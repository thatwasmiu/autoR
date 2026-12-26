"""A private Chrome (or Edge) window that Python can run JavaScript in.

Talks DevTools over a pipe instead of a debugging port: any program on the PC could
connect to a port and take over the logged-in session. The browser also quits by
itself when the pipe closes, so it never outlives the app.
"""
import json
import logging
import msvcrt
import os
import queue
import subprocess
import threading
import time
import winreg

logger = logging.getLogger("exportR." + __name__)

APP_PATHS = "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\"
BROWSERS = {"Chrome": "chrome.exe", "Edge": "msedge.exe"}  # in order of preference


class BrowserError(RuntimeError):
    """Message is ready to show to the user."""


class BrowserClosedError(BrowserError):
    pass


def _find(exe):
    """Path of an installed browser, or None."""
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            path = winreg.QueryValue(hive, APP_PATHS + exe).strip('"')
        except OSError:
            continue
        if os.path.isfile(path):
            return path
    return None


def open_browser(folder, *args):
    """Start the first browser that can be controlled. Logins are kept in folder, one profile each."""
    problem = BrowserError("Không tìm thấy Chrome hoặc Edge trên máy này.")
    for name, exe in BROWSERS.items():
        program = _find(exe)
        if not program:
            continue
        browser = None
        try:
            browser = Browser(name, program, folder / name.lower(), *args)
            browser._call("Browser.getVersion")  # a company policy may forbid controlling it
            return browser
        except (OSError, BrowserError) as e:
            logger.warning(f"Cannot use {name}: {e}")
            problem = e if isinstance(e, BrowserError) else BrowserError(f"Không mở được {name}: {e}")
            if browser:
                browser.close()
    raise problem


class Browser:
    def __init__(self, name, program, profile, *args):
        """profile: folder for this window's own logins, separate from the user's own browser."""
        self.name = name
        their_in, self._out = os.pipe()
        self._in, their_out = os.pipe()
        handles = [msvcrt.get_osfhandle(their_in), msvcrt.get_osfhandle(their_out)]
        try:
            for handle in handles:
                os.set_handle_inheritable(handle, True)
            self._process = subprocess.Popen(
                [program, "--remote-debugging-pipe",
                 f"--remote-debugging-io-pipes={handles[0]},{handles[1]}",
                 f"--user-data-dir={profile}", "--no-first-run", "--no-default-browser-check",
                 *args, "about:blank"],
                startupinfo=subprocess.STARTUPINFO(lpAttributeList={"handle_list": handles}))
        finally:
            os.close(their_in)
            os.close(their_out)
        self._last_id = 0
        self._target = self._session = None
        self._replies = queue.Queue()
        threading.Thread(target=self._read, daemon=True).start()

    def _read(self):
        """Own thread: a pipe read cannot time out, a queue can."""
        buffer = b""
        try:
            while chunk := os.read(self._in, 65536):
                *messages, buffer = (buffer + chunk).split(b"\0")
                for message in messages:
                    self._replies.put(json.loads(message))
        except OSError:
            pass
        self._replies.put(None)

    @property
    def alive(self):
        return self._process.poll() is None

    def _call(self, method, params=None, session=None, timeout=30):
        self._last_id += 1
        message = {"id": self._last_id, "method": method, "params": params or {}}
        if session:
            message["sessionId"] = session
        try:
            os.write(self._out, json.dumps(message).encode() + b"\0")
            deadline = time.monotonic() + timeout
            while True:
                reply = self._replies.get(timeout=max(0, deadline - time.monotonic()))
                if reply is None:
                    self._replies.put(None)  # keep it for the next call
                    raise OSError
                if reply.get("id") == self._last_id:
                    break
        except queue.Empty:
            raise BrowserError(f"{self.name} không phản hồi sau {timeout} giây.") from None
        except OSError:
            raise BrowserClosedError(f"Cửa sổ {self.name} đã đóng. Nếu đang mở 2 Poppico thì tắt bớt 1.") from None
        if "error" in reply:
            raise BrowserError(reply["error"]["message"])
        return reply["result"]

    def goto(self, url, timeout=60):
        """Open url in our tab, or in a new one if the user closed it."""
        tabs = [t["targetId"] for t in self._call("Target.getTargets")["targetInfos"] if t["type"] == "page"]
        if self._target not in tabs:
            self._target = tabs[0] if tabs and not self._target else \
                self._call("Target.createTarget", {"url": "about:blank"})["targetId"]
            self._session = self._call(
                "Target.attachToTarget", {"targetId": self._target, "flatten": True})["sessionId"]
        self._call("Page.navigate", {"url": url}, self._session, timeout)

    def evaluate(self, script, timeout=30):
        """Value of a JavaScript expression in our tab; waits for promises."""
        reply = self._call("Runtime.evaluate", {
            "expression": script, "awaitPromise": True, "returnByValue": True}, self._session, timeout)
        if "exceptionDetails" in reply:
            details = reply["exceptionDetails"]
            text = details.get("exception", {}).get("description") or details["text"]
            raise BrowserError(text.splitlines()[0])
        return reply["result"].get("value")

    def cookies(self, url):
        return self._call("Network.getCookies", {"urls": [url]}, self._session)["cookies"]

    def show(self):
        self._call("Page.bringToFront", session=self._session)

    def close(self):
        try:
            os.close(self._out)
        except OSError:
            pass  # already closed
        try:
            self._process.wait(10)
        except subprocess.TimeoutExpired:
            self._process.kill()
