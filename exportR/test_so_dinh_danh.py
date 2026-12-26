"""Run: python test_so_dinh_danh.py [Chrome|Edge]   (default: the one the app would pick; never touches the real site)"""
import http.server
import json
import logging
import os
import socket
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
os.environ["LOCALAPPDATA"] = tmp.name  # must be set before modules.settings is imported

from openpyxl import load_workbook

from modules import browser, so_dinh_danh as sdd

logging.getLogger("exportR").addHandler(logging.NullHandler())  # failures below are on purpose
COMPANY = "0100000000"
FORM_SHOWN = "{pt1:popupCapmoi={_shown=pt1:popupCapmoi}}"


class Customs(http.server.BaseHTTPRequestHandler):
    """Fake customs site. Shapes copied from requests recorded on pus.customs.gov.vn, 26/12/2026."""
    protocol_version = "HTTP/1.1"
    issued = []        # every number given out, whether or not the app heard about it
    asked = 0          # how many times a number was requested
    faults = []        # for the next requests: "drop" (issue, lose reply), "slow drop", "crash", "refuse",
                       # "bare" (number without its date)
    broken_opens = 0   # how many times opening the form fails first
    down_until = 0     # page loads get no answer at all before this time
    rejected = []      # requests a real ADF server would not accept
    page_id = 0
    form_page = None
    hangs = 0          # how many page loads get no answer for a long time
    sid = 1            # session customs accepts; changing it logs the user out
    login_host = "127.0.0.1"
    typed = ""         # what the user already typed as user name on the login page
    seen = []          # login form as the user finds it, then again after customs emptied the password
    sheet = []         # rows the Apps Script received
    sheet_delay = 0    # seconds the Apps Script takes
    sheet_replies = [] # its next answers as (status, text); otherwise it accepts the row

    def do_GET(self):
        path, _, query = self.path.partition("?")
        if time.monotonic() < self.down_until:
            self.close_connection = True
            return self.connection.shutdown(socket.SHUT_RDWR)
        if path == "/echo":  # Apps Script answers through a redirect
            return self.reply('{"ok":true}', kind="application/json")
        if path == "/faces/Login":  # field ids copied from the real page; the script stands in for the user
            return self.reply(f"""<input id="pt1:it1::content" value="{self.typed}">
                <input id="pt1:it2::content" type="password">
                <input type="radio" name="pt1:rsoLoginType" id="pt1:rsoLoginType:_0" value="0" checked>
                <input type="radio" name="pt1:rsoLoginType" id="pt1:rsoLoginType:_1" value="1">
                <input id="pt1:it42::content"><script>
                const get = id => document.getElementById('pt1:' + id);
                const look = () => fetch('/seen', {{method: 'POST', body: JSON.stringify([get('it1::content').value,
                  get('it2::content').value, get('rsoLoginType:_1').checked, document.activeElement.id])}});
                setTimeout(async () => {{ await look(); get('it2::content').value = ''; document.activeElement.blur(); }}, 900);
                setTimeout(async () => {{ await look();
                  location = 'http://127.0.0.1:{self.server.server_port}/faces/Enter'; }}, 1800);</script>""")
        if path == "/faces/Enter":
            return self.reply("", 302, **{"Location": "/faces/ChooseDocument", "Set-Cookie": f"sid={self.sid}; Path=/"})
        if path == "/faces/ChooseDocument":
            return self.reply('<div id="pt1:dc7:dinhDanhhangHoa">Định danh hàng hóa</div>')
        if path != "/faces/SoDinhDanh":
            return self.reply("", 404)
        if f"sid={self.sid}" not in self.headers.get("Cookie", ""):
            return self.reply("", 302, Location=f"http://{self.login_host}:{self.server.server_port}/faces/Login")
        if Customs.hangs:
            Customs.hangs -= 1
            time.sleep(12)
        if "_afrLoop" not in query:
            return self.reply("<script>location.replace('?_afrLoop=1')</script>")
        Customs.page_id += 1
        self.reply(f"""<form id="f1" method="post">
            <input type="hidden" name="org.apache.myfaces.trinidad.faces.FORM" value="f1">
            <input type="hidden" name="javax.faces.ViewState" value="!state{self.page_id}"></form>
            <div id="pt1:b1">Cấp mới</div>
            <script>history.replaceState(null, '', location.pathname);
            for (const [name, value] of [['Adf-Window-Id', 'w1'], ['Adf-Page-Id', '{self.page_id}']])
              f1.append(Object.assign(document.createElement('input'), {{type: 'hidden', name, value}}));</script>""")

    def do_POST(self):
        body = self.rfile.read(int(self.headers["Content-Length"])).decode()
        if self.path == "/seen":
            Customs.seen.append(json.loads(body))
            return self.reply("")
        if self.path == "/exec":
            time.sleep(self.sheet_delay)
            if self.sheet_replies:
                status, text = Customs.sheet_replies.pop(0)
                return self.reply(text, status)
            Customs.sheet.append(json.loads(body))
            return self.reply("", 302, Location="/echo")
        form = dict(urllib.parse.parse_qsl(body, keep_blank_values=True))
        event = form.get("event")
        kind = "fetch" if event in ("pt1:popupCapmoi", "pt1:p1") else "action"
        wanted = {
            "org.apache.myfaces.trinidad.faces.FORM": "f1", "Adf-Window-Id": "w1",
            "Adf-Page-Id": str(self.page_id), "javax.faces.ViewState": f"!state{self.page_id}",
            f"event.{event}": f'<m xmlns="http://oracle.com/richClient/comm"><k v="type"><s>{kind}</s></k></m>',
            "oracle.adf.view.rich.PROCESS": "pt1:popupCapmoi,pt1:cb3" if event == "pt1:cb3" else event,
        }
        wrong = [k for k, v in wanted.items() if form.get(k) != v]
        if f"sid={self.sid}" not in self.headers.get("Cookie", "") or self.headers.get("Adf-Rich-Message") != "true":
            wrong.append("headers")
        if "Mozilla/5.0" not in self.headers.get("User-Agent", ""):
            wrong.append("User-Agent")  # the real server answers 500 to anything else
        if wrong:
            Customs.rejected.append((event, wrong))
            return self.reply("", 500)

        if event == "pt1:b1":
            if Customs.broken_opens:
                Customs.broken_opens -= 1
                return self.reply("", 500)
            return self.partial({"pt1:pc1:t2": "<div></div>"})
        if event == "pt1:popupCapmoi":
            Customs.form_page = self.page_id
            options = lambda labels: "".join(f'<option value="{i}">{t}</option>' for i, t in enumerate(labels))
            return self.partial({event: f"""<span id="pt1:it4::content">{COMPANY}</span>
                <select id="pt1:soc1::content" name="pt1:soc1">{options(sdd.TARGETS)}</select>
                <select id="pt1:soc2::content" name="pt1:soc2">{options(sdd.KINDS)}</select>
                <input id="pt1:it5::content" name="pt1:it5">"""})
        if event == "pt1:p1":
            n = self.issued[-1] if self.issued else dict.fromkeys(("code", "tax", "kind", "target", "at"), "")
            return self.partial({event: f"""<span id="pt1:it11::content">{n['code']}</span>
                <span id="pt1:it14::content">{n['tax']}</span><span id="pt1:it15::content">{n['kind']}</span>
                <span id="pt1:it16::content">{n['target']}</span><span id="pt1:it18::content">{n['at']}</span>"""})
        if event == "pt1:cb3":
            return self.issue(form)
        Customs.rejected.append((event, ["unknown event"]))
        self.reply("", 500)

    def issue(self, form):
        Customs.asked += 1
        if self.form_page != self.page_id or form.get("oracle.adf.view.rich.DELTAS") != FORM_SHOWN:
            Customs.rejected.append(("pt1:cb3", ["form not open"]))
            return self.reply("", 500)
        fault = Customs.faults.pop(0) if Customs.faults else ""
        if fault == "crash":
            return self.reply("", 500)
        if fault == "refuse":
            return self.partial({"pt1:it5": ""}, "AdfPage.PAGE.addMessage('pt1:it5', new AdfFacesMessage("
                                r"AdfFacesMessage.TYPE_ERROR,'M\xe3 s\u1ed1 thu\u1ebf','Kh\xf4ng t\u1ed3n t\u1ea1i',null));")
        bare = fault == "bare"
        give = lambda: Customs.issued.append({
            "code": f"1126{len(self.issued) + 1:011d}", "tax": form["pt1:it5"],
            "at": "" if bare else "2026-12-26 09:54:31",
            "kind": sdd.KINDS[int(form["pt1:soc2"])], "target": sdd.TARGETS[int(form["pt1:soc1"])]})
        if fault == "slow drop":  # connection lost while the server is still working
            threading.Timer(3, give).start()
        else:
            give()
        if fault and not bare:
            self.close_connection = True
            return self.connection.shutdown(socket.SHUT_RDWR)
        self.partial({"pt1:pc1:t2": "<div></div>"})

    def partial(self, updates, script=""):
        parts = "".join(f'<update id="{k}"><![CDATA[{v}]]></update>' for k, v in updates.items())
        self.reply(f'<?xml version="1.0" ?><partial-response><changes>{parts}'
                   f"<eval><![CDATA[{script}]]></eval></changes></partial-response>", kind="text/xml")

    def reply(self, text, status=200, kind="text/html", **headers):
        data = text.encode()
        self.send_response(status)
        for k, v in {"Content-Type": f"{kind};charset=utf-8", "Content-Length": len(data), **headers}.items():
            self.send_header(k, str(v))
        self.end_headers()
        try:
            self.wfile.write(data)
        except ConnectionError:  # the app gave up on a page that hung, as it should
            self.close_connection = True

    def log_message(self, *args):
        pass


def run(kinds, faults=(), broken_opens=0, tax_code="", stop_after=None, stop_on=None, target="DN XNK", sheet_replies=(), login=None):
    """One batch against the fake site. Returns (file with an unsent number, problem, numbers shown, issued, times asked)."""
    Customs.faults, Customs.broken_opens = list(faults), broken_opens
    Customs.sheet, Customs.sheet_replies = [], list(sheet_replies)
    already, asked = len(Customs.issued), Customs.asked
    stop, shown = threading.Event(), []

    def on_number(number):
        shown.append(number)
        if len(shown) == stop_after:
            stop.set()

    def on_status(text):
        statuses.append(text)
        if stop_on and stop_on in text:
            stop.set()

    sent, path, problem = sdd.run_batch(kinds, target, tax_code, SCRIPT_URL, login, on_status, on_number, stop)
    time.sleep(0.3)
    assert not Customs.rejected, Customs.rejected
    assert [row["code"] for row in Customs.sheet] == [n["code"] for n in shown][:sent], Customs.sheet
    assert (path is None) == (sent == len(shown)) == (not list(sdd.BACKUP_DIR.glob("*"))), (sent, path)
    return path, problem, [n["code"] for n in shown], Customs.issued[already:], Customs.asked - asked


server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Customs)
threading.Thread(target=server.serve_forever, daemon=True).start()
sdd.URL = f"http://127.0.0.1:{server.server_port}/faces/SoDinhDanh"
SCRIPT_URL = f"http://127.0.0.1:{server.server_port}/exec"
sdd.FIND_SECONDS, sdd.FIND_DELAY, sdd.SEND_DELAY = 6, 1, 0.1
statuses = []
if len(sys.argv) > 1:
    browser.BROWSERS = {sys.argv[1]: browser.BROWSERS[sys.argv[1]]}
sdd._browser = browser.open_browser(Path(tmp.name), "--headless=new")
print("Testing with", sdd._browser.name)
try:
    # Waits for the site and the login, then issues each kind and sends it like webR did
    Customs.down_until = time.monotonic() + 5
    path, problem, shown, issued, asked = run(["Nhập khẩu", "Nội địa"])
    assert problem is None, problem
    assert any("chưa vào được" in s for s in statuses), statuses  # site was down at first
    assert any("đăng nhập" in s for s in statuses), statuses
    assert [n["kind"] for n in issued] == ["Nhập khẩu", "Nội địa"]
    assert {(n["target"], n["tax"]) for n in issued} == {("DN XNK", COMPANY)}  # blank = own company
    assert shown == [n["code"] for n in issued]
    assert Customs.sheet[1] == {"code": shown[1], "qr": "", "invoiceNo": COMPANY, "runIndex": 2, "configTarget": "0",
                                "configType": "2", "runInConfig": 1, "runsInConfig": 1}, Customs.sheet[1]

    assert Customs.seen == [["", "", False, ""]] * 2, Customs.seen  # no account given: form left alone

    # The account typed in the app is filled in, again if customs empties the password; captcha is up to the user
    captcha, secret = "pt1:it42::content", "p'a\"s\\s</script>ệ"
    for login, host, typed, wanted in (
            (("me@example.com", secret), "127.0.0.1", "", ["me@example.com", secret, False, captcha]),
            (("0100000000", secret), "127.0.0.1", "", ["0100000000", secret, True, captcha]),
            (("me@example.com", secret), "127.0.0.1", "other", ["other", "", False, ""]),  # user's own typing wins
            (("me@example.com", secret), "localhost", "", ["", "", False, ""])):  # never on another site
        Customs.sid, Customs.login_host, Customs.typed, Customs.seen = Customs.sid + 1, host, typed, []
        statuses.clear()
        _, problem, _, _, asked = run(["Nhập khẩu"], login=login)
        assert (problem, asked) == (None, 1) and Customs.seen == [wanted] * 2, (problem, host, Customs.seen)
        assert not any(secret in s for s in statuses)

    # Another company and object type
    _, problem, _, issued, _ = run(["Xuất khẩu"], tax_code=" 0200000000 ", target="DN KBC")
    assert problem is None and (issued[0]["target"], issued[0]["tax"]) == ("DN KBC", "0200000000")

    # Missing details must not stop the number itself from being sent
    _, problem, _, _, _ = run(["Nhập khẩu"], ["bare"])
    assert problem is None, problem

    # The reply is lost but the number exists: find it, never request another
    for fault in ("drop", "slow drop"):
        _, problem, shown, issued, asked = run(["Nhập khẩu"], [fault])
        assert (problem, len(issued), asked) == (None, 1, 1), (fault, problem, issued, asked)
        assert shown == [issued[0]["code"]]

    # Pressing Stop while looking for a lost number must not abandon it
    _, problem, shown, issued, asked = run(["Nhập khẩu"], ["slow drop"], stop_on="Mất phản hồi")
    assert problem is None and shown == [issued[0]["code"]] and asked == 1, (problem, shown, asked)

    # Nobody can tell whether a number was issued: stop, keep what we have, do not ask again
    _, problem, shown, issued, asked = run(["Nhập khẩu"] * 3, ["", "crash"])
    assert "Tra cứu" in problem and asked == 2 and len(shown) == len(issued) == 1, (problem, asked)

    # Refused by customs: show their reason
    path, problem, shown, _, asked = run(["Nhập khẩu"] * 2, ["refuse"])
    assert "Mã số thuế" in problem and "Không tồn tại" in problem and asked == 1, problem
    assert path is None and not shown

    # Failing before the request is sent is harmless, so it is retried
    _, problem, _, issued, asked = run(["Nhập khẩu"], broken_opens=2)
    assert (problem, len(issued), asked) == (None, 1, 1), (problem, asked)

    # So is a request that could not even reach customs
    urlopen, failures = urllib.request.urlopen, [urllib.error.URLError("no route")]
    urllib.request.urlopen = lambda *a, **k: (_ for _ in ()).throw(failures.pop()) if failures else urlopen(*a, **k)
    _, problem, _, issued, asked = run(["Nhập khẩu"])
    urllib.request.urlopen = urlopen
    assert not failures and (problem, len(issued), asked) == (None, 1, 1), (problem, asked)

    # Stop button: the number in progress finishes, the rest are not requested
    _, problem, shown, issued, asked = run(["Nhập khẩu"] * 3, stop_after=1)
    assert "dừng" in problem.lower() and asked == len(shown) == 1, problem

    # The customs page hangs: say so, and load it again instead of waiting for it
    Customs.hangs, sdd.PAGE_TIMEOUT, started = 2, 2, time.monotonic()
    statuses.clear()
    _, problem, _, _, asked = run(["Nhập khẩu"])
    sdd.PAGE_TIMEOUT = 20
    assert (problem, asked) == (None, 1) and time.monotonic() - started < 11, (problem, asked)
    assert "Đang mở trang hải quan" in statuses[0] and any("chưa vào được" in s for s in statuses), statuses

    # Apps Script can take a minute: the user sees that the app is still waiting
    Customs.sheet_delay = 2.5
    statuses.clear()
    _, problem, _, _, _ = run(["Nhập khẩu"])
    Customs.sheet_delay = 0
    assert problem is None and any("2 giây" in s and "Apps Script" in s for s in statuses), statuses

    # The sheet fails for a moment: send the same number again
    _, problem, _, _, asked = run(["Nhập khẩu"], sheet_replies=[(500, ""), (200, '{"status":"error","message":"busy"}')])
    assert problem is None and asked == 1, problem

    # The sheet keeps failing, whatever form that takes: request no more numbers and keep this one in a file
    for reply, reason in (((200, '{"status":"error","message":"no sheet"}'), "no sheet"),
                          ((200, '{"ok":false,"error":"denied"}'), "denied"),
                          ((200, "<!DOCTYPE html><title>Error</title>"), "Apps Script")):
        path, problem, shown, _, asked = run(["Nhập khẩu"] * 3, sheet_replies=[reply] * 3)
        assert asked == 1 and reason in problem and str(path) in problem and shown[0] in problem, problem
        ws = load_workbook(path).active
        assert ws["B2"].value == shown[0] and ws["F2"].value.year == 2026
        path.unlink()

    # Browser window closed by the user: clear message, and nothing was requested
    sdd._browser.close()
    sdd._open_browser = lambda: sdd._browser
    _, problem, _, _, asked = run(["Nhập khẩu"])
    assert f"Cửa sổ {sdd._browser.name} đã đóng" in problem and asked == 0, problem
finally:
    sdd._browser.close()
    server.shutdown()

# Chrome first; Edge when Chrome is missing, or starts but cannot be controlled (here: quits at once)
if len(sys.argv) == 1:
    find = browser._find
    quits = Path(os.environ["SystemRoot"]) / "System32" / "hostname.exe"
    for i, (chrome, wanted) in enumerate(((find("chrome.exe"), "Chrome" if find("chrome.exe") else "Edge"),
                                          (None, "Edge"), (str(quits), "Edge"))):
        browser._find = lambda exe: chrome if exe == "chrome.exe" else find(exe)
        opened = browser.open_browser(Path(tmp.name) / str(i), "--headless=new")
        opened.close()
        assert opened.name == wanted, (chrome, opened.name)
    browser._find = lambda exe: None
    try:
        browser.open_browser(Path(tmp.name) / "none")
        assert False, "no browser, so this must fail"
    except browser.BrowserError as e:
        assert "Chrome" in str(e) and "Edge" in str(e), e

print("PASS")
