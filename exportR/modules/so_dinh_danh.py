"""Issue "số định danh hàng hóa" on pus.customs.gov.vn by sending its requests, not by clicking.

The site is Oracle ADF: every action is a POST to the page itself, answered with XML.
The user logs in (captcha) in a private Chrome or Edge window. An account typed in the app is
only filled into that form: never log the password, and save it only through set_secret. Harmless requests run inside that page.

Each accepted "pt1:cb3" request creates a real number, and the site has no way to undo it.
Everything before it may be retried; that request itself must never be sent twice for one
number.
"""
import http.client
import json
import logging
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FutureTimeout
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font

from .browser import BrowserClosedError, BrowserError, open_browser
from .errors import describe_error
from .settings import APP_DIR

logger = logging.getLogger("exportR." + __name__)

URL = "https://pus.customs.gov.vn/faces/SoDinhDanh"
TARGETS = ("DN XNK", "DN KBC")
KINDS = ("Nhập khẩu", "Xuất khẩu", "Nội địa")
BACKUP_DIR = APP_DIR / "so_dinh_danh"  # a number lives here until the sheet has it

OPEN_ATTEMPTS = 3
PAGE_TIMEOUT = 20    # one page load once hung for 50 s
ISSUE_TIMEOUT = 180  # the server took 11 s on a normal day
FIND_SECONDS = 90    # after a lost reply the server may still be working
FIND_DELAY = 5
SEND_ATTEMPTS = 3
SEND_DELAY = 2

STATE = """(() => {
  if (location.protocol === 'chrome-error:') return 'error';
  if (location.pathname.endsWith('/Login')) return 'login';
  if (!location.pathname.endsWith('/SoDinhDanh'))
    return document.querySelector('[id$=":dinhDanhhangHoa"]') ? 'elsewhere' : 'loading';
  const form = document.getElementById('f1');
  return !window.__sdd && document.readyState === 'complete' && document.getElementById('pt1:b1')
    && ['javax.faces.ViewState', 'Adf-Window-Id', 'Adf-Page-Id'].every(name => form?.elements[name]?.value)
    ? 'ready' : 'loading';
})()"""

# Only on customs' own address, and never over something the user is typing
FILL_LOGIN = """((origin, user, password) => {
  const get = id => document.getElementById('pt1:' + id);
  const name = get('it1::content'), secret = get('it2::content'), captcha = get('it42::content');
  const type = get('rsoLoginType:_' + (user.includes('@') ? 0 : 1));  // email: portal account, tax code: VNACCS
  if (location.origin !== origin || !name || !secret || !type || document.readyState !== 'complete'
      || secret.value || (name.value && name.value !== user) || [name, secret].includes(document.activeElement)) return;
  if (!type.checked) type.click();
  for (const [field, value] of [[name, user], [secret, password]]) {
    field.value = value;
    field.dispatchEvent(new Event('change', {bubbles: true}));
  }
  captcha?.focus();
})"""

LIBRARY = r"""window.__sdd = (() => {
  const form = document.getElementById('f1'), field = name => form.elements[name].value;
  function request(id, type, extra = {}, process = id) {
    const page = {'Adf-Window-Id': field('Adf-Window-Id'), 'Adf-Page-Id': field('Adf-Page-Id')};
    return {
      url: location.origin + location.pathname + '?' + new URLSearchParams(page),
      headers: {'Adf-Rich-Message': 'true', 'Adf-Ads-Page-Id': '1',
                'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'},
      body: new URLSearchParams({
        'org.apache.myfaces.trinidad.faces.FORM': 'f1', ...page,
        'javax.faces.ViewState': field('javax.faces.ViewState'), ...extra,
        event: id,
        ['event.' + id]: `<m xmlns="http://oracle.com/richClient/comm"><k v="type"><s>${type}</s></k></m>`,
        'oracle.adf.view.rich.PROCESS': process,
      }).toString(),
    };
  }
  async function post(id, type) {
    const {url, headers, body} = request(id, type);
    const response = await fetch(url, {method: 'POST', headers, body});
    if (!response.ok) throw new Error('HTTP ' + response.status);
    return response.text();
  }
  async function dialog(id) {
    const xml = new DOMParser().parseFromString(await post(id, 'fetch'), 'text/xml');
    const html = [...xml.querySelectorAll('update')].find(update => update.id === id).textContent;
    return new DOMParser().parseFromString(html, 'text/html');
  }
  const text = (html, id) => html.getElementById(id + '::content').textContent.trim();
  return {
    // The number customs issued last in this login session, with their own record of it
    async last() {
      const html = await dialog('pt1:p1');
      return {code: text(html, 'pt1:it11'), taxCode: text(html, 'pt1:it14'), kind: text(html, 'pt1:it15'),
              target: text(html, 'pt1:it16'), issuedAt: text(html, 'pt1:it18')};
    },
    // Opens the form and returns the request that would issue a number, without sending it
    async open(kind, target, taxCode) {
      await post('pt1:b1', 'action');
      const html = await dialog('pt1:popupCapmoi');
      const option = (id, label) =>
        [...html.getElementById(id + '::content').options].find(o => o.text.trim() === label).value;
      const issue = request('pt1:cb3', 'action', {
        'pt1:soc1': option('pt1:soc1', target), 'pt1:soc2': option('pt1:soc2', kind),
        'pt1:it5': taxCode || text(html, 'pt1:it4'),
        'oracle.adf.view.rich.DELTAS': '{pt1:popupCapmoi={_shown=pt1:popupCapmoi}}',
      }, 'pt1:popupCapmoi,pt1:cb3');
      Object.assign(issue.headers, {'User-Agent': navigator.userAgent, Origin: location.origin, Referer: location.href});
      return issue;
    },
  };
})(), 0"""


class CustomsError(RuntimeError):
    """Message is ready to show to the user."""


class _Stopped(Exception):
    pass


_browser = None  # kept open between batches so one login is enough


def _open_browser():
    global _browser
    if not (_browser and _browser.alive):
        _browser = open_browser(APP_DIR / "browser")
    return _browser


class _Deadline:
    """Has the same is_set() as the Stop button's event."""
    def __init__(self, seconds):
        self._end = time.monotonic() + seconds

    def is_set(self):
        return time.monotonic() > self._end


def _open_page(browser, on_status, stop, login):
    """Load a fresh page, waiting as long as it takes for the user to log in."""
    def load():
        try:
            browser.goto(URL, PAGE_TIMEOUT)
        except BrowserClosedError:
            raise
        except BrowserError as e:  # no answer in time: just load it again, nothing was requested yet
            logger.warning(f"Customs page did not open: {e}")
            on_status("⏳ Trang hải quan chưa vào được, đang thử lại…")
            return False
        return True

    on_status("Đang mở trang hải quan…")
    loaded = load()
    since, asked_login = time.monotonic(), False
    while True:
        if stop.is_set():
            raise _Stopped
        if not loaded:
            loaded, since = load(), time.monotonic()
            continue
        try:
            state = browser.evaluate(STATE)
        except BrowserClosedError:
            raise
        except BrowserError:
            state = "loading"  # the page is changing under us
        if state == "ready":
            browser.evaluate(LIBRARY)
            return
        if state == "login":
            if not asked_login:
                browser.show()
                asked_login = True
            if login:
                origin = "{0.scheme}://{0.netloc}".format(urllib.parse.urlsplit(URL))
                try:
                    browser.evaluate(f"{FILL_LOGIN}(...{json.dumps([origin, *login])})")
                except BrowserClosedError:
                    raise
                except BrowserError as e:
                    logger.warning(f"Could not fill the login form: {e}")
            on_status(f"🔐 Hãy {'nhập mã xác nhận và bấm Đăng nhập' if login else 'đăng nhập hải quan'} "
                      f"trong cửa sổ {browser.name} vừa mở, app sẽ tự chạy tiếp.")
            since = time.monotonic()
        elif state == "elsewhere" or time.monotonic() - since > (3 if state == "error" else 30):
            if state != "elsewhere":
                on_status("⏳ Trang hải quan chưa vào được, đang thử lại…")
            loaded = load()
            since = time.monotonic()
        time.sleep(0.3)


def _send_once(browser, request):
    """Send the issuing request ourselves and return the answer, or None if it got lost.

    Not from the page: when a connection drops, the browser silently sends the POST again on a
    new one, and that would issue a second number.
    """
    cookies = "; ".join(f"{c['name']}={c['value']}" for c in browser.cookies(request["url"]))
    post = urllib.request.Request(
        request["url"], request["body"].encode(), {**request["headers"], "Cookie": cookies})
    try:
        with urllib.request.urlopen(post, timeout=ISSUE_TIMEOUT) as response:
            return response.read().decode("utf-8")
    except urllib.error.HTTPError as e:
        logger.warning(f"Issue request answered with {e}")
    except urllib.error.URLError:
        raise  # could not even connect, so nothing was requested
    except (OSError, http.client.HTTPException) as e:
        logger.warning(f"Lost the reply to an issue request: {e!r}")
    return None


def _refusal(reply):
    """The error message customs put in the reply, if any."""
    found = re.search(r"TYPE_(?:ERROR|FATAL),'((?:[^'\\]|\\.)*)','((?:[^'\\]|\\.)*)'", reply or "")
    if not found:
        return None
    unescape = lambda m: m[3] or chr(int(m[1] or m[2], 16))
    return ": ".join(re.sub(r"\\(?:u([0-9a-fA-F]{4})|x([0-9a-fA-F]{2})|(.))", unescape, text)
                     for text in found.groups() if text)


def _issue_one(browser, kind, target, tax_code, login, on_status, stop):
    for attempt in range(1, OPEN_ATTEMPTS + 1):
        try:
            _open_page(browser, on_status, stop, login)
            on_status("Đang xin số…")
            before = browser.evaluate("__sdd.last()")["code"]
            request = browser.evaluate(
                f"__sdd.open({json.dumps(kind)}, {json.dumps(target)}, {json.dumps(tax_code)})")
            reply = _send_once(browser, request)
            break
        except BrowserClosedError:
            raise
        except (BrowserError, urllib.error.URLError) as e:
            logger.warning(f"Nothing requested yet, attempt {attempt}/{OPEN_ATTEMPTS} failed: {e}")
            if attempt == OPEN_ATTEMPTS:
                raise CustomsError(f"Không mở được form cấp số trên trang hải quan ({e}).") from e

    # Point of no return: from here on only look for the number, never ask again.
    # The Stop button does not cut this short, or a real number could be lost.
    give_up, reopen = _Deadline(FIND_SECONDS), False
    while not give_up.is_set():
        try:
            if reopen:
                on_status("⚠️ Mất phản hồi từ hải quan, đang tìm lại số vừa xin…")
                time.sleep(FIND_DELAY)
                _open_page(browser, on_status, give_up, login)
            reopen = True
            number = browser.evaluate("__sdd.last()")
            if number["code"] and number["code"] != before:
                return number
        except BrowserClosedError:
            break
        except (BrowserError, _Stopped) as e:
            logger.warning(f"Could not look for the number: {e!r}")
        if refusal := _refusal(reply):
            raise CustomsError(f"Hải quan không cấp số: {refusal}")
    raise CustomsError("Mất phản hồi, không rõ hải quan đã cấp số hay chưa. Đã dừng để tránh cấp trùng, "
                       "hãy bấm Tra cứu trên trang hải quan để kiểm tra trước khi chạy tiếp.")


def _date(text):
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return text


def write_report(path, numbers):
    wb = Workbook()
    ws = wb.active
    ws.title = "Số định danh"
    ws.append(["STT", "Số định danh", "Loại hàng hóa", "Đối tượng", "MST", "Ngày cấp"])
    for column, width in zip("ABCDEF", (6, 20, 15, 12, 16, 20)):
        ws.column_dimensions[column].width = width
        ws[f"{column}1"].font = Font(bold=True)
    ws.freeze_panes = "A2"
    for row, number in enumerate(numbers, start=2):
        ws.append([row - 1, number["code"], number["kind"], number["target"], number["taxCode"],
                   _date(number["issuedAt"])])
        ws[f"F{row}"].number_format = "dd/mm/yyyy hh:mm:ss"
    wb.save(path)


def _sheet_error(reply):
    """Why the Apps Script did not save the row, or None. It answers 200 even when it fails."""
    if reply.startswith("<"):
        return "Apps Script trả về trang lỗi, hãy kiểm tra lại URL và quyền truy cập"
    try:
        answer = json.loads(reply)
    except ValueError:
        return None
    if isinstance(answer, dict) and (answer.get("ok") is False or answer.get("status") == "error"
                                     or answer.get("error") or answer.get("errors")):
        return str(answer.get("message") or answer.get("error") or answer.get("errors") or reply)[:300]
    return None


def _send_to_sheet(url, row, say):
    """_post_row, telling the user every second that we are still waiting: Google can take a minute."""
    with ThreadPoolExecutor(1) as pool:
        task, seconds = pool.submit(_post_row, url, row), 0
        while True:
            say(f"Đang gửi {row['code']} tới Apps Script" + (f"… đã chờ {seconds} giây" if seconds else "…"))
            try:
                return task.result(timeout=1)
            except FutureTimeout:
                seconds += 1


def _post_row(url, row):
    """Post one row the way webR did. Returns the problem, or None once it is saved.

    Unlike asking customs, repeating this is harmless: at worst the sheet gets a row twice.
    """
    for attempt in range(SEND_ATTEMPTS):
        if attempt:
            time.sleep(SEND_DELAY)
        try:
            post = urllib.request.Request(url, json.dumps(row).encode(), {"Content-Type": "application/json"})
            with urllib.request.urlopen(post, timeout=60) as response:
                problem = _sheet_error(response.read().decode("utf-8", "replace").strip())
        except (OSError, http.client.HTTPException, ValueError) as e:
            problem = str(e)
        if not problem:
            return None
        logger.warning(f"Apps Script attempt {attempt + 1}/{SEND_ATTEMPTS} failed: {problem}")
    return problem


def run_batch(kinds, target, tax_code, script_url, login, on_status, on_number, stop):
    """Issue one number per entry in kinds and send each to the Google Sheet's Apps Script.

    login: (user name, password) to fill in when customs asks, or None.
    Returns (how many were sent, Excel file with the number that was not or None, problem
    for the user or None). A number that cannot be sent ends the batch.
    """
    sent = 0
    try:
        browser = _open_browser()
        for i, kind in enumerate(kinds, 1):
            if stop.is_set():
                raise _Stopped
            say = lambda text: on_status(f"[{i}/{len(kinds)}] {text}")
            number = _issue_one(browser, kind, target, tax_code.strip(), login, say, stop)
            on_number(number)
            backup = BACKUP_DIR / f"SDD_{number['code']}.xlsx"  # in case the app dies while sending
            try:
                BACKUP_DIR.mkdir(parents=True, exist_ok=True)
                write_report(backup, [number])
            except Exception:  # must not keep the number from being sent
                logger.exception("Could not write the backup file")
            problem = _send_to_sheet(script_url, {
                "code": number["code"], "qr": "", "invoiceNo": number["taxCode"],
                "runIndex": i, "configTarget": str(TARGETS.index(target)), "configType": str(KINDS.index(kind)),
                "runInConfig": kinds[:i].count(kind), "runsInConfig": kinds.count(kind)}, say)
            if problem:
                kept = backup if backup.exists() else None
                return sent, kept, (f"Số {number['code']} đã cấp nhưng chưa gửi được tới Apps Script ({problem}). "
                                    + (f"Số được lưu ở {kept}" if kept else "Hãy chép lại số trong bảng."))
            sent += 1
            backup.unlink(missing_ok=True)
    except _Stopped:
        return sent, None, "Đã dừng theo yêu cầu."
    except (CustomsError, BrowserError) as e:
        return sent, None, str(e)
    except Exception as e:
        logger.exception("Issuing numbers failed")
        return sent, None, describe_error(e)
    return sent, None, None
