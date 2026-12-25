# Local web UI for Payment Tool. Binds 127.0.0.1 only, serves app\ui and runs each step as a job.
# Started by "Payment Tool.bat" with pyembed\pythonw.exe (no console window).
#   python.exe app\server.py --diag   -> same server with the log in a console (for troubleshooting)
import os, re, sys, json, time, glob, codecs, shutil, socket, zipfile, ctypes, tempfile, threading, subprocess, webbrowser
import io, csv, stat, unicodedata
import urllib.request, urllib.error
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from layout import (APP, ROOT, DATA, DONE, PEOPLE, people_dirs, scan_full, read_invoice, read_check_log, check_problem,
                    done_names, pdf_text, pdf_kind, is_all, make_all)
import access as A
import slip as SL
import pick

# a locked PC still gets the page, its lock screen, the update and the close buttons; every other API says 409
FREE_GET  = {"/api/state", "/api/access", "/api/job", "/api/update/check"}
FREE_POST = {"/api/ping", "/api/run", "/api/answer", "/api/stop", "/api/restart", "/api/quit"}

PORT    = 8711
HOST    = "127.0.0.1"
UI      = os.path.join(APP, "ui")
DUMP    = os.path.join(APP, "dump")
VERFILE = os.path.join(ROOT, "VERSION")
CFGFILE = os.path.join(APP, "update.json")
TOKFILE = os.path.join(DUMP, "ui_token.txt")
LOGFILE = os.path.join(DUMP, "server.log")
INPUT   = os.path.join(DATA, "Request_Input.xlsx")
CHECKLOG= os.path.join(DATA, "Check_Log.xlsx")
GUIDE   = os.path.join(ROOT, "Operating_Guide.html")
BAT     = os.path.join(ROOT, "Payment Tool.bat")
NAME    = "Payment Tool - Nam Doo"
DIAG    = "--diag" in sys.argv

PY   = [sys.executable] if sys.executable else ["py", "-3.12"]
NODE = os.path.join(APP, "node.exe")
if not os.path.exists(NODE): NODE = "node"
NO_WINDOW = 0x08000000 if os.name == "nt" else 0
ANSI = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")   # colour codes in child output


def log(msg):
    line = time.strftime("%H:%M:%S ") + str(msg)
    if DIAG: print(line, flush=True)
    try:
        os.makedirs(DUMP, exist_ok=True)
        with open(LOGFILE, "a", encoding="utf-8") as f: f.write(line + "\n")
    except Exception: pass


OLD_NAME = "Payment Tool"

def rename_old_shortcut():
    """The app used to be called OLD_NAME: rename its Desktop and Start menu shortcuts to NAME (once)."""
    try:
        buf = ctypes.create_unicode_buffer(260)
        for csidl in (0x10, 0x02):                # Desktop, Start menu Programs
            if ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf) != 0: continue
            old = os.path.join(buf.value, OLD_NAME + ".lnk"); new = os.path.join(buf.value, NAME + ".lnk")
            if os.path.exists(old):
                if os.path.exists(new): os.remove(old)
                else: os.rename(old, new)
    except Exception as ex:
        log("rename shortcut: %r" % ex)



def box(msg, title=NAME):
    """Fatal error popup: pythonw has no console, so a message box is the only way to be seen."""
    if DIAG: print(msg, flush=True); return
    try: ctypes.windll.user32.MessageBoxW(0, str(msg), title, 0x10)
    except Exception: pass


def version():
    try: return open(VERFILE, encoding="utf-8").read().strip() or "0.0.0"
    except Exception: return "0.0.0"


def cfg():
    out = {"repo": "", "branch": "main", "token": ""}
    try: out.update(json.load(open(CFGFILE, encoding="utf-8")))
    except Exception: pass
    return out


# ------------------------------------------------------------------ jobs
class Job:
    """One step of the tool = a chain of child processes, output streamed to the page.
    A child that prints '[[ASK]] <text>' is waiting for the user to click a button here;
    the answer is a newline written to its stdin."""
    def __init__(self, action, steps, label):
        self.action, self.steps, self.label = action, steps, label
        self.lines, self.ask, self.rc = [], None, None
        self.progress = ""              # last \r line (a progress bar), shown on its own row
        self.state = "running"          # running | waiting | login | done
        self.started = time.time()
        self.proc = None
        self.stopped = False
        # Edge windows open before a portal step, so the one playwright opens can be told apart
        self.before = edge_windows() if action in ("fill", "login") else None
        self.lock = threading.Lock()

    def put(self, text):
        with self.lock:
            self.lines.append(text); self.progress = ""

    def answer(self, text=""):
        p = self.proc
        self.ask = None
        if self.state in ("waiting", "login"): self.state = "running"
        if p and p.poll() is None:
            try:
                p.stdin.write(((text or "") + "\n").encode("utf-8")); p.stdin.flush(); return True
            except Exception: return False
        return False

    def feed(self, text, ended_with_cr):
        """One chunk of child output. A chunk that ended with \\r is a progress bar redrawing
        itself on the same line, so it replaces the progress row instead of piling up."""
        text = ANSI.sub("", text).rstrip()      # Invoice Check colours its bar, the page shows plain text
        if not text: return
        if ended_with_cr:
            with self.lock: self.progress = text
            return
        if text.startswith("[[FRONT]]"):          # the portal step wants its Edge window seen
            if self.before is not None:
                threading.Thread(target=raise_portal, args=(self.before,), daemon=True).start()
            return
        if text.startswith("[[USER]]"):           # the portal login of this account (login.js checkLogin)
            user = text[8:].strip()
            if user and getattr(self, "acc", ""):
                try: users_learn(self.acc, user)
                except Exception as ex: log("portal user: %r" % ex)
            if user: self.put("Logged in to the portal as " + user)
            return
        if text.startswith("[[EMAIL]]"):          # the email this account picks on the Microsoft list ("-" = forget)
            email = text[9:].strip()
            if getattr(self, "acc", ""):
                try: users_learn(self.acc, "" if email == "-" else email, key="email")
                except Exception as ex: log("portal email: %r" % ex)
            if email and email != "-": self.put("Saved the email of this account: " + email)
            return
        if text.startswith("[[ASK]]"):
            self.ask = text[7:].strip(); self.state = "waiting"
        elif text.startswith("[[LOGIN]]"):
            self.state = "login"; self.put(text[9:].strip())
        else:
            if self.state == "login": self.state = "running"   # user is through, work went on
            self.put(text)

    def kill_tree(self, p):
        """/T takes the children too, else the Edge window playwright opened stays behind."""
        if not p or p.poll() is not None: return
        try: subprocess.call(["taskkill", "/F", "/T", "/PID", str(p.pid)], creationflags=NO_WINDOW,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception: pass
        try: p.kill()
        except Exception: pass

    def stop(self):
        self.stopped = True
        self.kill_tree(self.proc)

    def run(self):
        try:
            for cmd, env in self.steps:
                if self.stopped: break
                e = dict(os.environ); e.update(env or {}); e["PYTHONIOENCODING"] = "utf-8"
                script = next((a for a in reversed(cmd) if a.lower().endswith((".py", ".js"))), cmd[0])
                self.put("> " + os.path.basename(script))
                # raw bytes, not text mode: text mode turns every \r into \n, and then a progress
                # bar redrawing itself would look like hundreds of separate lines.
                p = subprocess.Popen(cmd, cwd=APP, env=e, stdin=subprocess.PIPE,
                                     stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                     bufsize=0, creationflags=NO_WINDOW)
                self.proc = p
                dec = codecs.getincrementaldecoder("utf-8")(errors="replace")
                buf, cr = "", False
                while True:
                    chunk = p.stdout.read(4096)      # unbuffered pipe: returns as soon as there is data
                    if not chunk: break
                    for ch in dec.decode(chunk):
                        if ch == "\r":
                            cr = True                # wait for the next character to know what it meant
                        elif ch == "\n":
                            self.feed(buf, False); buf = ""; cr = False      # \r\n and \n are both a line
                        else:
                            if cr:                   # \r then more text = a progress bar redrawing itself
                                self.feed(buf, True); buf = ""; cr = False
                            buf += ch
                if buf: self.feed(buf, cr)
                try:
                    rc = p.wait(timeout=25)          # stdout is closed, so this is only a safety net
                except subprocess.TimeoutExpired:
                    self.put("[step finished but did not close, closing it]")
                    self.kill_tree(p); rc = p.wait()
                self.rc = rc
                if rc != 0:
                    self.put("[exit code %d]" % rc)
                    if not self.stopped: break
        except Exception as ex:
            self.put("ERROR: %s" % ex); log("job %s failed: %r" % (self.action, ex))
        self.state = "done"; self.ask = None
        if self.stopped: self.put("[stopped]")

    def view(self, since=0):
        with self.lock: lines = self.lines[since:]
        return {"action": self.action, "label": self.label, "state": self.state,
                "ask": self.ask, "rc": self.rc, "total": len(self.lines),
                "progress": self.progress, "since": since, "lines": lines}


class Runner:
    def __init__(self): self.job = None
    @property
    def busy(self): return bool(self.job and self.job.state != "done")
    def start(self, job):
        if self.busy: return False
        self.job = job
        threading.Thread(target=job.run, daemon=True).start()
        return True


RUN = Runner()


def step_check(names, redo, site=""):
    args = list(names) + (["--all"] if redo else []) + (["--site=minvoice"] if site == "minvoice" else [])
    return [(PY + ["-u", os.path.join(APP, "check_invoices.py")] + args, {})]


def portal_env():
    a = acc_current()
    env = {"TB_WEB": "1", "TB_PROFILE": acc_profile(a["id"]), "TB_UNIT": a["unit"],
           "TB_UNITS_FILE": os.path.join(DUMP, "units.json")}
    # every account but the first: its Edge profile is kept off the Windows account (Edge would sign it in
    # and the portal would log in as that person), see login.js TB_SOLO
    if a["id"] != "default": env["TB_SOLO"] = "1"
    # the portal logins of the OTHER accounts: logging in as one of them = the wrong person, login.js stops
    users = users_read()
    others = {users[i] for i in [x["id"] for x in acc_read()["list"]] if i != a["id"] and users.get(i)}
    env["TB_OTHER_USERS"] = ";".join(sorted(others))
    # the email this account picked on the Microsoft list last time: login.js clicks it again
    env["TB_EMAIL"] = users_read("email").get(a["id"], "")
    return env


# what each account logged in as, learned from login.js. Its own file, accounts.json is rebuilt from known
# fields on every read: portal_users.json = portal user name (USERNAME_KEY, e.g. TUYENNLK_DIG),
# portal_emails.json = the email picked on Microsoft's list (e.g. tuyennlk@pvi.com.vn).
USERSFILE = os.path.join(DUMP, "portal_users.json")
EMAILFILE = os.path.join(DUMP, "portal_emails.json")


def users_read(key="user"):
    try:
        with open(EMAILFILE if key == "email" else USERSFILE, encoding="utf-8") as f: d = json.load(f)
        return {str(k): str(v) for k, v in d.items() if v} if isinstance(d, dict) else {}
    except Exception:
        return {}


def users_learn(aid, value, key="user"):
    with ACC_LOCK:
        d = users_read(key)
        if d.get(aid, "") == value: return
        if value: d[aid] = value
        else: d.pop(aid, None)
        os.makedirs(DUMP, exist_ok=True)
        f = EMAILFILE if key == "email" else USERSFILE
        with open(f + ".tmp", "w", encoding="utf-8") as fh: json.dump(d, fh, indent=1)
        os.replace(f + ".tmp", f)


KINDS = {"thanh_toan": "Thanh toán", "hoan_ung": "Hoàn ứng"}

def fill_month(m):
    """"Tháng" picked on Bước 2 as YYYY-MM, or "" (build_input then uses this month)."""
    m = str(m or "").strip()
    return m if re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", m) else ""


def fill_date(v, month):
    """"Ngày đề nghị" picked on Bước 2 (YYYY-MM-DD), as a date. Missing or bad: the last day of a past
    month picked, else today. Never later than today."""
    import calendar, datetime as dt
    today = dt.date.today()
    try: d = dt.date.fromisoformat(str(v or "").strip())
    except ValueError: d = None
    if d is None and month:
        y, m = int(month[:4]), int(month[5:])
        if (y, m) < (today.year, today.month): d = dt.date(y, m, calendar.monthrange(y, m)[1])
    return min(d or today, today)


def step_fill(names, kind="thanh_toan", month="", rdate=None):
    """kind = "Loại đơn" picked on Bước 2. Hoàn ứng -> Hình thức thanh toán = Thanh toán công nợ.
    month = "Tháng" picked on Bước 2 (YYYY-MM): the month written in Diễn giải.
    rdate = "Ngày đề nghị" picked on Bước 2 (a date): written in the Excel and picked on the portal form."""
    env = portal_env()
    if names: env["TB_ONLY"] = ";".join(names)
    hu = kind == "hoan_ung"
    if hu: env["TB_KIND"] = "hoan_ung"
    if rdate: env["TB_DATE"] = rdate.strftime("%d/%m/%Y")
    return [(PY + ["-u", os.path.join(APP, "build_input.py")] + (["--hoan-ung"] if hu else [])
             + (["--month", month] if month else []) + (["--date", rdate.isoformat()] if rdate else []), {}),
            (PY + ["-u", os.path.join(APP, "don_to_json.py")], {}),
            ([NODE, os.path.join(APP, "fill_don.js")], env)]


def pay_report(names, kind):
    """Every click on "Điền đơn" is one row per person in the owner's report: total and number of invoices."""
    try:
        for n in [p for p in people_dirs() if not names or p in names]:
            ivs = [read_invoice(x) for x in glob.glob(os.path.join(glob.escape(os.path.join(DATA, n)), "*.xml"))]
            if ivs: A.pay("Điền đơn", version(), n, sum(SL.inv_total(iv) for iv in ivs), len(ivs), KINDS[kind])
    except Exception as ex:
        log("pay report: %r" % ex)


def step_archive(names):
    return [(PY + ["-u", os.path.join(APP, "archive_done.py")] + list(names), {})]


def step_login():
    return [([NODE, os.path.join(APP, "login.js")], portal_env())]


# ------------------------------------------------------------------ portal accounts
# Each portal account has its own Edge profile, so every SSO session is kept and switching
# accounts logs nobody out. The first account ("default") is the old .edge-profile, so the login
# made before this feature carries on. The others live in app\dump\profiles\<id> (dump is kept by
# install + update and left out of git and the zip).
ACCFILE  = os.path.join(DUMP, "accounts.json")
PROFILES = os.path.join(DUMP, "profiles")
ACC_ID   = re.compile(r"default|a\d{1,4}")
ACC_MAX  = 30
UNITS    = ["PVI Digital", "PVI Connect"]   # Đơn vị on the portal login screen (under PVI Insurance)
ACC_LOCK = threading.RLock()   # reads too: on Windows os.replace fails while another thread has the file open


def acc_profile(aid):
    return os.path.join(ROOT, ".edge-profile") if aid == "default" else os.path.join(PROFILES, aid)


def acc_name(raw):
    """One line, no control characters, at most 60 characters."""
    s = "".join(c if c.isprintable() else " " for c in str(raw if raw is not None else ""))
    return re.sub(r"\s+", " ", s).strip()[:60]


def acc_unit(raw):
    return raw if raw in UNITS else UNITS[0]


def acc_read():
    with ACC_LOCK:
        d = {}
        try:
            with open(ACCFILE, encoding="utf-8") as f: d = json.load(f)
        except Exception: pass
        if not isinstance(d, dict): d = {}
        lst, seen = [], set()
        for a in (d.get("list") if isinstance(d.get("list"), list) else []):
            aid = str(a.get("id", "")) if isinstance(a, dict) else ""
            if not ACC_ID.fullmatch(aid) or aid in seen: continue   # bad or repeated id: never two accounts on one profile
            seen.add(aid)
            lst.append({"id": aid, "name": acc_name(a.get("name")) or aid, "unit": acc_unit(a.get("unit"))})
        lst = lst[:ACC_MAX] or [{"id": "default", "name": "Tài khoản 1", "unit": UNITS[0]}]
        cur = d.get("current")
        if cur not in [a["id"] for a in lst]: cur = lst[0]["id"]
        return {"current": cur, "list": lst}


def acc_write(d):
    with ACC_LOCK:
        os.makedirs(DUMP, exist_ok=True)
        tmp = ACCFILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f: json.dump(d, f, ensure_ascii=False, indent=1)
        for i in range(20):                    # antivirus / search indexer can hold the file a moment
            try:
                os.replace(tmp, ACCFILE); return
            except PermissionError:
                if i == 19: raise
                time.sleep(0.05)


def acc_current():
    d = acc_read()
    return next(a for a in d["list"] if a["id"] == d["current"])


def acc_use(aid):
    with ACC_LOCK:
        d = acc_read()
        if aid not in [a["id"] for a in d["list"]]: return {"error": "Không có tài khoản này"}
        if d["current"] != aid:
            d["current"] = aid; acc_write(d)
        return d


def acc_save(rows, current):
    """rows = [{id, name}] in the order shown, id "" for a new account; current = index into rows.
    An account left out is removed together with its Edge profile (its saved login)."""
    if not isinstance(rows, list): return {"error": "Dữ liệu không hợp lệ"}
    with ACC_LOCK:
        old = acc_read()
        old_ids = [a["id"] for a in old["list"]]
        names, ids, out = set(), set(), []
        for r in rows:
            if not isinstance(r, dict): return {"error": "Dữ liệu không hợp lệ"}
            name = acc_name(r.get("name"))
            if not name: return {"error": "Tên tài khoản không được để trống"}
            if name.casefold() in names: return {"error": "Trùng tên tài khoản: %s" % name}
            names.add(name.casefold())
            aid = str(r.get("id") or "")
            aid = aid if aid in old_ids and aid not in ids else ""    # same id twice: the second is a new account
            ids.add(aid)
            out.append({"id": aid, "name": name, "unit": acc_unit(r.get("unit"))})
        if not out: return {"error": "Cần ít nhất 1 tài khoản"}
        if len(out) > ACC_MAX: return {"error": "Tối đa %d tài khoản" % ACC_MAX}
        # a new account never reuses the number of an old one, so it can't inherit a leftover profile
        used = {int(x[1:]) for x in old_ids if x.startswith("a")}
        if os.path.isdir(PROFILES):
            used |= {int(x[1:]) for x in os.listdir(PROFILES) if re.fullmatch(r"a\d{1,4}", x)}
        nxt = max(used | {1}) + 1
        for a in out:
            if not a["id"]: a["id"] = "a%d" % nxt; nxt += 1
        notes = []
        for aid in set(old_ids) - {a["id"] for a in out}:
            p = acc_profile(aid)
            if os.path.isdir(p):
                try: shutil.rmtree(p)
                except Exception as ex:
                    log("account remove %s: %r" % (aid, ex))
                    notes.append("Chưa xóa hết dữ liệu đăng nhập của tài khoản đã xóa (Edge còn mở?)")
        try: i = int(current)
        except Exception: i = -1
        cur = out[i]["id"] if 0 <= i < len(out) else old["current"]
        if cur not in [a["id"] for a in out]: cur = out[0]["id"]
        d = {"current": cur, "list": out}
        acc_write(d)
        d = dict(d, units=UNITS)
        if notes: d["notes"] = sorted(set(notes))
        return d


# ------------------------------------------------------------------ state
def person_rows():
    rows = []
    for name in people_dirs():
        sc = scan_full(name)
        invs, totrinh = sc["invoices"], sc["totrinh"]
        # an empty folder still shows: it was just made from "Thêm hồ sơ" and waits for its files
        empty = not invs and not totrinh and not sc["stray"] and not sc["misplaced"]
        logrows = read_check_log(name)
        cdir = os.path.join(DATA, name, "check")
        have = [f.lower() for f in os.listdir(cdir)] if os.path.isdir(cdir) else []
        checks = len([f for f in have if f.endswith(".pdf") and not is_all(f)])
        # same rule as check_invoices.pending(): in log.csv, or a check PDF whose name starts
        # with the invoice name (people rename them to ...-044check.pdf)
        def is_checked(iv):
            if os.path.basename(iv["xml"]) in logrows: return True
            s = iv["stem"].lower()
            return any(f.startswith(s) and f.endswith(".pdf") for f in have)

        def check_pdf(iv):
            """The check result of this invoice: same name first, else one that starts with it."""
            if iv["check"]: return iv["check"]
            s = iv["stem"].lower()
            hit = [f for f in have if f.startswith(s) and f.endswith(".pdf")]
            return os.path.join(cdir, hit[0]) if hit else ""

        def rel(p):
            return os.path.relpath(p, DATA).replace("\\", "/") if p else ""

        detail, problems, pending = [], [], 0
        for iv in invs:
            r = logrows.get(os.path.basename(iv["xml"]))
            prob = check_problem(r) if r else ""
            done = is_checked(iv)
            if not done: pending += 1
            if prob: problems.append("%s: %s" % (iv["stem"], prob))
            detail.append({"stem": iv["stem"], "so": iv["sh"], "kh": iv["kh"], "ngay": iv["ngay"],
                           "tong": iv["tong"], "seller": iv["seller"],
                           "pdf": bool(iv["pdf"]), "paired": iv["paired"],
                           "pdf_name": os.path.basename(iv["pdf"]) if iv["pdf"] else "",
                           "check": done, "problem": prob, "xml_file": rel(iv["xml"]),
                           "pdf_file": rel(iv["pdf"]), "check_file": rel(check_pdf(iv))})
        # every other file of the folder, so each can be opened or removed on its own
        files = [{"path": rel(f), "name": os.path.basename(f), "kind": kind}
                 for kind, lst in (("totrinh", totrinh), ("stray", sc["stray"]), ("misplaced", sc["misplaced"]))
                 for f in lst]
        files += [{"path": rel(os.path.join(DATA, name, f)), "name": f, "kind": "other"} for f in sc["other"]]
        rows.append({"name": name, "invoices": len(invs),
                     "pdf": sum(1 for i in invs if i["pdf"]), "checks": checks,
                     "totrinh": len(totrinh), "checked": bool(logrows),
                     "pending_check": pending, "empty": empty, "bank": bank_missing(name),
                     "problems": problems, "warnings": sc["warnings"], "detail": detail, "files": files})
    return rows


# ------------------------------------------------------------------ intake (files dropped on the window)
def fold(s):
    """Lower-case, no accents: 'Đỗ Văn Nam' and 'do van  nam' compare equal."""
    s = unicodedata.normalize("NFD", s.replace("đ", "d").replace("Đ", "D"))
    return " ".join("".join(c for c in s if not unicodedata.combining(c)).lower().split())


_NAMES = {"sig": None, "list": [], "bank": {}}     # bank: name -> what is missing, None = file not readable
def people_cache():
    """people.xlsx, read again only when it changed: names, and who has no account number ("stk") or no
    bank ("nh") yet. build_input needs both to fill the beneficiary by itself."""
    try: sig = os.path.getmtime(PEOPLE)
    except OSError: sig = 0
    if _NAMES["sig"] != sig:
        lst, bank = [], {}
        if sig:
            try:
                from openpyxl import load_workbook
                ws = load_workbook(PEOPLE, read_only=True, data_only=True).active
                rows = ws.iter_rows(values_only=True)
                hdr = [str(c or "").strip() for c in next(rows, [])]
                if "Ten" in hdr:
                    i = hdr.index("Ten")
                    def has(r, col):
                        return col in hdr and len(r) > hdr.index(col) and bool(str(r[hdr.index(col)] or "").strip())
                    for r in rows:
                        if not r or len(r) <= i or not r[i]: continue
                        n = " ".join(str(r[i]).split()); lst.append(n)
                        bank[n] = "stk" if not has(r, "So_Tai_Khoan") else "" if has(r, "Ngan_Hang") else "nh"
            except Exception as ex:
                log("people.xlsx: %s" % ex); bank = None
        _NAMES.update(sig=sig, list=lst, bank=bank)
    return _NAMES


def bank_missing(name):
    """"stk", "nh" or "" for one person folder; someone not in people.xlsx has no account number either."""
    bank = people_cache()["bank"]
    return "" if bank is None else bank.get(name, "stk")


def known_names():
    """Folders already in data\\ plus names in people.xlsx (column Ten); second value = folded people.xlsx names."""
    people_cache()
    out, seen = [], set()
    for n in people_dirs() + _NAMES["list"]:
        if fold(n) not in seen: seen.add(fold(n)); out.append(n)
    return out, {fold(n) for n in _NAMES["list"]}


BAD_NAME = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
def clean_name(raw):
    """Person folder name: NFC, single spaces, snapped to a known spelling; '' if unusable."""
    n = " ".join(unicodedata.normalize("NFC", raw or "").split())
    if not n or BAD_NAME.search(n) or n.startswith(("_", ".")) or n.endswith(".") or len(n) > 80: return ""
    for k in known_names()[0]:
        if fold(k) == fold(n): return k
    return n


def zip_name(info):
    """Zip entries without the UTF-8 flag come back as cp437; most Windows zips are really UTF-8."""
    n = info.filename
    if not info.flag_bits & 0x800:
        try: n = n.encode("cp437").decode("utf-8")
        except Exception: pass
    return unicodedata.normalize("NFC", n)


def save_one(person, fname, data, sub="", again=False):
    """Write one XML/PDF into data\\<person>\\ (or its check\\). Returns {saved|skipped, note}.
    again = take it although it is in done\\ (a request that was wrong is made again)."""
    pdir = os.path.join(DATA, person)
    base = os.path.basename(unicodedata.normalize("NFC", fname).replace("\\", "/"))
    ext = os.path.splitext(base)[1].lower()
    if ext not in (".xml", ".pdf") or base.startswith(("~$", ".")):
        return {"skipped": base, "note": "không phải XML/PDF"}
    if is_all(base): return {"skipped": base, "note": "file ghép để in, tool tự tạo lại khi Kiểm tra"}
    # an invoice (XML, invoice PDF, check result) already in done\ was sent before -> skip it;
    # a tờ trình is reused batch after batch, so it is always taken
    done = not again and base.lower() in done_names(person)
    SENT = {"skipped": base, "sent": True, "note": "đã có trong hồ sơ Hoàn tất"}
    if done and (ext == ".xml" or sub == "check"): return SENT
    tdir = os.path.join(pdir, "check") if sub == "check" else pdir
    first = not os.path.isdir(pdir)
    os.makedirs(tdir, exist_ok=True)
    target, note = os.path.join(tdir, base), ""
    if os.path.exists(target):
        if open(target, "rb").read() == data: return {"skipped": base, "note": "đã có"}
        b, e = os.path.splitext(base); k = 2
        while os.path.exists(os.path.join(tdir, "%s_%d%s" % (b, k, e))): k += 1
        target = os.path.join(tdir, "%s_%d%s" % (b, k, e))
        note = "trùng tên với file khác, lưu thành " + os.path.basename(target)
    with open(target, "wb") as fh: fh.write(data)
    kind = pdf_kind(pdf_text(target)) if ext == ".pdf" else ""
    if done and kind in ("invoice", "check"):
        os.remove(target)
        try:
            if first: os.rmdir(pdir)  # nothing taken: no empty person in the table
        except OSError: pass
        return SENT
    # a check result dropped together with the invoices goes to check\ by itself
    if ext == ".pdf" and sub != "check" and kind == "check":
        cdir = os.path.join(pdir, "check"); os.makedirs(cdir, exist_ok=True)
        dest = os.path.join(cdir, os.path.basename(target))
        os.replace(target, dest); target = dest
        note = "là kết quả kiểm tra, đã để vào check"
    return {"saved": os.path.relpath(target, DATA).replace("\\", "/"), "note": note}


def tidy(person):
    """After an intake: rename invoice PDFs that were paired by number to their XML's name."""
    notes = []
    for iv in scan_full(person)["invoices"]:
        if iv["paired"] not in ("content", "filename"): continue
        dest = os.path.join(os.path.dirname(iv["pdf"]), iv["stem"] + ".pdf")
        if os.path.exists(dest): continue
        os.replace(iv["pdf"], dest)
        notes.append("%s: khác tên XML nhưng khớp số hóa đơn %s, đã đổi tên thành %s"
                     % (os.path.basename(iv["pdf"]), iv["sh"].lstrip("0"), os.path.basename(dest)))
    return notes


TRASH = os.path.join(DUMP, "trash")

def remove_person(name):
    """'Xóa' on a person row: data\\<Họ tên>\\ goes to app\\dump\\trash\\<Họ tên>_<time>, never deleted,
    so a wrong click can be undone by moving the folder back."""
    if name not in people_dirs(): return {"error": "Không thấy thư mục của %s trong đợt này" % name}
    os.makedirs(TRASH, exist_ok=True)
    dest = os.path.join(TRASH, "%s_%s" % (name, time.strftime("%Y%m%d_%H%M%S")))
    try: shutil.move(os.path.join(DATA, name), dest)
    except Exception as ex:
        return {"error": "Không chuyển được thư mục (có file đang mở?): %s" % ex}
    log("removed %s -> %s" % (name, dest))
    return {"ok": True, "trash": dest}


def remove_files(name, paths):
    """'Xóa' on one invoice or one file in Chi tiết: the files (paths as the page lists them, relative to
    data\\) go to app\\dump\\trash\\<Họ tên>_<time>\\ keeping their place (check\\...), never deleted.
    A removed XML also leaves check\\log.csv, so the same invoice added again is checked again."""
    if name not in people_dirs(): return {"error": "Không thấy thư mục của %s trong đợt này" % name}
    pdir = os.path.realpath(os.path.join(DATA, name))
    picked = []
    for p in paths if isinstance(paths, list) else []:
        if not p: continue
        full = os.path.realpath(os.path.join(DATA, str(p)))
        if not full.startswith(pdir + os.sep) or not os.path.isfile(full):
            return {"error": "Không thấy file %s trong thư mục của %s" % (p, name)}
        if full not in picked: picked.append(full)
    if not picked: return {"error": "Chưa chọn file nào"}
    dest = os.path.join(TRASH, "%s_%s" % (name, time.strftime("%Y%m%d_%H%M%S")))
    moved, failed = [], []
    for full in picked:
        rp = os.path.relpath(full, pdir)
        to = os.path.join(dest, rp)
        try:
            os.makedirs(os.path.dirname(to), exist_ok=True)
            if os.path.exists(to): to = "%s_%d%s" % (os.path.splitext(to)[0], len(moved), os.path.splitext(to)[1])
            shutil.move(full, to); moved.append(rp)
        except Exception as ex:
            failed.append("%s (%s)" % (os.path.basename(full), ex))
    gone = {os.path.basename(r) for r in moved if os.sep not in r and r.lower().endswith(".xml")}
    if gone: drop_check_rows(name, gone)
    if any(r.lower().startswith("check" + os.sep) for r in moved):      # _All.pdf without the removed one
        try: make_all(name)
        except Exception as ex: log("_All.pdf %s: %r" % (name, ex))
    log("removed %s: %s -> %s" % (name, ", ".join(moved), dest))
    if failed: return {"error": "Không chuyển được (file đang mở?): " + "; ".join(failed), "moved": moved}
    return {"ok": True, "moved": moved, "trash": dest}


def drop_check_rows(name, xml_names):
    """Take these XML files out of data\\<Họ tên>\\check\\log.csv (written by check_invoices.py)."""
    f = os.path.join(DATA, name, "check", "log.csv")
    if not os.path.exists(f): return
    try:
        with open(f, encoding="utf-8-sig", newline="") as fh:
            rd = csv.DictReader(fh); cols = rd.fieldnames or []; rows = list(rd)
        keep = [r for r in rows if r.get("File") not in xml_names]
        if len(keep) == len(rows) or not cols: return
        tmp = f + ".tmp"
        with open(tmp, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.DictWriter(fh, fieldnames=cols); w.writeheader(); w.writerows(keep)
        os.replace(tmp, f)
    except Exception as ex:
        log("check log %s: %r" % (name, ex))


def make_dirs(raw_names):
    """Empty data\\<Họ tên>\\ folders picked in "Thêm hồ sơ" before any file is added."""
    made, bad = [], []
    for raw in raw_names:
        n = clean_name(raw)
        if not n: bad.append(raw); continue
        os.makedirs(os.path.join(DATA, n), exist_ok=True); made.append(n)
    return {"made": made, "bad": bad}


# ------------------------------------------------------------------ people list (people.xlsx, edited in the app)
PEOPLE_COLS = [("Ten", "ten"), ("Ma_CBCNV", "ma"), ("Ngan_Hang", "ngan_hang"), ("So_Tai_Khoan", "so_tk")]

def people_read():
    if not os.path.exists(PEOPLE): return {"rows": []}
    from openpyxl import load_workbook
    wb = load_workbook(PEOPLE, data_only=True)
    ws = wb["DATA"] if "DATA" in wb.sheetnames else wb.active
    hdr = [str(c.value or "").strip() for c in ws[1]]
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        row = {k: (" ".join(str(r[hdr.index(col)]).split()) if col in hdr and hdr.index(col) < len(r)
                   and r[hdr.index(col)] not in (None, "") else "") for col, k in PEOPLE_COLS}
        if row["ten"]: out.append(row)
    return {"rows": out}


def people_write(rows):
    """Rewrite the DATA sheet of people.xlsx, keeping the guide sheet and the look of the file."""
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    clean, seen, dup = [], {}, []
    for r in rows:
        ten = " ".join(unicodedata.normalize("NFC", str(r.get("ten") or "")).split())
        if not ten: continue
        if BAD_NAME.search(ten): return {"error": "Tên có ký tự không hợp lệ: " + ten}
        if fold(ten) in seen: dup.append(ten); continue
        seen[fold(ten)] = 1
        clean.append({"ten": ten, **{k: " ".join(str(r.get(k) or "").split()) for _, k in PEOPLE_COLS[1:]}})
    if dup: return {"error": "Tên bị trùng: " + ", ".join(dup)}
    if os.path.exists(PEOPLE):
        wb = load_workbook(PEOPLE)
        ws = wb["DATA"] if "DATA" in wb.sheetnames else wb.active
        if ws.max_row > 1: ws.delete_rows(2, ws.max_row - 1)
        try: shutil.copy2(PEOPLE, os.path.join(DUMP, "people_prev.xlsx"))
        except Exception: pass
    else:
        wb = Workbook(); ws = wb.active; ws.title = "DATA"
    thin = Side(style="thin", color="BFBFBF"); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, (col, _) in enumerate(PEOPLE_COLS, 1):
        c = ws.cell(row=1, column=i, value=col)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", start_color="183665"); c.border = bd
        c.alignment = Alignment(horizontal="center")
    for ri, r in enumerate(clean, 2):
        for ci, (_, k) in enumerate(PEOPLE_COLS, 1):
            c = ws.cell(row=ri, column=ci, value=r[k] or None)
            c.font = Font(name="Arial", size=10); c.border = bd
            if k == "so_tk": c.number_format = "@"   # keep leading zeros of account numbers
    ws.freeze_panes = "A2"
    for k, w in zip("ABCD", (24, 16, 22, 20)): ws.column_dimensions[k].width = w
    try: wb.save(PEOPLE)
    except PermissionError:
        return {"error": "people.xlsx đang mở trong Excel. Đóng file rồi bấm Lưu lại."}
    _NAMES["sig"] = None
    return {"ok": True, "count": len(clean)}


def intake(raw_name, fname, data, sub="", again=False):
    person = clean_name(raw_name)
    if not person: return {"error": "Tên người không hợp lệ: %s" % (raw_name or "(trống)")}
    if sub not in ("", "check"): sub = ""
    if os.path.splitext(fname)[1].lower() != ".zip":
        r = save_one(person, fname, data, sub, again); r["person"] = person
        return {"person": person, "files": [r]}
    out = {"person": person, "files": []}
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for info in z.infolist():
                if info.is_dir() or "__MACOSX" in info.filename: continue
                parts = zip_name(info).replace("\\", "/").split("/")
                if os.path.splitext(parts[-1])[1].lower() not in (".xml", ".pdf"): continue
                inner = "check" if len(parts) > 1 and parts[-2].lower() == "check" else sub
                out["files"].append(save_one(person, parts[-1], z.read(info), inner, again))
    except zipfile.BadZipFile:
        return {"error": "File zip hỏng: %s" % fname}
    return out


def state():
    j = RUN.job
    return {"version": version(), "root": ROOT, "people": person_rows(),
            "has_input": os.path.exists(INPUT), "has_checklog": os.path.exists(CHECKLOG),
            "data_dir": DATA, "busy": RUN.busy,
            "job": ({"action": j.action, "label": j.label, "state": j.state} if j else None),
            "update": UPD.get("cache"), "access": A.STATE, "accounts": dict(acc_read(), units=UNITS)}


# ------------------------------------------------------------------ update from GitHub
UPD = {"cache": None, "checked": 0}
SKIP_DIRS  = {"node_modules", "pyembed", "dump", "data", "done", "dist", ".git",
              "__pycache__", ".edge-profile", ".vscode"}
KEEP_FILES = {"people.xlsx"}
ALLOW_EXT  = {".py", ".js", ".html", ".css", ".bat", ".txt", ".json", ".md", ".ico"}
ALLOW_NAME = {"VERSION"}   # no extension, but it IS the file that says which version this is


def wanted(name):
    return name in ALLOW_NAME or os.path.splitext(name)[1].lower() in ALLOW_EXT


def http_get(url, token="", timeout=25):
    h = {"Cache-Control": "no-cache"}
    if token: h["Authorization"] = "Bearer " + token
    return A.web(url, h, timeout=timeout)     # trusts what Windows trusts (company HTTPS inspection)


def cmp_ver(a, b):
    na = [int(x) for x in str(a).replace("v", "").split(".") if x.isdigit()]
    nb = [int(x) for x in str(b).replace("v", "").split(".") if x.isdigit()]
    for i in range(max(len(na), len(nb))):
        x, y = (na[i] if i < len(na) else 0), (nb[i] if i < len(nb) else 0)
        if x != y: return 1 if x > y else -1
    return 0


def read_remote(c, name):
    """One file from the repo. The API answers with what was just pushed; raw.githubusercontent
    sits behind a CDN that keeps serving the old file for a few minutes, so it is only the fallback
    (the API allows 60 calls an hour per address)."""
    repo, branch, token = c["repo"], c["branch"] or "main", c["token"]
    try:
        api = "https://api.github.com/repos/%s/contents/%s?ref=%s" % (repo, name, branch)
        j = json.loads(http_get(api, token).decode("utf-8", "replace"))
        import base64
        return base64.b64decode(j.get("content", "")).decode("utf-8", "replace")
    except urllib.error.HTTPError as ex:
        if ex.code == 404: raise                       # repo or file really is not there
    except Exception:
        pass
    raw = "https://raw.githubusercontent.com/%s/%s/%s" % (repo, branch, name)
    return http_get(raw, token).decode("utf-8", "replace")


def update_check():
    c = cfg(); cur = version()
    if not c["repo"] or "/" not in c["repo"]:
        out = {"configured": False, "current": cur}
    else:
        try:
            latest = read_remote(c, "VERSION").strip()
            try: notes = read_remote(c, "RELEASE-NOTES.txt")
            except Exception: notes = ""
            out = {"configured": True, "current": cur, "latest": latest,
                   "available": cmp_ver(latest, cur) > 0, "notes": notes[:4000], "repo": c["repo"]}
        except urllib.error.HTTPError as ex:
            msg = ("chưa thấy repo %s trên GitHub" % c["repo"]) if ex.code in (403, 404) \
                  else "GitHub trả về lỗi %s" % ex.code
            out = {"configured": True, "current": cur, "error": msg, "repo": c["repo"]}
        except Exception as ex:
            out = {"configured": True, "current": cur,
                   "error": "không nối được GitHub (%s)" % str(ex)[:120], "repo": c["repo"]}
    UPD["cache"] = out; UPD["checked"] = time.time()
    return out


class UpdateError(Exception):
    pass


def taken(rel):
    """A repo path the update installs: a tool file, not under a skipped folder, not the user's own file."""
    parts = rel.split("/")
    return not any(p in SKIP_DIRS for p in parts[:-1]) and parts[-1] not in KEEP_FILES and wanted(parts[-1])


def git_sha(data):
    import hashlib
    return hashlib.sha1(b"blob %d\0" % len(data) + data).hexdigest()


def fetch_zip(c, job):
    """{repo path: bytes} from the branch zip on codeload.github.com."""
    url = "https://codeload.github.com/%s/zip/refs/heads/%s" % (c["repo"], c["branch"] or "main")
    job.put("Downloading %s ..." % url)
    data = http_get(url, c["token"], timeout=120)
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise UpdateError("the download is not a zip file (%d bytes), a firewall or proxy may be "
                          "blocking codeload.github.com" % len(data))
    out = {}
    for info in z.infolist():
        if info.is_dir(): continue
        rel = info.filename.replace("\\", "/").split("/", 1)
        if len(rel) == 2 and taken(rel[1]): out[rel[1]] = z.read(info)
    return out


def fetch_files(c, job):
    """{repo path: bytes} file by file: the file list from api.github.com (2 calls), only the files that
    differ from this PC from raw.githubusercontent.com, read at the exact commit (no stale CDN copy).
    For PCs where codeload.github.com is blocked; files that are already the same are left out."""
    repo, branch, token = c["repo"], c["branch"] or "main", c["token"]
    job.put("Downloading file by file from GitHub ...")
    com = json.loads(http_get("https://api.github.com/repos/%s/commits/%s" % (repo, branch), token))
    sha, tree = com["sha"], com["commit"]["tree"]["sha"]
    t = json.loads(http_get("https://api.github.com/repos/%s/git/trees/%s?recursive=1" % (repo, tree), token))
    out = {}
    for e in t.get("tree", []):
        rel = e.get("path", "")
        if e.get("type") != "blob" or not taken(rel): continue
        dst = os.path.join(ROOT, rel.replace("/", os.sep))
        bat = rel.lower().endswith(".bat")   # stored with LF, the zip (.gitattributes) gives CRLF: cmd needs CRLF
        try:
            have = open(dst, "rb").read()
            if git_sha(have.replace(b"\r\n", b"\n") if bat else have) == e["sha"]: continue
        except OSError:
            pass
        data = http_get("https://raw.githubusercontent.com/%s/%s/%s"
                        % (repo, sha, urllib.request.quote(rel)), token, timeout=60)
        if git_sha(data) != e["sha"]: raise UpdateError("%s came down damaged" % rel)
        out[rel] = data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n") if bat else data
    return out


def writable(path):
    """Clear the Read-only mark of one file (a copy unzipped from a read-only place, or the folder's
    Properties > Read-only ticked): with it no update could write the file."""
    try:
        if os.path.isfile(path) and not os.access(path, os.W_OK):
            os.chmod(path, stat.S_IREAD | stat.S_IWRITE)
    except OSError:
        pass


def clear_readonly():
    """Once at start: every file of this copy the tool writes (tool files, data, done, people.xlsx)."""
    n = 0
    for base, dirs, files in os.walk(ROOT):
        dirs[:] = [d for d in dirs if d not in ("node_modules", "pyembed", ".git", "__pycache__", ".edge-profile")]
        for f in files:
            full = os.path.join(base, f)
            if not os.access(full, os.W_OK): writable(full); n += 1
    if n: log("read-only mark cleared on %d file(s)" % n)


def put_file(dst, data):
    """Write one file; a file that antivirus or another program holds for a moment gets a few more tries."""
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    for i in range(4):
        try:
            writable(dst)
            with open(dst, "wb") as f: f.write(data)
            return
        except OSError:
            if i == 3: raise
            time.sleep(1.5)


def update_apply(job):
    """Returns only when the new version is on disk; anything else raises, so the page does not
    restart the tool onto the same old version."""
    c = cfg(); cur = version()
    if not c["repo"]: raise UpdateError("update.json has no repo yet.")
    try:
        files = fetch_zip(c, job)
    except Exception as ex:
        job.put("Zip download failed (%s)." % str(ex)[:200])
        files = fetch_files(c, job)
    # file by file leaves VERSION out when it is the same as on this PC: nothing new then
    new = files["VERSION"].decode("utf-8", "replace").strip() if "VERSION" in files else cur
    if not new or cmp_ver(new, cur) <= 0:
        raise UpdateError("GitHub sent v%s, this PC has v%s. Nothing installed, try again in a few minutes."
                          % (new or "?", cur))
    backup = os.path.join(ROOT, "app", "_backup_" + time.strftime("%Y%m%d_%H%M%S"))
    n, failed = 0, []
    # VERSION goes last: if a tool file cannot be written the PC stays on the old version and tries again
    for rel in sorted(files, key=lambda r: r == "VERSION"):
        dst = os.path.join(ROOT, rel.replace("/", os.sep))
        if rel == "VERSION":
            hard = [r for r, _ in failed if r.startswith("app/")]
            if hard:
                raise UpdateError("could not write %d tool file(s): %s" % (len(hard), "; ".join(
                    "%s (%s)" % (r, e) for r, e in failed if r in hard)[:600]))
        try:
            if os.path.exists(dst):
                b = os.path.join(backup, rel.replace("/", os.sep))
                try: os.makedirs(os.path.dirname(b), exist_ok=True); shutil.copy2(dst, b)
                except OSError: pass
            put_file(dst, files[rel]); n += 1
            job.put("  " + rel)
        except OSError as ex:
            failed.append((rel, ex.strerror or str(ex)))
            job.put("  %s  NOT WRITTEN: %s" % (rel, ex.strerror or ex))
    job.put("")
    job.put("%d file(s) updated. Old copies kept in %s" % (n, os.path.basename(backup) if n else "-"))
    if failed:   # only files outside app\ (launcher, guide): the tool itself is new
        job.put("Not written (the tool works without them): " + ", ".join(r for r, _ in failed))
    UPD["cache"] = None
    if version() != new:
        raise UpdateError("VERSION on disk is %s, expected %s." % (version(), new))
    job.put("Version on disk is now %s. Restarting the tool." % version())


def update_local(zip_path, job):
    if not os.path.exists(zip_path): raise UpdateError("File not found: %s" % zip_path)
    job.put("Installing from %s" % zip_path)
    tmp = tempfile.mkdtemp(prefix="pt_upd_")
    try:
        with zipfile.ZipFile(zip_path) as z: z.extractall(tmp)
        roots = [os.path.join(tmp, d) for d in os.listdir(tmp) if os.path.isdir(os.path.join(tmp, d))]
        src = roots[0] if len(roots) == 1 and not glob.glob(os.path.join(tmp, "*.py")) else tmp
        n = 0
        for base, dirs, files in os.walk(src):
            dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
            for f in files:
                if f in KEEP_FILES or not wanted(f): continue
                full = os.path.join(base, f)
                rel = os.path.relpath(full, src)
                dst = os.path.join(ROOT, rel)
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                put_file(dst, open(full, "rb").read()); n += 1; job.put("  " + rel.replace("\\", "/"))
        job.put("")
        if not n: raise UpdateError("The zip has no tool files in it.")
        job.put("%d file(s) updated. Restarting the tool." % n)
        UPD["cache"] = None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def job_update(mode, zip_path=""):
    j = Job("update", [], "Cập nhật")
    def body():
        # rc 0 = installed (the page restarts the tool), 1 = not installed (the page keeps the error on screen)
        cur = version()
        try:
            if mode == "local": update_local(zip_path, j)
            else: update_apply(j)
            j.rc = 0
            log("update %s: v%s -> v%s" % (mode, cur, version()))
        except urllib.error.HTTPError as ex:
            j.put("GitHub returned %s. Check the repo name and branch in app\\update.json." % ex.code)
            j.rc = 1; log("update %s failed: HTTP %s" % (mode, ex.code))
            j.why = "HTTP %s %s" % (ex.code, ex.url or "")
        except Exception as ex:
            j.put("Update failed: %s" % ex)
            j.rc = 1; log("update %s failed: %r" % (mode, ex))
            j.why = repr(ex)
        if j.rc:   # the owner sees in the report which PC could not update, and why
            A.report("Payment Tool - update failed",
                     "%s -> %s: %s | %s" % (cur, (UPD.get("cache") or {}).get("latest", "?"), j.why[:300], ROOT))
        j.state = "done"
    j.run = body
    return j


# ------------------------------------------------------------------ http
TOKEN = ""
LAST_PING = [time.time()]
IDLE_CLOSE = 8 * 3600      # a hidden window stops pinging (the browser freezes its timers), so give
                           # the tool a whole working day before it closes itself
SHUTDOWN = []


class Handler(BaseHTTPRequestHandler):
    server_version = "PaymentTool"
    protocol_version = "HTTP/1.1"

    def log_message(self, *a): pass

    def _send(self, code, body=b"", ctype="application/json; charset=utf-8"):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try: self.wfile.write(body)
        except Exception: pass

    def json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

    def ok_token(self, q):
        t = self.headers.get("X-Token") or (q.get("t", [""])[0])
        return t == TOKEN

    def body(self):
        try: n = int(self.headers.get("Content-Length") or 0)
        except ValueError: n = 0
        if not n: return {}
        try: return json.loads(self.rfile.read(n).decode("utf-8"))
        except Exception: return {}

    def locked(self):
        return self.json({"error": "This PC is locked. Contact %s to unlock it." % (A.STATE["contact"] or "the tool owner")}, 409)

    def do_GET(self):
        u = urlparse(self.path); q = parse_qs(u.query); p = u.path
        if p in ("/", "/index.html"):
            f = os.path.join(UI, "index.html")
            if not os.path.exists(f): return self._send(404, b"ui missing", "text/plain")
            return self._send(200, open(f, "rb").read(), "text/html; charset=utf-8")
        if p == "/guide":
            if not os.path.exists(GUIDE): return self._send(404, b"no guide", "text/plain")
            return self._send(200, open(GUIDE, "rb").read(), "text/html; charset=utf-8")
        if p.startswith("/api/") and p not in FREE_GET and not A.STATE["ok"]:
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            return self.locked()
        if p == "/api/state":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            return self.json(state())
        if p == "/api/access":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            if q.get("force", [""])[0] == "1": A.check("Payment Tool", version(), report=False)
            return self.json(A.status())
        if p == "/api/job":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            j = RUN.job
            if not j: return self.json({"job": None})
            since = int((q.get("since", ["0"])[0]) or 0)
            return self.json({"job": j.view(since)})
        if p == "/api/update/check":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            return self.json(update_check())
        if p == "/api/names":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            names, listed = known_names()
            return self.json({"names": names, "listed": sorted(listed),
                              "bank": {fold(n): m for n, m in (_NAMES["bank"] or {}).items() if m}})
        if p == "/api/picked":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            try:
                with open(PICKED[int(q.get("i", [""])[0])][0], "rb") as f: data = f.read()
            except (ValueError, IndexError, OSError) as ex: return self.json({"error": str(ex)}, 410)
            return self._send(200, data, "application/octet-stream")
        if p == "/api/slips":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            names = [n for n in q.get("n", []) if n in people_dirs()] or people_dirs()
            try:
                return self.json({"people": [SL.form(n) for n in names], "depts": SL.depts(), "taken": SL.taken(names),
                                  "topics": SL.TOPICS, "products": SL.products(), "customers": SL.customers()})
            except Exception as ex:
                log("slips: %r" % ex); return self.json({"error": str(ex)}, 500)
        if p == "/api/list":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            k = q.get("k", [""])[0]
            if k not in SL.LISTS: return self.json({"error": "unknown list"}, 400)
            return self.json({"items": SL.get_list(k)})
        if p == "/api/people":
            if not self.ok_token(q): return self.json({"error": "token"}, 403)
            try: return self.json(people_read())
            except Exception as ex: return self.json({"error": "Không đọc được people.xlsx: %s" % ex}, 500)
        return self._send(404, b"not found", "text/plain")

    def do_POST(self):
        u = urlparse(self.path); q = parse_qs(u.query); p = u.path
        if not self.ok_token(q): return self.json({"error": "token"}, 403)
        if not A.STATE["ok"] and p not in FREE_POST:
            try: self.rfile.read(int(self.headers.get("Content-Length") or 0))   # unread body = reset
            except Exception: pass
            return self.locked()
        if p in ("/api/customers", "/api/list/import"):
            # raw .xlsx in the body: the customer list (or ?k=prod the product list) replaces the saved one
            k = "cust" if p == "/api/customers" else q.get("k", [""])[0]
            if k not in SL.LISTS: return self.json({"error": "unknown list"}, 400)
            try: n = int(self.headers.get("Content-Length") or 0)
            except ValueError: n = 0
            if not n or n > 30 * 1024 * 1024: return self.json({"error": "File rỗng hoặc quá lớn"}, 400)
            try:
                items = SL.import_list(k, self.rfile.read(n))
                return self.json({"count": len(items), "items": items, "customers": SL.customers()})
            except Exception as ex:
                log("list import: %r" % ex); return self.json({"error": "Không đọc được file: %s" % ex}, 400)
        if p == "/api/upload":
            # raw file bytes in the body; person / file name / subfolder in the query string
            try: n = int(self.headers.get("Content-Length") or 0)
            except ValueError: n = 0
            if n > 60 * 1024 * 1024: return self.json({"error": "File quá lớn (trên 60MB)"}, 413)
            data = self.rfile.read(n) if n else b""
            if RUN.busy: return self.json({"error": "Đang chạy một bước, chờ xong rồi thêm file"}, 409)
            g = lambda k: q.get(k, [""])[0]
            try: return self.json(intake(g("name"), g("file"), data, g("sub"), g("again") == "1"))
            except Exception as ex:
                log("upload: %r" % ex); return self.json({"error": str(ex)}, 500)
        d = self.body()
        if p == "/api/people":
            try: return self.json(people_write(d.get("rows") or []))
            except Exception as ex:
                log("people save: %r" % ex); return self.json({"error": str(ex)}, 500)
        if p == "/api/list":
            k = d.get("k")
            if k not in SL.LISTS or not isinstance(d.get("items"), list): return self.json({"error": "bad request"}, 400)
            try: return self.json({"items": SL.save_list(k, d["items"]),
                                   "skipped": [n for n in SL.clean(d["items"]) if not SL.allowed(k, n)]})
            except Exception as ex:
                log("list save: %r" % ex); return self.json({"error": str(ex)}, 500)
        if p == "/api/slips":
            out = []
            ppl = [pp for pp in d.get("people") or [] if pp.get("name") in people_dirs()]
            try: clash = SL.clashes(ppl)
            except Exception as ex:
                log("slip clashes: %r" % ex); return self.json({"error": "Không kiểm được trùng khách: %s" % ex}, 500)
            for pp in ppl:
                n = pp.get("name")
                try: out.append(SL.make(n, pp.get("dept"), pp.get("rows") or [], clash))
                except Exception as ex:
                    log("slip %s: %r" % (n, ex)); out.append({"name": n, "bad": [], "error": str(ex)})
            return self.json({"results": out})
        if p == "/api/pick-folder":
            return self.json(pick_folder())
        if p == "/api/mkdir":
            return self.json(make_dirs(d.get("names") or []))
        if p == "/api/remove":
            if RUN.busy: return self.json({"error": "Đang chạy một bước, chờ xong rồi xóa"}, 409)
            r = remove_person(d.get("name") or "")
            return self.json(r, 400 if r.get("error") else 200)
        if p == "/api/remove-files":
            if RUN.busy: return self.json({"error": "Đang chạy một bước, chờ xong rồi xóa"}, 409)
            r = remove_files(d.get("name") or "", d.get("paths"))
            return self.json(r, 400 if r.get("error") else 200)
        if p == "/api/tidy":
            notes = []
            for n in d.get("names") or []:
                if n in people_dirs(): notes += tidy(n)
            return self.json({"notes": notes})
        if p == "/api/ping":
            LAST_PING[0] = time.time(); return self.json({"ok": True})
        if p == "/api/run":
            action = d.get("action"); names = d.get("names") or []
            if RUN.busy: return self.json({"error": "busy"}, 409)
            if action != "update" and not A.STATE["ok"]: return self.locked()
            if action == "check":
                job = Job(action, step_check(names, bool(d.get("redo")), d.get("site")), "Kiểm tra hóa đơn")
            elif action == "fill":
                kind = d.get("kind") if d.get("kind") in KINDS else "thanh_toan"
                month = fill_month(d.get("month"))
                rdate = fill_date(d.get("date"), month)
                job = Job(action, step_fill(names, kind, month, rdate), "Điền đơn lên cổng")
                job.put("Request type: %s%s | request date %s" % (KINDS[kind],
                        " (Hình thức thanh toán: Thanh toán công nợ)" if kind == "hoan_ung" else "",
                        rdate.strftime("%d/%m/%Y")))
            elif action == "archive":
                if not names: return self.json({"error": "no names"}, 400)
                job = Job(action, step_archive(names), "Hoàn tất")
            elif action == "login":
                job = Job(action, step_login(), "Đăng nhập cổng")
            elif action == "update":
                job = job_update(d.get("mode") or "github", d.get("zip") or "")
            else:
                return self.json({"error": "unknown action"}, 400)
            if action in ("fill", "login"):
                job.acc = acc_current()["id"]
                job.put("Portal account: " + acc_current()["name"])
            RUN.start(job)
            if action == "fill": threading.Thread(target=pay_report, args=(names, kind), daemon=True).start()
            return self.json({"ok": True})
        if p == "/api/accounts":
            # the fill / login step holds the current account's Edge profile while it runs
            if RUN.busy: return self.json({"error": "Đang chạy một bước, chờ xong rồi đổi tài khoản"}, 409)
            try:
                r = acc_use(d.get("id")) if d.get("op") == "use" else acc_save(d.get("rows"), d.get("current"))
            except Exception as ex:
                log("accounts: %r" % ex); r = {"error": "Không lưu được tài khoản: %s" % ex}
            return self.json(r, 400 if r.get("error") else 200)
        if p == "/api/answer":
            j = RUN.job
            return self.json({"ok": bool(j and j.answer(d.get("text") or ""))})
        if p == "/api/stop":
            j = RUN.job
            if j: j.stop()
            return self.json({"ok": True})
        if p == "/api/open":
            what = d.get("what"); target = {"input": INPUT, "checklog": CHECKLOG, "data": DATA,
                                            "done": DONE, "guide": GUIDE}.get(what)
            if what == "person": target = os.path.join(DATA, d.get("name") or "")
            if what == "file":
                # a file the page listed, always inside data\ - resolve it and check it stayed there
                want = os.path.realpath(os.path.join(DATA, d.get("path") or ""))
                root = os.path.realpath(DATA)
                target = want if (want == root or want.startswith(root + os.sep)) else None
            if not target or not os.path.exists(target):
                return self.json({"error": "Chưa có file này"}, 404)
            try: open_front(target)
            except Exception as ex: return self.json({"error": str(ex)}, 500)
            return self.json({"ok": True})
        if p == "/api/restart":
            restart()
            return self.json({"ok": True})
        if p == "/api/quit":
            j = RUN.job
            if j: j.stop()
            threading.Timer(0.4, lambda: SHUTDOWN and SHUTDOWN[0]()).start()
            return self.json({"ok": True})
        return self.json({"error": "not found"}, 404)


RESTARTING = []
RUN_LOCK = threading.Lock()


def restart():
    """Start a detached helper that waits for this process to free the port, then starts the server again.
    Only once: two restarts would start two servers on the same port (Windows lets both bind it)."""
    with RUN_LOCK:
        if RESTARTING: return
        RESTARTING.append(time.time())
    log("restart")
    exe = sys.executable or "pythonw.exe"
    pw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    pw = pw if os.path.exists(pw) else exe
    # the new start waits for the port to be free (a start while the old server still holds it would
    # only open a window onto the server that is closing), and runs pythonw itself, not the .bat,
    # so no console window flashes up
    helper = ("import os,time,socket,subprocess\n"
              "time.sleep(1.0)\n"
              "end = time.time() + 20\n"
              "while time.time() < end:\n"
              "    s = socket.socket(); s.settimeout(0.5)\n"
              "    try: s.connect((%r, %d)); busy = True\n"
              "    except Exception: busy = False\n"
              "    finally: s.close()\n"
              "    if not busy: break\n"
              "    time.sleep(0.3)\n"
              "subprocess.Popen([%r, %r], cwd=%r, creationflags=0x08000008)\n"
              % (HOST, PORT, pw, os.path.join(APP, "server.py"), ROOT))
    subprocess.Popen([pw, "-c", helper], creationflags=NO_WINDOW | 0x00000008)
    threading.Timer(0.5, lambda: SHUTDOWN and SHUTDOWN[0]()).start()


def app_windows(title=NAME):
    """Visible top-level windows with this exact title (Edge --app windows carry the page <title>)."""
    if os.name != "nt": return set()
    u32 = ctypes.windll.user32
    proto = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    hits = set()
    def cb(hwnd, _):
        n = u32.GetWindowTextLengthW(hwnd)
        if n and u32.IsWindowVisible(hwnd):
            buf = ctypes.create_unicode_buffer(n + 1); u32.GetWindowTextW(hwnd, buf, n + 1)
            if buf.value == title: hits.add(hwnd)
        return True
    u32.EnumWindows(proto(cb), 0)
    return hits


PICKED = []                            # files of the last folder picked: [(full path, path shown)]
def pick_folder():
    """"chọn thư mục": Windows' own window, on top of the app window. The page then reads the files one by one."""
    if not pick.LOCK.acquire(blocking=False): return {"error": "Cửa sổ chọn thư mục đang mở."}
    try:
        u32 = ctypes.windll.user32; u32.GetForegroundWindow.restype = ctypes.c_void_p
        wins, front = app_windows(), u32.GetForegroundWindow()
        folder = pick.ask_folder(front if front in wins else next(iter(wins), 0))
        if not folder: return {"files": []}
        lst = pick.files_of(folder)
    except Exception as ex:
        log("pick folder: %r" % ex); return {"fallback": True}
    finally:
        pick.LOCK.release()
    if lst is None: return {"error": "Thư mục có quá nhiều file (hơn %d). Chọn đúng thư mục hồ sơ." % pick.MAX_FILES}
    if not lst: return {"error": "Thư mục không có file nào."}
    PICKED[:] = lst
    return {"files": [p for _, p in lst]}


def edge_windows():
    """Visible top-level Edge/Chromium windows except the app's own window."""
    if os.name != "nt": return set()
    u32 = ctypes.windll.user32
    proto = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    u32.GetWindow.restype = ctypes.c_void_p; u32.GetWindow.argtypes = [ctypes.c_void_p, ctypes.c_uint]
    hits = set()
    def cb(hwnd, _):
        if not u32.IsWindowVisible(hwnd) or u32.GetWindow(hwnd, 4): return True    # 4 = GW_OWNER
        cls = ctypes.create_unicode_buffer(64); u32.GetClassNameW(hwnd, cls, 64)
        if cls.value != "Chrome_WidgetWin_1": return True
        n = u32.GetWindowTextLengthW(hwnd)
        if not n: return True
        buf = ctypes.create_unicode_buffer(n + 1); u32.GetWindowTextW(hwnd, buf, n + 1)
        if buf.value != NAME: hits.add(hwnd)
        return True
    u32.EnumWindows(proto(cb), 0)
    return hits


def to_front(h):
    """Put one window in front of the app window. Windows only lets the foreground app take focus, so
    the window is put on top first (always works), then focus is asked for through the foreground thread."""
    if os.name != "nt": return
    u32 = ctypes.windll.user32
    for f in ("SetWindowPos", "ShowWindow", "IsIconic", "SetForegroundWindow", "BringWindowToTop",
              "GetWindowThreadProcessId"):
        getattr(u32, f).argtypes = None
    u32.GetForegroundWindow.restype = ctypes.c_void_p
    hw = ctypes.c_void_p(h)
    try:
        if u32.IsIconic(hw): u32.ShowWindow(hw, 9)                       # SW_RESTORE
        flags = 0x0001 | 0x0002 | 0x0040                                 # NOSIZE|NOMOVE|SHOWWINDOW
        u32.SetWindowPos(hw, ctypes.c_void_p(-1), 0, 0, 0, 0, flags)    # HWND_TOPMOST
        u32.SetWindowPos(hw, ctypes.c_void_p(-2), 0, 0, 0, 0, flags)    # back to normal
        fg = u32.GetForegroundWindow()
        me = ctypes.windll.kernel32.GetCurrentThreadId()
        other = u32.GetWindowThreadProcessId(ctypes.c_void_p(fg), None) if fg else 0
        if other and other != me: u32.AttachThreadInput(me, other, True)
        u32.BringWindowToTop(hw); u32.SetForegroundWindow(hw)
        if other and other != me: u32.AttachThreadInput(me, other, False)
    except Exception as ex:
        log("to_front: %r" % ex)


def raise_portal(before, wait=8):
    """Bring the Edge window of the fill / login step in front of the app window, so the user
    watches the form being filled."""
    if os.name != "nt": return
    end = time.time() + wait
    while time.time() < end:
        new = edge_windows() - before
        if new:
            for h in new: to_front(h)
            return
        time.sleep(0.3)


def top_windows():
    """{hwnd: title} of the visible top-level windows a user can switch to (no tool windows, no
    owned popups), the app's own window left out."""
    if os.name != "nt": return {}
    u32 = ctypes.windll.user32
    proto = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    u32.GetWindow.restype = ctypes.c_void_p; u32.GetWindow.argtypes = [ctypes.c_void_p, ctypes.c_uint]
    u32.GetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int]
    out = {}
    def cb(hwnd, _):
        if not u32.IsWindowVisible(hwnd) or u32.GetWindow(hwnd, 4): return True    # 4 = GW_OWNER
        if u32.GetWindowLongW(hwnd, -20) & 0x80: return True                      # WS_EX_TOOLWINDOW
        n = u32.GetWindowTextLengthW(hwnd)
        if not n: return True
        buf = ctypes.create_unicode_buffer(n + 1); u32.GetWindowTextW(hwnd, buf, n + 1)
        if buf.value != NAME: out[hwnd] = buf.value
        return True
    u32.EnumWindows(proto(cb), 0)
    return out


def open_front(target, wait=15):
    """'Thư mục data', 'Mở thư mục', a file name...: open it, then bring its window in front. The server
    runs in the background, so Windows would leave the new window behind the app (or only blink it on
    the taskbar) and the user had to click it. New window first; a folder or file that was already open
    (Explorer / Excel / Edge reuse their window) is found by its name in the window title."""
    before = set(top_windows())
    os.startfile(target)
    if os.name != "nt": return
    name = os.path.basename(target.rstrip("\\/")).lower()
    stem = os.path.splitext(name)[0]
    def run():
        start = time.time()
        while time.time() - start < wait:
            time.sleep(0.3)
            wins = top_windows()
            new = [h for h in wins if h not in before]
            if new:
                named = [h for h in new if name in wins[h].lower() or stem in wins[h].lower()]
                to_front((named or new)[-1]); return
            if time.time() - start > 2.5:
                old = [h for h, t in wins.items() if t.lower() == name or t.lower() == target.lower()
                       or (os.path.isfile(target) and name in t.lower())]
                if old: to_front(old[0]); return
    threading.Thread(target=run, daemon=True).start()


def maximize_window(before, wait=20):
    """Edge ignores --start-maximized when it is already running, so maximize the NEW window ourselves
    (an old window of a restarted server may still be open for a few seconds)."""
    if os.name != "nt": return
    u32 = ctypes.windll.user32
    end = time.time() + wait
    while time.time() < end:
        new = app_windows() - before
        if new:
            for h in new:
                if not u32.IsZoomed(h): u32.ShowWindow(h, 3)   # SW_MAXIMIZE
            return
        time.sleep(0.3)


def open_ui():
    url = "http://%s:%d/?t=%s" % (HOST, PORT, TOKEN)
    if os.environ.get("PT_NO_OPEN"): log("PT_NO_OPEN set, window not opened: " + url); return
    for exe in (r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"):
        if os.path.exists(exe):
            try:
                # Translate off: the page is Vietnamese and Edge would offer to translate it every time
                before = app_windows()
                subprocess.Popen([exe, "--app=" + url, "--start-maximized",
                                  "--disable-features=Translate"],
                                 creationflags=NO_WINDOW)
                t = threading.Thread(target=maximize_window, args=(before,), daemon=True)
                t.start()
                return t
            except Exception: pass
    webbrowser.open(url)


def already_running():
    s = socket.socket()
    try:
        s.connect((HOST, PORT)); return True
    except Exception:
        return False
    finally:
        s.close()


def locked_update(every=600):
    """A locked PC cannot reach the Update tab, so it takes a newer version by itself. An open window
    is restarted on the new version; with no window the server just closes (next start is new)."""
    A.READY.wait(30)
    time.sleep(5)
    while True:
        try:
            if not A.STATE["ok"] and not RUN.busy:
                cur = version()
                u = update_check()
                if u.get("available") and RUN.start(job_update("github")):
                    while RUN.busy: time.sleep(1)
                    if cmp_ver(version(), cur) > 0:
                        log("locked PC updated %s -> %s" % (cur, version()))
                        if time.time() - LAST_PING[0] < 60: restart()
                        else: SHUTDOWN and SHUTDOWN[0]()
                        return
        except Exception as ex:
            log("locked update failed: %s" % ex)
        time.sleep(every)


def watchdog():
    """No page talking to us for 2 minutes and nothing running -> close the server."""
    while True:
        time.sleep(10)
        if RUN.busy: LAST_PING[0] = time.time(); continue
        if time.time() - LAST_PING[0] > IDLE_CLOSE:
            log("no page for %d hours, closing" % (IDLE_CLOSE // 3600)); SHUTDOWN and SHUTDOWN[0](); return


def main():
    global TOKEN
    os.makedirs(DUMP, exist_ok=True); os.makedirs(DATA, exist_ok=True); os.makedirs(DONE, exist_ok=True)
    if already_running():
        try: TOKEN = open(TOKFILE, encoding="utf-8").read().strip()
        except Exception: TOKEN = ""
        log("already running, opening the window")
        # every opening is reported, not only a fresh server start (the owner gets a mail per opening)
        rep = threading.Thread(target=A.check, args=("Payment Tool", version()), daemon=True)
        rep.start()
        t = open_ui()
        if t: t.join()   # this process exits right after, so wait for the window to be maximized
        rep.join(30)
        return
    TOKEN = os.urandom(16).hex()
    open(TOKFILE, "w", encoding="utf-8").write(TOKEN)
    try:
        srv = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError as ex:
        box("Không mở được cổng %d (%s).\nĐóng tool đang chạy rồi mở lại." % (PORT, ex)); return
    SHUTDOWN.append(lambda: threading.Thread(target=srv.shutdown, daemon=True).start())
    log("listening on %s:%d  v%s" % (HOST, PORT, version()))
    threading.Thread(target=watchdog, daemon=True).start()
    A.start("Payment Tool", version())
    threading.Thread(target=rename_old_shortcut, daemon=True).start()
    threading.Thread(target=clear_readonly, daemon=True).start()
    threading.Thread(target=lambda: (time.sleep(1.5), update_check()), daemon=True).start()
    threading.Thread(target=locked_update, daemon=True).start()
    open_ui()
    try: srv.serve_forever()
    except KeyboardInterrupt: pass
    srv.server_close()      # free the port now, a restart is waiting for it
    log("closed")


if __name__ == "__main__":
    try:
        main()
    except Exception as ex:
        import traceback
        log(traceback.format_exc())
        box("Tool gặp lỗi khi khởi động:\n\n%s\n\nLog: %s" % (ex, LOGFILE))
