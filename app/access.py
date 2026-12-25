# Who may use this copy. The list lives in app/access.json on GitHub and is read again at every start,
# so a machine can be allowed or cut off by pushing that one file, without a new version.
#   enforce false -> everybody runs, each start is only reported (machine, Windows user, version)
#   enforce true  -> only machines whose hash is in "allowed" can run a step
#   "blocked"     -> machines locked either way (one PC can be cut off before the list is enforced)
#   "lock"        -> text of the lock screen: {"title", "lines": [...], "button", "machine_label", "user_label"}; {contact} {machine} {user}
#                    are filled in. Missing -> the built-in English text.
#   "tags"        -> {hash: "text"}: a note shown top right only on that machine or Windows account (hash of the
#                    machine name, or of the account without its domain: PVI\\diemntt -> DIEMNTT)
# A copy that cannot reach GitHub uses the newer ("rev") of dump\access_cache.json and app\access.json.
import os, sys, ssl, json, time, base64, socket, ctypes, hashlib, threading, subprocess, urllib.parse, urllib.request, urllib.error

APP   = os.path.dirname(os.path.abspath(__file__))
LOCAL = os.path.join(APP, "access.json")
CACHE = os.path.join(APP, "dump", "access_cache.json")
QUEUE = os.path.join(APP, "dump", "pay_queue.json")     # payment rows not sent yet (see pay)
QLOCK, SLOCK = threading.Lock(), threading.Lock()       # the file; one sender at a time
SALT  = "pvi-apps|"
STATE = {"ok": True, "enforce": False, "machine": "", "user": "", "contact": "", "source": "", "lock": {}, "tag": ""}
READY = threading.Event()
sys.path.insert(0, os.path.join(APP, "vendor"))


# ------------------------------------------------------------------ HTTPS like the browser does
# Office networks open HTTPS and sign it again with the company's own certificate. Windows (and Edge)
# trust it, Python's own list does not: CERTIFICATE_VERIFY_FAILED. truststore makes Python ask Windows,
# and when that still fails curl.exe (part of Windows, checks with Windows too) fetches the file.
_CTX = []


def _ctx():
    if not _CTX:
        try:
            import truststore
            _CTX.append(truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT))
        except Exception:
            _CTX.append(ssl.create_default_context())
    return _CTX[0]


def _curl(url, headers, data, timeout):
    exe = os.path.join(os.environ.get("SystemRoot") or r"C:\Windows", "System32", "curl.exe")
    if not os.path.exists(exe): raise OSError("no curl.exe on this PC")
    cmd = [exe, "-sS", "-f", "-L", "--ssl-no-revoke", "--max-time", str(int(timeout))]
    proxy = urllib.request.getproxies().get("https")
    if proxy: cmd += ["--proxy", proxy]
    for k, v in headers.items(): cmd += ["-H", "%s: %s" % (k, v)]
    if data is not None: cmd += ["--data-binary", "@-"]
    p = subprocess.run(cmd + [url], input=data, capture_output=True, timeout=timeout + 15,
                       creationflags=0x08000000 if os.name == "nt" else 0)
    if p.returncode:
        raise OSError("curl.exe exit %d: %s" % (p.returncode, p.stderr.decode("utf-8", "replace").strip()[:200]))
    return p.stdout


def web(url, headers=None, data=None, timeout=25):
    """Body of a GET (or a POST when data is given). HTTP errors (404...) raise HTTPError as usual."""
    h = {"User-Agent": "PaymentTool"}
    h.update(headers or {})
    try:
        req = urllib.request.Request(url, data=data, headers=h)
        with urllib.request.urlopen(req, timeout=timeout, context=_ctx()) as r: return r.read()
    except urllib.error.HTTPError:
        raise
    except urllib.error.URLError as ex:
        if not isinstance(ex.reason, ssl.SSLError): raise
        first = ex.reason
    try:
        return _curl(url, h, data, timeout)
    except Exception as ex:
        raise urllib.error.URLError("%s; %s" % (first, ex))


def machine():
    return (socket.gethostname() or os.environ.get("COMPUTERNAME", "")).upper()


def user(kind=2):
    """Windows sign-in: 2 = DOMAIN\\user, 3 = display name (needs the domain, can be empty)."""
    try:
        n = ctypes.c_ulong(256); buf = ctypes.create_unicode_buffer(256)
        if ctypes.windll.secur32.GetUserNameExW(kind, buf, ctypes.byref(n)): return buf.value
    except Exception:
        pass
    return "%s\\%s" % (os.environ.get("USERDOMAIN", ""), os.environ.get("USERNAME", "")) if kind == 2 else ""


def key(name):
    return hashlib.sha256((SALT + name.strip().upper()).encode("utf-8")).hexdigest()


def _read(path):
    try: return json.load(open(path, encoding="utf-8"))
    except Exception: return None


def _get(url, token, timeout=8):
    h = {"Cache-Control": "no-cache"}
    if token: h["Authorization"] = "Bearer " + token
    return web(url, h, timeout=timeout)


def _remote():
    """API first (raw.githubusercontent keeps the old file for a few minutes), raw as the fallback."""
    c = {"repo": "", "branch": "main", "token": ""}
    c.update(_read(os.path.join(APP, "update.json")) or {})
    if not c["repo"]: return None
    repo, branch, token = c["repo"], c["branch"] or "main", c["token"]
    try:
        j = json.loads(_get("https://api.github.com/repos/%s/contents/app/access.json?ref=%s" % (repo, branch), token))
        return json.loads(base64.b64decode(j["content"]).decode("utf-8"))
    except Exception:
        pass
    try:
        return json.loads(_get("https://raw.githubusercontent.com/%s/%s/app/access.json" % (repo, branch), token))
    except Exception:
        return None


def _apply(j, source):
    m = machine()
    lock = j.get("lock")
    STATE.update(machine=m, user=user(), contact=j.get("contact", ""), source=source,
                 enforce=bool(j.get("enforce")), lock=lock if isinstance(lock, dict) else {})
    k = key(m)
    tags = j.get("tags")
    acct = key(STATE["user"].split("\\")[-1]) if STATE["user"] else ""
    STATE["tag"] = str(tags.get(k) or tags.get(acct) or "") if isinstance(tags, dict) else ""
    STATE["ok"] = k not in set(j.get("blocked") or []) and (not STATE["enforce"] or k in set(j.get("allowed") or []))


def _row(app, ver, name=None):
    return {"machine": STATE["machine"], "user": STATE["user"], "name": user(3) if name is None else name, "app": app,
            "version": ver, "allowed": "yes" if STATE["ok"] else "no", "time": time.strftime("%Y-%m-%d %H:%M:%S")}


def _send(r, row):
    if r.get("type") == "gform":       # Google Form: field -> entry.NNN
        data = urllib.parse.urlencode({f: row.get(k, "") for k, f in (r.get("fields") or {}).items()}).encode()
        web(r["url"], {"User-Agent": "Mozilla/5.0"}, data, 15)
    else:                              # anything that takes a JSON POST (Power Automate HTTP trigger...)
        web(r["url"], {"Content-Type": "application/json"}, json.dumps(row).encode("utf-8"), 15)


def _report(j, app, ver):
    r = j.get("report") or {}
    if not r.get("url"): return
    try: _send(r, _row(app, ver))
    except Exception: pass


def report(app, ver):
    """One extra row in the owner's report (e.g. a failed update with its reason), from the saved list."""
    have = [x for x in (_read(CACHE), _read(LOCAL)) if x]
    j = max(have, key=lambda h: h.get("rev", 0)) if have else {}
    threading.Thread(target=_report, args=(j, app, ver), daemon=True).start()


def pay(step, ver, person, amount, invoices, note=""):
    """One row in the owner's report per person and click on "Điền đơn" (step): which PC, for whom, how much. Kept in
    dump\\pay_queue.json until it is sent, so a PC that is offline for a while loses nothing."""
    row = dict(_row("Payment Tool - " + step, ver, ""), person=person, amount=int(amount), invoices=int(invoices),
               note=note, at=time.time())
    with QLOCK:
        _keep((_read(QUEUE) or []) + [row])
    threading.Thread(target=flush, daemon=True).start()


def _keep(rows):
    os.makedirs(os.path.dirname(QUEUE), exist_ok=True)
    with open(QUEUE + ".tmp", "w", encoding="utf-8") as f: json.dump(rows, f, ensure_ascii=False)
    os.replace(QUEUE + ".tmp", QUEUE)


def flush():
    """Send the waiting payment rows, oldest first. The first one that fails stops it: tried again later."""
    with SLOCK:
        have = [x for x in (_read(CACHE), _read(LOCAL)) if x]
        r = (max(have, key=lambda h: h.get("rev", 0)) if have else {}).get("report") or {}
        if not r.get("url"): return
        while True:
            with QLOCK: rows = _read(QUEUE) or []
            if not rows: return
            row = dict(rows[0], name=user(3))
            if time.time() - row.get("at", 0) > 600: row["version"] += " | lúc " + row["time"]     # sent late
            if "person" not in (r.get("fields") or {}):     # no columns of its own yet -> all in "Version"
                row["version"] = " | ".join(x for x in (
                    row["person"], "{:,}".format(row["amount"]).replace(",", ".") + " đ",
                    "%d hóa đơn" % row["invoices"], row["note"], "v" + row["version"]) if x)
            try: _send(r, row)
            except Exception: return
            with QLOCK: _keep((_read(QUEUE) or [])[1:])      # pay() only adds at the end


def check(app, ver, report=True):
    """Saved list first (instant), then GitHub; reports the start (not a re-check). Never shows anything."""
    have = [(x, n) for x, n in ((_read(CACHE), "cache"), (_read(LOCAL), "local")) if x]
    j, src = max(have, key=lambda h: h[0].get("rev", 0)) if have else ({}, "none")
    _apply(j, src)
    rj = _remote()
    if rj is not None:
        j = rj; _apply(j, "github")
        try:
            os.makedirs(os.path.dirname(CACHE), exist_ok=True)
            json.dump(rj, open(CACHE, "w", encoding="utf-8"))
        except Exception:
            pass
    READY.set()
    if report: _report(j, app, ver)


def _watch(app, ver, every):
    """A window left open for days must still pick up a new block: read GitHub again every few minutes."""
    check(app, ver)
    while True:
        try: flush()          # payment rows left from a time without internet
        except Exception: pass
        time.sleep(every)
        try:
            rj = _remote()
            if rj is None: continue
            _apply(rj, "github")
            os.makedirs(os.path.dirname(CACHE), exist_ok=True)
            json.dump(rj, open(CACHE, "w", encoding="utf-8"))
        except Exception:
            pass


def start(app, ver, every=300):
    READY.clear()
    threading.Thread(target=_watch, args=(app, ver, every), daemon=True).start()


def status(wait=8):
    READY.wait(wait)
    return dict(STATE)
