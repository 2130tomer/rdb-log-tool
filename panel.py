"""panel - copy the logs of a WinCC Comfort / Advanced panel to the PC through the panel's own web server.

Usage:  python panel.py <panel IP[:port]> <web user> <target folder> [--root /StorageCardSD/Logs]
                         [--from D] [--to D]     only the days D..D, both included (22/12, 22/12/2026, 2026-12-22)
        The password is asked for on the console and is never written anywhere.

The panel's web server with its "File Browser" page is a standard Siemens feature (application example 109476153,
"Remote Access to SIMATIC HMI Comfort Panels - Integrated HMI web server"): in TIA, Runtime settings > Services >
Diagnostics > "HTML pages"; on the panel, Control Panel > WinCC Internet Settings > Web Server > User Administration
(the web user). The login is accepted over HTTPS only.

Page layout, as seen on a TP1500 Comfort (image V17, Miniweb P06.01.03, 19 Oct 2026):
  login page    /Templates/Loginpage.html?Redirection=<page>
                form "LoginForm": POST /FormLogin with the fields Login, Password, Redirection, FormGuid; before the
                browser posts, the page copies FormGuid into the cookie siemens_automation_formguid
  folder page   <folder>?UP=TRUE&FORCEBROWSE   table rows: <a href="<entry>?UP=TRUE&FORCEBROWSE">name</a>, then
                the cells size ("12288 K"; blank for a folder), attributes, write time
  file          <folder>/<file>?UP=TRUE&FORCEBROWSE   the response body is the file
  logged out    every page then carries the LoginForm in its left column
This client only reads: one POST for the login, GET requests for folder pages and files. The page's Delete, Upload
and MKDir functions are never called.

Certificate: a Comfort panel presents its own self-signed certificate. On the first connection the user confirms
its SHA-256 fingerprint (the browser shows the same one under the padlock / "Not secure" > Certificate) and the
certificate is saved as a .pem file. Every later connection is verified by the normal TLS machinery against that
file alone (the host name check is off, because the certificate names the device and not its IP address; the
identity is the saved certificate). A panel that shows a different certificate is refused until the user removes
the saved file on purpose.

The panel writes the logs while they are copied (SQLite in WAL mode): <log>.rdb and <log>.rdb-wal are copied as a
pair, the pair is opened with sqlite3 (PRAGMA quick_check) and copied again when the copy was caught mid-write.
Only the Python standard library is used.

Period: a segmented log is a folder of files, <Log>0.rdb, <Log>1.rdb ..., each filled in time order and then closed.
Checked on the segmented logs of 19 Dec 2026: a closed segment has no -wal, and the oldest record of every segment
has rowid 1 and sits in one of the first pages of the file. So the first 64 KB of a file tell when the segment starts, and
only the segments that touch the period are fetched. A segment whose start cannot be read is fetched unless the
next one proves that it ended before the period. The panel serves whole files only: the days outside the period
that come along inside a fetched segment are cut by rdb2csv.convert(period=...).
"""
import getpass, hashlib, html.parser, http.cookiejar, os, re, shutil, sqlite3, ssl, sys, tempfile
import urllib.error, urllib.parse, urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))          # also under python -I
import rdb2csv as core

BROWSE = "?UP=TRUE&FORCEBROWSE"
LOGIN_PAGE = "/Templates/Loginpage.html"
LOGIN_POST = "/FormLogin"
GUID_COOKIE = "siemens_automation_formguid"
DEFAULT_ROOT = "/StorageCardSD/Logs"
SQLITE_MAGIC = b"SQLite format 3\x00"
WAL_MAGIC = (b"\x37\x7f\x06\x82", b"\x37\x7f\x06\x83")
CHUNK = 256 * 1024
HEAD_BYTES = 64 * 1024                       # enough for the first record of a segment
MARGIN_MS = 1e6 / 24                         # one hour: safety margin around a segment's time range
RETRIES = 3
CERT_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "RDB_Log_Tool", "certs")


class PanelError(Exception): pass
class LoginFailed(PanelError): pass
class CertificateMismatch(PanelError): pass


# ---------- certificate handling ----------
def split_host(s):
    """'192.168.1.5' -> ('192.168.1.5', 443); '192.168.1.5:8443' -> ('192.168.1.5', 8443)"""
    s = s.strip().rstrip("/")
    for p in ("https://", "http://"): s = s[len(p):] if s.lower().startswith(p) else s
    host, _, port = s.partition(":")
    return host, int(port) if port else 443

def cert_file(host):
    """Where the confirmed certificate of a panel is kept."""
    h, p = split_host(host)
    return os.path.join(CERT_DIR, f"{h}_{p}.pem")

def fetch_certificate(host, timeout=15):
    """The certificate the panel presents, as PEM (standard-library call; nothing is trusted yet)."""
    h, p = split_host(host)
    try:
        return ssl.get_server_certificate((h, p), timeout=timeout)
    except OSError as e:
        raise PanelError(f"{h}:{p}: {e}") from e

def fingerprint(pem):
    """SHA-256 fingerprint in the form the browser shows (AB:CD:...)."""
    h = hashlib.sha256(ssl.PEM_cert_to_DER_cert(pem)).hexdigest().upper()
    return ":".join(h[i:i + 2] for i in range(0, len(h), 2))

def save_certificate(host, pem):
    os.makedirs(CERT_DIR, exist_ok=True)
    with open(cert_file(host), "w", encoding="ascii") as f: f.write(pem)
    return cert_file(host)


# ---------- folder page parsing ----------
class Entry:
    __slots__ = ("name", "path", "is_dir", "size", "mtime")
    def __init__(self, name, path, is_dir, size, mtime):
        self.name, self.path, self.is_dir, self.size, self.mtime = name, path, is_dir, size, mtime
    def __repr__(self): return f"Entry({self.name!r}, dir={self.is_dir}, size={self.size!r})"

class _Listing(html.parser.HTMLParser):
    """Rows of the File Browser table: the cell with the entry link, then size / attributes / write time."""
    def __init__(self):
        super().__init__()
        self.rows, self._cells, self._href, self._name, self._in_a, self._name_cell = [], None, None, "", False, -1

    def handle_starttag(self, tag, attrs):
        if tag == "tr": self._cells, self._href, self._name, self._name_cell = [], None, "", -1
        elif tag == "td" and self._cells is not None: self._cells.append("")
        elif tag == "a" and self._cells is not None:
            href = dict(attrs).get("href", "")
            if "FORCEBROWSE" in href.upper():
                self._href, self._in_a, self._name_cell = href, True, len(self._cells) - 1

    def handle_endtag(self, tag):
        if tag == "a": self._in_a = False
        elif tag == "tr" and self._cells is not None:
            if self._href and self._name.strip():
                self.rows.append((self._name.strip(), self._href, self._cells, self._name_cell))
            self._cells = None

    def handle_data(self, data):
        if self._in_a: self._name += data
        elif self._cells: self._cells[-1] += data

def parse_listing(page):
    p = _Listing(); p.feed(page)
    out = []
    for name, href, cells, i in p.rows:
        if name in ("..", "."): continue
        path = urllib.parse.unquote(href.split("?", 1)[0])
        after = [c.replace("\xa0", " ").strip() for c in cells[i + 1:]]
        size = after[0] if after else ""
        mtime = after[2] if len(after) > 2 else ""
        out.append(Entry(name, path, size == "", size, mtime))
    return out

def logged_out(page):
    """A page served to a visitor who is not logged in carries the login form."""
    return "LoginForm" in page

def is_html(head):
    return head.lstrip()[:1] == b"<"


# ---------- which segments hold a period ----------
def head_times(head):
    """First bytes of a .rdb -> (start, newest): start = Time_ms of the record with rowid 1 (None when it is not
    there), newest = the latest time seen in these pages (None when no record was readable).
    Every table leaf page in the head is put in the place of the table's root page of a small in-memory copy, so
    SQLite itself decodes the records (NOT INDEXED: the pages of the Time_ms index are not all in the head)."""
    if len(head) < 512 or not head.startswith(SQLITE_MAGIC): return None, None
    size = int.from_bytes(head[16:18], "big"); size = 65536 if size == 1 else size
    n = len(head) // size
    if n < 2: return None, None
    img = bytearray(head[:n * size])
    img[18:20] = b"\x01\x01"                                    # no WAL for the in-memory copy
    img[28:32] = n.to_bytes(4, "big"); img[92:96] = img[24:28]   # "this file has n pages"
    def query(data, sql):
        con = sqlite3.connect(":memory:"); con.text_factory = bytes
        try:
            con.deserialize(bytes(data)); return con.execute(sql).fetchall()
        except sqlite3.Error:
            return []
        finally:
            con.close()
    root = query(img, "SELECT rootpage FROM sqlite_master WHERE type='table' AND name='logdata'")
    if not root or not 2 <= root[0][0] <= n: return None, None
    r, start, newest = root[0][0] - 1, None, None
    for p in range(1, n):
        if img[p * size] != 0x0D: continue                       # 0x0D = table leaf page
        one = bytearray(img); one[r * size:(r + 1) * size] = img[p * size:(p + 1) * size]
        for rowid, t in query(one, "SELECT rowid, Time_ms FROM logdata NOT INDEXED"):
            if not isinstance(t, (int, float)) or not 36526e6 < t < 73051e6: continue      # years 2000 .. 2100
            if rowid == 1: start = t
            newest = t if newest is None else max(newest, t)
    return start, newest

def segment_no(name):
    m = re.search(r"(\d+)\.rdb$", name, re.I)
    return int(m.group(1)) if m else -1

def pick_segments(segs, a, b):
    """segs = [(name, start, newest, has_wal)] of one log; a..b = the period as Time_ms (b not included).
    Returns the names to fetch. In doubt a segment is fetched: a missing file loses data, an extra one only time."""
    if len(segs) < 2: return [s[0] for s in segs]
    known = sorted((s[1], s[0]) for s in segs if s[1] is not None)
    ends = {name: known[i + 1][0] for i, (_, name) in enumerate(known[:-1])}      # a segment ends where the next starts
    order = sorted(segs, key=lambda s: segment_no(s[0]))
    keep = []
    for i, (name, start, newest, has_wal) in enumerate(order):
        end = ends.get(name)
        if start is None and i + 1 < len(order):                  # e.g. the old circular log that became segment 0
            nxt = order[i + 1][1]
            if nxt is not None and newest is not None and newest <= nxt: end = nxt
        if has_wal: end = None                                    # the segment being written now
        if start is not None and start - MARGIN_MS >= b: continue
        if end is not None and end + MARGIN_MS < a: continue
        keep.append(name)
    return keep


# ---------- the client ----------
class Panel:
    def __init__(self, host, user, password, certificate, timeout=30, log=None):
        """certificate = path of the confirmed .pem of this panel (see fetch_certificate / save_certificate)."""
        self.host, self.port = split_host(host)
        self.base = f"https://{self.host}:{self.port}"
        self.user, self._password = user, password
        self.timeout, self.log = timeout, log or (lambda msg: None)
        ctx = ssl.create_default_context(cafile=certificate)          # trust store = this panel's certificate only
        ctx.check_hostname = False                                     # the certificate names the device, not the IP
        ctx.verify_flags |= ssl.VERIFY_X509_PARTIAL_CHAIN              # a device certificate is not a CA
        self.jar = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=ctx),
                                                  urllib.request.HTTPCookieProcessor(self.jar))
        self.opener.addheaders = [("User-Agent", "RDB-Log-Tool/2.3")]
        self.logged_in = False
        self.segmented = set()             # after fetch_logs: folders with more than one .rdb on the panel
        self.skipped = []                  # after fetch_logs(period=...): (folder, file) not fetched, outside the period

    # -- transport --
    def _open(self, path, data=None):
        try:
            return self.opener.open(urllib.request.Request(self.base + path, data=data), timeout=self.timeout)
        except urllib.error.HTTPError as e:
            raise PanelError(f"HTTP {e.code} for {path}") from e
        except (urllib.error.URLError, OSError) as e:
            reason = getattr(e, "reason", e)
            if isinstance(reason, ssl.SSLCertVerificationError) or isinstance(e, ssl.SSLCertVerificationError):
                raise CertificateMismatch(f"{self.host}:{self.port}: the certificate differs from the saved one") from e
            raise PanelError(f"{self.host}:{self.port}: {reason}") from e

    def _page(self, path):
        with self._open(path) as r:
            return r.read().decode("utf-8", "replace"), r.geturl()

    def _set_cookie(self, name, value):
        self.jar.set_cookie(http.cookiejar.Cookie(0, name, value, None, False, self.host, False, False, "/", True,
                                                  True, None, True, None, None, {}))

    # -- login --
    def login(self):
        page, _ = self._page(LOGIN_PAGE + "?Redirection=" + urllib.parse.quote(DEFAULT_ROOT + BROWSE, safe="/?=&"))
        m = re.search(r"name=['\"]FormGuid['\"]\s+value=['\"]([^'\"]+)['\"]", page)
        if not m: raise PanelError("the login page was not recognised (no FormGuid field)")
        guid = m.group(1)
        self._set_cookie(GUID_COOKIE, guid)
        body = urllib.parse.urlencode({"Login": self.user, "Password": self._password,
                                       "Redirection": DEFAULT_ROOT + BROWSE, "FormGuid": guid}).encode()
        with self._open(LOGIN_POST, data=body) as r:
            page = r.read().decode("utf-8", "replace")
        if logged_out(page): raise LoginFailed("the panel did not accept the user name or password")
        self.logged_in = True
        self.log(f"logged in to {self.host} as {self.user}")

    def _page_logged_in(self, path):
        if not self.logged_in: self.login()
        page, url = self._page(path)
        if logged_out(page) or LOGIN_PAGE.lower() in url.lower():
            self.logged_in = False; self.login()               # the panel's session expired: once more
            page, url = self._page(path)
            if logged_out(page): raise LoginFailed("logged out again right after the login")
        return page

    # -- read --
    def listdir(self, folder):
        """Entries of a folder on the panel, e.g. '/StorageCardSD/Logs'."""
        return parse_listing(self._page_logged_in(folder.rstrip("/") + BROWSE))

    def download(self, path, dest, progress=None):
        """Copy one file of the panel to dest; progress(done_bytes, total_bytes) is called per chunk."""
        if not self.logged_in: self.login()
        for attempt in (1, 2):
            tmp = dest + ".part"
            with self._open(path + BROWSE) as r, open(tmp, "wb") as f:
                total, done, head = int(r.headers.get("Content-Length") or 0), 0, b""
                while True:
                    chunk = r.read(CHUNK)
                    if not chunk: break
                    if not head: head = chunk[:64]
                    f.write(chunk); done += len(chunk)
                    if progress: progress(done, total)
            if is_html(head):                                        # a page instead of the file: session expired
                page = open(tmp, encoding="utf-8", errors="replace").read(); os.remove(tmp)
                if attempt == 1 and logged_out(page):
                    self.logged_in = False; self.login(); continue
                raise PanelError(f"{path}: the panel sent a page instead of the file")
            low = dest.lower()
            if low.endswith(".rdb") and not head.startswith(SQLITE_MAGIC):
                os.remove(tmp); raise PanelError(f"{path}: not an SQLite file")
            if low.endswith(".rdb-wal") and done and head[:4] not in WAL_MAGIC:
                os.remove(tmp); raise PanelError(f"{path}: not a WAL file")
            os.replace(tmp, dest)
            return done
        raise PanelError(f"{path}: could not be fetched")

    def read_head(self, path, size=HEAD_BYTES):
        """The first bytes of a file; the transfer is closed after them. b"" when it is not an SQLite file."""
        for attempt in (1, 2):
            if not self.logged_in: self.login()
            with self._open(path + BROWSE) as r:
                try: head = r.read(size)
                except OSError as e: raise PanelError(f"{path}: {e}") from e
            if head.startswith(SQLITE_MAGIC): return head
            if is_html(head) and attempt == 1: self.logged_in = False; continue      # session expired: once more
            return b""

    def _in_period(self, sub, folder, files, names, period, status):
        """The .rdb files of one log folder that can hold records of the period."""
        segs = []
        for i, name in enumerate(names):
            if status: status(sub, name, 0)
            try: start, newest = head_times(self.read_head(folder.rstrip("/") + "/" + name))
            except LoginFailed: raise
            except PanelError as e:
                self.log(f"{sub}/{name}: {e}"); start = newest = None                 # unknown: will be fetched
            segs.append((name, start, newest, name + "-wal" in files))
        keep = pick_segments(segs, *core.period_ms(period))
        self.skipped += [(sub, n) for n in names if n not in keep]
        return [n for n in names if n in keep]

    def fetch_logs(self, root, target, status=None, progress=None, period=None):
        """Copy every log under root (each .rdb with its .rdb-wal) into target/<log folder>/.
        status(folder, file, attempt) and progress(done, total) report; returns [(folder, file, bytes, ok, note)].
        period = (first day, last day), see core.make_period: segments outside it are not fetched (self.skipped);
        status is then called with attempt 0 while the start of a segment is read."""
        self.segmented, self.skipped = set(), []
        top = self.listdir(root)
        jobs = [(root, "", top)] if any(e.name.lower().endswith(".rdb") for e in top if not e.is_dir) else []
        jobs += [(e.path, e.name, None) for e in top if e.is_dir]
        if not jobs: raise PanelError(f"no log folders and no .rdb files under {root}")
        result = []
        for folder, sub, entries in jobs:
            entries = entries if entries is not None else self.listdir(folder)
            files = {e.name: e for e in entries if not e.is_dir}
            dest_dir = os.path.join(target, sub) if sub else target
            names = sorted((n for n in files if n.lower().endswith(".rdb")), key=lambda n: (segment_no(n), n))
            if sub and len(names) > 1:
                self.segmented.add(sub)
                if period: names = self._in_period(sub, folder, files, names, period, status)
            if names: os.makedirs(dest_dir, exist_ok=True)
            for name in names:
                pair = [name] + ([name + "-wal"] if name + "-wal" in files else [])
                ok, note, size = False, "", 0
                for attempt in range(1, RETRIES + 1):
                    size = 0
                    for fn in pair:
                        if status: status(sub or root, fn, attempt)
                        size += self.download(folder.rstrip("/") + "/" + fn, os.path.join(dest_dir, fn), progress)
                    ok, note = check_copy(os.path.join(dest_dir, name))
                    if ok: break
                    self.log(f"{sub}/{name}: copy inconsistent ({note}), fetching again")
                result.append((sub or os.path.basename(root.rstrip("/")), name, size, ok, note))
        return result


def check_copy(rdb_path):
    """Open a copy of <log>.rdb (+ -wal) with sqlite3 and run quick_check -> (ok, note)."""
    tmpdir = tempfile.mkdtemp(prefix="rdbchk_")
    try:
        tmp = os.path.join(tmpdir, os.path.basename(rdb_path))
        shutil.copy2(rdb_path, tmp)
        if os.path.exists(rdb_path + "-wal"): shutil.copy2(rdb_path + "-wal", tmp + "-wal")
        con = sqlite3.connect(tmp)
        try:
            res = con.execute("PRAGMA quick_check").fetchone()[0]
            n = con.execute("SELECT COUNT(*) FROM logdata").fetchone()[0]
        finally:
            con.close()
        return (res == "ok", f"{res}, {n} records")
    except sqlite3.DatabaseError as e:
        return (False, str(e))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


# ---------- console use ----------
def main(argv):
    args, opts = list(argv), {}
    for opt in ("--root", "--from", "--to"):
        if opt in args:
            i = args.index(opt); opts[opt] = args[i + 1] if i + 1 < len(args) else "?"; del args[i:i + 2]
    root = opts.get("--root", DEFAULT_ROOT)
    try: period = core.make_period(opts.get("--from"), opts.get("--to"))
    except ValueError as e: print(e); return 1
    if len(args) < 3:
        print(__doc__); return 1
    host, user, target = args[:3]
    cert = cert_file(host)
    if not os.path.exists(cert):
        pem = fetch_certificate(host)
        print(f"first connection to {host}. Certificate fingerprint (SHA-256):\n  {fingerprint(pem)}")
        if input("same as the browser shows? [y/N] ").strip().lower() != "y": return 1
        print("saved:", save_certificate(host, pem))
    panel = Panel(host, user, getpass.getpass("web user password: "), cert, log=print)
    panel.login()
    done = panel.fetch_logs(root, target, status=lambda d, f, a: print(f"  {d}/{f}" + (f" (attempt {a})" if a > 1 else " (dates)" if a == 0 else "")),
                            period=period)
    if panel.skipped: print(f"{len(panel.skipped)} segments outside the period were not fetched")
    for folder, name, size, ok, note in done:
        print(f"{folder}/{name}: {size:,} bytes, {'OK' if ok else 'NOT OK'} ({note})")
    return 0 if all(d[3] for d in done) else 2

if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
