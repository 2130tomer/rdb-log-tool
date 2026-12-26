"""rdb2csv - convert WinCC Comfort / Advanced panel logs (*.rdb from the panel's storage card) to CSV for Excel.

Usage:  python rdb2csv.py <file.rdb | folder> [more files/folders] [--raw] [--from D] [--to D]
        [--lang he|en]
        (or drag them onto rdb2csv.bat)
        --from / --to: only the records of these days, both included. D = 22/12, 22/12/2026 or 2026-12-22 (without a
        year: the last such day that has passed). The output folder is then csv_<from>_to_<to> instead of csv.
        A folder is searched recursively (the SD card keeps one sub-folder per log). Copy each .rdb together with
        its .rdb-wal file: the newest records are still in the WAL.
Output: a folder "csv" inside each folder argument (next to the file for a file argument):
  <log>__wide.csv     data log: one row per logging cycle, one column per tag (name from the optional names file
                      tag_names.tsv, else the tag), first column = time, last column = event (Runtime stop rows)
  <log>__alarms.csv   alarm log: time, number, state, class, text (Hebrew decoded), PLC
  <log>__raw.csv      only with --raw: the logdata table as it is, plus a decoded time column
  <log>__info.txt     time range, row counts, tags with their Hebrew names, gaps, Runtime stops, ring-buffer warning

Format (checked on the real files of 19 Oct 2026): every .rdb is an SQLite database in WAL mode with one table
logdata. Data log: VarName (HMI tag, e.g. Motor_1_Speed) / TimeString (empty) / VarValue / Validity / Time_ms.
Alarm log: Time_ms / MsgProc / StateAfter / MsgClass / MsgNumber / Var1..8 / TimeString / MsgText / PLC; Hebrew
message texts are stored in visual (reversed) order and are turned back into reading order.
Time_ms = OLE date x 1e6 (days since 1899-12-30, panel local time). Validity 1 = good; the only other value seen
(2) belongs to the "$RT_OFF$" marker the panel writes when Runtime stops. Values with Validity <> 1 are left out.
The rows of one cycle carry time stamps a few ms apart, so the wide table groups rows into cycles (new cycle when
the time moves on by more than CYCLE_SPLIT_S). The original files are never opened: they are copied to a temp
folder first. CSV files are UTF-8 with BOM, so Excel shows Hebrew names. Only the Python standard library is used.
Validated against a live panel trend view: the table values under the trend ruler equal the CSV to all decimals.
"""
import csv, datetime as dt, os, re, shutil, sqlite3, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
# frozen .exe (PyInstaller): a tag_names.tsv next to the .exe wins over the copy packed inside it
NAME_DIRS = [os.path.dirname(sys.executable), getattr(sys, "_MEIPASS", HERE)] if getattr(sys, "frozen", False) else [HERE]
SQLITE_MAGIC = b"SQLite format 3\x00"
OLE0 = dt.datetime(1899, 12, 30)
CYCLE_SPLIT_S = 5          # rows less than 5 s after the first row of a cycle belong to that cycle (cycle = 60 s)
GAP_WARN_S = 75            # a cycle step longer than this is listed as a gap in __info.txt
LOG_MAX_ROWS = 500000      # records per data log in the TIA project (circular log: the oldest are overwritten)
RT_OFF = "$RT_OFF$"
DEFAULT_LANG = "en"        # "he" / "en": window language on the first start, column titles, trend page
LABELS = {
    "he": {"time": "זמן", "event": "אירוע", "rt_off": "Runtime נעצר",
           "alarm": ["זמן", "מספר", "StateAfter", "MsgClass", "MsgProc", "טקסט", "בקר"]},
    "en": {"time": "Time", "event": "Event", "rt_off": "Runtime stopped",
           "alarm": ["Time", "Number", "StateAfter", "MsgClass", "MsgProc", "Text", "PLC"]},
}

def log_label(path):
    """Display name of a log: the panel keeps <Log>/<Log>0.rdb, so the folder name is the log name when it matches."""
    base = os.path.splitext(os.path.basename(path))[0]
    folder = os.path.basename(os.path.dirname(os.path.abspath(path)))
    return folder if folder and base.lower().startswith(folder.lower()) else base

def default_names_file():
    return next((os.path.join(d, "tag_names.tsv") for d in NAME_DIRS if os.path.exists(os.path.join(d, "tag_names.tsv"))), "")

def load_names(path=None):
    """Optional names file: tag -> display name. Tab- (or ';' / ',') separated, UTF-8, first line = header.
    2 columns: tag, name. 3+ columns: tag, [source tag], ..., name = the LAST column... except the original
    4-column layout logging_tag / source_tag / log / description, where the description is column 4."""
    path = default_names_file() if path is None else path
    names = {}
    if not path or not os.path.exists(path): return names
    with open(path, encoding="utf-8-sig") as f:
        lines = f.read().splitlines()
    if not lines: return names
    sep = "\t" if "\t" in lines[0] else (";" if ";" in lines[0] else ",")
    for line in lines[1:]:
        c = [x.strip() for x in line.split(sep)]
        if len(c) < 2 or not c[-1]: continue
        keys = [c[0], c[1]] if len(c) >= 3 else [c[0]]
        for key in keys:
            if key: names[key.lower()] = c[-1]
    return names

def ole_time(v, ms=False):
    """Time_ms (OLE date x 1e6) -> 'YYYY-MM-DD HH:MM:SS' (Excel reads it as a date/time)."""
    if v is None: return ""
    t = OLE0 + dt.timedelta(days=float(v) / 1e6)
    return t.strftime("%Y-%m-%d %H:%M:%S.%f")[:-3] if ms else t.strftime("%Y-%m-%d %H:%M:%S")

def to_ole(t):
    """datetime -> Time_ms (the inverse of ole_time)."""
    return (t - OLE0) / dt.timedelta(days=1) * 1e6

def parse_day(s, today=None):
    """'22/12', '22/12/2026', '22.12.26' or '2026-12-22' -> date; empty -> None; ValueError when it is not a date.
    Without a year: the last such day that is not in the future."""
    s = (s or "").strip()
    if not s: return None
    today = today or dt.date.today()
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m: return dt.date(*map(int, m.groups()))
    m = re.fullmatch(r"(\d{1,2})[/.\-](\d{1,2})(?:[/.\-](\d{4}|\d{2}))?", s)
    if not m: raise ValueError(f"not a date: {s}")
    d, mon, y = int(m[1]), int(m[2]), m[3]
    if y: return dt.date(int(y) + (2000 if len(y) == 2 else 0), mon, d)
    for year in range(today.year, today.year - 8, -1):           # 29/2 needs up to 8 years back
        try: day = dt.date(year, mon, d)
        except ValueError: continue
        if day <= today: return day
    raise ValueError(f"not a date: {s}")

def make_period(first, last, today=None):
    """Texts of the first and last day (both included, each may be empty) -> (first day, last day) or None for
    'everything'. ValueError: not a date, or the last day is before the first."""
    a, b = parse_day(first, today), parse_day(last, today)
    if a and b and b < a: raise ValueError("the last day is before the first day")
    return (a, b) if a or b else None

def period_ms(period):
    """(first day, last day) -> (from, to) as Time_ms, 'to' not included; -inf / inf for an open side."""
    a, b = period or (None, None)
    mid = dt.time()
    return (to_ole(dt.datetime.combine(a, mid)) if a else float("-inf"),
            to_ole(dt.datetime.combine(b + dt.timedelta(days=1), mid)) if b else float("inf"))

def period_name(period):
    """For folder names: 2026-12-22_to_2026-12-25"""
    a, b = period
    return f"{a or 'start'}_to_{b or 'end'}"

def cut_to_period(con, period):
    """Delete the records outside the period from the temp copy. Returns (rows, first, last) of the log before that."""
    total, first, last = con.execute("SELECT COUNT(*), MIN(Time_ms), MAX(Time_ms) FROM logdata").fetchone()
    a, b = period_ms(period)
    if a != float("-inf"): con.execute("DELETE FROM logdata WHERE Time_ms < ?", (a,))
    if b != float("inf"): con.execute("DELETE FROM logdata WHERE Time_ms >= ?", (b,))
    con.commit()
    return total, first, last

def num(v):
    """Float32 values without the noise digits (9.866155624389648 -> 9.8662); integers stay integers."""
    if v is None: return ""
    if isinstance(v, float):
        if v.is_integer(): return str(int(v))
        return f"{v:.4f}".rstrip("0").rstrip(".")
    return v

def text(b):
    """Text columns: UTF-8 when valid, else Windows-1255 (the panel writes Hebrew alarm texts that way)."""
    try: return b.decode("utf-8")
    except UnicodeDecodeError: return b.decode("cp1255", errors="replace")

HEB = re.compile("[֐-׿]")
LTR_RUN = re.compile(r"[A-Za-z0-9](?:[A-Za-z0-9 .,:/_+\-%°']*[A-Za-z0-9])?")
MIRROR = str.maketrans("()[]{}<>", ")(][}{><")

def logical(s):
    """The panel stores Hebrew alarm texts in visual order ("תרושקת ןיא"): reverse the line, put the Latin/digit
    runs back in reading order and mirror the brackets. Texts without Hebrew letters are kept as they are."""
    if not s or not HEB.search(s): return s
    return LTR_RUN.sub(lambda m: m.group(0)[::-1], s[::-1]).translate(MIRROR)

def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(header); n = 0
        for r in rows: w.writerow(r); n += 1
    return n

def open_copy(path):
    """Copy the .rdb (and its -wal) to a temp folder and open the copy; SQLite replays the WAL into it."""
    tmpdir = tempfile.mkdtemp(prefix="rdb_")
    tmp = os.path.join(tmpdir, os.path.basename(path))
    shutil.copy2(path, tmp)
    has_wal = os.path.exists(path + "-wal")
    if has_wal: shutil.copy2(path + "-wal", tmp + "-wal")   # the -shm is rebuilt by SQLite
    con = sqlite3.connect(tmp)
    con.text_factory = text
    return con, tmpdir, has_wal

def data_log(con, base, outdir, names, info, lang=DEFAULT_LANG, max_rows=LOG_MAX_ROWS, col_mode="name", total=None):
    """total = records in the whole log when con holds only a period of it (for the 'log is full' warning)."""
    rows = con.execute("SELECT VarName, VarValue, Validity, Time_ms FROM logdata ORDER BY Time_ms, rowid").fetchall()
    if not rows:
        info.append("logdata is empty"); return {"kind": "data", "records": 0}
    L = LABELS.get(lang, LABELS["he"])
    cycles, tags, counts, bad, stops = [], [], {}, 0, []
    start = None
    for name, val, validity, tms in rows:
        if start is None or (tms - start) * 0.0864 > CYCLE_SPLIT_S:      # 1e-6 day = 86.4 ms
            start = tms; cycles.append([tms, {}, ""])
        cyc = cycles[-1]
        if name == RT_OFF:
            cyc[2] = L["rt_off"]; stops.append(ole_time(tms)); continue
        if name not in counts: tags.append(name); counts[name] = 0
        if validity != 1:
            bad += 1; continue
        counts[name] += 1
        cyc[1][name] = val
    title = (lambda k: k) if col_mode == "tag" else (lambda k: names.get(k.lower(), k))
    hdr = [L["time"]] + [title(k) for k in tags] + [L["event"]]
    n = write_csv(os.path.join(outdir, f"{base}__wide.csv"), hdr,
                  ([ole_time(t)] + [num(v.get(k)) for k in tags] + [ev] for t, v, ev in cycles))
    first, last = rows[0][3], rows[-1][3]
    info += [f"type: data log, {len(rows)} records (log limit {max_rows or 'unknown'})",
             f"time range: {ole_time(first)} .. {ole_time(last)}  ({(last - first) / 1e6:.2f} days)",
             f"wide table: {n} cycles x {len(tags)} tags -> {base}__wide.csv"]
    total = total or len(rows)
    if max_rows and total >= 0.9 * max_rows:
        info.append(f"WARNING: {total} records = {total / max_rows:.0%} of the {max_rows} limit - the "
                    "log is circular, the oldest records are being overwritten. Copy the logs regularly.")
    if bad: info.append(f"values with Validity <> 1 left out: {bad}")
    info.append(f"Runtime stops ({RT_OFF}): {len(stops)}" + (": " + ", ".join(stops) if stops else ""))
    gaps = [(ole_time(a[0]), round((b[0] - a[0]) * 0.0864)) for a, b in zip(cycles, cycles[1:])
            if (b[0] - a[0]) * 0.0864 > GAP_WARN_S]
    info.append(f"gaps > {GAP_WARN_S} s: {len(gaps)}" + "".join(f"\n  after {t}: {s} s" for t, s in gaps))
    info.append("columns (tag / records / name):")
    info += [f"  {k}\t{counts[k]}\t{names.get(k.lower(), '(no name in tag_names.tsv)')}" for k in tags]
    return {"kind": "data", "records": len(rows), "first": ole_time(first), "last": ole_time(last),
            "days": (last - first) / 1e6, "cycles": n, "tags": len(tags), "fill": total / max_rows if max_rows else None,
            "stops": len(stops), "gaps": len(gaps), "csv": f"{base}__wide.csv",
            "unnamed": [k for k in tags if k.lower() not in names]}

def alarm_log(con, base, outdir, info, lang=DEFAULT_LANG):
    cur = con.execute("SELECT Time_ms, MsgNumber, StateAfter, MsgClass, MsgProc, MsgText, PLC, "
                      "Var1, Var2, Var3, Var4, Var5, Var6, Var7, Var8 FROM logdata ORDER BY Time_ms, rowid")
    hdr = LABELS.get(lang, LABELS["he"])["alarm"] + [f"Var{i}" for i in range(1, 9)]
    n = write_csv(os.path.join(outdir, f"{base}__alarms.csv"), hdr,
                  ([ole_time(r[0])] + [num(x) for x in r[1:5]] + [logical(r[5])] + [num(x) for x in r[6:]] for r in cur))
    first, last = con.execute("SELECT MIN(Time_ms), MAX(Time_ms) FROM logdata").fetchone()
    info += [f"type: alarm log, {n} records -> {base}__alarms.csv",
             f"time range: {ole_time(first)} .. {ole_time(last)}"]
    return {"kind": "alarm", "records": n, "first": ole_time(first), "last": ole_time(last),
            "days": ((last or 0) - (first or 0)) / 1e6, "csv": f"{base}__alarms.csv"}

def group_logs(files):
    """Segmented logs: the panel writes <Log>0.rdb, <Log>1.rdb ... into the folder <Log>. Files of one log folder are
    grouped (one CSV per log); a file that is not inside its own log folder stays on its own."""
    groups, order = {}, []
    for f in files:
        folder, label = os.path.dirname(os.path.abspath(f)), log_label(f)
        base = os.path.splitext(os.path.basename(f))[0]
        key = (folder, label) if label != base else (folder, base)
        if key not in groups: groups[key] = []; order.append(key)
        groups[key].append(f)
    return [sorted(groups[k]) for k in order]

def merge_segments(paths, tmpdir):
    """Copy every segment (with its -wal) to tmpdir and merge their logdata into one SQLite file, exact duplicate
    rows dropped (DISTINCT). Returns (connection, wal_found). Closed segments normally have no -wal; only the
    segment being written has one, so a -wal next to any segment counts."""
    merged = os.path.join(tmpdir, "merged.db")
    con = sqlite3.connect(merged); con.text_factory = text
    any_wal = False
    for i, p in enumerate(paths):
        seg = os.path.join(tmpdir, f"seg{i}_" + os.path.basename(p))
        shutil.copy2(p, seg)
        if os.path.exists(p + "-wal"): shutil.copy2(p + "-wal", seg + "-wal"); any_wal = True
        con.execute("ATTACH DATABASE ? AS s", (seg,))
        if i == 0:
            sql = con.execute("SELECT sql FROM s.sqlite_master WHERE type='table' AND name='logdata'").fetchone()
            if not sql: raise ValueError(f"{p}: no logdata table")
            con.execute(sql[0].replace("logdata", "raw_all", 1))
        con.execute("INSERT INTO raw_all SELECT * FROM s.logdata")
        con.commit(); con.execute("DETACH DATABASE s")
    con.execute("CREATE TABLE logdata AS SELECT DISTINCT * FROM raw_all")
    con.execute("DROP TABLE raw_all"); con.commit()
    return con, any_wal

def find_rdb(folder):
    """All .rdb files under folder (recursive), skipping output folders named csv."""
    found = []
    for d, sub, fs in os.walk(folder):
        sub[:] = sorted(x for x in sub if x.lower() != "csv")
        found += [os.path.join(d, f) for f in sorted(fs) if f.lower().endswith(".rdb")]
    return found

def is_later_segment(path):
    """Log_Process/Log_Process5.rdb: a file number above 0 exists only in a segmented log."""
    n = os.path.splitext(os.path.basename(path))[0][len(log_label(path)):]
    return n.isdigit() and int(n) > 0

def convert(path, outdir, names, raw=False, lang=DEFAULT_LANG, max_rows=LOG_MAX_ROWS, col_mode="name", period=None,
            segmented=False):
    """Convert one log: a .rdb path, or the list of segment files of one log (merged into one time series, sorted by
    Time_ms, exact duplicates dropped). Output files are named after the log (its folder name) when the files sit
    in their own log folder. Returns a summary dict (kind = data / alarm / unknown / not_sqlite, counts, times).
    period = (first day, last day), see make_period: only these days are written; log_first / log_last / log_days in
    the summary then describe the whole file(s). segmented = True: the files are segments picked from a segmented log
    on the panel, so a missing -wal is normal (closed segments have none) and there is no 'full' warning."""
    paths = sorted(path) if isinstance(path, (list, tuple)) else [path]
    path = paths[0]
    label = log_label(path)
    base = label
    os.makedirs(outdir, exist_ok=True)
    info = [f"file: {p}" for p in paths] + [f"size: {sum(os.path.getsize(p) for p in paths)} bytes",
                                             f"segments: {len(paths)}"]
    for p in paths:
        with open(p, "rb") as f: head = f.read(64)
        if not head.startswith(SQLITE_MAGIC):
            info += [f"NOT an SQLite file: {p}. First 64 bytes:", head.hex(" "), repr(head)]
            open(os.path.join(outdir, base + "__info.txt"), "w", encoding="utf-8").write("\n".join(info) + "\n")
            return {"base": base, "kind": "not_sqlite", "wal": False, "label": label}
    if len(paths) == 1:
        con, tmpdir, has_wal = open_copy(path)
    else:
        tmpdir = tempfile.mkdtemp(prefix="rdb_")
        con, has_wal = merge_segments(paths, tmpdir)
    if segmented or len(paths) > 1 or is_later_segment(path):
        max_rows = 0                     # segmented log: the panel deletes whole old segments, no "full" warning
    try:
        info.append("wal: " + ("included" if has_wal else "none (closed segments)" if segmented else
                               "NOT FOUND - the newest records may be missing"))
        has_wal = has_wal or segmented
        tables = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")]
        cols = [r[1] for r in con.execute("PRAGMA table_info(logdata)")] if "logdata" in tables else []
        info += [f"tables: {tables}", f"logdata columns: {cols}"]
        whole = None
        if period and "Time_ms" in cols:
            whole = cut_to_period(con, period)
            info.append(f"PERIOD: only {period[0] or 'start'} .. {period[1] or 'end'} (both days included); the file(s) "
                        f"hold {whole[0]} records, {ole_time(whole[1])} .. {ole_time(whole[2])}")
            if whole[2] is not None and whole[2] >= period_ms(period)[1]:
                has_wal = True           # records after the period exist: nothing of the period can be missing in a WAL
        if {"VarName", "VarValue", "Validity", "Time_ms"} <= set(cols):
            summary = data_log(con, base, outdir, names, info, lang, max_rows, col_mode, whole and whole[0])
        elif {"MsgNumber", "MsgText", "Time_ms"} <= set(cols):
            summary = alarm_log(con, base, outdir, info, lang)
        else:
            summary = {"kind": "unknown"}
            info.append("unknown layout - use --raw and adapt the tool")
        if whole and whole[0]:
            a, b = period_ms(period)
            tol = to_ole(OLE0 + dt.timedelta(minutes=10))
            summary.update(log_first=ole_time(whole[1]), log_last=ole_time(whole[2]), log_days=(whole[2] - whole[1]) / 1e6,
                           starts_late=bool(period[0]) and whole[1] > a + tol, ends_early=bool(period[1]) and whole[2] < min(b, to_ole(dt.datetime.now())) - tol)
        if raw:
            for t in tables:
                cur = con.execute(f'SELECT * FROM "{t}" ORDER BY rowid')
                c = [d[0] for d in cur.description]
                it = cur
                if "Time_ms" in c:
                    i = c.index("Time_ms"); c = [LABELS[lang]["time"] + " (Time_ms)"] + c
                    it = ([ole_time(r[i], ms=True)] + list(r) for r in cur)
                n = write_csv(os.path.join(outdir, f"{base}__raw.csv" if t == "logdata" else f"{base}__{t}.csv"), c, it)
                info.append(f"raw {t}: {n} rows")
    finally:
        con.close()
        shutil.rmtree(tmpdir, ignore_errors=True)
    open(os.path.join(outdir, base + "__info.txt"), "w", encoding="utf-8").write("\n".join(info) + "\n")
    summary.update(base=base, wal=has_wal, label=label, segments=len(paths))
    return summary

def main(args):
    args, raw = list(args), "--raw" in args
    days = {}
    for opt in ("--from", "--to", "--lang"):
        if opt in args:
            i = args.index(opt); days[opt] = args[i + 1] if i + 1 < len(args) else "?"; del args[i:i + 2]
    try: period = make_period(days.get("--from"), days.get("--to"))
    except ValueError as e: print(e); return 1
    lang = days.get("--lang", DEFAULT_LANG)
    if lang not in LABELS: print("--lang he or --lang en"); return 1
    args = [a for a in args if a != "--raw"]
    if not args:
        print(__doc__); return 1
    csv_name = "csv_" + period_name(period) if period else "csv"
    names = load_names(); jobs = []
    for a in args:
        if os.path.isdir(a):
            out = os.path.join(os.path.abspath(a), csv_name)
            jobs += [(g, out) for g in group_logs(find_rdb(a))]
        elif os.path.isfile(a):
            jobs.append((a, os.path.join(os.path.dirname(os.path.abspath(a)), csv_name)))
    if not jobs:
        print("no .rdb files found"); return 1
    for f, out in jobs:
        try:
            r = convert(f, out, names, raw, lang, period=period)
            print(f"  {r['base']}: {r['kind']}, {r.get('records', 0)} records, {r['segments']} file(s) -> {out}")
        except Exception as e: print(f"  {os.path.basename(f)}: ERROR {type(e).__name__}: {e}")
    return 0

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv[1:]))
