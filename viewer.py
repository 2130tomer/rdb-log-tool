"""viewer - build an interactive trend page (graphs.html) from a csv folder written by rdb2csv.

Usage:  python viewer.py <csv folder> [--lang he|en]
The page is one self-contained HTML file (uPlot, MIT licence, is embedded from vendor/), so it opens in any browser
without internet. It reads every <log>__wide.csv (+ its __info.txt for the tag names) and <log>__alarms.csv.
Times are kept as written in the CSV (panel local time): they are stored as UTC seconds and shown in UTC, so the
browser's own time zone never shifts them.
"""
import csv, datetime as dt, glob, json, os, re, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))          # also under python -I
import rdb2csv as core

HERE = os.path.dirname(os.path.abspath(__file__))
UNIT = re.compile(r"\(([^()]{1,14})\)\s*$")
EPOCH = dt.datetime(1970, 1, 1)
PAGE = "graphs.html"

def res(*parts):
    """A file shipped with the tool (inside the .exe when frozen)."""
    for base in (getattr(sys, "_MEIPASS", None), HERE):
        if base and os.path.exists(os.path.join(base, *parts)): return os.path.join(base, *parts)
    raise FileNotFoundError(os.path.join(*parts))

def secs(s):
    return int((dt.datetime.strptime(s, "%Y-%m-%d %H:%M:%S") - EPOCH).total_seconds())

def num(x):
    if x == "": return None
    try:
        v = float(x)
        return int(v) if v.is_integer() else v
    except ValueError:
        return None

def info_of(csv_path):
    """(source .rdb path, [tag keys in column order]) from the matching __info.txt."""
    p = csv_path.rsplit("__", 1)[0] + "__info.txt"
    src, keys, on = "", [], False
    if os.path.exists(p):
        for line in open(p, encoding="utf-8"):
            if line.startswith("file: "): src = line[6:].strip()
            elif line.startswith("columns ("): on = True
            elif on and line.startswith("  "): keys.append(line.strip().split("\t")[0])
    return src, keys

def label_of(src, csv_path):
    if src:
        base = os.path.splitext(os.path.basename(src))[0]
        folder = os.path.basename(os.path.dirname(src.replace("\\", "/")))
        if folder and base.lower().startswith(folder.lower()): return folder
        return base
    return os.path.basename(csv_path).rsplit("__", 1)[0]

def load_wide(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if len(rows) < 2: return None
    head, body = rows[0], rows[1:]
    src, keys = info_of(path)
    names = head[1:-1]
    if len(keys) != len(names): keys = names
    t, cols, ev = [], [[] for _ in names], []
    for r in body:
        tt = secs(r[0])
        if r[-1] and all(x == "" for x in r[1:-1]):          # Runtime stop marker row
            ev.append(tt); continue
        t.append(tt)
        for i in range(len(names)): cols[i].append(num(r[i + 1]))
    if not t: return None
    # break the lines across long gaps (Runtime off, panel off): one null point after the gap start
    steps = sorted(b - a for a, b in zip(t, t[1:])) or [60]
    med = steps[len(steps) // 2] or 60
    limit = max(5 * med, 300)
    gi = [i for i in range(len(t) - 1) if t[i + 1] - t[i] > limit]
    for i in reversed(gi):
        t.insert(i + 1, t[i] + med)
        for c in cols: c.insert(i + 1, None)
    series = []
    for k, n, v in zip(keys, names, cols):
        vals = {x for x in v if x is not None}
        m = UNIT.search(n) if n != k else None
        series.append({"k": k, "n": n, "u": m.group(1).strip() if m else "", "b": int(bool(vals) and vals <= {0, 1}), "v": v})
    return {"id": label_of(src, path), "t": t, "s": series, "ev": ev, "step": med}

def load_alarms(path):
    out = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        rd = csv.reader(f); next(rd, None)
        for r in rd:
            if len(r) >= 6 and r[0]:
                out.append([secs(r[0]), num(r[1]), num(r[2]), num(r[3]), r[5]])
    return out

def build(csv_dir, lang=core.DEFAULT_LANG):
    """Write <csv_dir>/graphs.html; returns its path (None when the folder has no wide CSV)."""
    logs = [l for l in (load_wide(p) for p in sorted(glob.glob(os.path.join(csv_dir, "*__wide.csv")))) if l]
    if not logs: return None
    alarms = []
    for p in sorted(glob.glob(os.path.join(csv_dir, "*__alarms.csv"))): alarms += load_alarms(p)
    alarms.sort(key=lambda a: a[0])
    title = os.path.basename(os.path.dirname(os.path.abspath(csv_dir))) if os.path.basename(csv_dir).lower() == "csv" \
        else os.path.basename(os.path.abspath(csv_dir))
    data = {"title": title, "lang": lang, "logs": logs, "alarms": alarms,
            "built": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
    page = open(res("viewer_template.html"), encoding="utf-8").read()
    page = page.replace("/*UPLOT_CSS*/", open(res("vendor", "uPlot.min.css"), encoding="utf-8").read())
    page = page.replace("/*UPLOT_JS*/", open(res("vendor", "uPlot.iife.min.js"), encoding="utf-8").read())
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    page = page.replace("/*DATA*/null", js)
    out = os.path.join(csv_dir, PAGE)
    with open(out, "w", encoding="utf-8") as f: f.write(page)
    return out

if __name__ == "__main__":
    a = [x for x in sys.argv[1:] if not x.startswith("--")]
    lg = (sys.argv[sys.argv.index("--lang") + 1:] or [""])[0] if "--lang" in sys.argv else core.DEFAULT_LANG
    if not a or lg not in core.LABELS: print(__doc__); sys.exit(1)
    p = build(a[0], lg)
    print(p or "no __wide.csv files in " + a[0])
