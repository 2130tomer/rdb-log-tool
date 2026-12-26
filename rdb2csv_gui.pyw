"""RDB Log Tool - GUI for rdb2csv + viewer: WinCC Comfort / Advanced panel logs (*.rdb) -> Excel CSV + trend page.

Double-click this file (or the packed RDB_Log_Tool.exe), or drag a log folder onto it (it then starts at once).
Pick the folder with the panel logs (the storage card or a copy of it) and press Convert. The tool copies the
original files into the archive folder (panel logs are circular: the oldest records are overwritten) and writes
    <archive>\\<YYYY-MM-DD_HHMM>\\rdb\\...       copy of the .rdb / .rdb-wal files as they were on the card
    <archive>\\<YYYY-MM-DD_HHMM>\\csv\\...       <log>__wide.csv, <log>__alarms.csv, <log>__info.txt, graphs.html
graphs.html is an interactive trend page (opens in the browser, works offline). "Trends from a folder" builds it
for any csv folder made earlier. "Download from panel": the logs are fetched straight from the panel's own web
server (File Browser, see panel.py) into the archive and converted; the panel's certificate is confirmed once. Hebrew / English interface (button at the top). Optional names file (tag -> name)
in Settings; by default tag_names.tsv next to the program is used when it exists.
Dates (optional, both days included, never remembered between runs): only these days are converted, and of a
segmented log only the segments that touch them are fetched from the panel. The archive folder is then named
<YYYY-MM-DD_HHMM>_<from>_to_<to>.
Settings: %APPDATA%\\RDB_Log_Tool\\settings.json. Only the Python standard library is used.
"""
import calendar, ctypes, datetime as dt, glob, json, os, queue, re, shutil, string, sys, threading, traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rdb2csv as core
import panel
import viewer

VERSION = "2.4 (26.12.2026)"
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "RDB_Log_Tool", "settings.json")
FONT = ("Segoe UI", 10)
HEB = re.compile("[֐-׿]")

TXT = {
 "he": {
  "app": "כלי לוגים RDB", "sub": "ממיר לוגים של פנל WinCC (קובצי rdb) ל-Excel ולגרפים",
  "help": "עזרה", "settings": "הגדרות", "lang": "English", "files": " קבצים ",
  "src": "תיקיית מקור (הלוגים מהפנל):", "dst": "תיקיית ארכיון (לשמירה):", "pick": "בחר...", "find_sd": "חפש כרטיס SD",
  "keep": "שמור עותק של הקבצים המקוריים בארכיון (מומלץ)", "raw": "גם טבלה גולמית (raw)",
  "mkgraphs": "צור קובץ גרפים", "openend": "פתח את התיקייה בסיום",
  "convert": "המר", "ready": "מוכן", "results": " תוצאות (לחיצה כפולה פותחת ב-Excel) ",
  "graphs": "📈 גרפים", "graphs_dir": "גרפים מתיקייה קיימת...", "open_dir": "פתח תיקיית תוצאות", "open_xl": "פתח ב-Excel",
  "messages": " הודעות ", "version": "גרסה", "credit": "נוצר ע\"י 2130tomer",
  "cols": {"log": "לוג", "records": "רשומות", "first": "מתאריך", "last": "עד תאריך", "days": "ימים", "fill": "מילוי", "note": "הערות"},
  "found_sd": "נמצאו לוגים בכונן {0}:", "no_sd": "לא נמצא כרטיס SD או דיסק נשלף עם קבצי rdb.\nבחר את התיקייה ידנית.",
  "busy_close": "ההמרה עדיין רצה. לסגור בכל זאת?", "no_src": "תיקיית המקור לא קיימת. בחר את התיקייה עם הלוגים.",
  "no_rdb": "לא נמצאו קבצי rdb בתיקיית המקור (גם לא בתתי-התיקיות).", "no_dst": "בחר תיקיית ארכיון.",
  "start": "מתחיל: {0} קבצים מהתיקייה:", "inside": "תיקיית המקור כבר בתוך הארכיון: לא מעתיקים, ה-CSV נכתבים ל-csv שבתוכה.",
  "copying": "מעתיק {0}/{1}: {2}", "copied": "עותק של הקבצים המקוריים נשמר בתיקייה:", "converting": "ממיר {0}/{1}: {2}",
  "no_names": "לא נמצא קובץ שמות תגים: העמודות יקבלו את שמות התגים.", "names_used": "קובץ שמות: {0} ({1} שמות)",
  "records": "{0}: {1} רשומות", "done": "הסתיים. הקבצים נמצאים בתיקייה:", "failed": "נכשל", "finished": "הסתיים",
  "building": "בונה גרפים...", "graphs_ok": "קובץ הגרפים מוכן:", "graphs_none": "אין בתיקייה קובצי __wide.csv.",
  "pick_csv": "בחר תיקייה עם קובצי ה-CSV (או תיקיית ארכיון)", "next_copy": "כדאי להעתיק שוב מהפנל עד {0}, אחרת יימחקו רשומות של '{1}' שלא נשמרו.",
  "error": "שגיאה: {0}",
  "n_err": "שגיאה: {0}", "n_notsql": "הקובץ אינו SQLite (ראה info.txt)", "n_unknown": "מבנה לא מוכר (ראה info.txt)",
  "n_wal": "אין קובץ rdb-wal", "n_full": "מלא - הישן נמחק", "n_stops": "{0} עצירות", "n_segments": "{0} קטעים", "n_unnamed": "{0} בלי שם",
  "alarm_log": "לוג תקלות",
  "set_title": "הגדרות", "set_names": "קובץ שמות תגים (לא חובה):", "set_names_auto": "אוטומטי: tag_names.tsv ליד התוכנה, אם קיים", "set_names_found": "נמצא ליד התוכנה: {0}",
  "set_clear": "נקה", "set_titles": "כותרות העמודות ב-CSV:", "set_t_name": "השם מקובץ השמות", "set_t_tag": "שם התג",
  "set_max": "מספר רשומות מרבי בלוג (מהגדרות הלוג ב-TIA, 0 = לא ידוע):", "set_ok": "שמור", "set_cancel": "ביטול",
  "set_note": "שפת הכותרות 'זמן' / 'אירוע' בקובצי ה-CSV היא שפת הממשק.",
  "close": "סגור",
  "panel": " הורדה מהפנל (דרך שרת ה-Web של הפנל) ",
  "p_ip": "כתובת IP של הפנל:", "p_user": "משתמש Web:", "p_pw": "סיסמה:", "p_root": "תיקיית הלוגים בכרטיס:",
  "p_test": "בדוק חיבור", "p_go": "הורד מהפנל והמר",
  "p_need": "מלא כתובת IP, משתמש וסיסמה.",
  "p_cert_title": "אישור תעודת הפנל",
  "p_cert_text": "זה החיבור הראשון לפנל {0}.\nהפנל הציג תעודה עם טביעת האצבע הזו (SHA-256):\n\n{1}\n\nהשווה אותה לתעודה שהדפדפן מציג לאותו פנל.\nבדפדפן לוחצים על 'Not secure', אחר כך על Certificate, ומחפשים SHA-256.\nאם היא זהה, אשר. התוכנה תשמור את התעודה ותאמת אותה בכל חיבור.",
  "p_cert_yes": "זהה, שמור", "p_cert_no": "ביטול",
  "p_cert_saved": "תעודת הפנל נשמרה:", "p_cert_cancel": "החיבור בוטל: התעודה לא אושרה.",
  "p_cert_changed": "הפנל הציג תעודה שונה מזו שנשמרה. אם הפנל הוחלף או שהתעודה חודשה, מחק את הקובץ הזה ונסה שוב:",
  "p_connecting": "מתחבר לפנל {0}...", "p_login_ok": "מחובר לפנל {0} כמשתמש {1}",
  "p_login_bad": "הפנל לא קיבל את שם המשתמש או הסיסמה.",
  "p_folders": "תיקיות ב-{0}:", "p_fetching": "מוריד {0}/{1}{2}", "p_attempt": " (ניסיון {0})",
  "p_fetched": "הורדו {0} לוגים ({1:.1f} MB) מהפנל אל:", "p_bad_copy": "{0}: העותק לא תקין גם אחרי {1} ניסיונות ({2})",
  "p_err": "שגיאה בחיבור לפנל: {0}",
  "p_hint": "בדוק שהמחשב ברשת של הפנל, שב-TIA מסומן 'HTML pages' (Runtime settings, Services) ושבפנל הוגדר משתמש Web (WinCC Internet Settings).",
  "d_from": "מתאריך:", "d_to": "עד תאריך (כולל):", "d_all": "כל התאריכים", "d_hint": "ריק = כל הנתונים. תקף להורדה מהפנל ולהמרה.",
  "d_bad": "תאריך לא תקין. כתוב למשל 22/12 או 22/12/2026, ובדוק שתאריך הסיום לא לפני תאריך ההתחלה.",
  "d_days": ["א", "ב", "ג", "ד", "ה", "ו", "ש"],
  "d_using_from": "רק מתאריך: {0}", "d_using_to": "רק עד תאריך (כולל): {0}",
  "d_checking": "בודק תאריכים: {0}/{1}", "d_skipped": "דילגתי על {0} קבצים שמחוץ לטווח התאריכים.",
  "d_none": "אין בפנל נתונים בטווח התאריכים שנבחר.",
  "n_no_rows": "אין רשומות בטווח", "n_late": "בלוג יש נתונים רק מ-{0}", "n_early": "בלוג יש נתונים רק עד {0}",
  "help_err": "לא הצלחתי לפתוח את העזרה בדפדפן. הקובץ נמצא כאן:\n{0}"},
 "en": {
  "app": "RDB Log Tool", "sub": "Converts WinCC panel logs (rdb files) to Excel and trends",
  "help": "Help", "settings": "Settings", "lang": "עברית", "files": " Files ",
  "src": "Source folder (panel logs):", "dst": "Archive folder:", "pick": "Browse...", "find_sd": "Find SD card",
  "keep": "Keep a copy of the original files in the archive (recommended)", "raw": "Also raw table",
  "mkgraphs": "Build trend page", "openend": "Open the folder when done",
  "convert": "Convert", "ready": "Ready", "results": " Results (double-click opens Excel) ",
  "graphs": "📈 Trends", "graphs_dir": "Trends from a folder...", "open_dir": "Open results folder", "open_xl": "Open in Excel",
  "messages": " Messages ", "version": "Version", "credit": "Created by 2130tomer",
  "cols": {"log": "Log", "records": "Records", "first": "From", "last": "To", "days": "Days", "fill": "Fill", "note": "Notes"},
  "found_sd": "Logs found on drive {0}:", "no_sd": "No SD card / removable drive with rdb files found.\nPick the folder by hand.",
  "busy_close": "The conversion is still running. Close anyway?", "no_src": "The source folder does not exist. Pick the folder with the logs.",
  "no_rdb": "No rdb files in the source folder (or its sub-folders).", "no_dst": "Pick an archive folder.",
  "start": "Starting: {0} files from:", "inside": "The source folder is inside the archive: nothing copied, CSV go to its csv folder.",
  "copying": "Copying {0}/{1}: {2}", "copied": "Copy of the original files saved in:", "converting": "Converting {0}/{1}: {2}",
  "no_names": "No names file found: columns get the tag names.", "names_used": "Names file: {0} ({1} names)",
  "records": "{0}: {1} records", "done": "Done. The files are in:", "failed": "Failed", "finished": "Done",
  "building": "Building trends...", "graphs_ok": "Trend page ready:", "graphs_none": "No __wide.csv files in that folder.",
  "pick_csv": "Pick a folder with the CSV files (or an archive folder)", "next_copy": "Copy the logs from the panel again by {0}, or records of '{1}' not saved yet will be overwritten.",
  "error": "Error: {0}",
  "n_err": "Error: {0}", "n_notsql": "Not an SQLite file (see info.txt)", "n_unknown": "Unknown layout (see info.txt)",
  "n_wal": "no rdb-wal file", "n_full": "full - oldest overwritten", "n_stops": "{0} stops", "n_segments": "{0} segments", "n_unnamed": "{0} unnamed",
  "alarm_log": "Alarm log",
  "set_title": "Settings", "set_names": "Tag names file (optional):", "set_names_auto": "Automatic: tag_names.tsv next to the program, if present", "set_names_found": "Found next to the program: {0}",
  "set_clear": "Clear", "set_titles": "CSV column titles:", "set_t_name": "Name from the names file", "set_t_tag": "Tag name",
  "set_max": "Max records per log (from the log settings in TIA, 0 = unknown):", "set_ok": "Save", "set_cancel": "Cancel",
  "set_note": "The 'Time' / 'Event' titles in the CSV follow the interface language.",
  "close": "Close",
  "panel": " Download from the panel (through the panel's web server) ",
  "p_ip": "Panel IP address:", "p_user": "Web user:", "p_pw": "Password:", "p_root": "Log folder on the card:",
  "p_test": "Test connection", "p_go": "Download from panel and convert",
  "p_need": "Fill in the IP address, user and password.",
  "p_cert_title": "Confirm the panel's certificate",
  "p_cert_text": "This is the first connection to panel {0}.\nThe panel presented a certificate with this fingerprint (SHA-256):\n\n{1}\n\nCompare it with the certificate your browser shows for the same panel (click 'Not secure', then Certificate, and look for the SHA-256 fingerprint / thumbprint).\nIf it is the same, confirm. The tool saves the certificate and verifies it on every connection.",
  "p_cert_yes": "Same, save it", "p_cert_no": "Cancel",
  "p_cert_saved": "Panel certificate saved:", "p_cert_cancel": "Connection cancelled: the certificate was not confirmed.",
  "p_cert_changed": "The panel presented a certificate different from the saved one. If the panel was replaced or its certificate renewed, delete this file and try again:",
  "p_connecting": "Connecting to panel {0}...", "p_login_ok": "Logged in to panel {0} as {1}",
  "p_login_bad": "The panel did not accept the user name or password.",
  "p_folders": "Folders in {0}:", "p_fetching": "Fetching {0}/{1}{2}", "p_attempt": " (attempt {0})",
  "p_fetched": "{0} logs ({1:.1f} MB) fetched from the panel into:", "p_bad_copy": "{0}: copy still inconsistent after {1} attempts ({2})",
  "p_err": "Panel connection error: {0}",
  "p_hint": "Check that this PC is on the panel's network, that 'HTML pages' is ticked in TIA (Runtime settings, Services) and that a web user exists on the panel (WinCC Internet Settings).",
  "d_from": "From date:", "d_to": "To date (included):", "d_all": "All dates", "d_hint": "Empty = everything",
  "d_bad": "Not a valid date. Write for example 22/12 or 22/12/2026 (day/month), and check that the last day is not before the first.",
  "d_days": ["Su", "Mo", "Tu", "We", "Th", "Fr", "Sa"],
  "d_using_from": "Only from: {0}", "d_using_to": "Only up to (included): {0}",
  "d_checking": "Checking dates: {0}/{1}", "d_skipped": "{0} files outside the dates were skipped.",
  "d_none": "The panel has no data in the chosen dates.",
  "n_no_rows": "no records in the dates", "n_late": "log has data only from {0}", "n_early": "log has data only up to {0}",
  "help_err": "Could not open the help in the browser. The file is here:\n{0}"},
}

def R(s):
    """Tk draws every text left-to-right: wrap Hebrew lines in RLE..PDF so brackets, numbers and Latin words land in
    the right place ("(מומלץ)", "ב-Excel")."""
    return "\n".join("‫" + x + "‬" if HEB.search(x) else x for x in str(s).split("\n"))

def load_settings():
    try:
        with open(SETTINGS, encoding="utf-8-sig") as f: return json.load(f)
    except (OSError, ValueError):
        return {}

def save_settings(d):
    try:
        os.makedirs(os.path.dirname(SETTINGS), exist_ok=True)
        with open(SETTINGS, "w", encoding="utf-8") as f: json.dump(d, f, ensure_ascii=False, indent=1)
    except OSError:
        pass

def removable_drives():
    """Drive letters of removable drives (SD / USB), Windows only."""
    out = []
    try:
        mask = ctypes.windll.kernel32.GetLogicalDrives()
        for i, letter in enumerate(string.ascii_uppercase):
            if mask >> i & 1 and ctypes.windll.kernel32.GetDriveTypeW(f"{letter}:\\") == 2: out.append(f"{letter}:\\")
    except (AttributeError, OSError):
        pass
    return out

def find_log_root(top, depth=3):
    """The folder under top that holds the .rdb files (their common parent), searching a few levels only."""
    hits = []
    for d, sub, fs in os.walk(top):
        if d[len(top):].count(os.sep) >= depth: sub[:] = []
        sub[:] = [x for x in sub if not x.startswith(("$", "System Volume"))]
        if any(f.lower().endswith(".rdb") for f in fs): hits.append(d)
    return os.path.commonpath(hits) if hits else None

def find_csv_dir(top):
    """A folder with __wide.csv files: top itself, top\\csv, or the newest such folder below top."""
    for d in (top, os.path.join(top, "csv")):
        if glob.glob(os.path.join(d, "*__wide.csv")): return d
    hits = [d for d, _, fs in os.walk(top) if any(f.endswith("__wide.csv") for f in fs)]
    return max(hits, key=os.path.getmtime) if hits else None

def short(t):
    try: return dt.datetime.strptime(t, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
    except (TypeError, ValueError): return t or ""

def is_inside(child, parent):
    try: return os.path.commonpath([os.path.abspath(child), os.path.abspath(parent)]) == os.path.abspath(parent)
    except ValueError: return False


class App:
    def __init__(self, root):
        self.root, self.q, self.busy = root, queue.Queue(), False
        self.outdir, self.graphs = None, None
        self.summaries, self.messages, self.results = [], [], {}
        self.status_key = ("ready", ())
        st = load_settings()
        self.lang = st.get("lang", core.DEFAULT_LANG)
        self.src = tk.StringVar(value=st.get("source", ""))
        self.dst = tk.StringVar(value=st.get("archive", os.path.join(os.path.expanduser("~"), "Documents", "RDB_Logs")))
        self.keep = tk.BooleanVar(value=st.get("keep_copy", True))
        self.raw = tk.BooleanVar(value=st.get("raw", False))
        self.mkgraphs = tk.BooleanVar(value=st.get("graphs", True))
        self.open_end = tk.BooleanVar(value=st.get("open_folder", False))
        self.names_file = st.get("names_file", "")          # "" = automatic
        self.col_mode = st.get("col_mode", "name")
        self.max_rows = int(st.get("max_rows", core.LOG_MAX_ROWS))
        self.p_ip = tk.StringVar(value=st.get("panel_ip", ""))
        self.p_user = tk.StringVar(value=st.get("panel_user", ""))
        self.p_root = tk.StringVar(value=st.get("panel_root", panel.DEFAULT_ROOT))
        self.p_pw = tk.StringVar()                        # typed for the session, never written to disk
        self.d_from, self.d_to = tk.StringVar(), tk.StringVar()      # not remembered: an old range would hide data
        root.geometry(st.get("geometry", "1060x880"))
        root.minsize(900, 700)
        root.option_add("*Font", FONT)
        style = ttk.Style()
        if "vista" in style.theme_names(): style.theme_use("vista")
        style.configure("Big.TButton", font=("Segoe UI", 12, "bold"), padding=(18, 8))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Treeview", rowheight=24)
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        style.configure("Title.TLabel", font=("Segoe UI", 15, "bold"))
        self.build()
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.bind("<F1>", self.help)
        root.after(100, self.poll)
        dropped = [a for a in sys.argv[1:] if os.path.isdir(a)]
        if dropped:                                   # a folder dragged onto the program: convert it right away
            self.src.set(os.path.normpath(dropped[0])); root.after(500, self.start)
        elif not self.src.get(): root.after(300, lambda: self.find_sd(quiet=True))

    # ---------- language ----------
    def t(self, key, *a):
        s = TXT[self.lang][key]
        return s.format(*a) if a else s

    def build(self):
        """(Re)build every widget in the current language; right-to-left layout for Hebrew."""
        for w in self.root.winfo_children(): w.destroy()
        he = self.lang == "he"
        S, E = ("right", "left") if he else ("left", "right")          # start / end side
        A = "e" if he else "w"
        T = self.t
        self.root.title(T("app"))
        main = ttk.Frame(self.root, padding=12); main.pack(fill="both", expand=True)

        head = ttk.Frame(main); head.pack(fill="x")
        ttk.Label(head, text=R(T("app")), style="Title.TLabel").pack(side=S)
        ttk.Label(head, text=R(T("sub")), foreground="#555").pack(side=S, padx=12)
        for txt, cmd in ((T("help"), self.help), (T("settings"), self.settings_dialog), (T("lang"), self.toggle_lang)):
            ttk.Button(head, text=R(txt), command=cmd).pack(side=E, padx=(0, 6) if he else (6, 0))

        box = ttk.LabelFrame(main, text=R(T("files")), padding=10, labelanchor="ne" if he else "nw")
        box.pack(fill="x", pady=(10, 6))
        self.path_row(box, 0, T("src"), self.src, self.pick_src, extra=(T("find_sd"), self.find_sd))
        self.path_row(box, 1, T("dst"), self.dst, self.pick_dst)

        dr = ttk.Frame(main, padding=(10, 0)); dr.pack(fill="x", pady=(0, 6))
        cells = []
        for key, var in (("d_from", self.d_from), ("d_to", self.d_to)):
            f = ttk.Frame(dr)
            ttk.Entry(f, textvariable=var, width=12, justify="left").pack(side=S)
            b = ttk.Button(f, text="\U0001F4C5", width=3); b.pack(side=S, padx=2)
            b.configure(command=lambda b=b, var=var: self.calendar(b, var))
            cells.append((T(key), f))
        cells.append((None, ttk.Button(dr, text=R(T("d_all")), command=lambda: (self.d_from.set(""), self.d_to.set("")))))
        cells.append((None, ttk.Label(dr, text=R(T("d_hint")), foreground="#777")))
        self.grid_row(dr, cells)

        pb = ttk.LabelFrame(main, text=R(T("panel")), padding=10, labelanchor="ne" if he else "nw")
        pb.pack(fill="x", pady=(0, 6))
        self.grid_row(pb, [(T("p_ip"), ttk.Entry(pb, textvariable=self.p_ip, width=16, justify="left")),
                              (T("p_user"), ttk.Entry(pb, textvariable=self.p_user, width=12, justify="left")),
                              (T("p_pw"), ttk.Entry(pb, textvariable=self.p_pw, width=12, show="\u2022", justify="left"))])
        self.b_ptest = ttk.Button(pb, text=R(T("p_test")), command=self.panel_test)
        self.b_pgo = ttk.Button(pb, text=R(T("p_go")), style="Accent.TButton", command=self.panel_start)
        self.grid_row(pb, [(T("p_root"), ttk.Entry(pb, textvariable=self.p_root, width=28, justify="left")),
                              (None, self.b_ptest), (None, self.b_pgo)])

        opt = ttk.Frame(main); opt.pack(fill="x", pady=4)
        for var, key in ((self.keep, "keep"), (self.mkgraphs, "mkgraphs"), (self.raw, "raw"), (self.open_end, "openend")):
            ttk.Checkbutton(opt, text=R(T(key)), variable=var).pack(side=S, padx=(0, 18) if he else (0, 18))

        act = ttk.Frame(main); act.pack(fill="x", pady=8)
        self.go = ttk.Button(act, text=R(T("convert")), style="Big.TButton", command=self.start); self.go.pack(side=S)
        self.bar = ttk.Progressbar(act, mode="determinate"); self.bar.pack(side=S, fill="x", expand=True, padx=12)
        self.status = ttk.Label(act, width=34, anchor=A); self.status.pack(side=E)
        self.set_status(self.status_key)

        tbl = ttk.LabelFrame(main, text=R(T("results")), padding=6, labelanchor="ne" if he else "nw")
        cols = ["log", "records", "first", "last", "days", "fill", "note"]
        if he: cols.reverse()                       # Tk tables are left-to-right: reverse so "לוג" ends up on the right
        widths = {"log": 170, "records": 80, "first": 135, "last": 135, "days": 50, "fill": 55, "note": 250}
        self.tree = ttk.Treeview(tbl, columns=cols, show="headings", height=7)
        for c in cols:
            self.tree.heading(c, text=R(T("cols")[c]), anchor=A)
            self.tree.column(c, width=widths[c], minwidth=40, anchor=A, stretch=c == "note")
        self.tree.tag_configure("warn", background="#fff3cd")
        self.tree.tag_configure("err", background="#f8d7da")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", self.open_selected)

        btm = ttk.Frame(main)
        self.b_graphs = ttk.Button(btm, text=R(T("graphs")), style="Accent.TButton", command=self.open_graphs)
        self.b_graphs.pack(side=S)
        self.b_xl = ttk.Button(btm, text=R(T("open_xl")), command=self.open_selected); self.b_xl.pack(side=S, padx=8)
        self.b_open = ttk.Button(btm, text=R(T("open_dir")), command=self.open_folder); self.b_open.pack(side=S)
        ttk.Button(btm, text=R(T("graphs_dir")), command=self.graphs_from_folder).pack(side=S, padx=8)
        ver = ttk.Frame(btm); ver.pack(side=E)
        ttk.Label(ver, text=R(f"{T('version')} {VERSION}"), foreground="#888").pack(anchor="w" if he else "e")
        ttk.Label(ver, text=R(T("credit")), foreground="#999", font=("Segoe UI", 8)).pack(anchor="w" if he else "e")

        lg = ttk.LabelFrame(main, text=R(T("messages")), padding=4, labelanchor="ne" if he else "nw")
        lg.pack(side="bottom", fill="x", pady=(6, 0))           # in a low window the table gives way, not the messages
        btm.pack(side="bottom", fill="x", pady=(6, 0))
        tbl.pack(fill="both", expand=True)
        self.msg = tk.Text(lg, height=3, wrap="word", relief="flat", background="#fafafa")
        sb = ttk.Scrollbar(lg, command=self.msg.yview); self.msg.configure(yscrollcommand=sb.set)
        sb.pack(side=E, fill="y"); self.msg.pack(side=S, fill="x", expand=True)
        j = "right" if he else "left"
        self.msg.tag_configure("r", justify=j)
        self.msg.tag_configure("warn", foreground="#a15c00", justify=j)
        self.msg.tag_configure("err", foreground="#b00020", justify=j)
        self.msg.tag_configure("ok", foreground="#1e6b30", justify=j, font=("Segoe UI", 10, "bold"))
        self.msg.configure(state="disabled")

        # replay results and messages in the new language
        self.results.clear()
        for r in self.summaries: self.add_row(r, log=False)
        for key, args, tag in self.messages: self._show(key, args, tag)
        self.refresh_buttons()
        if self.busy: self.go.configure(state="disabled")

    def set_status(self, key, *args):
        self.status_key = (key[0], key[1]) if isinstance(key, tuple) else (key, args)
        self.status.configure(text=R(self.t(self.status_key[0], *self.status_key[1])))

    def toggle_lang(self):
        self.lang = "en" if self.lang == "he" else "he"
        save_settings(self.settings())
        self.build()

    # ---------- helpers ----------
    def grid_row(self, parent, items):
        """One more row in parent. items = [(label or None, widget)] in reading order; laid out right-to-left for
        Hebrew. Every row has its own frame, so the rows do not widen each other's columns."""
        row = ttk.Frame(parent); row.pack(anchor="e" if self.lang == "he" else "w")
        for _, w in items: w.lift(row)
        cells = []
        for label, w in items:
            if label: cells.append(ttk.Label(parent, text=R(label)))
            cells.append(w)
        if self.lang == "he": cells.reverse()
        for c, w in enumerate(cells): w.grid(in_=row, row=0, column=c, sticky="w", padx=4, pady=3)

    def calendar(self, button, var):
        """Month popup under the button; a click on a day writes it into var."""
        he = self.lang == "he"
        try: day = core.parse_day(var.get())
        except ValueError: day = None
        today = dt.date.today()
        shown = [(day or today).replace(day=1)]
        w = tk.Toplevel(self.root); w.title(""); w.transient(self.root); w.resizable(False, False)
        w.geometry(f"+{button.winfo_rootx() - 120}+{button.winfo_rooty() + button.winfo_height() + 2}")
        f = ttk.Frame(w, padding=8); f.pack()
        def pick(d): var.set(f"{d:%d/%m/%Y}"); w.destroy()
        def move(n):
            m = shown[0].year * 12 + shown[0].month - 1 + n
            shown[0] = dt.date(m // 12, m % 12 + 1, 1); draw()
        def draw():
            for x in f.winfo_children(): x.destroy()
            col = (lambda i: 6 - i) if he else (lambda i: i)          # Hebrew: Sunday on the right
            ttk.Button(f, text="\u25b6" if he else "\u25c0", width=3, command=lambda: move(-1)).grid(row=0, column=col(0))
            ttk.Button(f, text="\u25c0" if he else "\u25b6", width=3, command=lambda: move(1)).grid(row=0, column=col(6))
            ttk.Label(f, text=f"{shown[0]:%m/%Y}", font=("Segoe UI", 11, "bold")).grid(row=0, column=1, columnspan=5, pady=4)
            for i, name in enumerate(self.t("d_days")): ttk.Label(f, text=name, foreground="#777").grid(row=1, column=col(i))
            for r, week in enumerate(calendar.Calendar(6).monthdatescalendar(shown[0].year, shown[0].month), 2):
                for i, d in enumerate(week):
                    if d.month != shown[0].month: continue
                    tk.Button(f, text=str(d.day), width=3, relief="solid" if d == today else "flat",
                              background="#cfe2ff" if d == day else "#ffffff", state="disabled" if d > today else "normal",
                              command=lambda d=d: pick(d)).grid(row=r, column=col(i), padx=1, pady=1)
        draw(); w.bind("<Escape>", lambda e: w.destroy()); w.grab_set(); w.focus_set()

    def period(self):
        """The chosen dates -> (ok, period or None); shows a message when they are not valid."""
        try: p = core.make_period(self.d_from.get(), self.d_to.get())
        except ValueError:
            messagebox.showwarning(self.t("app"), R(self.t("d_bad")), parent=self.root); return False, None
        for var, d in zip((self.d_from, self.d_to), p or ()):
            if d: var.set(f"{d:%d/%m/%Y}")                            # show the year that was understood
        return True, p

    def say_period(self, period):
        for key, d in zip(("d_using_from", "d_using_to"), period or ()):
            if d: self.say(key, f"{d:%d/%m/%Y}", tag="ok")

    def path_row(self, parent, r, label, var, cmd, extra=None):
        he = self.lang == "he"
        lc, ec, bc = (2, 1, 0) if he else (0, 1, 2)
        ttk.Label(parent, text=R(label)).grid(row=r, column=lc, sticky="e" if he else "w", padx=8, pady=3)
        ttk.Entry(parent, textvariable=var, justify="left").grid(row=r, column=ec, sticky="ew", pady=3)
        f = ttk.Frame(parent); f.grid(row=r, column=bc, sticky="w" if he else "e", padx=(0, 8) if he else (8, 0))
        ttk.Button(f, text=R(self.t("pick")), command=cmd).pack(side="left")
        if extra: ttk.Button(f, text=R(extra[0]), command=extra[1]).pack(side="left", padx=(6, 0))
        parent.columnconfigure(ec, weight=1)

    def say(self, key, *args, tag="r"):
        """key = TXT key (formatted with args) or None for a literal (paths): kept so a language switch can replay it."""
        self.messages.append((key, args, tag)); self._show(key, args, tag)

    def _show(self, key, args, tag):
        text = self.t(key, *args) if key else args[0]
        self.msg.configure(state="normal")
        self.msg.insert("end", R(text) + "\n", tag)
        self.msg.see("end")
        self.msg.configure(state="disabled")

    def help(self, _event=None):
        """The illustrated help (help.html, built by make_help.py) in the browser, in the current language. It is copied
        out first: a packed .exe deletes its own files when it closes."""
        out = os.path.join(os.path.dirname(SETTINGS), "help.html")
        try:
            with open(viewer.res("help.html"), encoding="utf-8") as f: page = f.read()
            os.makedirs(os.path.dirname(out), exist_ok=True)
            with open(out, "w", encoding="utf-8") as f: f.write(re.sub('data-show=".."', f'data-show="{self.lang}"', page, count=1))
            os.startfile(out)
        except OSError:
            messagebox.showwarning(self.t("app"), R(self.t("help_err", out)), parent=self.root)

    def settings_dialog(self):
        he = self.lang == "he"; A = "e" if he else "w"; S = "right" if he else "left"
        w = tk.Toplevel(self.root); w.title(R(self.t("set_title"))); w.transient(self.root); w.grab_set()
        w.geometry(f"+{self.root.winfo_rootx() + 80}+{self.root.winfo_rooty() + 80}")
        f = ttk.Frame(w, padding=14); f.pack(fill="both", expand=True)
        names = tk.StringVar(value=self.names_file)
        mode = tk.StringVar(value=self.col_mode)
        maxr = tk.StringVar(value=str(self.max_rows))
        ttk.Label(f, text=R(self.t("set_names"))).pack(anchor=A)
        row = ttk.Frame(f); row.pack(fill="x", pady=(2, 0))
        ttk.Entry(row, textvariable=names, width=60).pack(side=S, fill="x", expand=True)
        def pick():
            p = filedialog.askopenfilename(parent=w, filetypes=[("names", "*.tsv *.txt *.csv"), ("*", "*.*")])
            if p: names.set(os.path.normpath(p))
        ttk.Button(row, text=R(self.t("pick")), command=pick).pack(side=S, padx=6)
        ttk.Button(row, text=R(self.t("set_clear")), command=lambda: names.set("")).pack(side=S)
        auto = core.default_names_file()
        ttk.Label(f, text=R(self.t("set_names_auto")), foreground="#777").pack(anchor=A, pady=(2, 0))
        if auto: ttk.Label(f, text=R(self.t("set_names_found", os.path.basename(auto))), foreground="#1e6b30").pack(anchor=A)
        ttk.Frame(f, height=8).pack()
        ttk.Label(f, text=R(self.t("set_titles"))).pack(anchor=A)
        for val, key in (("name", "set_t_name"), ("tag", "set_t_tag")):
            ttk.Radiobutton(f, text=R(self.t(key)), value=val, variable=mode).pack(anchor=A)
        ttk.Label(f, text=R(self.t("set_max"))).pack(anchor=A, pady=(10, 0))
        ttk.Entry(f, textvariable=maxr, width=12, justify="left").pack(anchor=A)
        ttk.Label(f, text=R(self.t("set_note")), foreground="#777").pack(anchor=A, pady=(10, 0))
        bb = ttk.Frame(f); bb.pack(fill="x", pady=(14, 0))
        def ok():
            self.names_file, self.col_mode = names.get().strip().strip('"'), mode.get()
            try: self.max_rows = max(0, int(maxr.get()))
            except ValueError: pass
            save_settings(self.settings()); w.destroy()
        ttk.Button(bb, text=R(self.t("set_ok")), command=ok).pack(side=S)
        ttk.Button(bb, text=R(self.t("set_cancel")), command=w.destroy).pack(side=S, padx=8)

    def pick_src(self):
        d = filedialog.askdirectory(initialdir=self.src.get() or None)
        if d: self.src.set(os.path.normpath(d))

    def pick_dst(self):
        d = filedialog.askdirectory(initialdir=self.dst.get() or None)
        if d: self.dst.set(os.path.normpath(d))

    def find_sd(self, quiet=False):
        for drv in removable_drives():
            root = find_log_root(drv)
            if root:
                self.src.set(os.path.normpath(root))
                self.say("found_sd", drv[0]); self.say(None, root); return
        if not quiet: messagebox.showinfo(self.t("app"), R(self.t("no_sd")), parent=self.root)

    def settings(self):
        return {"lang": self.lang, "source": self.src.get(), "archive": self.dst.get(), "keep_copy": self.keep.get(),
                "raw": self.raw.get(), "graphs": self.mkgraphs.get(), "open_folder": self.open_end.get(),
                "names_file": self.names_file, "col_mode": self.col_mode, "max_rows": self.max_rows,
                "panel_ip": self.p_ip.get().strip(), "panel_user": self.p_user.get().strip(),
                "panel_root": self.p_root.get().strip(), "geometry": self.root.geometry()}

    def close(self):
        if self.busy and not messagebox.askyesno(self.t("app"), R(self.t("busy_close")), parent=self.root): return
        save_settings(self.settings()); self.root.destroy()

    def refresh_buttons(self):
        ok = bool(self.outdir and os.path.isdir(self.outdir)) and not self.busy
        self.b_open.configure(state="normal" if ok else "disabled")
        self.b_xl.configure(state="normal" if ok and self.results else "disabled")
        self.b_graphs.configure(state="normal" if ok else "disabled")
        for b in (getattr(self, "b_ptest", None), getattr(self, "b_pgo", None)):
            if b: b.configure(state="disabled" if self.busy else "normal")

    # ---------- run ----------
    def start(self):
        if self.busy: return
        src, dst = self.src.get().strip().strip('"'), self.dst.get().strip().strip('"')
        if not os.path.isdir(src):
            messagebox.showwarning(self.t("app"), R(self.t("no_src")), parent=self.root); return
        files = core.find_rdb(src)
        if not files:
            messagebox.showwarning(self.t("app"), R(self.t("no_rdb")), parent=self.root); return
        if not dst:
            messagebox.showwarning(self.t("app"), R(self.t("no_dst")), parent=self.root); return
        ok, period = self.period()
        if not ok: return
        save_settings(self.settings())
        self.tree.delete(*self.tree.get_children()); self.results.clear(); self.summaries = []; self.graphs = None
        self.busy = True; self.go.configure(state="disabled"); self.refresh_buttons()
        copy = self.keep.get() and not is_inside(src, dst)
        self.bar.configure(maximum=len(files) * (1 if copy else 0) + len(core.group_logs(files)) + (1 if self.mkgraphs.get() else 0), value=0)
        self.say("start", len(files)); self.say(None, src); self.say_period(period)
        args = (src, dst, files, copy, self.raw.get(), self.mkgraphs.get(), self.lang, self.names_file, self.col_mode, self.max_rows)
        threading.Thread(target=self.work, args=args, kwargs={"period": period}, daemon=True).start()

    def work(self, src, dst, files, copy, raw, graphs, lang, names_file, col_mode, max_rows, outdir=None, period=None,
             segmented=()):
        """segmented = log folders that are segmented on the panel (panel download)."""
        put = self.q.put
        tail = "_" + core.period_name(period) if period else ""
        try:
            if outdir:
                pass                                                   # the caller decided (panel download)
            elif is_inside(src, dst):
                outdir = os.path.join(os.path.dirname(src) if os.path.basename(src).lower() == "rdb" else src, "csv" + tail)
                put(("say", "inside", ()))
            else:
                base = os.path.join(dst, dt.datetime.now().strftime("%Y-%m-%d_%H%M") + tail)
                outdir = os.path.join(base, "csv")
                if copy:
                    for i, f in enumerate(files, 1):
                        put(("status", "copying", (i, len(files), os.path.basename(f))))
                        tdir = os.path.normpath(os.path.join(base, "rdb", os.path.relpath(os.path.dirname(f), src)))
                        os.makedirs(tdir, exist_ok=True)
                        for ext in ("", "-wal", "-shm"):
                            if os.path.exists(f + ext): shutil.copy2(f + ext, os.path.join(tdir, os.path.basename(f) + ext))
                        put(("step",))
                    put(("say", "copied", ())); put(("say", None, (os.path.join(base, "rdb"),)))
                    files = core.find_rdb(os.path.join(base, "rdb"))     # convert the archived copy
            nf = names_file or core.default_names_file()
            names = core.load_names(nf) if nf else {}
            if names: put(("say", "names_used", (os.path.basename(nf), len(names))))
            else: put(("say", "no_names", (), "warn"))
            put(("outdir", outdir))
            groups = core.group_logs(files)                       # segments of one log -> one CSV
            for i, g in enumerate(groups, 1):
                put(("status", "converting", (i, len(groups), core.log_label(g[0]))))
                try:
                    r = core.convert(g, outdir, names, raw, lang, max_rows, col_mode, period,
                                     segmented=core.log_label(g[0]) in segmented)
                except Exception as e:
                    r = {"base": core.log_label(g[0]), "label": core.log_label(g[0]), "kind": "error",
                         "error": f"{type(e).__name__}: {e}"}
                put(("row", r, outdir)); put(("step",))
            if graphs:
                put(("status", "building", ()))
                put(("graphs", viewer.build(outdir, lang))); put(("step",))
            put(("done", outdir))
        except Exception as e:
            put(("say", "error", (f"{type(e).__name__}: {e}",), "err"))
            put(("say", None, (traceback.format_exc(limit=2),), "err"))
            put(("done", None))

    def poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "say": self.say(m[1], *m[2], tag=m[3] if len(m) > 3 else "r")
                elif m[0] == "status": self.set_status(m[1], *m[2])
                elif m[0] == "step": self.bar.step(1)
                elif m[0] == "outdir": self.outdir = m[1]
                elif m[0] == "row": self.summaries.append(m[1]); self.add_row(m[1])
                elif m[0] == "graphs": self.graphs = m[1]
                elif m[0] == "graphs_ready": self.graphs_ready(m[1])
                elif m[0] == "cert": self.ask_cert(*m[1:])
                elif m[0] == "bar": self.bar.configure(maximum=100, value=m[1])
                elif m[0] == "barmax": self.bar.configure(maximum=m[1], value=0)
                elif m[0] == "idle":
                    self.busy = False; self.go.configure(state="normal"); self.refresh_buttons(); self.set_status(m[1])
                elif m[0] == "done": self.finish(m[1])
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def add_row(self, r, log=True):
        T = self.t
        kind = r.get("kind")
        name = T("alarm_log") if kind == "alarm" else r.get("label") or r.get("base", "?")
        notes, tag = [], ""
        if kind == "error": notes.append(T("n_err", r["error"])); tag = "err"
        elif kind == "not_sqlite": notes.append(T("n_notsql")); tag = "err"
        elif kind == "unknown": notes.append(T("n_unknown")); tag = "err"
        else:
            if not r.get("wal"): notes.append(T("n_wal")); tag = "warn"
            if not r.get("records"): notes.append(T("n_no_rows")); tag = tag or "warn"
            if r.get("starts_late"): notes.append(T("n_late", short(r["log_first"]))); tag = tag or "warn"
            if r.get("ends_early") and kind == "data": notes.append(T("n_early", short(r["log_last"]))); tag = tag or "warn"
            if (r.get("fill") or 0) >= 0.9: notes.append(T("n_full")); tag = tag or "warn"
            if r.get("stops"): notes.append(T("n_stops", r["stops"]))
            if (r.get("segments") or 1) > 1: notes.append(T("n_segments", r["segments"]))
            if r.get("unnamed"): notes.append(T("n_unnamed", len(r["unnamed"])))
        vals = {"log": name, "records": f"{r.get('records', 0):,}", "first": short(r.get("first")), "last": short(r.get("last")),
                "days": f"{r['days']:.1f}" if r.get("days") else "", "fill": f"{r['fill']:.0%}" if r.get("fill") else "",
                "note": " · ".join(notes)}
        iid = self.tree.insert("", "end", values=[R(vals[c]) for c in self.tree["columns"]], tags=(tag,) if tag else ())
        if r.get("csv") and self.outdir: self.results[iid] = os.path.join(self.outdir, r["csv"])
        if log:
            if kind in ("data", "alarm"): self.say("records", name, f"{r.get('records', 0):,}")
            else: self.say(None, f"{name}: {notes[0] if notes else kind}", tag="err")

    def finish(self, outdir):
        self.busy = False; self.go.configure(state="normal")
        self.bar.configure(value=self.bar["maximum"])          # step() wraps to 0 at the maximum
        if not outdir:
            self.set_status("failed"); self.refresh_buttons(); return
        self.set_status("finished")
        self.refresh_buttons()
        self.say("done", tag="ok"); self.say(None, outdir, tag="ok")
        self.next_copy_hint()
        if self.open_end.get(): self.open_folder()

    def next_copy_hint(self):
        """Full circular logs keep about 'days' of history: copy again before the shortest one runs out."""
        due = []
        for r in self.summaries:
            days, end = r.get("log_days") or r.get("days"), r.get("log_last") or r.get("last")
            if r.get("kind") == "data" and (r.get("fill") or 0) >= 0.9 and days and end:
                last = dt.datetime.strptime(end, "%Y-%m-%d %H:%M:%S")
                due.append((last + dt.timedelta(days=days - 1), r.get("label") or r["base"]))
        if due:
            d, who = min(due)
            self.say("next_copy", f"{d:%d.%m.%Y}", who, tag="warn")

    # ---------- panel (web server) ----------
    def panel_args(self):
        ip, user, pw = self.p_ip.get().strip(), self.p_user.get().strip(), self.p_pw.get()
        if not (ip and user and pw):
            messagebox.showwarning(self.t("app"), R(self.t("p_need")), parent=self.root); return None
        save_settings(self.settings())
        return ip, user, pw, (self.p_root.get().strip() or panel.DEFAULT_ROOT)

    def panel_test(self):
        a = self.panel_args()
        if not a or self.busy: return
        self.busy = True; self.go.configure(state="disabled"); self.refresh_buttons()
        threading.Thread(target=self.panel_work, args=a + (None, None), daemon=True).start()

    def panel_start(self):
        a = self.panel_args()
        if not a or self.busy: return
        dst = self.dst.get().strip().strip('"')
        if not dst:
            messagebox.showwarning(self.t("app"), R(self.t("no_dst")), parent=self.root); return
        ok, period = self.period()
        if not ok: return
        self.say_period(period)
        self.tree.delete(*self.tree.get_children()); self.results.clear(); self.summaries = []; self.graphs = None
        self.busy = True; self.go.configure(state="disabled"); self.refresh_buttons()
        base = os.path.join(dst, dt.datetime.now().strftime("%Y-%m-%d_%H%M") + ("_" + core.period_name(period) if period else ""))
        opts = (period, dst, self.raw.get(), self.mkgraphs.get(), self.lang, self.names_file, self.col_mode, self.max_rows)
        threading.Thread(target=self.panel_work, args=a + (base, opts), daemon=True).start()

    def panel_work(self, ip, user, pw, root, base, opts):
        """Thread: confirm the panel's certificate (first time), log in, then list (base=None) or fetch + convert."""
        put = self.q.put
        try:
            cert = panel.cert_file(ip)
            if not os.path.exists(cert):
                pem = panel.fetch_certificate(ip)
                ev, box = threading.Event(), {}
                put(("cert", ip, panel.fingerprint(pem), ev, box)); ev.wait()
                if not box.get("ok"):
                    put(("say", "p_cert_cancel", (), "warn")); put(("idle", "ready")); return
                panel.save_certificate(ip, pem); put(("say", "p_cert_saved", ())); put(("say", None, (cert,)))
            put(("status", "p_connecting", (ip,)))
            p = panel.Panel(ip, user, pw, cert, log=lambda m: put(("say", None, (m,))))
            p.login(); put(("say", "p_login_ok", (ip, user)))
            if base is None:                                           # test only: show the log folders
                put(("say", "p_folders", (root,)))
                for e in p.listdir(root):
                    put(("say", None, (f"   {e.name}" + ("/" if e.is_dir else "   " + e.size) + "   " + e.mtime,)))
                put(("idle", "finished")); return
            rdb_dir = os.path.join(base, "rdb")
            period = opts[0]
            def status(folder, fn, attempt):
                if attempt == 0: put(("status", "d_checking", (folder, fn))); return
                put(("status", "p_fetching", (folder, fn, self.t("p_attempt", attempt) if attempt > 1 else "")))
            def progress(done, total):
                put(("bar", done * 100 / total if total else 0))
            rows = p.fetch_logs(root, rdb_dir, status=status, progress=progress, period=period)
            if p.skipped: put(("say", "d_skipped", (len(p.skipped),)))
            if not rows: put(("say", "d_none", (), "warn")); put(("done", None)); return
            for r in rows:
                if not r[3]: put(("say", "p_bad_copy", (f"{r[0]}/{r[1]}", panel.RETRIES, r[4]), "err"))
            put(("say", "p_fetched", (len(rows), sum(r[2] for r in rows) / 1e6))); put(("say", None, (rdb_dir,)))
        except panel.LoginFailed:
            put(("say", "p_login_bad", (), "err")); put(("done", None)); return
        except panel.CertificateMismatch:
            put(("say", "p_cert_changed", (), "err")); put(("say", None, (panel.cert_file(ip),), "err")); put(("done", None)); return
        except panel.PanelError as e:
            put(("say", "p_err", (str(e),), "err")); put(("say", "p_hint", (), "warn")); put(("done", None)); return
        except Exception as e:
            put(("say", "error", (f"{type(e).__name__}: {e}",), "err")); put(("done", None)); return
        period, dst, raw, graphs, lang, names_file, col_mode, max_rows = opts
        files = core.find_rdb(rdb_dir)
        put(("barmax", len(core.group_logs(files)) + (1 if graphs else 0)))
        self.work(rdb_dir, dst, files, False, raw, graphs, lang, names_file, col_mode, max_rows,
                  outdir=os.path.join(base, "csv"), period=period, segmented=p.segmented)

    def ask_cert(self, ip, fp, ev, box):
        """First connection to a panel: the user compares the fingerprint with the browser's and confirms."""
        he = self.lang == "he"
        w = tk.Toplevel(self.root); w.title(R(self.t("p_cert_title"))); w.transient(self.root); w.grab_set()
        w.geometry(f"+{self.root.winfo_rootx() + 120}+{self.root.winfo_rooty() + 160}")
        f = ttk.Frame(w, padding=16); f.pack(fill="both", expand=True)
        shown = fp[:47] + "\n" + fp[48:]
        for line in self.t("p_cert_text", ip, shown).split("\n"):
            mono = line.count(":") >= 15
            ttk.Label(f, text=R(line), font=("Consolas", 11) if mono else FONT, wraplength=700,
                      justify="right" if he else "left").pack(anchor="e" if he else "w", pady=(0, 2))
        def answer(ok):
            box["ok"] = ok; ev.set(); w.destroy()
        bb = ttk.Frame(f); bb.pack(fill="x", pady=(14, 0))
        ttk.Button(bb, text=R(self.t("p_cert_yes")), command=lambda: answer(True)).pack(side="right" if he else "left")
        ttk.Button(bb, text=R(self.t("p_cert_no")), command=lambda: answer(False)).pack(side="right" if he else "left", padx=8)
        w.protocol("WM_DELETE_WINDOW", lambda: answer(False))

    # ---------- open ----------
    def open_selected(self, _event=None):
        sel = self.tree.selection() or self.tree.get_children()[:1]
        for iid in sel:
            p = self.results.get(iid)
            if p and os.path.exists(p): os.startfile(p); return
        self.open_folder()

    def open_folder(self):
        if self.outdir and os.path.isdir(self.outdir): os.startfile(self.outdir)

    def open_graphs(self):
        if self.graphs and os.path.exists(self.graphs): os.startfile(self.graphs); return
        if self.outdir: self.build_graphs(self.outdir)

    def graphs_from_folder(self):
        d = filedialog.askdirectory(title=self.t("pick_csv"), initialdir=self.outdir or self.dst.get() or None)
        if not d: return
        c = find_csv_dir(os.path.normpath(d))
        if not c:
            messagebox.showwarning(self.t("app"), R(self.t("graphs_none")), parent=self.root); return
        self.build_graphs(c)

    def build_graphs(self, csv_dir):
        self.set_status("building")
        lang = self.lang
        def job():
            try: self.q.put(("graphs_ready", viewer.build(csv_dir, lang)))
            except Exception as e: self.q.put(("say", "error", (f"{type(e).__name__}: {e}",), "err"))
        threading.Thread(target=job, daemon=True).start()

    def graphs_ready(self, path):
        self.set_status("finished")
        if not path:
            self.say("graphs_none", tag="warn"); return
        self.graphs = path
        self.say("graphs_ok"); self.say(None, path)
        os.startfile(path)


def main():
    try: ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError): pass
    root = tk.Tk()
    ico = os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), "rdb2csv.ico")
    if os.path.exists(ico):
        try: root.iconbitmap(default=ico)                 # default= : the settings / help windows get it too
        except tk.TclError: pass
    App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
