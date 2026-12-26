"""make_help - builds help.html, the illustrated help of the tool (Hebrew + English in one offline page).

Usage:  python make_help.py
Run it after a change in the program window or in the trend page, then build_exe.bat (help.html is packed into the .exe).
It makes a small set of demo logs with general names (Motor 1, Temperature 1 ...), opens the real program window on them,
takes the pictures, numbers the parts and puts everything into help_template.html ({{img:name}} -> embedded picture).
No real plant data is used. Needs Windows, Pillow (pip install pillow) and Microsoft Edge (pictures of the trend page).
While it runs (about 20 s) the program window is on top of the screen: do not cover it.
"""
import base64, ctypes, datetime as dt, glob, importlib.machinery, importlib.util, io, json, math, os, random, re, shutil
import sqlite3, subprocess, sys, tempfile, time

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = tempfile.mkdtemp(prefix="rdb_help_")
os.environ["APPDATA"] = os.path.join(WORK, "appdata")              # never touch the user's own settings
sys.path.insert(0, HERE)
import tkinter as tk
from PIL import Image, ImageDraw, ImageFont, ImageGrab
import rdb2csv as core
import viewer

SHOWN_ARCHIVE = r"C:\RDB_Logs"
RED = (214, 40, 40)

# tag: (Hebrew, English)
TAGS = {
    "Log_Process": {"Temperature_1": ("טמפרטורה 1 (°C)", "Temperature 1 (°C)"), "Temperature_2": ("טמפרטורה 2 (°C)", "Temperature 2 (°C)"),
                    "Pressure_1": ("לחץ 1 (bar)", "Pressure 1 (bar)"), "Flow_1": ("ספיקה 1 (m³/h)", "Flow 1 (m³/h)"),
                    "Level_1": ("מפלס 1 (%)", "Level 1 (%)")},
    "Log_Motors": {"Motor_1_Run": ("מנוע 1 - פועל", "Motor 1 - running"), "Motor_1_Speed": ("מנוע 1 - מהירות (%)", "Motor 1 - speed (%)"),
                   "Motor_2_Run": ("מנוע 2 - פועל", "Motor 2 - running"), "Motor_2_Speed": ("מנוע 2 - מהירות (%)", "Motor 2 - speed (%)")},
    "Log_Energy": {"Power_1": ("הספק 1 (kW)", "Power 1 (kW)"), "Power_2": ("הספק 2 (kW)", "Power 2 (kW)")},
}
ALARMS = [(101, "מנוע 1 - תקלה", "Motor 1 - fault"), (102, "טמפרטורה 1 גבוהה", "Temperature 1 high"),
          (103, "לחץ 1 נמוך", "Pressure 1 low"), (104, "מפלס 1 נמוך", "Level 1 low")]
FIRST, LAST = dt.datetime(2026, 5, 1), dt.datetime(2026, 5, 9, 10, 0)

def value(tag, t):
    h = t.hour + t.minute / 60
    wave = math.sin((h - 9) / 24 * 2 * math.pi)
    run1, run2 = 6 <= h < 20, 8 <= h < 16
    r = random.uniform(-1, 1)
    return {"Temperature_1": 42 + 9 * wave + .4 * r, "Temperature_2": 31 + 5 * wave + .3 * r, "Pressure_1": 3.1 + .5 * wave + .03 * r,
            "Flow_1": (80 + 22 * wave + r) if run1 else 0, "Level_1": 62 - 18 * wave + .2 * r, "Motor_1_Run": int(run1),
            "Motor_1_Speed": (70 + 18 * wave + .8 * r) if run1 else 0, "Motor_2_Run": int(run2),
            "Motor_2_Speed": (55 + 20 * wave + .8 * r) if run2 else 0, "Power_1": (28 + 9 * wave + .5 * r) if run1 else 1.2,
            "Power_2": (17 + 6 * wave + .5 * r) if run2 else .8}[tag]

def demo_logs(root, lang):
    random.seed(1)
    i = 0 if lang == "he" else 1
    for log, tags in TAGS.items():
        os.makedirs(os.path.join(root, log))
        t, rows = FIRST, []
        while t < LAST:
            rows += [(tag, None, float(value(tag, t)), 1, core.to_ole(t + dt.timedelta(milliseconds=5 * k))) for k, tag in enumerate(tags)]
            t += dt.timedelta(minutes=1)
        half = len(rows) // 2 if log == "Log_Process" else len(rows)      # one log in two segments
        for n, part in enumerate((rows[:half], rows[half:])):
            if not part: continue
            con = sqlite3.connect(os.path.join(root, log, f"{log}{n}.rdb"))
            con.execute("CREATE TABLE logdata(VarName TEXT,TimeString TEXT,VarValue DOUBLE,Validity INT,Time_ms DOUBLE)")
            con.executemany("INSERT INTO logdata VALUES(?,?,?,?,?)", part); con.commit(); con.close()
    os.makedirs(os.path.join(root, "Alarm_log_1"))
    con = sqlite3.connect(os.path.join(root, "Alarm_log_1", "Alarm_log_10.rdb"))
    con.execute("CREATE TABLE logdata(Time_ms DOUBLE,MsgProc INT,StateAfter INT,MsgClass INT,MsgNumber INT,Var1,Var2,Var3,Var4,"
                "Var5,Var6,Var7,Var8,TimeString TEXT,MsgText TEXT,PLC TEXT)")
    t = FIRST + dt.timedelta(hours=3)
    while t < LAST:
        no, he, en = random.choice(ALARMS)
        for state, at in ((1, t), (0, t + dt.timedelta(minutes=random.randint(2, 40)))):
            con.execute("INSERT INTO logdata VALUES(?,2,?,1,?,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,?,'PLC_1')",
                        (core.to_ole(at), state, no, en if i else he[::-1]))      # Hebrew: visual order, as the panel stores it
        t += dt.timedelta(hours=random.uniform(3, 9))
    con.commit(); con.close()
    for f in glob.glob(root + "/**/*.rdb", recursive=True): open(f + "-wal", "wb").close()
    names = os.path.join(root, "names.tsv")
    with open(names, "w", encoding="utf-8") as f:
        f.write("tag\tname\n")
        for tags in TAGS.values():
            for tag, n in tags.items(): f.write(f"{tag}\t{n[i]}\n")
    return names

# ---------- numbered marks ----------
def mark(img, marks, r=13):
    """marks = [(number, x, y)] - a red numbered disc centred on each point."""
    big = img.convert("RGB").resize((img.width * 2, img.height * 2), Image.LANCZOS)      # smooth discs
    d, font = ImageDraw.Draw(big), ImageFont.truetype("segoeuib.ttf", 34)
    for n, x, y in marks:
        x, y = min(max(x, r + 1), img.width - r - 1) * 2, min(max(y, r + 1), img.height - r - 1) * 2
        d.ellipse((x - 2 * r, y - 2 * r, x + 2 * r, y + 2 * r), fill=RED, outline="white", width=3)
        d.text((x, y - 1), str(n), fill="white", font=font, anchor="mm")
    return big.resize(img.size, Image.LANCZOS)

def png(img):
    b = io.BytesIO(); img.convert("RGB").quantize(128, dither=Image.Dither.NONE).save(b, "PNG", optimize=True)
    return b.getvalue()

# ---------- the program window ----------
def window_pictures(g, lang, out):
    src = os.path.join(WORK, "src_" + lang); os.makedirs(src)
    arch = os.path.join(WORK, "arch_" + lang)
    names = demo_logs(src, lang)
    os.makedirs(os.path.dirname(g.SETTINGS), exist_ok=True)
    with open(g.SETTINGS, "w", encoding="utf-8") as f:
        json.dump({"lang": lang, "geometry": "1060x880+60+10", "archive": arch, "source": src, "names_file": names}, f)
    root = tk.Tk(); root.attributes("-topmost", True); app = g.App(root)
    show = app._show
    def shown(key, args, tag):                                      # the messages show a tidy path instead of the temp one
        if args and isinstance(args[0], str):
            args = (re.sub(r"\d{4}-\d\d-\d\d_\d{4}", "2026-05-09_1000", args[0].replace(arch, SHOWN_ARCHIVE)
                           .replace(src, r"E:\Logs")).replace("/", "\\") if ("\\" in args[0] or "/" in args[0]) else args[0], *args[1:])
        show(key, args, tag)
    app._show = shown
    def spin(s=.5, until=None):
        end = time.time() + s
        while time.time() < end and not (until and until()): root.update(); time.sleep(.02)
    def grab(w=root):
        spin(); x, y = w.winfo_rootx(), w.winfo_rooty()
        return ImageGrab.grab((x, y, x + w.winfo_width(), y + w.winfo_height()))
    def every(w):
        yield w
        for c in w.winfo_children(): yield from every(c)
    def find(key):
        want = g.R(app.t(key))
        for w in every(root):
            try:
                if str(w.cget("text")) == want: return w
            except tk.TclError: pass
        raise KeyError(key)
    def pop():
        return [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)][-1]
    side = 1 if lang == "he" else 0                                 # the side where a text starts
    def at(w, dx=0, dy=0, mid=True):
        x = w.winfo_rootx() - root.winfo_rootx() + (w.winfo_width() if side else 0) + (dx if side else -dx)
        y = w.winfo_rooty() - root.winfo_rooty() + (w.winfo_height() / 2 if mid else 0) + dy
        return x, y
    app.d_from.set("5/5/2026"); app.d_to.set("8/5/2026")
    app.start(); spin(60, lambda: not app.busy)
    app.src.set(r"E:\Logs"); app.dst.set(SHOWN_ARCHIVE)
    app.p_ip.set("192.168.0.10"); app.p_user.set("operator"); app.p_pw.set("12345678"); root.focus_set()
    img = grab()
    pts = [(1, *at(find("src"), 16)), (2, *at(find("dst"), 16)), (3, *at(find("d_from"), 12)), (4, *at(find("p_ip"), 16)),
           (5, *at(app.b_pgo, 2, -14)), (6, *at(find("keep"), 16)), (7, *at(app.go, -14, 0)), (8, *at(app.tree, 14, 60, False)),
           (9, *at(app.b_graphs, 2, -14)), (10, *at(app.msg, 14, 14, False)), (11, *at(find("lang"), 2, -12))]
    out["main"], out["plain_window"] = mark(img, pts), img
    def crop(a, b, pad=8):
        top = a.winfo_rooty() - root.winfo_rooty() - pad; bot = b.winfo_rooty() + b.winfo_height() - root.winfo_rooty() + pad
        return img.crop((0, max(0, top), img.width, bot))
    panel_box = app.b_pgo.master
    out["panel"] = mark(img, [(1, *at(find("p_ip"), 16)), (2, *at(app.b_ptest, 2, -14)), (3, *at(app.b_pgo, 2, -14))]).crop(
        (0, panel_box.winfo_rooty() - root.winfo_rooty() - 6, img.width, panel_box.winfo_rooty() + panel_box.winfo_height() - root.winfo_rooty() + 8))
    out["results"] = crop(app.tree.master, app.tree.master, 4)
    # calendar
    app.d_from.set("05/05/2026"); app.calendar(app.b_ptest, app.d_from); w = pop(); w.attributes("-topmost", True)
    out["calendar"] = grab(w); w.destroy()
    # certificate
    fp = ":".join(f"{(37 * k * k + 11 * k + 90) % 256:02X}" for k in range(32))
    app.ask_cert("192.168.0.10", fp, type("E", (), {"set": lambda s: None})(), {}); w = pop(); w.attributes("-topmost", True)
    out["cert"] = grab(w); w.destroy()
    # settings
    g.core.default_names_file = lambda: r"C:\RDB_Log_Tool\tag_names.tsv"
    app.names_file = ""; app.settings_dialog(); w = pop(); w.attributes("-topmost", True)
    out["settings"] = grab(w); w.destroy()
    page = app.graphs
    root.destroy()
    return page

# ---------- the trend page ----------
def edge():
    for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles")):
        p = os.path.join(base or "", r"Microsoft\Edge\Application\msedge.exe")
        if os.path.exists(p): return p
    raise SystemExit("Microsoft Edge not found")

def trend_picture(page, lang, alarms, spots=True):
    with open(page, encoding="utf-8") as f: html = f.read()
    title = {"he": "דוגמה", "en": "Example"}[lang]
    html = re.sub(r'const DATA = \{"title": ?"[^"]*"', f'const DATA = {{"title":"{title}"', html, count=1)
    sec = lambda *a: int((dt.datetime(*a) - viewer.EPOCH).total_seconds())
    ids = ["Log_Process|Temperature_1", "Log_Process|Temperature_2", "Log_Motors|Motor_1_Speed", "Log_Energy|Power_1"]
    pick = json.dumps([{"id": i, "color": c, "hidden": False} for i, c in zip(ids, ("#1f77b4", "#d62728", "#2ca02c", "#ff7f0e"))])
    before = (f'<style>html,body{{height:760px!important;overflow:hidden}}</style><script>localStorage.clear();const K="rdbtrend:{title}";localStorage.setItem(K+":sel",JSON.stringify({pick}));'
              f'localStorage.setItem(K+":view","[{sec(2026, 5, 6)},{sec(2026, 5, 8)}]");localStorage.setItem("rdbtrend:lang",\'"{lang}"\');'
              f'localStorage.setItem(K+":views",JSON.stringify({{"{ {"he": "מנועים", "en": "Motors"}[lang]}":["Log_Motors|Motor_1_Speed","Log_Motors|Motor_2_Speed"]}}));</script>')
    spots = spots and [("#q", 1), ("#presets", 2), ("#bPrev2", 3), ("#dFrom", 4), ("#bPng", 5), ("#chart", 6), ("#overview", 7), ("#tabs", 8), ("#bSave", 9)]
    after = """<script>setTimeout(()=>{
      const o=document.querySelector("#chart .u-over"),b=o.getBoundingClientRect();
      const go=e=>o.dispatchEvent(new MouseEvent(e,{clientX:b.left+b.width*.42,clientY:b.top+b.height*.45,bubbles:true}));
      if(%s){document.querySelector("#tabAl").click();setTimeout(()=>{const r=document.querySelectorAll("#panel tr[data-t]");r[3]&&r[3].click()},50)}
      else{go("mouseenter");go("mousemove");
      for(const [s,n] of %s){const r=document.querySelector(s).getBoundingClientRect(),d=document.createElement("div"),
        rtl=document.documentElement.dir==="rtl",big=s==="#chart"||s==="#overview"||s==="#tabs";
        const x=big?(rtl?r.left+34:r.right-34):(rtl?r.right-2:r.left+2),y=s==="#chart"?r.top+34:big?r.top+r.height/2:r.top+1;
        d.textContent=n;d.style.cssText=`position:fixed;z-index:99;left:${x-12}px;top:${Math.max(0,y-12)}px;width:24px;height:24px;border-radius:50%%;background:#d62828;color:#fff;font:700 14px/22px Segoe UI;text-align:center;border:1px solid #fff;direction:ltr;box-sizing:border-box`;
        document.body.appendChild(d)}}
    },300)</script>""" % ("true" if alarms else "false", json.dumps(spots or []))
    html = html.replace("<script>const DATA", before + "<script>const DATA", 1).replace("</body>", after + "</body>")
    src, shot = os.path.join(WORK, "trend.html"), os.path.join(WORK, f"trend_{lang}_{alarms}_{bool(spots)}.png")
    with open(src, "w", encoding="utf-8") as f: f.write(html)
    subprocess.run([edge(), "--headless=new", "--disable-gpu", "--hide-scrollbars", "--window-size=1280,760", "--virtual-time-budget=4000",
                    "--user-data-dir=" + os.path.join(WORK, "edge"), "--screenshot=" + shot, "file:///" + src.replace("\\", "/")],
                   check=True, timeout=60, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return Image.open(shot)

def main():
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
    loader = importlib.machinery.SourceFileLoader("rdb_gui", os.path.join(HERE, "rdb2csv_gui.pyw"))
    g = importlib.util.module_from_spec(importlib.util.spec_from_loader("rdb_gui", loader))
    sys.dont_write_bytecode = True; loader.exec_module(g); sys.argv = sys.argv[:1]
    auto, pics = core.default_names_file, {}
    try:
        for lang in ("he", "en"):
            core.default_names_file = auto
            out = {}; page = window_pictures(g, lang, out)
            out["trend"], out["alarms"] = trend_picture(page, lang, False), trend_picture(page, lang, True)
            if os.environ.get("HELP_PICS"): out["plain_trend"] = trend_picture(page, lang, False, False)
            pics.update({f"{k}_{lang}": v for k, v in out.items()})
        with open(os.path.join(HERE, "help_template.html"), encoding="utf-8") as f: html = f.read()
        used = set()
        def embed(m):
            used.add(m[1]); return "data:image/png;base64," + base64.b64encode(png(pics[m[1]])).decode()
        html = re.sub(r"\{\{img:(\w+)\}\}", embed, html).replace("{{version}}", g.VERSION)
        with open(os.path.join(HERE, "help.html"), "w", encoding="utf-8", newline="\n") as f: f.write(html)
        if os.environ.get("HELP_PICS"):                            # also save the pictures as files (for checking)
            d = os.environ["HELP_PICS"]
            for k, v in pics.items(): v.save(os.path.join(d, k + ".png"))
        print(f"help.html: {os.path.getsize(os.path.join(HERE, 'help.html')) / 1e3:.0f} kB, {len(used)} pictures; not used: {sorted(set(pics) - used)}")
    finally:
        shutil.rmtree(WORK, ignore_errors=True)

if __name__ == "__main__":
    main()
