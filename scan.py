import io, os, re, json, datetime, threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pythoncom, win32com.client
from PIL import Image

CFG = os.path.join(os.path.expanduser("~"), "autoscan.json")
BMP = "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}"
PAPER = {"a4": (8.27, 11.69), "a5": (5.83, 8.27), "letter": (8.5, 11), "full": None}
DEF = dict(scanner="", source="شیشه", dpi="200", color="رنگی", paper="a4", format="jpg",
           maxKB="300", maxDim="2500", folder=os.path.join(os.path.expanduser("~"), "Pictures", "Scans"),
           pattern="اسکن-{jdate}-{n}", counter="1")

def jdate(d):
    gy, gm, gd = d.year, d.month, d.day
    g = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = 355666 + 365*gy + (gy2+3)//4 - (gy2+99)//100 + (gy2+399)//400 + gd + g[gm-1]
    jy = -1595 + 33*(days//12053); days %= 12053
    jy += 4*(days//1461); days %= 1461
    if days > 365:
        jy += (days-1)//365; days = (days-1) % 365
    jm, jd = (1+days//31, 1+days%31) if days < 186 else (7+(days-186)//30, 1+(days-186)%30)
    return f"{jy}-{jm:02}-{jd:02}"

def scanners():
    infos = win32com.client.Dispatch("WIA.DeviceManager").DeviceInfos
    return [(i.Properties("Name").Value, i) for i in infos if i.Type == 1]

def setp(obj, pid, val):
    for p in obj.Properties:
        if p.PropertyID == pid:
            try: p.Value = val
            except Exception: pass

def scan(c):
    found = scanners()
    if not found: raise RuntimeError("هیچ اسکنری پیدا نشد")
    dev = dict(found).get(c["scanner"], found[0][1]).Connect()
    feeder = c["source"] == "فیدر"
    setp(dev, 3088, 1 if feeder else 2)
    item, dpi, pages = dev.Items(1), int(c["dpi"]), []
    setp(item, 6146, {"رنگی": 1, "خاکستری": 2, "سیاه‌وسفید": 4}[c["color"]])
    setp(item, 6147, dpi); setp(item, 6148, dpi)
    if PAPER[c["paper"]]:
        w, h = PAPER[c["paper"]]
        setp(item, 6149, 0); setp(item, 6150, 0)
        setp(item, 6151, int(w*dpi)); setp(item, 6152, int(h*dpi))
    while True:
        try: f = item.Transfer(BMP)
        except Exception as e:
            if feeder and pages and "-2145320957" in str(e): break  # کاغذ تمام شد
            raise
        im = Image.open(io.BytesIO(bytes(f.FileData.BinaryData)))
        im = im.convert("RGB" if c["color"] == "رنگی" else "L")
        m = int(c["maxDim"] or 0)
        if m: im.thumbnail((m, m))
        pages.append(im)
        if not feeder: return pages
    return pages

def encode(pages, fmt, limit):
    scale = 1.0
    while True:
        ims = [p.resize((int(p.width*scale), int(p.height*scale))) for p in pages]
        for q in (90, 80, 70, 60, 50, 40):
            b = io.BytesIO()
            if fmt == "pdf":
                ims[0].save(b, "PDF", save_all=True, append_images=ims[1:], quality=q)
            else:
                ims[0].save(b, "JPEG", quality=q, optimize=True)
            if not limit or b.tell() <= limit: return b.getvalue()
        if scale < 0.3: return b.getvalue()
        scale *= 0.85

def save(pages, c):
    os.makedirs(c["folder"], exist_ok=True)
    now = datetime.datetime.now()
    name = c["pattern"]
    for k, v in {"{jdate}": jdate(now), "{date}": f"{now:%Y-%m-%d}", "{time}": f"{now:%H-%M-%S}",
                 "{n}": c["counter"].zfill(3)}.items():
        name = name.replace(k, v)
    name = re.sub(r'[<>:"/\\|?*]', "-", name).strip(". ") or "scan"
    limit, fmt, out = int(c["maxKB"] or 0)*1024, c["format"], []
    for group in ([pages] if fmt == "pdf" else [[p] for p in pages]):
        path, i = os.path.join(c["folder"], f"{name}.{fmt}"), 2
        while os.path.exists(path):
            path = os.path.join(c["folder"], f"{name} ({i}).{fmt}"); i += 1
        data = encode(group, fmt, limit)
        with open(path, "wb") as f: f.write(data)
        out.append(f"{os.path.basename(path)}  ({len(data)//1024} KB)")
    return out

root = tk.Tk(); root.title("اسکن خودکار"); root.resizable(False, False)
try: saved = json.load(open(CFG, encoding="utf-8"))
except Exception: saved = {}
V = {k: tk.StringVar(value=saved.get(k, v)) for k, v in DEF.items()}
try: names = [n for n, _ in scanners()]
except Exception: names = []
rows = [("scanner", "اسکنر", names), ("source", "منبع کاغذ", ["شیشه", "فیدر"]),
        ("dpi", "رزولوشن", ["100", "150", "200", "300", "600"]),
        ("color", "رنگ", ["رنگی", "خاکستری", "سیاه‌وسفید"]), ("paper", "کاغذ", list(PAPER)),
        ("format", "فرمت", ["jpg", "pdf"]), ("maxKB", "حداکثر حجم (KB)", None),
        ("maxDim", "حداکثر ابعاد", None), ("folder", "پوشه ذخیره", None),
        ("pattern", "الگوی نام", None), ("counter", "شماره بعدی", None)]
for r, (k, label, opts) in enumerate(rows):
    ttk.Label(root, text=label).grid(row=r, column=1, sticky="e", padx=8, pady=3)
    w = ttk.Entry(root, textvariable=V[k], width=38) if opts is None else \
        ttk.Combobox(root, textvariable=V[k], values=opts, state="readonly", width=35)
    w.grid(row=r, column=0, padx=8, pady=3)

def pick():
    d = filedialog.askdirectory()
    if d: V["folder"].set(d)

def done(files=None, err=None):
    btn.config(state="normal", text="اسکن")
    if err: return messagebox.showerror("خطا", err)
    V["counter"].set(str(int(V["counter"].get()) + 1))
    json.dump({k: v.get() for k, v in V.items()}, open(CFG, "w", encoding="utf-8"), ensure_ascii=False)
    status.config(text="ذخیره شد:\n" + "\n".join(files))

def work(c):
    pythoncom.CoInitialize()
    try:
        files = save(scan(c), c); root.after(0, done, files)
    except Exception as e:
        root.after(0, done, None, str(e))
    finally:
        pythoncom.CoUninitialize()

def start():
    c = {k: v.get().strip() for k, v in V.items()}
    if not all(c[k].isdigit() for k in ("maxKB", "maxDim", "counter")):
        return messagebox.showerror("خطا", "حجم، ابعاد و شماره باید عدد باشند")
    btn.config(state="disabled", text="در حال اسکن…")
    threading.Thread(target=work, args=(c,), daemon=True).start()

n = len(rows)
ttk.Button(root, text="انتخاب پوشه", command=pick).grid(row=n, column=0, pady=4)
btn = ttk.Button(root, text="اسکن", command=start); btn.grid(row=n+1, column=0, columnspan=2, sticky="ew", padx=8, ipady=8)
ttk.Button(root, text="باز کردن پوشه", command=lambda: os.path.isdir(V["folder"].get()) and os.startfile(V["folder"].get())).grid(row=n+2, column=0, columnspan=2, pady=4)
status = ttk.Label(root, text=""); status.grid(row=n+3, column=0, columnspan=2, pady=6)
root.mainloop()
