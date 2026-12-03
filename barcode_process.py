"""แสดงบาร์โค้ดจากไฟล์ Excel/CSV ทีละอัน มี 2 โหมด
  - waybill_no (คอลัมน์ A)
  - Drop (คอลัมน์ E)
ใช้งาน:
  - ลูกศรลง/ขวา = อันถัดไป, ลูกศรขึ้น/ซ้าย = ย้อนกลับ
  - ปุ่ม "เริ่ม" (หรือกด Space) = เลื่อนอัตโนมัติจนถึงอันสุดท้าย กดอีกครั้งเพื่อหยุด
  - ช่อง "ลำดับที่" พิมพ์เลขแล้วกด Enter เพื่อข้ามไป
  - ช่อง "ค้นหา" พิมพ์บางส่วนของเลข/ชื่อ แล้วกด Enter (กด Enter ซ้ำ = ผลถัดไป)
  - ปุ่ม "ตัวกรอง" = ติ๊กเลือกค่าในคอลัมน์ B (เช่น P1, G1) เหมือน filter ใน Excel
    และกรองช่วงเวลาจากคอลัมน์ I (เวลาที่พัสดุถึง) ได้ เช่น 2026-12-01 18:00 ถึง 2026-12-01 23:59
    หรือใส่แค่เวลา เช่น 18:00 ถึง 23:59 (ทุกวัน)
  - ย่อ/ขยายหน้าต่างได้ บาร์โค้ดจะปรับขนาดให้พอดีเอง (ถ้าหน้าต่างเล็กมากจะมีแถบ scroll
    ด้านขวา ใช้ล้อเมาส์เลื่อน) กด F11 = เต็มจอ, Esc = ออกจากเต็มจอ

ติดตั้ง:  pip install python-barcode pillow openpyxl "setuptools<81"
รัน:      python waybill_barcode.py            (จะมีหน้าต่างให้เลือกไฟล์)
หรือ:     python waybill_barcode.py data.xlsx
"""
import csv
import io
from datetime import datetime, timedelta
from collections import Counter
import sys
import tkinter as tk
from functools import lru_cache
from tkinter import filedialog, messagebox

import barcode
from barcode.writer import ImageWriter
from openpyxl import load_workbook
from PIL import Image, ImageTk

try:  # Windows: ให้คมชัดบนจอ DPI สูง / หลายจอ
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

# แปลงตัวอักษรไทยบนแถวตัวเลข (คีย์บอร์ดเกษมณี) และเลขไทย ให้เป็นเลขอารบิก
THAI_TO_DIGIT = str.maketrans("ๅ/-ภถุึคตจ๑๒๓๔๕๖๗๘๙๐", "12345678901234567890")

MODES = {"waybill": "waybill_no (A)", "drop": "Drop (E)"}


def norm(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def parse_dt(v):
    """แปลงค่าคอลัมน์ I เป็น datetime (ได้ทั้งค่าวันที่จาก Excel และข้อความ) ถ้าอ่านไม่ได้คืน None"""
    if isinstance(v, datetime):
        return v
    t = norm(v)
    for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M:%S",
              "%Y/%m/%d %H:%M", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M"):
        try:
            return datetime.strptime(t, f)
        except ValueError:
            pass
    return None


def parse_spec(text, is_end=False):
    """แปลงข้อความที่ผู้ใช้พิมพ์เป็น ("dt", datetime) หรือ ("t", time) หรือ None (ว่าง)
    รับ: 2026-12-01 18:00[:30] | 2026-12-01 | 18:00[:30]"""
    text = text.strip()
    if not text:
        return None
    for f, has_sec in (("%Y-%m-%d %H:%M:%S", True), ("%Y-%m-%d %H:%M", False),
                       ("%Y/%m/%d %H:%M:%S", True), ("%Y/%m/%d %H:%M", False)):
        try:
            d = datetime.strptime(text, f)
            return ("dt", d + timedelta(seconds=59) if is_end and not has_sec else d)
        except ValueError:
            pass
    for f in ("%Y-%m-%d", "%Y/%m/%d"):
        try:
            d = datetime.strptime(text, f)
            return ("dt", d + timedelta(days=1, seconds=-1) if is_end else d)
        except ValueError:
            pass
    for f, has_sec in (("%H:%M:%S", True), ("%H:%M", False)):
        try:
            t = datetime.strptime(text, f).time()
            if is_end and not has_sec:
                t = t.replace(second=59)
            return ("t", t)
        except ValueError:
            pass
    raise ValueError(text)


def in_time_range(dt, f, t):
    """dt อยู่ในช่วง f..t หรือไม่ (f, t เป็นผลจาก parse_spec; ว่าง = ไม่จำกัดด้านนั้น)"""
    if f is None and t is None:
        return True
    if dt is None:
        return False
    if (f and f[0] == "t") or (t and t[0] == "t"):  # โหมดเวลาในแต่ละวัน
        x = dt.time()
        if f and t:
            return f[1] <= x <= t[1] if f[1] <= t[1] else (x >= f[1] or x <= t[1])
        return x >= f[1] if f else x <= t[1]
    return (f is None or dt >= f[1]) and (t is None or dt <= t[1])


def read_sheets(path):
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            return [list(csv.reader(f))]
    wb = load_workbook(path, read_only=True, data_only=True)
    return [list(ws.iter_rows(values_only=True)) for ws in wb.worksheets]


def extract(rows, kind):
    """คืน [(รหัสที่ใช้ทำบาร์โค้ด, drop_name, ค่าคอลัมน์ B), ...]
    (ยังไม่ตัดรหัสซ้ำ การตัดซ้ำของโหมด Drop ทำหลังกรองใน App.apply_filter)
    โหมด Drop ใช้คอลัมน์ F เป็นชื่อ"""
    if not rows:
        return []
    default_col = 0 if kind == "waybill" else 4  # A หรือ E
    col, name_col, has_header = default_col, None, False
    time_col = 8  # คอลัมน์ I
    for i, h in enumerate(rows[0]):
        t = norm(h).lower()
        if kind == "waybill" and "waybill" in t and not has_header:
            col, has_header = i, True
        if kind == "drop" and t == "drop":
            col, has_header = i, True
        if t.startswith("เวลาที่พัสดุถึง"):
            time_col = i
        if "drop_name" in t:
            name_col = i
    if kind == "drop" and name_col is None:
        name_col = 5  # หาหัว drop_name ไม่เจอ ใช้คอลัมน์ F
    if not has_header and rows[0] and "waybill" in norm(rows[0][0]).lower():
        has_header = True  # มีหัวตารางแต่หาคอลัมน์ตามชื่อไม่เจอ
    items = []
    for r in (rows[1:] if has_header else rows):
        code = norm(r[col]) if col < len(r) else ""
        if not code:
            continue
        name = norm(r[name_col]) if name_col is not None and name_col < len(r) else ""
        b = norm(r[1]) if len(r) > 1 else ""  # คอลัมน์ B
        tm = parse_dt(r[time_col]) if time_col < len(r) else None  # คอลัมน์ I
        items.append((code, name, b, tm))
    return items


def load_all(path):
    sheets = read_sheets(path)
    result = {}
    for kind in MODES:
        result[kind] = next((it for it in (extract(r, kind) for r in sheets) if it), [])
    return result


@lru_cache(maxsize=64)
def make_base(text):
    """สร้างภาพบาร์โค้ดต้นฉบับ (เก็บแคชไว้ ปรับขนาดซ้ำได้เร็ว)"""
    code = barcode.get("code128", text, writer=ImageWriter())
    buf = io.BytesIO()
    code.write(buf, options={
        "module_width": 0.4, "module_height": 20, "font_size": 11,
        "text_distance": 4, "quiet_zone": 6, "dpi": 200,
    })
    buf.seek(0)
    return Image.open(buf).convert("RGB")


def fit_image(img, max_w, max_h, min_w=360):
    """ย่อ/ขยายให้พอดีกรอบ โดยไม่เล็กกว่า min_w (เพื่อให้ยังสแกนได้)"""
    scale = min(max_w / img.width, max_h / img.height)
    w = max(min_w, int(img.width * scale))
    h = int(img.height * w / img.width)
    return img.resize((w, h), Image.LANCZOS)


class App:
    def __init__(self, root, data):
        self.root, self.data = root, data
        self.mode = "waybill" if data["waybill"] else "drop"
        self.items, self.i = [], 0
        self.excluded = set()  # ค่าคอลัมน์ B ที่ติ๊กออก (ไม่แสดง)
        self.tf_var, self.tt_var = tk.StringVar(), tk.StringVar()  # ช่องช่วงเวลา (คอลัมน์ I)
        self.t_from = self.t_to = None
        self.pop, self.fvars = None, {}
        self.playing, self.job = False, None
        self.matches, self.mpos, self.last_q = [], -1, None

        root.title("Barcode Viewer")
        root.configure(bg="black")
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{min(820, sw - 80)}x{min(740, sh - 120)}+40+20")
        root.minsize(420, 300)
        self.cur_code, self.rjob, self.full = None, None, False
        root.lift()
        root.attributes("-topmost", True)  # ดึงหน้าต่างขึ้นมาอยู่หน้าสุดชั่วครู่
        root.after(300, lambda: root.attributes("-topmost", False))
        root.focus_force()

        # ---- โครงหน้าจอ: canvas + scrollbar (โผล่เมื่อหน้าต่างเตี้ยกว่า MIN_H) ----
        self.MIN_H = 600
        self.vsb = tk.Scrollbar(root, orient="vertical")
        self.canvas = tk.Canvas(root, bg="black", highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.vsb.config(command=self.canvas.yview)
        body = self.body = tk.Frame(self.canvas, bg="black")
        body.pack_propagate(False)
        self.win = self.canvas.create_window((0, 0), window=body, anchor="nw")
        self.canvas.bind("<Configure>", self.on_canvas_resize)
        root.bind("<MouseWheel>", self.on_wheel)
        root.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-2, "units"))
        root.bind("<Button-5>", lambda e: self.canvas.yview_scroll(2, "units"))
        root.bind("<F11>", self.toggle_full)
        root.bind("<Escape>", lambda e: self.toggle_full(False))

        # ---- แถวบน: เลือกโหมด + ค้นหา ----
        top = tk.Frame(body, bg="black")
        top.pack(pady=(14, 0))
        self.mode_btns = {}
        for k, label in MODES.items():
            b = tk.Button(top, text=label, command=lambda k=k: self.set_mode(k),
                          takefocus=0, relief="flat", font=("Tahoma", 11, "bold"),
                          padx=12, pady=3)
            b.pack(side="left", padx=(0, 6))
            self.mode_btns[k] = b
        tk.Label(top, text="ค้นหา", bg="black", fg="#ddd",
                 font=("Tahoma", 11)).pack(side="left", padx=(18, 6))
        self.qvar = tk.StringVar()
        self.search = tk.Entry(top, textvariable=self.qvar, width=20,
                               font=("Tahoma", 12), relief="solid", bd=1)
        self.search.pack(side="left")
        tk.Button(top, text="🔍", command=self.do_search, takefocus=0, relief="flat",
                  bg="#222", fg="white", font=("Tahoma", 11),
                  padx=8).pack(side="left", padx=(6, 0))
        self.fbtn = tk.Button(top, text="ตัวกรอง ▾", command=self.open_filter,
                              takefocus=0, relief="flat", font=("Tahoma", 11, "bold"),
                              bg="#222", fg="white", padx=10, pady=3)
        self.fbtn.pack(side="left", padx=(12, 0))
        self.status = tk.Label(body, bg="black", fg="#9a9a9a", font=("Tahoma", 10))
        self.status.pack(pady=(4, 0))

        # ---- ชื่อด้านบน ----
        self.title = tk.Label(body, bg="black", fg="white", font=("Tahoma", 20, "bold"))
        self.title.pack(pady=(8, 0))
        self.sub = tk.Label(body, bg="black", fg="#9a9a9a", font=("Tahoma", 12))
        self.sub.pack(pady=(2, 10))

        # ---- กรอบบาร์โค้ด ----
        panel = self.panel = tk.Frame(body, bg="white")
        panel.pack(padx=24, pady=(0, 16), fill="both", expand=True)
        panel.pack_propagate(False)
        self.img_label = tk.Label(panel, bg="white")
        self.img_label.place(relx=0.5, rely=0.5, anchor="center")
        panel.bind("<Configure>", lambda e: self.schedule_render())

        # ---- ลำดับที่ (พิมพ์ได้) ----
        seq = tk.Frame(body, bg="white")
        seq.pack()
        self.var = tk.StringVar()
        self.entry = tk.Entry(seq, textvariable=self.var, width=6, justify="center",
                              font=("Tahoma", 18, "bold"), relief="solid", bd=1)
        self.entry.pack(side="left", padx=(20, 12), pady=8)
        self.var.trace_add("write", self.only_digits)
        tk.Label(seq, text="ลำดับที่", bg="white", fg="#111",
                 font=("Tahoma", 13)).pack(side="left")
        self.total = tk.Label(seq, bg="white", fg="#777", font=("Tahoma", 11))
        self.total.pack(side="left", padx=(12, 20))

        # ---- ปุ่มเริ่ม/หยุด และความเร็ว ----
        ctl = tk.Frame(body, bg="black")
        ctl.pack(pady=(14, 0))
        self.btn = tk.Button(ctl, text="▶ เริ่ม", command=self.toggle, takefocus=0,
                             font=("Tahoma", 13, "bold"), bg="#3b82f6", fg="white",
                             activebackground="#2563eb", activeforeground="white",
                             relief="flat", padx=18, pady=4)
        self.btn.pack(side="left")
        tk.Label(ctl, text="เลื่อนทุก", bg="black", fg="#ddd",
                 font=("Tahoma", 11)).pack(side="left", padx=(16, 6))
        self.speed = tk.StringVar(value="2")
        tk.Spinbox(ctl, values=("0.5", "1", "2", "3", "5", "10"), textvariable=self.speed,
                   width=4, state="readonly", font=("Tahoma", 12),
                   takefocus=0).pack(side="left")
        tk.Label(ctl, text="วินาที", bg="black", fg="#ddd",
                 font=("Tahoma", 11)).pack(side="left", padx=(6, 0))

        tk.Label(body, text="ลูกศรลง ↓ = ถัดไป   ลูกศรขึ้น ↑ = ย้อนกลับ   Space = เริ่ม/หยุด\n"
                            "พิมพ์เลขที่ช่องลำดับที่ แล้วกด Enter เพื่อข้ามไป",
                 bg="black", fg="#9a9a9a", font=("Tahoma", 10)).pack(pady=12)

        for k in ("<Down>", "<Right>"):
            root.bind(k, lambda e: self.move(1))
        for k in ("<Up>", "<Left>"):
            root.bind(k, lambda e: self.move(-1))
        root.bind("<space>", lambda e: self.toggle())
        self.entry.bind("<Return>", self.jump)
        self.entry.bind("<FocusIn>", lambda e: self.entry.selection_range(0, "end"))
        self.entry.bind("<FocusOut>", lambda e: self.var.set(str(self.i + 1 if self.items else 0)))
        self.search.bind("<Return>", self.do_search)
        self.search.bind("<Escape>", lambda e: self.root.focus_set())
        root.bind("<Button-1>", self.click_away)
        self.refresh_mode_buttons()
        self.apply_filter()

    # ---------- ขนาดหน้าจอ / scroll ----------
    def on_canvas_resize(self, e):
        h = max(e.height, self.MIN_H)
        self.canvas.itemconfigure(self.win, width=e.width, height=h)
        self.canvas.configure(scrollregion=(0, 0, e.width, h))
        if e.height < self.MIN_H:  # หน้าต่างเตี้ย: โชว์แถบ scroll ด้านขวา
            self.vsb.pack(side="right", fill="y", before=self.canvas)
        else:
            self.vsb.pack_forget()
            self.canvas.yview_moveto(0)

    def on_wheel(self, e):
        if self.canvas.winfo_height() < self.MIN_H:
            self.canvas.yview_scroll(-1 if e.delta > 0 else 1, "units")

    def toggle_full(self, state=None):
        """F11 (ส่ง event เข้ามา) = สลับเต็มจอ, Esc (ส่ง False) = ออกจากเต็มจอ"""
        want = state if isinstance(state, bool) else (not self.full)
        if want == self.full:
            return
        self.full = want
        self.root.attributes("-fullscreen", want)

    def schedule_render(self):
        if self.rjob:
            self.root.after_cancel(self.rjob)
        self.rjob = self.root.after(60, self.render)

    def render(self):
        self.rjob = None
        if not self.cur_code:
            return
        w, h = self.panel.winfo_width() - 32, self.panel.winfo_height() - 32
        if w < 50 or h < 50:
            return
        try:
            self.photo = ImageTk.PhotoImage(fit_image(make_base(self.cur_code), w, h))
            self.img_label.config(image=self.photo, text="")
        except Exception as e:
            self.img_label.config(image="", text=f"สร้างบาร์โค้ดไม่ได้: {self.cur_code}\n{e}",
                                  fg="red")

    # ---------- ช่วยเหลือ ----------
    def typing(self):
        return self.root.focus_get() in (self.entry, self.search)

    def only_digits(self, *_):
        cur = self.var.get()
        s = "".join(c for c in cur.translate(THAI_TO_DIGIT) if c.isdigit())
        if s != cur:
            self.var.set(s)

    def click_away(self, e):
        if e.widget in (self.entry, self.search):
            e.widget.focus_force()
        else:
            self.root.focus_set()

    # ---------- โหมด ----------
    def refresh_mode_buttons(self):
        for k, b in self.mode_btns.items():
            on = k == self.mode
            b.config(bg="#3b82f6" if on else "#222", fg="white",
                     activebackground="#2563eb" if on else "#333", activeforeground="white")

    def set_mode(self, kind):
        if kind == self.mode:
            return
        if not self.data[kind]:
            messagebox.showinfo("ไม่พบข้อมูล", f"ไม่พบข้อมูลของ {MODES[kind]} ในไฟล์")
            return
        self.stop()
        self.close_filter()
        self.mode = kind
        self.refresh_mode_buttons()
        self.apply_filter()

    # ---------- ตัวกรองคอลัมน์ B ----------
    def apply_filter(self):
        """สร้างรายการที่แสดงจากข้อมูลดิบ: กรองคอลัมน์ B ก่อน แล้วค่อยตัดรหัส Drop ซ้ำ"""
        self.stop()
        items, seen = [], set()
        for code, name, b, tm in self.data[self.mode]:
            if b in self.excluded:
                continue
            if not in_time_range(tm, self.t_from, self.t_to):
                continue
            if self.mode == "drop":
                if code in seen:
                    continue
                seen.add(code)
            items.append((code, name, b, tm))
        self.items, self.i = items, 0
        self.matches, self.mpos, self.last_q = [], -1, None
        vals = {d[2] for d in self.data[self.mode]}
        hidden = len(vals & self.excluded)
        timed = self.t_from is not None or self.t_to is not None
        if hidden or timed:
            parts = ([f"B {len(vals) - hidden}/{len(vals)}"] if hidden else []) + \
                    (["เวลา"] if timed else [])
            self.fbtn.config(text="ตัวกรอง: " + " + ".join(parts) + " ▾",
                             bg="#f59e0b", fg="black")
            self.status.config(text=f"กรองอยู่ เหลือ {len(items)} รายการ", fg="#fbbf24")
        else:
            self.fbtn.config(text="ตัวกรอง ▾", bg="#222", fg="white")
            self.status.config(text="")
        self.show()

    def open_filter(self):
        if self.pop and self.pop.winfo_exists():
            self.pop.lift()
            return
        counts = Counter(d[2] for d in self.data[self.mode])
        pop = self.pop = tk.Toplevel(self.root)
        pop.title("ตัวกรอง")
        pop.configure(bg="white")
        pop.geometry("340x600")
        pop.transient(self.root)

        # ---- ช่วงเวลา (คอลัมน์ I) ----
        tb = tk.LabelFrame(pop, text=" ช่วงเวลา (คอลัมน์ I) ", bg="white",
                           font=("Tahoma", 10, "bold"))
        tb.pack(fill="x", padx=10, pady=(10, 4))
        times = [d[3] for d in self.data[self.mode] if d[3]]
        if times:
            tk.Label(tb, bg="white", fg="#777", font=("Tahoma", 9), justify="left",
                     text=f"ข้อมูลมีช่วง {min(times):%Y-%m-%d %H:%M} ถึง {max(times):%Y-%m-%d %H:%M}"
                     ).grid(row=0, column=0, columnspan=2, sticky="w", padx=6, pady=(2, 4))
        tk.Label(tb, text="ตั้งแต่", bg="white", font=("Tahoma", 10)).grid(
            row=1, column=0, sticky="e", padx=(6, 4), pady=2)
        e1 = tk.Entry(tb, textvariable=self.tf_var, width=22, font=("Tahoma", 11))
        e1.grid(row=1, column=1, sticky="w", pady=2)
        tk.Label(tb, text="ถึง", bg="white", font=("Tahoma", 10)).grid(
            row=2, column=0, sticky="e", padx=(6, 4), pady=2)
        e2 = tk.Entry(tb, textvariable=self.tt_var, width=22, font=("Tahoma", 11))
        e2.grid(row=2, column=1, sticky="w", pady=2)
        e1.bind("<Return>", lambda e: self.apply_time())
        e2.bind("<Return>", lambda e: self.apply_time())
        tk.Label(tb, bg="white", fg="#777", font=("Tahoma", 9), justify="left",
                 text="ตัวอย่าง: 2026-12-01 18:00   หรือ   2026-12-01\n"
                      "หรือใส่แค่เวลา 18:00 (ทุกวัน)  เว้นช่องว่าง = ไม่จำกัด"
                 ).grid(row=3, column=0, columnspan=2, sticky="w", padx=6)
        tbb = tk.Frame(tb, bg="white")
        tbb.grid(row=4, column=0, columnspan=2, sticky="w", padx=6, pady=6)
        tk.Button(tbb, text="ใช้ช่วงเวลา", command=self.apply_time, relief="groove",
                  font=("Tahoma", 10, "bold"), bg="#3b82f6", fg="white").pack(side="left")
        tk.Button(tbb, text="ล้างเวลา", command=self.clear_time, relief="groove",
                  font=("Tahoma", 10)).pack(side="left", padx=6)
        self.terr = tk.Label(tb, bg="white", fg="#dc2626", font=("Tahoma", 9))
        self.terr.grid(row=5, column=0, columnspan=2, sticky="w", padx=6)

        tk.Label(pop, text="ค่าคอลัมน์ B (first_dispatch_code)", bg="white",
                 font=("Tahoma", 10, "bold")).pack(anchor="w", padx=12, pady=(6, 0))
        bar = tk.Frame(pop, bg="white")
        bar.pack(fill="x", padx=10, pady=8)
        tk.Button(bar, text="เลือกทั้งหมด", command=lambda: self.set_all(True),
                  relief="groove", font=("Tahoma", 10)).pack(side="left")
        tk.Button(bar, text="ล้างทั้งหมด", command=lambda: self.set_all(False),
                  relief="groove", font=("Tahoma", 10)).pack(side="left", padx=6)

        wrap = tk.Frame(pop, bg="white")
        wrap.pack(fill="both", expand=True, padx=10)
        canvas = tk.Canvas(wrap, bg="white", highlightthickness=0)
        sb = tk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg="white")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        pop.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-1 if e.delta > 0 else 1, "units"))

        self.fvars = {}
        for v in sorted(counts, key=lambda x: (x == "", x)):
            var = tk.BooleanVar(value=v not in self.excluded)
            self.fvars[v] = var
            tk.Checkbutton(inner, text=f"{v or '(ว่าง)'}   ({counts[v]})", variable=var,
                           command=self.on_filter_change, bg="white", anchor="w",
                           font=("Tahoma", 11)).pack(fill="x", anchor="w")
        tk.Label(pop, text="ติ๊กออก = ซ่อน, ติ๊กถูก = แสดง (ตัวเลขคือจำนวนแถว)",
                 bg="white", fg="#777", font=("Tahoma", 9)).pack(pady=6)

    def apply_time(self):
        try:
            f = parse_spec(self.tf_var.get(), False)
            t = parse_spec(self.tt_var.get(), True)
        except ValueError as e:
            self.terr.config(text=f"รูปแบบไม่ถูกต้อง: {e}")
            return
        if f and t and (f[0] != t[0]):
            self.terr.config(text="ทั้งสองช่องต้องเป็นรูปแบบเดียวกัน (วันที่+เวลา หรือเวลาอย่างเดียว)")
            return
        self.terr.config(text="")
        self.t_from, self.t_to = f, t
        self.apply_filter()

    def clear_time(self):
        self.tf_var.set("")
        self.tt_var.set("")
        self.terr.config(text="")
        self.t_from = self.t_to = None
        self.apply_filter()

    def close_filter(self):
        if self.pop and self.pop.winfo_exists():
            self.pop.destroy()
        self.pop = None

    def set_all(self, state):
        for var in self.fvars.values():
            var.set(state)
        self.on_filter_change()

    def on_filter_change(self):
        for v, var in self.fvars.items():
            if var.get():
                self.excluded.discard(v)
            else:
                self.excluded.add(v)
        self.apply_filter()

    # ---------- ค้นหา ----------
    def do_search(self, _=None):
        q = self.qvar.get().strip().lower()
        if not q:
            self.status.config(text="")
            return
        if q != self.last_q:
            self.matches = [k for k, (c, n, _b, _t) in enumerate(self.items)
                            if q in c.lower() or q in n.lower()]
            self.mpos, self.last_q = -1, q
        if not self.matches:
            self.status.config(text="ไม่พบรายการที่ค้นหา", fg="#f87171")
            return
        self.stop()
        self.mpos = (self.mpos + 1) % len(self.matches)
        self.go(self.matches[self.mpos])
        self.status.config(
            text=f"พบ {len(self.matches)} รายการ (ผลที่ {self.mpos + 1}) กด Enter เพื่อดูผลถัดไป",
            fg="#9a9a9a")

    # ---------- เลื่อน ----------
    def move(self, d):
        if self.typing():  # กำลังพิมพ์ ไม่ต้องเลื่อน
            return
        self.go(self.i + d)

    def toggle(self):
        if self.typing():
            return
        if self.playing:
            self.stop()
            return
        if not self.items:
            return
        if self.i >= len(self.items) - 1:  # อยู่ท้ายสุดแล้ว เริ่มใหม่จากต้น
            self.go(0)
        self.playing = True
        self.btn.config(text="⏸ หยุด")
        self.schedule()

    def schedule(self):
        try:
            ms = int(float(self.speed.get()) * 1000)
        except ValueError:
            ms = 2000
        self.job = self.root.after(ms, self.tick)

    def tick(self):
        if self.i < len(self.items) - 1:
            self.go(self.i + 1)
        if self.i < len(self.items) - 1:
            self.schedule()
        else:
            self.stop()  # ถึงอันสุดท้ายแล้ว

    def stop(self):
        self.playing = False
        if self.job:
            self.root.after_cancel(self.job)
            self.job = None
        self.btn.config(text="▶ เริ่ม")

    def jump(self, _=None):
        try:
            n = int(self.var.get()) - 1
        except ValueError:
            n = self.i
        self.go(max(0, min(len(self.items) - 1, n)))
        self.root.focus_set()

    def go(self, n):
        if 0 <= n < len(self.items):
            self.i = n
            self.show()

    def show(self):
        if not self.items:  # ไม่มีข้อมูลตามตัวกรอง
            self.var.set("0")
            self.total.config(text="จาก 0")
            self.title.config(text="")
            self.sub.config(text="ไม่มีข้อมูลตามตัวกรองที่เลือก")
            self.cur_code = None
            self.img_label.config(image="", text="")
            return
        code, name, _b, _t = self.items[self.i]
        self.var.set(str(self.i + 1))
        self.total.config(text=f"จาก {len(self.items)}")
        self.title.config(text=code)
        self.sub.config(text=name)
        self.cur_code = code
        self.render()


def main():
    root = tk.Tk()
    path = sys.argv[1] if len(sys.argv) > 1 else filedialog.askopenfilename(
        title="เลือกไฟล์ Excel/CSV",
        filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv")])
    if not path:
        return
    try:
        data = load_all(path)
    except Exception as e:
        messagebox.showerror("อ่านไฟล์ไม่ได้", str(e))
        return
    if not any(data.values()):
        messagebox.showerror("ไม่พบข้อมูล", "ไม่พบเลข waybill หรือ Drop ในไฟล์")
        return
    App(root, data)
    root.mainloop()


if __name__ == "__main__":
    main()