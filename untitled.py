# -*- coding: utf-8 -*-
"""
جعبه لایتنر شخصی - نسخه حرفه‌ای دسکتاپ ویندوز (Tkinter)
مسیر داده: C:\LitnerBoxSajjadSohrabi
امکانات:
- منطق کلاسیک لایتنر (۱، ۳، ۷، ۱۴، ۳۰ روز)
- بکاپ خودکار روزانه در پوشه backups
- دسته‌بندی موضوعی کامل + فیلتر مرور و مدیریت بر اساس دسته‌بندی
- پیوست فایل (PNG, JPG, GIF, BMP, WEBP, XLSX, CSV, DOCX, PDF, HTML, TXT) + لینک منبع (URL)
- ایمپورت و تبدیل خودکار متن به کارت از Excel, CSV, Word, PDF, HTML, TXT و تصاویر (OCR)
- خروجی (Export) تکی و دسته‌جمعی به Excel, CSV, Word, PDF, HTML, TXT و تصاویر (PNG, JPG, GIF, BMP, WEBP)
- پشتیبانی از فارسی و انگلیسی و انتخاب تمام فونت‌های C:\Windows\Fonts
"""

import csv
import datetime
import html as html_lib
import json
import os
import random
import re
import shutil
import textwrap
import time
import urllib.request
import webbrowser
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, font as tkfont

# کتابخانه‌های اختیاری (در بیلد GitHub Actions همگی نصب می‌شوند)
try:
    from PIL import Image, ImageTk, ImageDraw, ImageFont
    HAS_PIL = True
except Exception:
    HAS_PIL = False

try:
    import openpyxl
    HAS_XLSX = True
except Exception:
    HAS_XLSX = False

try:
    import docx
    HAS_DOCX = True
except Exception:
    HAS_DOCX = False

try:
    from pypdf import PdfReader
    HAS_PDF_READ = True
except Exception:
    HAS_PDF_READ = False

try:
    from bs4 import BeautifulSoup
    HAS_BS4 = True
except Exception:
    HAS_BS4 = False

try:
    from reportlab.pdfgen import canvas as pdf_canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    import arabic_reshaper
    from bidi.algorithm import get_display
    HAS_PDF_WRITE = True
except Exception:
    HAS_PDF_WRITE = False

try:
    import pytesseract
    HAS_TESSERACT = True
except Exception:
    HAS_TESSERACT = False


# ----------------------- تنظیمات و مسیرهای داده -----------------------
CUSTOM_DATA_DIR = r"C:\LitnerBoxSajjadSohrabi"
WINDOWS_FONTS_DIR = r"C:\Windows\Fonts"

DEFAULT_CATEGORIES = [
    "توسعه فردی",
    "مدیریت و رهبری",
    "استراتژی",
    "کسب و کار",
    "پرورش مغز",
    "تخصص شغلی",
    "فروش و مذاکره و متقاعد سازی",
    "شبکه سازی و بازاریابی و بازارشناسی",
    "خودشناسی و شخصیت شناسی و روانشناسی",
    "روابط و هوش عاطفی",
    "پرورش مغز و مهارت ها",
    "برنامه نویسی",
    "زبان",
    "مالی و سرمایه گذاری",
]


def _get_data_dir():
    try:
        if not os.path.exists(CUSTOM_DATA_DIR):
            os.makedirs(CUSTOM_DATA_DIR)
        test_file = os.path.join(CUSTOM_DATA_DIR, ".write_test")
        with open(test_file, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(test_file)
        return CUSTOM_DATA_DIR
    except Exception:
        home = os.path.expanduser("~")
        fallback = os.path.join(home, "LitnerBoxSajjadSohrabi")
        os.makedirs(fallback, exist_ok=True)
        return fallback


DATA_DIR = _get_data_dir()
ATTACH_DIR = os.path.join(DATA_DIR, "attachments")
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
os.makedirs(ATTACH_DIR, exist_ok=True)
os.makedirs(BACKUP_DIR, exist_ok=True)

DATA_FILE = os.path.join(DATA_DIR, "leitner_data.json")
SETTINGS_FILE = os.path.join(DATA_DIR, "settings.json")

INTERVALS = [1, 3, 7, 14, 30]
LABELS = ["هر ۱ روز", "هر ۳ روز", "هر ۷ روز", "هر ۱۴ روز", "هر ۳۰ روز"]
DAY_MS = 86400000
FA_DIGITS = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")

IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp")
KIND_LABEL = {
    "image": "عکس",
    "pdf": "PDF",
    "html": "HTML",
    "sheet": "Excel/CSV",
    "word": "Word",
    "txt": "متن (TXT)",
    "link": "لینک منبع",
    "file": "فایل",
}


def fa(n):
    return str(n).translate(FA_DIGITS)


def now_ms():
    return int(time.time() * 1000)


def safe_name(name):
    return "".join(ch if ch not in '\\/:*?"<>|' else "_" for ch in name)


def guess_kind(filename):
    if filename.lower().startswith(("http://", "https://")):
        return "link"
    ext = os.path.splitext(filename)[1].lower()
    if ext in IMG_EXT:
        return "image"
    if ext == ".pdf":
        return "pdf"
    if ext in (".html", ".htm"):
        return "html"
    if ext in (".xlsx", ".xls", ".csv"):
        return "sheet"
    if ext in (".docx", ".doc"):
        return "word"
    if ext == ".txt":
        return "txt"
    return "file"


def prepare_rtl_text(text):
    """آماده‌سازی متن فارسی/عربی برای رندر صحیح در تصویر و PDF"""
    if not text:
        return ""
    try:
        if HAS_PDF_WRITE:
            reshaped = arabic_reshaper.reshape(text)
            return get_display(reshaped)
    except Exception:
        pass
    return text


def get_windows_fonts_map():
    """یافتن فایل‌های فونت از C:\\Windows\\Fonts برای استفاده در خروجی تصویر و PDF"""
    font_map = {}
    if os.path.exists(WINDOWS_FONTS_DIR):
        try:
            for fn in os.listdir(WINDOWS_FONTS_DIR):
                if fn.lower().endswith((".ttf", ".otf")):
                    base = os.path.splitext(fn)[0]
                    font_map[base.lower()] = os.path.join(WINDOWS_FONTS_DIR, fn)
        except Exception:
            pass
    return font_map


def resolve_font_file(font_family):
    fmap = get_windows_fonts_map()
    key = font_family.lower().strip()
    if key in fmap:
        return fmap[key]
    for k, path in fmap.items():
        if key in k or k in key:
            return path
    for fallback in ("tahoma", "arial", "segoeui", "calibri", "vazirmatn", "b nazanin"):
        for k, path in fmap.items():
            if fallback in k:
                return path
    return next(iter(fmap.values()), None)


# ----------------------- استخراج متن (تبدیل خودکار فایل به کارت) -----------------------
def extract_text_from_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".txt":
        for enc in ("utf-8-sig", "utf-8", "cp1256", "latin-1"):
            try:
                with open(path, "r", encoding=enc) as f:
                    return f.read()
            except Exception:
                continue
        return ""

    if ext in (".html", ".htm"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            raw = f.read()
        if HAS_BS4:
            soup = BeautifulSoup(raw, "html.parser")
            return soup.get_text("\n")
        return re.sub(r"<[^>]+>", "\n", html_lib.unescape(raw))

    if ext == ".docx":
        if not HAS_DOCX:
            raise RuntimeError("کتابخانه python-docx نصب نیست.")
        d = docx.Document(path)
        lines = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        for tbl in d.tables:
            for row in tbl.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if len(cells) >= 2:
                    lines.append(f"{cells[0]} :: {cells[1]}")
        return "\n".join(lines)

    if ext == ".pdf":
        if not HAS_PDF_READ:
            raise RuntimeError("کتابخانه pypdf نصب نیست.")
        reader = PdfReader(path)
        pages = []
        for page in reader.pages:
            t = page.extract_text() or ""
            if t.strip():
                pages.append(t)
        return "\n".join(pages)

    if ext in IMG_EXT:
        # 1) تلاش با Tesseract محلی در صورت نصب بودن روی ویندوز
        if HAS_TESSERACT and HAS_PIL:
            tess_paths = [
                r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            ]
            for tp in tess_paths:
                if os.path.exists(tp):
                    pytesseract.pytesseract.tesseract_cmd = tp
                    break
            try:
                img = Image.open(path)
                return pytesseract.image_to_string(img, lang="fas+eng")
            except Exception:
                pass
        # 2) تلاش با API آنلاین رایگان OCR.space (بدون نیاز به نصب محلی)
        try:
            with open(path, "rb") as f:
                img_bytes = f.read()
            boundary = "----LeitnerOCRBoundary7MA4YWxkTrZu0gW"
            filename = os.path.basename(path)
            body = (
                f"--{boundary}\r\n"
                f'Content-Disposition: form-data; name="apikey"\r\n\r\nhelloworld\r\n'
                f"--{boundary}\r\n"
                f'Content-Disposition: form-data; name="language"\r\n\r\neng\r\n'
                f"--{boundary}\r\n"
                f'Content-Disposition: form-data; name="isOverlayRequired"\r\n\r\nfalse\r\n'
                f"--{boundary}\r\n"
                f'Content-Disposition: form-data; name="file"; filename="{filename}"\r\n'
                f"Content-Type: application/octet-stream\r\n\r\n"
            ).encode("utf-8") + img_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")
            req = urllib.request.Request(
                "https://api.ocr.space/parse/image",
                data=body,
                headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
            )
            with urllib.request.urlopen(req, timeout=25) as resp:
                res = json.loads(resp.read().decode("utf-8", errors="ignore"))
                parsed = res.get("ParsedResults", [])
                if parsed:
                    return "\n".join(p.get("ParsedText", "") for p in parsed)
        except Exception as e:
            raise RuntimeError(
                "برای خواندن متن عکس، اتصال اینترنت (جهت OCR رایگان آنلاین) یا نصب Tesseract-OCR لازم است.\n"
                f"جزئیات: {e}"
            )
    return ""


def parse_text_to_cards(raw_text, default_tag=""):
    """تبدیل متن استخراج‌شده به جفت‌های (روی کارت، پشت کارت، تگ)"""
    cards = []
    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
    # الگوهای رایج جداکننده در یک خط: :: یا | یا -> یا تب یا مساوی
    sep_patterns = [r"\s*::\s*", r"\s*\|\s*", r"\s*->\s*", r"\t+", r"\s*=\s*"]

    unpaired = []
    for ln in lines:
        matched = False
        for pat in sep_patterns:
            parts = re.split(pat, ln, maxsplit=2)
            if len(parts) >= 2 and parts[0].strip() and parts[1].strip():
                front = parts[0].strip()
                back = parts[1].strip()
                tag = parts[2].strip() if len(parts) > 2 and parts[2].strip() else default_tag
                cards.append((front, back, tag))
                matched = True
                break
        if not matched:
            unpaired.append(ln)

    # اگر خطوط جداکننده نداشتند، هر دو خط متوالی (پرسش و پاسخ) یک کارت می‌شوند
    if not cards and len(unpaired) >= 2:
        for i in range(0, len(unpaired) - 1, 2):
            f = re.sub(r"^(سوال|پرسش|Q)\s*[:：\-]\s*", "", unpaired[i], flags=re.I)
            b = re.sub(r"^(پاسخ|جواب|A)\s*[:：\-]\s*", "", unpaired[i + 1], flags=re.I)
            if f and b:
                cards.append((f, b, default_tag))

    return cards


# ----------------------- مدل داده و بکاپ خودکار -----------------------
class Store:
    def __init__(self):
        self.cards = []
        self.stats = {"right": 0, "wrong": 0}
        self.categories = list(DEFAULT_CATEGORIES)
        self.settings = {"font_family": "Tahoma", "font_size": 11}
        self.load()
        self.auto_daily_backup()

    def load(self):
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    self.settings.update(json.load(f))
            except Exception:
                pass
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    d = json.load(f)
                self.cards = d.get("cards", [])
                self.stats = d.get("stats", {"right": 0, "wrong": 0})
                saved_cats = d.get("categories", [])
                for c in saved_cats:
                    if c and c not in self.categories:
                        self.categories.append(c)
            except Exception:
                pass

    def save_settings(self):
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def save(self):
        try:
            with open(DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "cards": self.cards,
                        "stats": self.stats,
                        "categories": self.categories,
                    },
                    f,
                    ensure_ascii=False,
                    indent=2,
                )
        except Exception as e:
            messagebox.showerror("خطا در ذخیره", str(e))

    def auto_daily_backup(self):
        """بکاپ خودکار روزانه در مسیر C:\LitnerBoxSajjadSohrabi\backups"""
        if not self.cards and not os.path.exists(DATA_FILE):
            return
        today_str = datetime.date.today().strftime("%Y-%m-%d")
        daily_dir = os.path.join(BACKUP_DIR, f"backup_{today_str}")
        if os.path.exists(daily_dir):
            return
        try:
            os.makedirs(daily_dir, exist_ok=True)
            if os.path.exists(DATA_FILE):
                shutil.copy2(DATA_FILE, os.path.join(daily_dir, "leitner_data.json"))
            if os.path.exists(ATTACH_DIR):
                shutil.copytree(
                    ATTACH_DIR,
                    os.path.join(daily_dir, "attachments"),
                    dirs_exist_ok=True,
                )
        except Exception:
            pass

    def due_cards(self, tag_filter="همه دسته‌ها"):
        t = now_ms()
        res = [c for c in self.cards if c["due"] <= t]
        if tag_filter and tag_filter != "همه دسته‌ها":
            res = [c for c in res if c.get("tag", "") == tag_filter]
        return res


# ----------------------- اپلیکیشن اصلی -----------------------
class LeitnerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.store = Store()
        self.session = None
        self.reset_armed = False
        self.pending_atts = []  # لیست دیکشنری‌ها: {"kind":..., "name":..., "src":...}

        self.app_font = self.store.settings.get("font_family", "Tahoma")
        self.app_font_size = int(self.store.settings.get("font_size", 11))

        self.title("جعبه لایتنر شخصی | مسیر: " + DATA_DIR)
        self.geometry("960x760")
        self.minsize(720, 600)
        self.configure(bg="#f7f7f8")

        self._build_ui()
        self.refresh_stats()
        self.render_idle()

    def fnt(self, delta=0, bold=False):
        size = max(8, self.app_font_size + delta)
        return (self.app_font, size, "bold") if bold else (self.app_font, size)

    # ---------------- ساخت رابط کاربری ----------------
    def _build_ui(self):
        for w in self.winfo_children():
            w.destroy()

        header = tk.Frame(self, bg="#f7f7f8")
        header.pack(fill="x", padx=16, pady=(12, 4))

        right_box = tk.Frame(header, bg="#f7f7f8")
        right_box.pack(side="right", anchor="e")
        tk.Label(
            right_box,
            text="جعبه لایتنر شخصی",
            font=self.fnt(5, True),
            bg="#f7f7f8",
            fg="#1a1a1a",
        ).pack(anchor="e")
        tk.Label(
            right_box,
            text=f"ذخیره در: {DATA_DIR}  |  بکاپ خودکار روزانه فعال",
            font=self.fnt(-2),
            bg="#f7f7f8",
            fg="#666",
        ).pack(anchor="e")

        stats = tk.Frame(header, bg="#f7f7f8")
        stats.pack(side="left")
        self.lbl_total = self._stat_box(stats, "کل کارت‌ها")
        self.lbl_due = self._stat_box(stats, "آماده مرور")
        self.lbl_ret = self._stat_box(stats, "تسلط")

        # تب‌های اصلی
        self.tabs = tk.Frame(self, bg="#f7f7f8")
        self.tabs.pack(fill="x", padx=16, pady=(6, 0))
        self.tab_buttons = {}
        tab_items = [
            ("review", "مرور"),
            ("boxes", "جعبه‌ها (۱ تا ۵)"),
            ("add", "افزودن کارت"),
            ("import_export", "ایمپورت / خروجی / OCR"),
            ("manage", "مدیریت و تنظیمات فونت"),
        ]
        for key, label in tab_items:
            b = tk.Button(
                self.tabs,
                text=label,
                relief="flat",
                bd=0,
                bg="#f7f7f8",
                fg="#666",
                font=self.fnt(-1),
                padx=12,
                pady=7,
                cursor="hand2",
                command=lambda k=key: self.switch_tab(k),
            )
            b.pack(side="right")
            self.tab_buttons[key] = b
        tk.Frame(self, bg="#e0e0e0", height=1).pack(fill="x", padx=16)

        self.content = tk.Frame(self, bg="#f7f7f8")
        self.content.pack(fill="both", expand=True, padx=16, pady=10)

        self.views = {
            "review": self._build_review(),
            "boxes": self._build_boxes(),
            "add": self._build_add(),
            "import_export": self._build_import_export(),
            "manage": self._build_manage(),
        }

        self.current_view = "review"
        self.switch_tab("review")

    def _stat_box(self, parent, label):
        f = tk.Frame(parent, bg="#f7f7f8", padx=8)
        f.pack(side="right")
        b = tk.Label(f, text="۰", font=self.fnt(3, True), bg="#f7f7f8", fg="#1a1a1a")
        b.pack()
        tk.Label(f, text=label, font=self.fnt(-3), bg="#f7f7f8", fg="#777").pack()
        return b

    # ---------------- صفحه مرور ----------------
    def _build_review(self):
        frame = tk.Frame(self.content, bg="#f7f7f8")

        # نوار انتخاب دسته‌بندی برای مرور
        filter_bar = tk.Frame(frame, bg="#ffffff", highlightbackground="#e0e0e0", highlightthickness=1)
        filter_bar.pack(fill="x", pady=(0, 8))
        tk.Label(filter_bar, text="فیلتر دسته‌بندی (تگ):", font=self.fnt(-1), bg="#ffffff", fg="#444").pack(
            side="right", padx=10, pady=6
        )
        self.review_cat_var = tk.StringVar(value="همه دسته‌ها")
        self.review_cat_combo = ttk.Combobox(
            filter_bar,
            textvariable=self.review_cat_var,
            values=["همه دسته‌ها"] + self.store.categories,
            state="readonly",
            width=36,
            justify="right",
            font=self.fnt(-1),
        )
        self.review_cat_combo.pack(side="right", padx=6, pady=6)
        self.review_cat_combo.bind("<<ComboboxSelected>>", lambda e: self.render_idle())

        self.review_idle = tk.Frame(frame, bg="#f7f7f8")
        self.review_idle.pack(fill="both", expand=True)

        self.review_run = tk.Frame(frame, bg="#f7f7f8")

        self.prog_txt = tk.Label(
            self.review_run, text="", font=self.fnt(-2), bg="#f7f7f8", fg="#888", anchor="e"
        )
        self.prog_txt.pack(fill="x")
        self.prog_bar = ttk.Progressbar(self.review_run, mode="determinate")
        self.prog_bar.pack(fill="x", pady=(2, 10))

        self.card_frame = tk.Frame(
            self.review_run,
            bg="#ffffff",
            highlightbackground="#e0e0e0",
            highlightthickness=1,
            bd=0,
        )
        self.card_frame.pack(fill="both", expand=True, pady=4)
        self.card_frame.configure(height=240)
        self.card_frame.pack_propagate(False)

        self.f_tag = tk.Label(self.card_frame, text="", font=self.fnt(-1, True), bg="#ffffff", fg="#2563eb")
        self.f_tag.pack(pady=(14, 4))
        self.f_text = tk.Label(
            self.card_frame,
            text="",
            font=self.fnt(3),
            bg="#ffffff",
            fg="#1a1a1a",
            wraplength=760,
            justify="center",
        )
        self.f_text.pack(expand=True, padx=24)
        self.f_hint = tk.Label(
            self.card_frame,
            text="برای دیدن پاسخ دکمهٔ «نمایش پاسخ» را بزنید",
            font=self.fnt(-2),
            bg="#ffffff",
            fg="#888",
        )
        self.f_hint.pack(pady=(4, 14))

        self.att_row = tk.Frame(self.review_run, bg="#f7f7f8")

        self.btn_show = tk.Button(
            self.review_run,
            text="نمایش پاسخ",
            font=self.fnt(0, True),
            bg="#1a1a1a",
            fg="#fff",
            relief="flat",
            padx=24,
            pady=7,
            cursor="hand2",
            command=self.show_answer,
        )
        self.btn_show.pack(pady=8)

        self.answer_row = tk.Frame(self.review_run, bg="#f7f7f8")
        self.btn_wrong = tk.Button(
            self.answer_row,
            text="پاسخ اشتباه · بازگشت به جعبه ۱",
            font=self.fnt(-1, True),
            bg="#ffffff",
            fg="#c02626",
            relief="flat",
            padx=16,
            pady=7,
            cursor="hand2",
            highlightbackground="#e3b3b3",
            highlightthickness=1,
            command=self.answer_wrong,
        )
        self.btn_wrong.pack(side="right", padx=6)
        self.btn_right = tk.Button(
            self.answer_row,
            text="پاسخ درست · انتقال به جعبه بعدی",
            font=self.fnt(-1, True),
            bg="#15803d",
            fg="#fff",
            relief="flat",
            padx=16,
            pady=7,
            cursor="hand2",
            command=self.answer_right,
        )
        self.btn_right.pack(side="right", padx=6)

        tk.Button(
            self.review_run,
            text="پایان جلسه",
            font=self.fnt(-2),
            bg="#f7f7f8",
            fg="#555",
            relief="flat",
            cursor="hand2",
            command=self.end_session,
        ).pack(pady=6)

        self.review_done = tk.Frame(frame, bg="#f7f7f8")
        self.done_label = tk.Label(
            self.review_done, text="", font=self.fnt(2, True), bg="#f7f7f8", fg="#1a1a1a"
        )
        self.done_label.pack(pady=40)
        tk.Button(
            self.review_done,
            text="بازگشت",
            font=self.fnt(0),
            bg="#1a1a1a",
            fg="#fff",
            relief="flat",
            padx=24,
            pady=6,
            cursor="hand2",
            command=self.render_idle,
        ).pack()

        return frame

    # ---------------- صفحه جعبه‌ها ----------------
    def _build_boxes(self):
        frame = tk.Frame(self.content, bg="#f7f7f8")
        self.boxes_grid = tk.Frame(frame, bg="#f7f7f8")
        self.boxes_grid.pack(fill="x")
        self.box_buttons = []
        for i in range(1, 6):
            b = tk.Frame(
                self.boxes_grid,
                bg="#ffffff",
                highlightbackground="#e0e0e0",
                highlightthickness=1,
                cursor="hand2",
            )
            b.grid(row=0, column=i - 1, padx=4, pady=4, sticky="nsew")
            self.boxes_grid.columnconfigure(i - 1, weight=1)
            num = tk.Label(b, text=f"جعبه {fa(i)}", font=self.fnt(0, True), bg="#1a1a1a", fg="#fff", padx=8)
            num.pack(pady=(10, 6))
            cnt = tk.Label(b, text="۰", font=self.fnt(3, True), bg="#ffffff", fg="#1a1a1a")
            cnt.pack()
            lbl = tk.Label(b, text=LABELS[i - 1], font=self.fnt(-2), bg="#ffffff", fg="#777")
            lbl.pack(pady=(0, 4))
            due = tk.Label(b, text="", font=self.fnt(-2), bg="#ffffff", fg="#92600a")
            due.pack(pady=(0, 10))
            for w in (b, num, cnt, lbl, due):
                w.bind("<Button-1>", lambda e, n=i: self.show_box_cards(n))
            self.box_buttons.append((b, num, cnt, lbl, due))

        self.box_list = tk.Frame(frame, bg="#f7f7f8")
        self.box_list.pack(fill="both", expand=True, pady=(8, 0))
        return frame

    # ---------------- صفحه افزودن کارت ----------------
    def _build_add(self):
        frame = tk.Frame(self.content, bg="#f7f7f8")
        panel = tk.Frame(frame, bg="#ffffff", highlightbackground="#e0e0e0", highlightthickness=1)
        panel.pack(fill="both", expand=True, pady=4)

        tk.Label(panel, text="روی کارت (پرسش / عنوان / لغت):", font=self.fnt(-1, True), bg="#ffffff", fg="#444", anchor="e").pack(
            fill="x", padx=12, pady=(10, 2)
        )
        self.in_front = tk.Text(panel, height=3, font=self.fnt(0), wrap="word")
        self.in_front.pack(fill="x", padx=12)

        tk.Label(panel, text="پشت کارت (پاسخ / توضیح / معنی):", font=self.fnt(-1, True), bg="#ffffff", fg="#444", anchor="e").pack(
            fill="x", padx=12, pady=(8, 2)
        )
        self.in_back = tk.Text(panel, height=3, font=self.fnt(0), wrap="word")
        self.in_back.pack(fill="x", padx=12)

        # انتخاب دسته‌بندی (تگ)
        cat_row = tk.Frame(panel, bg="#ffffff")
        cat_row.pack(fill="x", padx=12, pady=(10, 2))
        tk.Label(cat_row, text="دسته‌بندی موضوعی (تگ):", font=self.fnt(-1, True), bg="#ffffff", fg="#444").pack(
            side="right"
        )
        self.in_tag_var = tk.StringVar(value=self.store.categories[0])
        self.in_tag_combo = ttk.Combobox(
            cat_row,
            textvariable=self.in_tag_var,
            values=self.store.categories,
            width=38,
            justify="right",
            font=self.fnt(-1),
        )
        self.in_tag_combo.pack(side="right", padx=8)

        # پیوست فایل و لینک منبع
        att_head = tk.Frame(panel, bg="#ffffff")
        att_head.pack(fill="x", padx=12, pady=(10, 4))
        tk.Label(
            att_head,
            text="پیوست‌ها (PNG, JPG, GIF, BMP, WEBP, Excel, CSV, Word, PDF, HTML, TXT):",
            font=self.fnt(-2, True),
            bg="#ffffff",
            fg="#444",
        ).pack(side="right")

        tk.Button(
            att_head,
            text="انتخاب فایل (تکی/دسته‌جمعی)…",
            font=self.fnt(-2),
            bg="#2563eb",
            fg="#fff",
            relief="flat",
            cursor="hand2",
            padx=10,
            pady=3,
            command=self.pick_attachments,
        ).pack(side="left")

        link_row = tk.Frame(panel, bg="#ffffff")
        link_row.pack(fill="x", padx=12, pady=(4, 4))
        tk.Label(link_row, text="افزودن لینک منبع (URL):", font=self.fnt(-2), bg="#ffffff", fg="#555").pack(side="right")
        self.in_link = tk.Entry(link_row, font=self.fnt(-1))
        self.in_link.pack(side="right", fill="x", expand=True, padx=6)
        tk.Button(
            link_row,
            text="+ ثبت لینک",
            font=self.fnt(-2),
            bg="#f3f4f6",
            fg="#1a1a1a",
            relief="flat",
            highlightbackground="#d1d5db",
            highlightthickness=1,
            cursor="hand2",
            padx=8,
            pady=2,
            command=self.add_link_attachment,
        ).pack(side="left")

        self.att_list = tk.Frame(panel, bg="#fafafa", highlightbackground="#eee", highlightthickness=1)
        self.att_list.pack(fill="x", padx=12, pady=4)
        self.render_pending_atts()

        row = tk.Frame(panel, bg="#ffffff")
        row.pack(fill="x", padx=12, pady=12)
        tk.Button(
            row,
            text="ذخیره کارت در جعبه ۱",
            font=self.fnt(0, True),
            bg="#1a1a1a",
            fg="#fff",
            relief="flat",
            padx=22,
            pady=7,
            cursor="hand2",
            command=self.add_card,
        ).pack(side="right")
        self.add_msg = tk.Label(row, text="", font=self.fnt(-1), bg="#ffffff", fg="#15803d")
        self.add_msg.pack(side="right", padx=12)

        for w in (self.in_front, self.in_back):
            w.bind("<Control-Return>", lambda e: self.add_card())
        return frame

    # ---------------- صفحه ایمپورت، تبدیل خودکار و خروجی (Export) ----------------
    def _build_import_export(self):
        frame = tk.Frame(self.content, bg="#f7f7f8")

        # انتخاب دسته‌بندی پیش‌فرض برای ایمپورت
        top_cat = tk.Frame(frame, bg="#ffffff", highlightbackground="#e0e0e0", highlightthickness=1)
        top_cat.pack(fill="x", pady=(0, 8))
        tk.Label(
            top_cat,
            text="دسته‌بندی پیش‌فرض برای کارت‌های ایمپورت‌شده:",
            font=self.fnt(-1, True),
            bg="#ffffff",
            fg="#333",
        ).pack(side="right", padx=10, pady=8)
        self.imp_cat_var = tk.StringVar(value=self.store.categories[0])
        ttk.Combobox(
            top_cat,
            textvariable=self.imp_cat_var,
            values=self.store.categories,
            width=36,
            justify="right",
            font=self.fnt(-1),
        ).pack(side="right", padx=6, pady=8)

        # بخش ۱: ایمپورت دسته‌جمعی و تبدیل خودکار متن به کارت
        imp_box = tk.LabelFrame(
            frame,
            text=" ۱. ایمپورت تکی و دسته‌جمعی و تبدیل خودکار به کارت ",
            font=self.fnt(0, True),
            bg="#ffffff",
            fg="#1a1a1a",
            padx=12,
            pady=10,
        )
        imp_box.pack(fill="x", pady=6)

        tk.Label(
            imp_box,
            text="• فایل‌های جدول (Excel / CSV): ستون اول = روی کارت، ستون دوم = پشت کارت، ستون سوم (اختیاری) = دسته‌بندی.\n"
            "• فایل‌های متنی و تصویری (Word, PDF, HTML, TXT و تصاویر PNG/JPG/GIF/BMP/WEBP): برنامه متن را می‌خواند و خطوط دارای جداکننده (:: یا | یا -> یا =) یا جفت خطوط پرسش/پاسخ را خودکار به کارت تبدیل می‌کند.",
            font=self.fnt(-2),
            bg="#ffffff",
            fg="#555",
            justify="right",
        ).pack(anchor="e", pady=(0, 8))

        btn_row1 = tk.Frame(imp_box, bg="#ffffff")
        btn_row1.pack(fill="x")
        tk.Button(
            btn_row1,
            text="ایمپورت جدول (Excel / CSV)",
            font=self.fnt(-1, True),
            bg="#1a1a1a",
            fg="#fff",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.import_sheet,
        ).pack(side="right", padx=4)

        tk.Button(
            btn_row1,
            text="تبدیل خودکار فایل متنی / Word / PDF / HTML به کارت",
            font=self.fnt(-1, True),
            bg="#2563eb",
            fg="#fff",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=lambda: self.import_documents_or_images(mode="doc"),
        ).pack(side="right", padx=4)

        tk.Button(
            btn_row1,
            text="خواندن متن از تصاویر (PNG/JPG/GIF/BMP/WEBP) و تبدیل به کارت",
            font=self.fnt(-1, True),
            bg="#0d9488",
            fg="#fff",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=lambda: self.import_documents_or_images(mode="img"),
        ).pack(side="right", padx=4)

        # بخش ۲: خروجی گرفتن (Export) تکی و دسته‌جمعی
        exp_box = tk.LabelFrame(
            frame,
            text=" ۲. خروجی گرفتن (Export) تکی و دسته‌جمعی برای پشتیبان‌گیری ",
            font=self.fnt(0, True),
            bg="#ffffff",
            fg="#1a1a1a",
            padx=12,
            pady=10,
        )
        exp_box.pack(fill="x", pady=8)

        scope_row = tk.Frame(exp_box, bg="#ffffff")
        scope_row.pack(fill="x", pady=(0, 8))
        tk.Label(scope_row, text="محدوده خروجی:", font=self.fnt(-1, True), bg="#ffffff").pack(side="right")
        self.exp_scope_var = tk.StringVar(value="all")
        tk.Radiobutton(
            scope_row, text="همه کارت‌ها (دسته‌جمعی)", variable=self.exp_scope_var, value="all", bg="#ffffff", font=self.fnt(-1)
        ).pack(side="right", padx=8)
        tk.Radiobutton(
            scope_row,
            text="فقط دسته‌بندی انتخاب‌شده در بالا",
            variable=self.exp_scope_var,
            value="cat",
            bg="#ffffff",
            font=self.fnt(-1),
        ).pack(side="right", padx=8)
        tk.Radiobutton(
            scope_row,
            text="فقط یک کارت تکی (اولین کارت یا انتخابی)",
            variable=self.exp_scope_var,
            value="single",
            bg="#ffffff",
            font=self.fnt(-1),
        ).pack(side="right", padx=8)

        doc_exp_row = tk.Frame(exp_box, bg="#ffffff")
        doc_exp_row.pack(fill="x", pady=4)
        tk.Label(doc_exp_row, text="خروجی فایل‌های سند و جدول:", font=self.fnt(-2, True), bg="#ffffff", fg="#444").pack(
            side="right", padx=(0, 8)
        )
        for fmt_label, fmt_key in [
            ("Excel (.xlsx)", "xlsx"),
            ("CSV (.csv)", "csv"),
            ("Word (.docx)", "docx"),
            ("PDF (.pdf)", "pdf"),
            ("HTML (.html)", "html"),
            ("متن (.txt)", "txt"),
        ]:
            tk.Button(
                doc_exp_row,
                text=fmt_label,
                font=self.fnt(-2),
                bg="#f3f4f6",
                fg="#1a1a1a",
                relief="flat",
                highlightbackground="#ccc",
                highlightthickness=1,
                padx=10,
                pady=4,
                cursor="hand2",
                command=lambda k=fmt_key: self.export_cards(k),
            ).pack(side="right", padx=3)

        img_exp_row = tk.Frame(exp_box, bg="#ffffff")
        img_exp_row.pack(fill="x", pady=(8, 2))
        tk.Label(img_exp_row, text="خروجی به تصویر (با فونت انتخابی):", font=self.fnt(-2, True), bg="#ffffff", fg="#444").pack(
            side="right", padx=(0, 8)
        )
        for ext in ("PNG", "JPG", "GIF", "BMP", "WEBP"):
            tk.Button(
                img_exp_row,
                text=ext,
                font=self.fnt(-2, True),
                bg="#1a1a1a",
                fg="#fff",
                relief="flat",
                padx=12,
                pady=4,
                cursor="hand2",
                command=lambda e=ext.lower(): self.export_cards(e),
            ).pack(side="right", padx=3)

        return frame

    # ---------------- صفحه مدیریت و فونت‌ها ----------------
    def _build_manage(self):
        frame = tk.Frame(self.content, bg="#f7f7f8")

        # تنظیمات فونت از C:\Windows\Fonts
        font_bar = tk.Frame(frame, bg="#ffffff", highlightbackground="#e0e0e0", highlightthickness=1)
        font_bar.pack(fill="x", pady=(0, 8))
        tk.Label(
            font_bar,
            text="انتخاب فونت سیستم (C:\\Windows\\Fonts):",
            font=self.fnt(-1, True),
            bg="#ffffff",
            fg="#333",
        ).pack(side="right", padx=8, pady=6)

        sys_fonts = sorted(set(tkfont.families()))
        self.font_var = tk.StringVar(value=self.app_font)
        font_combo = ttk.Combobox(font_bar, textvariable=self.font_var, values=sys_fonts, width=26, font=self.fnt(-1))
        font_combo.pack(side="right", padx=4, pady=6)

        tk.Label(font_bar, text="اندازه:", font=self.fnt(-1), bg="#ffffff").pack(side="right", padx=(8, 2))
        self.size_var = tk.IntVar(value=self.app_font_size)
        tk.Spinbox(font_bar, from_=8, to=22, textvariable=self.size_var, width=4, font=self.fnt(-1)).pack(
            side="right", padx=4
        )

        tk.Button(
            font_bar,
            text="اعمال فونت",
            font=self.fnt(-2, True),
            bg="#1a1a1a",
            fg="#fff",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.apply_font_settings,
        ).pack(side="right", padx=6)

        # فیلتر و ریست
        top = tk.Frame(frame, bg="#f7f7f8")
        top.pack(fill="x", pady=(0, 6))
        self.man_count = tk.Label(top, text="", font=self.fnt(-1), bg="#f7f7f8", fg="#555")
        self.man_count.pack(side="right")

        self.man_filter_var = tk.StringVar(value="همه دسته‌ها")
        man_combo = ttk.Combobox(
            top,
            textvariable=self.man_filter_var,
            values=["همه دسته‌ها"] + self.store.categories,
            state="readonly",
            width=32,
            justify="right",
            font=self.fnt(-2),
        )
        man_combo.pack(side="right", padx=10)
        man_combo.bind("<<ComboboxSelected>>", lambda e: self.render_manage())

        self.btn_reset = tk.Button(
            top,
            text="حذف همه کارت‌ها",
            font=self.fnt(-2),
            bg="#ffffff",
            fg="#c02626",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
            highlightbackground="#e3b3b3",
            highlightthickness=1,
            command=self.reset_all,
        )
        self.btn_reset.pack(side="left")

        tk.Button(
            top,
            text="بکاپ فوری اکنون",
            font=self.fnt(-2),
            bg="#15803d",
            fg="#fff",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.manual_backup_now,
        ).pack(side="left", padx=6)

        canvas = tk.Canvas(frame, bg="#f7f7f8", highlightthickness=0)
        scroll = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        self.man_inner = tk.Frame(canvas, bg="#f7f7f8")
        self.man_inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.man_inner, anchor="ne")
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="right", fill="both", expand=True)
        scroll.pack(side="left", fill="y")
        return frame

    def apply_font_settings(self):
        self.app_font = self.font_var.get().strip() or "Tahoma"
        self.app_font_size = int(self.size_var.get())
        self.store.settings["font_family"] = self.app_font
        self.store.settings["font_size"] = self.app_font_size
        self.store.save_settings()
        self._build_ui()
        self.refresh_stats()
        self.switch_tab("manage")
        messagebox.showinfo("فونت", f"فونت برنامه به «{self.app_font}» تغییر یافت.")

    def manual_backup_now(self):
        ts = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        bdir = os.path.join(BACKUP_DIR, f"manual_{ts}")
        os.makedirs(bdir, exist_ok=True)
        if os.path.exists(DATA_FILE):
            shutil.copy2(DATA_FILE, os.path.join(bdir, "leitner_data.json"))
        if os.path.exists(ATTACH_DIR):
            shutil.copytree(ATTACH_DIR, os.path.join(bdir, "attachments"), dirs_exist_ok=True)
        messagebox.showinfo("بکاپ", f"نسخه پشتیبان با موفقیت در مسیر زیر ذخیره شد:\n{bdir}")

    # ---------------- ناوبری ----------------
    def switch_tab(self, key):
        for k, b in self.tab_buttons.items():
            if k == key:
                b.configure(bg="#ffffff", fg="#1a1a1a", font=self.fnt(-1, True))
            else:
                b.configure(bg="#f7f7f8", fg="#666", font=self.fnt(-1))
        for v in self.views.values():
            v.pack_forget()
        self.views[key].pack(fill="both", expand=True)
        self.current_view = key
        if key == "boxes":
            self.render_boxes()
        elif key == "manage":
            self.render_manage()
        elif key == "review" and not self.session:
            self.render_idle()

    def refresh_stats(self):
        self.lbl_total.configure(text=fa(len(self.store.cards)))
        self.lbl_due.configure(text=fa(len(self.store.due_cards())))
        t = self.store.stats["right"] + self.store.stats["wrong"]
        self.lbl_ret.configure(text=(fa(round(self.store.stats["right"] / t * 100)) + "٪") if t else "—")

    # ---------------- پیوست‌ها و لینک ----------------
    def pick_attachments(self):
        paths = filedialog.askopenfilenames(
            title="انتخاب فایل‌های پیوست (تکی یا دسته‌جمعی)",
            filetypes=[
                (
                    "همه فایل‌های مجاز",
                    "*.png *.jpg *.jpeg *.gif *.bmp *.webp *.xlsx *.xls *.csv *.docx *.doc *.pdf *.html *.htm *.txt",
                ),
                ("تصاویر", "*.png *.jpg *.jpeg *.gif *.bmp *.webp"),
                ("اسناد و جداول", "*.xlsx *.xls *.csv *.docx *.doc *.pdf *.html *.htm *.txt"),
                ("همه فایل‌ها", "*.*"),
            ],
        )
        for p in paths:
            if p and not any(x.get("src") == p for x in self.pending_atts):
                self.pending_atts.append(
                    {"kind": guess_kind(p), "name": os.path.basename(p), "src": p}
                )
        self.render_pending_atts()

    def add_link_attachment(self):
        url = self.in_link.get().strip()
        if not url:
            return
        if not url.startswith(("http://", "https://")):
            url = "https://" + url
        self.pending_atts.append({"kind": "link", "name": url, "url": url})
        self.in_link.delete(0, "end")
        self.render_pending_atts()

    def render_pending_atts(self):
        for w in self.att_list.winfo_children():
            w.destroy()
        if not self.pending_atts:
            tk.Label(self.att_list, text="پیوست یا لینکی اضافه نشده است.", font=self.fnt(-2), bg="#fafafa", fg="#999").pack(
                anchor="e", padx=6, pady=4
            )
            return
        for i, item in enumerate(self.pending_atts):
            row = tk.Frame(self.att_list, bg="#fafafa")
            row.pack(fill="x", pady=1, padx=4)
            lbl_txt = f"[{KIND_LABEL.get(item['kind'], 'فایل')}] {item['name']}"
            tk.Label(row, text=lbl_txt, font=self.fnt(-2), bg="#fafafa", fg="#333").pack(side="right")
            tk.Button(
                row,
                text="حذف",
                font=self.fnt(-3),
                bg="#fafafa",
                fg="#c02626",
                relief="flat",
                cursor="hand2",
                command=lambda idx=i: self.remove_pending(idx),
            ).pack(side="left")

    def remove_pending(self, idx):
        if 0 <= idx < len(self.pending_atts):
            del self.pending_atts[idx]
        self.render_pending_atts()

    def save_attachments(self, card_id, items):
        saved = []
        for it in items:
            if it.get("kind") == "link":
                saved.append({"kind": "link", "name": it["name"], "url": it["url"]})
                continue
            src = it.get("src", "")
            if not src or not os.path.exists(src):
                continue
            base = os.path.basename(src)
            dest_name = f"{card_id}_{safe_name(base)}"
            dest = os.path.join(ATTACH_DIR, dest_name)
            try:
                shutil.copy2(src, dest)
                saved.append(
                    {
                        "kind": guess_kind(base),
                        "name": base,
                        "file": os.path.join("attachments", dest_name),
                    }
                )
            except Exception:
                pass
        return saved

    def open_attachment(self, att):
        if att.get("kind") == "link":
            webbrowser.open(att.get("url", att.get("name", "")))
            return
        p = os.path.join(DATA_DIR, att.get("file", ""))
        if not os.path.exists(p):
            messagebox.showwarning("پیوست", "فایل پیوست پیدا نشد:\n" + p)
            return
        if att.get("kind") == "image" and HAS_PIL:
            self.show_image(p, att.get("name", ""))
            return
        opener = getattr(os, "startfile", None)
        if opener:
            try:
                opener(p)
                return
            except Exception:
                pass
        webbrowser.open("file:///" + p.replace("\\", "/"))

    def show_image(self, path, name):
        try:
            win = tk.Toplevel(self)
            win.title("پیش‌نمایش تصویر - " + name)
            win.configure(bg="#f7f7f8")
            img = Image.open(path)
            img.thumbnail((820, 620))
            photo = ImageTk.PhotoImage(img)
            lbl = tk.Label(win, image=photo, bg="#f7f7f8")
            lbl.image = photo
            lbl.pack(padx=12, pady=12)
        except Exception as e:
            messagebox.showerror("خطا در نمایش عکس", str(e))

    def render_card_atts(self, card):
        for w in self.att_row.winfo_children():
            w.destroy()
        atts = card.get("attachments", [])
        if not atts:
            self.att_row.pack_forget()
            return
        tk.Label(self.att_row, text="پیوست‌ها و منابع:", font=self.fnt(-2, True), bg="#f7f7f8", fg="#555").pack(
            side="right", padx=(4, 0)
        )
        for a in atts:
            title = a.get("name", "")
            if len(title) > 32:
                title = title[:29] + "..."
            tk.Button(
                self.att_row,
                text=f"{KIND_LABEL.get(a.get('kind'), 'فایل')} · {title}",
                font=self.fnt(-2),
                bg="#ffffff",
                fg="#1a1a1a",
                relief="flat",
                cursor="hand2",
                highlightbackground="#d0d0d0",
                highlightthickness=1,
                padx=8,
                pady=2,
                command=lambda x=a: self.open_attachment(x),
            ).pack(side="right", padx=3)
        self.att_row.pack(fill="x", pady=(6, 0))

    # ---------------- افزودن کارت جدید ----------------
    def add_card(self):
        front = self.in_front.get("1.0", "end").strip()
        back = self.in_back.get("1.0", "end").strip()
        tag = self.in_tag_var.get().strip()
        if not front or not back:
            messagebox.showwarning("خطا", "لطفاً هم روی کارت و هم پشت کارت را پر کنید.")
            return
        if tag and tag not in self.store.categories:
            self.store.categories.append(tag)

        t = now_ms()
        cid = f"c{t}_{random.randint(1000, 9999)}"
        saved_atts = self.save_attachments(cid, self.pending_atts)
        self.store.cards.append(
            {
                "id": cid,
                "front": front,
                "back": back,
                "tag": tag,
                "attachments": saved_atts,
                "box": 1,
                "due": t,
                "created": t,
            }
        )
        self.store.save()
        self.in_front.delete("1.0", "end")
        self.in_back.delete("1.0", "end")
        self.pending_atts = []
        self.render_pending_atts()
        self.refresh_stats()
        self.add_msg.configure(text="✓ کارت در جعبه ۱ ذخیره شد.")
        self.after(2500, lambda: self.add_msg.configure(text=""))

    # ---------------- ایمپورت Excel/CSV ----------------
    def import_sheet(self):
        paths = filedialog.askopenfilenames(
            title="انتخاب فایل‌های Excel یا CSV",
            filetypes=[("Excel یا CSV", "*.xlsx *.csv")],
        )
        if not paths:
            return
        default_tag = self.imp_cat_var.get().strip()
        added = 0
        for path in paths:
            rows = []
            try:
                if path.lower().endswith(".csv"):
                    with open(path, encoding="utf-8-sig") as f:
                        rows = list(csv.reader(f))
                else:
                    if not HAS_XLSX:
                        messagebox.showwarning("خطا", "کتابخانه openpyxl در نسخه exe نصب نشده است.")
                        return
                    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                    ws = wb.active
                    rows = [list(r) for r in ws.iter_rows(values_only=True)]
                    wb.close()
            except Exception as e:
                messagebox.showerror("خطا در خواندن فایل", f"{os.path.basename(path)}:\n{e}")
                continue

            first = True
            for r in rows:
                if not r or len(r) < 2:
                    continue
                front = str(r[0]).strip() if r[0] is not None else ""
                back = str(r[1]).strip() if r[1] is not None else ""
                tag = str(r[2]).strip() if len(r) > 2 and r[2] is not None and str(r[2]).strip() else default_tag
                if not front or not back:
                    continue
                if first:
                    first = False
                    if (front.lower(), back.lower()) in [
                        ("front", "back"),
                        ("question", "answer"),
                        ("پرسش", "پاسخ"),
                        ("کلمه", "معنی"),
                        ("واژه", "معنی"),
                    ]:
                        continue
                t = now_ms()
                self.store.cards.append(
                    {
                        "id": f"c{t}_{random.randint(1000, 9999)}",
                        "front": front,
                        "back": back,
                        "tag": tag,
                        "attachments": [],
                        "box": 1,
                        "due": t,
                        "created": t,
                    }
                )
                added += 1

        self.store.save()
        self.refresh_stats()
        messagebox.showinfo("ایمپورت موفق", f"تعداد {fa(added)} کارت به جعبه ۱ اضافه شد.")

    # ---------------- تبدیل خودکار Word/PDF/HTML/TXT/تصاویر به کارت ----------------
    def import_documents_or_images(self, mode="doc"):
        if mode == "img":
            ftypes = [("تصاویر", "*.png *.jpg *.jpeg *.gif *.bmp *.webp")]
            title = "انتخاب تصاویر (تکی یا دسته‌جمعی) برای استخراج متن و ساخت کارت"
        else:
            ftypes = [("اسناد متنی", "*.docx *.pdf *.html *.htm *.txt")]
            title = "انتخاب فایل‌های Word / PDF / HTML / TXT برای تبدیل خودکار به کارت"

        paths = filedialog.askopenfilenames(title=title, filetypes=ftypes)
        if not paths:
            return

        default_tag = self.imp_cat_var.get().strip()
        added = 0
        for p in paths:
            try:
                raw_text = extract_text_from_file(p)
                pairs = parse_text_to_cards(raw_text, default_tag=default_tag)
                for front, back, tag in pairs:
                    t = now_ms()
                    cid = f"c{t}_{random.randint(1000, 9999)}"
                    # فایل منبع را هم به کارت پیوست می‌کنیم تا مرجع محفوظ بماند
                    atts = self.save_attachments(cid, [{"kind": guess_kind(p), "name": os.path.basename(p), "src": p}])
                    self.store.cards.append(
                        {
                            "id": cid,
                            "front": front,
                            "back": back,
                            "tag": tag,
                            "attachments": atts,
                            "box": 1,
                            "due": t,
                            "created": t,
                        }
                    )
                    added += 1
            except Exception as e:
                messagebox.showerror("خطا در پردازش فایل", f"{os.path.basename(p)}:\n{e}")

        self.store.save()
        self.refresh_stats()
        messagebox.showinfo(
            "تبدیل خودکار به کارت",
            f"تعداد {fa(added)} کارت از فایل‌های انتخاب‌شده استخراج و در جعبه ۱ ذخیره شد.",
        )

    # ---------------- خروجی گرفتن (Export) به تمام فرمت‌ها ----------------
    def _get_export_cards(self):
        scope = self.exp_scope_var.get()
        if scope == "cat":
            cat = self.imp_cat_var.get().strip()
            return [c for c in self.store.cards if c.get("tag") == cat]
        if scope == "single":
            if not self.store.cards:
                return []
            # پنجره کوچک انتخاب کارت تکی
            win = tk.Toplevel(self)
            win.title("انتخاب کارت تکی برای خروجی")
            win.geometry("520x380")
            lb = tk.Listbox(win, font=self.fnt(-1))
            lb.pack(fill="both", expand=True, padx=10, pady=10)
            for idx, c in enumerate(self.store.cards):
                lb.insert("end", f"{idx+1}. [{c.get('tag','')}] {c['front'][:55]}")
            lb.selection_set(0)
            chosen = []

            def confirm():
                sel = lb.curselection()
                if sel:
                    chosen.append(self.store.cards[sel[0]])
                win.destroy()

            tk.Button(win, text="تایید و ادامه", font=self.fnt(-1, True), bg="#1a1a1a", fg="#fff", command=confirm).pack(
                pady=8
            )
            self.wait_window(win)
            return chosen
        return list(self.store.cards)

    def export_cards(self, fmt):
        cards = self._get_export_cards()
        if not cards:
            messagebox.showwarning("خروجی", "کارتی برای خروجی گرفتن وجود ندارد.")
            return

        # خروجی تصویری (PNG, JPG, GIF, BMP, WEBP)
        if fmt in ("png", "jpg", "gif", "bmp", "webp"):
            if not HAS_PIL:
                messagebox.showerror("خطا", "کتابخانه Pillow برای ساخت تصویر نصب نیست.")
                return
            out_dir = filedialog.askdirectory(title=f"انتخاب پوشه برای ذخیره تصاویر {fmt.upper()}")
            if not out_dir:
                return
            font_path = resolve_font_file(self.app_font)
            try:
                pil_font = ImageFont.truetype(font_path, 24) if font_path else ImageFont.load_default()
                pil_font_small = ImageFont.truetype(font_path, 17) if font_path else ImageFont.load_default()
            except Exception:
                pil_font = ImageFont.load_default()
                pil_font_small = ImageFont.load_default()

            for idx, c in enumerate(cards, start=1):
                img = Image.new("RGB", (900, 540), color=(255, 255, 255))
                draw = ImageDraw.Draw(img)
                draw.rectangle([15, 15, 885, 525], outline=(37, 99, 235), width=3)
                header_txt = prepare_rtl_text(f"دسته‌بندی: {c.get('tag', '-')}  |  جعبه {c['box']}")
                draw.text((450, 45), header_txt, fill=(37, 99, 235), font=pil_font_small, anchor="mm")

                q_lines = textwrap.wrap(c["front"], width=48)
                y = 130
                for line in q_lines[:4]:
                    draw.text((450, y), prepare_rtl_text(line), fill=(20, 20, 20), font=pil_font, anchor="mm")
                    y += 36

                draw.line([80, 290, 820, 290], fill=(210, 210, 210), width=2)

                a_lines = textwrap.wrap(c["back"], width=48)
                y = 335
                for line in a_lines[:4]:
                    draw.text((450, y), prepare_rtl_text(line), fill=(21, 128, 61), font=pil_font, anchor="mm")
                    y += 36

                fname = os.path.join(out_dir, f"LeitnerCard_{idx}_{c['id']}.{fmt}")
                save_fmt = "JPEG" if fmt == "jpg" else fmt.upper()
                img.save(fname, format=save_fmt)

            messagebox.showinfo("خروجی تصویری", f"{fa(len(cards))} تصویر با فرمت {fmt.upper()} ذخیره شد.")
            return

        # خروجی فایل‌های متنی / جدول / سند
        ext_map = {
            "xlsx": ("Excel", "*.xlsx"),
            "csv": ("CSV", "*.csv"),
            "docx": ("Word", "*.docx"),
            "pdf": ("PDF", "*.pdf"),
            "html": ("HTML", "*.html"),
            "txt": ("Text", "*.txt"),
        }
        label, pattern = ext_map[fmt]
        save_path = filedialog.asksaveasfilename(
            title=f"ذخیره خروجی {label}",
            defaultextension=f".{fmt}",
            filetypes=[(label, pattern)],
            initialfile=f"Leitner_Backup_{datetime.date.today()}.{fmt}",
        )
        if not save_path:
            return

        try:
            if fmt == "csv":
                with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
                    w = csv.writer(f)
                    w.writerow(["پرسش (Front)", "پاسخ (Back)", "دسته‌بندی (Tag)", "شماره جعبه", "لینک‌ها و پیوست‌ها"])
                    for c in cards:
                        atts = " | ".join(a.get("name", "") for a in c.get("attachments", []))
                        w.writerow([c["front"], c["back"], c.get("tag", ""), c["box"], atts])

            elif fmt == "xlsx":
                if not HAS_XLSX:
                    raise RuntimeError("کتابخانه openpyxl نصب نیست.")
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "LeitnerCards"
                ws.append(["پرسش (Front)", "پاسخ (Back)", "دسته‌بندی (Tag)", "شماره جعبه", "لینک‌ها و پیوست‌ها"])
                for c in cards:
                    atts = " | ".join(a.get("name", "") for a in c.get("attachments", []))
                    ws.append([c["front"], c["back"], c.get("tag", ""), c["box"], atts])
                wb.save(save_path)

            elif fmt == "docx":
                if not HAS_DOCX:
                    raise RuntimeError("کتابخانه python-docx نصب نیست.")
                doc = docx.Document()
                doc.add_heading("پشتیبان کارت‌های جعبه لایتنر", level=1)
                for idx, c in enumerate(cards, 1):
                    doc.add_heading(f"{idx}. [{c.get('tag', '-')}] (جعبه {c['box']})", level=2)
                    doc.add_paragraph(f"پرسش: {c['front']}")
                    doc.add_paragraph(f"پاسخ: {c['back']}")
                doc.save(save_path)

            elif fmt == "txt":
                with open(save_path, "w", encoding="utf-8") as f:
                    for c in cards:
                        f.write(f"{c['front']} :: {c['back']} :: {c.get('tag', '')}\n")

            elif fmt == "html":
                rows_html = []
                for idx, c in enumerate(cards, 1):
                    rows_html.append(
                        f"<div style='border:1px solid #ddd;border-radius:8px;padding:12px;margin:10px 0;'>"
                        f"<div style='color:#2563eb;font-size:13px;'>#{idx} | {html_lib.escape(c.get('tag',''))} | جعبه {c['box']}</div>"
                        f"<p><b>پرسش:</b> {html_lib.escape(c['front'])}</p>"
                        f"<p style='color:#15803d;'><b>پاسخ:</b> {html_lib.escape(c['back'])}</p>"
                        f"</div>"
                    )
                html_doc = (
                    f"<!DOCTYPE html><html lang='fa' dir='rtl'><head><meta charset='utf-8'>"
                    f"<title>جعبه لایتنر</title><style>body{{font-family:'{self.app_font}',Tahoma,sans-serif;max-width:850px;margin:auto;padding:20px;}}</style>"
                    f"</head><body><h2>خروجی کارت‌های جعبه لایتنر</h2>{''.join(rows_html)}</body></html>"
                )
                with open(save_path, "w", encoding="utf-8") as f:
                    f.write(html_doc)

            elif fmt == "pdf":
                if not HAS_PDF_WRITE:
                    raise RuntimeError("کتابخانه‌های reportlab / arabic-reshaper / python-bidi نصب نیستند.")
                c_pdf = pdf_canvas.Canvas(save_path, pagesize=A4)
                width, height = A4
                font_path = resolve_font_file(self.app_font)
                fname = "CustomWinFont"
                if font_path:
                    pdfmetrics.registerFont(TTFont(fname, font_path))
                else:
                    fname = "Helvetica"
                y = height - 50
                for idx, card in enumerate(cards, 1):
                    if y < 120:
                        c_pdf.showPage()
                        y = height - 50
                    c_pdf.setFont(fname, 11)
                    hdr = prepare_rtl_text(f"{idx}. دسته: {card.get('tag','-')} | جعبه {card['box']}")
                    c_pdf.drawRightString(width - 40, y, hdr)
                    y -= 20
                    c_pdf.setFont(fname, 12)
                    q_txt = prepare_rtl_text(f"پرسش: {card['front'][:85]}")
                    c_pdf.drawRightString(width - 40, y, q_txt)
                    y -= 20
                    a_txt = prepare_rtl_text(f"پاسخ: {card['back'][:85]}")
                    c_pdf.drawRightString(width - 40, y, a_txt)
                    y -= 28
                c_pdf.save()

            messagebox.showinfo("خروجی موفق", f"فایل خروجی با موفقیت ذخیره شد:\n{save_path}")
        except Exception as e:
            messagebox.showerror("خطا در ساخت خروجی", str(e))

    # ---------------- منطق مرور کلاسیک لایتنر ----------------
    def render_idle(self):
        self.session = None
        for w in self.review_idle.winfo_children():
            w.destroy()
        self.review_run.pack_forget()
        self.review_done.pack_forget()
        self.review_idle.pack(fill="both", expand=True)

        selected_cat = self.review_cat_var.get()
        due_list = self.store.due_cards(selected_cat)
        all_in_cat = (
            self.store.cards
            if selected_cat == "همه دسته‌ها"
            else [c for c in self.store.cards if c.get("tag") == selected_cat]
        )

        if len(all_in_cat) == 0:
            msg = f"در دسته «{selected_cat}» هنوز کارتی ثبت نشده است."
            sub = "از تب «افزودن کارت» یا «ایمپورت» کارت‌های خود را اضافه کنید."
            btn_text, cb = "رفتن به افزودن کارت", lambda: self.switch_tab("add")
        elif len(due_list) == 0:
            msg = f"در دسته «{selected_cat}» کارت معوقه‌ای ندارید!"
            sub = "نوبت مرور همه کارت‌های این بخش به‌روز است."
            btn_text, cb = f"مرور زودهنگام همه ({fa(len(all_in_cat))} کارت)", lambda: self.start_session(all_in_cat)
        else:
            msg = f"{fa(len(due_list))} کارت آماده مرور در «{selected_cat}»"
            sub = "طبق فاصله‌های استاندارد لایتنر (۱، ۳، ۷، ۱۴ و ۳۰ روز)."
            btn_text, cb = f"شروع مرور ({fa(len(due_list))} کارت)", lambda: self.start_session(due_list)

        tk.Label(self.review_idle, text=msg, font=self.fnt(3, True), bg="#f7f7f8", fg="#1a1a1a").pack(pady=(50, 6))
        tk.Label(self.review_idle, text=sub, font=self.fnt(-1), bg="#f7f7f8", fg="#555").pack()
        tk.Button(
            self.review_idle,
            text=btn_text,
            font=self.fnt(0, True),
            bg="#1a1a1a",
            fg="#fff",
            relief="flat",
            padx=26,
            pady=9,
            cursor="hand2",
            command=cb,
        ).pack(pady=24)

    def start_session(self, lst):
        if not lst:
            return
        queue = lst[:]
        random.shuffle(queue)
        self.session = {"queue": queue, "idx": 0, "r": 0, "w": 0}
        self.review_idle.pack_forget()
        self.review_done.pack_forget()
        self.review_run.pack(fill="both", expand=True)
        self.next_card()

    def next_card(self):
        s = self.session
        if not s or s["idx"] >= len(s["queue"]):
            self.end_session()
            return
        c = s["queue"][s["idx"]]
        tag_str = f"{c.get('tag')}  ·  " if c.get("tag") else ""
        self.f_tag.configure(text=f"{tag_str}جعبه {fa(c['box'])} ({LABELS[c['box'] - 1]})")
        self.f_text.configure(text=c["front"])
        self.render_card_atts(c)
        self.btn_show.pack(pady=8)
        self.answer_row.pack_forget()
        total = len(s["queue"])
        self.prog_txt.configure(text=f"کارت {fa(s['idx'] + 1)} از {fa(total)}")
        self.prog_bar["value"] = s["idx"] / total * 100

    def show_answer(self):
        if not self.session:
            return
        c = self.session["queue"][self.session["idx"]]
        self.f_text.configure(text=c["back"])
        self.f_tag.configure(text="پاسخ کارت")
        self.btn_show.pack_forget()
        self.answer_row.pack(pady=6)

    def answer_right(self):
        s = self.session
        if not s:
            return
        c = s["queue"][s["idx"]]
        c["box"] = min(5, c["box"] + 1)
        c["due"] = now_ms() + INTERVALS[c["box"] - 1] * DAY_MS
        self.store.stats["right"] += 1
        s["r"] += 1
        s["idx"] += 1
        self.store.save()
        self.refresh_stats()
        self.next_card()

    def answer_wrong(self):
        s = self.session
        if not s:
            return
        c = s["queue"][s["idx"]]
        c["box"] = 1
        c["due"] = now_ms() + INTERVALS[0] * DAY_MS
        self.store.stats["wrong"] += 1
        s["w"] += 1
        s["idx"] += 1
        self.store.save()
        self.refresh_stats()
        self.next_card()

    def end_session(self):
        s = self.session
        self.review_run.pack_forget()
        self.session = None
        self.refresh_stats()
        if s and (s["r"] + s["w"]) > 0:
            self.done_label.configure(
                text=f"پایان جلسه مرور:  {fa(s['r'])} پاسخ درست  |  {fa(s['w'])} پاسخ اشتباه"
            )
            self.review_done.pack(fill="both", expand=True)
        else:
            self.render_idle()

    # ---------------- جعبه‌ها و مدیریت ----------------
    def render_boxes(self):
        t = now_ms()
        for i in range(1, 6):
            bc = [c for c in self.store.cards if c["box"] == i]
            bd = len([c for c in bc if c["due"] <= t])
            _, _, cnt, _, due = self.box_buttons[i - 1]
            cnt.configure(text=fa(len(bc)))
            due.configure(text=(f"{fa(bd)} آماده مرور") if bd else "به‌روز")

    def show_box_cards(self, box_no):
        for w in self.box_list.winfo_children():
            w.destroy()
        lst = [c for c in self.store.cards if c["box"] == box_no]
        if not lst:
            tk.Label(self.box_list, text=f"کارتی در جعبه {fa(box_no)} وجود ندارد.", font=self.fnt(-1), bg="#f7f7f8", fg="#888").pack(
                pady=16
            )
            return
        for c in lst[:60]:
            row = tk.Frame(self.box_list, bg="#ffffff", highlightbackground="#eee", highlightthickness=1)
            row.pack(fill="x", pady=2)
            tk.Button(
                row,
                text="حذف",
                font=self.fnt(-3),
                bg="#ffffff",
                fg="#c02626",
                relief="flat",
                cursor="hand2",
                command=lambda cid=c["id"]: self.delete_card(cid, refresh_box=box_no),
            ).pack(side="left", padx=6)
            tag_lbl = f"[{c.get('tag','')}] " if c.get("tag") else ""
            tk.Label(
                row,
                text=f"{tag_lbl}{c['front'][:70]}",
                font=self.fnt(-1),
                bg="#ffffff",
                fg="#1a1a1a",
                anchor="e",
            ).pack(side="right", padx=8, pady=4)

    def render_manage(self):
        for w in self.man_inner.winfo_children():
            w.destroy()
        flt = self.man_filter_var.get()
        lst = self.store.cards if flt == "همه دسته‌ها" else [c for c in self.store.cards if c.get("tag") == flt]
        self.man_count.configure(text=f"تعداد نمایش: {fa(len(lst))} کارت")

        for c in lst[:150]:
            row = tk.Frame(self.man_inner, bg="#ffffff", highlightbackground="#e5e7eb", highlightthickness=1, width=880)
            row.pack(fill="x", pady=2)
            tk.Button(
                row,
                text="حذف",
                font=self.fnt(-3),
                bg="#ffffff",
                fg="#c02626",
                relief="flat",
                cursor="hand2",
                command=lambda cid=c["id"]: self.delete_card(cid),
            ).pack(side="left", padx=6)

            info = f"جعبه {fa(c['box'])} | [{c.get('tag','بدون دسته')}]  {c['front'][:45]}  ←  {c['back'][:45]}"
            tk.Label(row, text=info, font=self.fnt(-2), bg="#ffffff", fg="#1a1a1a", anchor="e").pack(
                side="right", padx=8, pady=5
            )

    def delete_card(self, cid, refresh_box=None):
        self.store.cards = [c for c in self.store.cards if c["id"] != cid]
        self.store.save()
        self.refresh_stats()
        self.render_boxes()
        if refresh_box:
            self.show_box_cards(refresh_box)
        if self.current_view == "manage":
            self.render_manage()

    def reset_all(self):
        if messagebox.askyesno("تایید حذف کامل", "آیا مطمئن هستید که می‌خواهید همه کارت‌ها و آمار را پاک کنید؟"):
            self.store.cards = []
            self.store.stats = {"right": 0, "wrong": 0}
            self.store.save()
            self.refresh_stats()
            self.render_boxes()
            self.render_manage()
            self.render_idle()


if __name__ == "__main__":
    app = LeitnerApp()
    app.mainloop()