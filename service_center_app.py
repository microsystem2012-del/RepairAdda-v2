"""
RepairAdda
==========
A Windows desktop application (Tkinter + SQLite, local database) for a
walk-in customer repair/service shop.

Tabs:
    1. Company Profile
    2. Job Inward
    3. All Records
    4. Job Outward

WhatsApp messages are sent via the free "click to chat" link
(https://wa.me/<number>?text=<message>). This opens WhatsApp (desktop app
or WhatsApp Web) with the message pre-filled - the user still has to press
Send. There is no official free way to send WhatsApp messages fully
automatically without a paid WhatsApp Business API / Twilio account.

Run with:   python service_center_app.py     (or double-click on Windows)
Packaged to a single .exe with PyInstaller - see README.md.
"""

import sys
import os

# ---------------------------------------------------------------------
# Hide the console/command-prompt window on Windows so only the app shows.
# (Harmless no-op on Linux/Mac, or when there is no console to hide.)
# ---------------------------------------------------------------------
if sys.platform.startswith("win"):
    try:
        import ctypes
        _console_wnd = ctypes.windll.kernel32.GetConsoleWindow()
        if _console_wnd:
            ctypes.windll.user32.ShowWindow(_console_wnd, 0)  # SW_HIDE
    except Exception:
        pass

import csv
import re
import sqlite3
import shutil
import subprocess
import webbrowser
import urllib.parse
import calendar as calendar_mod
from datetime import date, datetime

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except Exception:
    PIL_AVAILABLE = False

try:
    from fpdf import FPDF
    FPDF_AVAILABLE = True
except Exception:
    FPDF_AVAILABLE = False


class SimplePDF:
    """A minimal, dependency-free PDF writer used as a fallback when the optional
    'fpdf2' package isn't installed, so Print Job Sheet always works out of the
    box with no pip install required. Mimics just enough of fpdf2's API
    (add_page/set_font/cell/multi_cell/ln/line/set_x/get_y/output/image) for the
    job-sheet layout below. Coordinates are in mm, top-left origin, like fpdf2."""

    MM_TO_PT = 72.0 / 25.4

    def __init__(self, page_w_mm=210, page_h_mm=297, margin_mm=10):
        self.page_w = page_w_mm
        self.page_h = page_h_mm
        self.margin = margin_mm
        self.pages = []
        self._ops = []
        self.x = self.margin
        self.y = self.margin
        self.font_style = ""
        self.font_size = 12
        self.draw_color = (0, 0, 0)
        self.line_width_pt = 1.0
        self._started = False

    def add_page(self):
        if self._started:
            self.pages.append("\n".join(self._ops))
        self._ops = []
        self.x = self.margin
        self.y = self.margin
        self._started = True

    def set_font(self, family="Helvetica", style="", size=12):
        self.font_style = style or ""
        self.font_size = size

    def set_draw_color(self, r, g, b):
        self.draw_color = (r / 255, g / 255, b / 255)

    def set_line_width(self, w_mm):
        self.line_width_pt = w_mm * self.MM_TO_PT

    def set_x(self, x_mm):
        self.x = x_mm

    def get_y(self):
        return self.y

    def image(self, *args, **kwargs):
        pass  # logo embedding is skipped in the no-dependency fallback

    def ln(self, h=None):
        if h is None:
            h = self.font_size * 0.5
        self.y += h
        self.x = self.margin
        if self.y > self.page_h - self.margin:
            self.add_page()

    def _font_res(self):
        return "F2" if "B" in self.font_style else "F1"

    def _text_w_mm(self, text):
        return (self.font_size * 0.5 * len(text)) / self.MM_TO_PT

    def _escape(self, text):
        return text.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")

    def _draw_line_of_text(self, text, h_mm):
        if not text:
            return
        x_pt = self.x * self.MM_TO_PT
        baseline_pt = (self.page_h - self.y - h_mm * 0.78) * self.MM_TO_PT
        op = (f"BT /{self._font_res()} {self.font_size} Tf {x_pt:.2f} {baseline_pt:.2f} Td "
              f"({self._escape(text)}) Tj ET")
        self._ops.append(op)

    def cell(self, w, h, text="", border=0, ln=0, align="L"):
        self._draw_line_of_text(text or "", h)
        if ln == 1:
            self.y += h
            self.x = self.margin
        elif ln == 2:
            self.y += h
        else:
            self.x += w
        if self.y > self.page_h - self.margin:
            self.add_page()

    def multi_cell(self, w, h, text):
        text = text or ""
        start_x = self.x
        for para in text.split("\n"):
            if para == "":
                self.y += h
                if self.y > self.page_h - self.margin:
                    self.add_page()
                continue
            words = para.split(" ")
            line = ""
            for word in words:
                test = (line + " " + word).strip()
                if line and self._text_w_mm(test) > w:
                    self.x = start_x
                    self._draw_line_of_text(line, h)
                    self.y += h
                    if self.y > self.page_h - self.margin:
                        self.add_page()
                    line = word
                else:
                    line = test
            self.x = start_x
            self._draw_line_of_text(line, h)
            self.y += h
            if self.y > self.page_h - self.margin:
                self.add_page()
        self.x = self.margin

    def line(self, x1, y1, x2, y2):
        x1p, y1p = x1 * self.MM_TO_PT, (self.page_h - y1) * self.MM_TO_PT
        x2p, y2p = x2 * self.MM_TO_PT, (self.page_h - y2) * self.MM_TO_PT
        r, g, b = self.draw_color
        op = f"{r:.2f} {g:.2f} {b:.2f} RG {self.line_width_pt:.2f} w {x1p:.2f} {y1p:.2f} m {x2p:.2f} {y2p:.2f} l S"
        self._ops.append(op)

    def output(self, path):
        if self._started:
            self.pages.append("\n".join(self._ops))
            self._started = False
        self._write(path)

    def _write(self, path):
        page_w_pt = self.page_w * self.MM_TO_PT
        page_h_pt = self.page_h * self.MM_TO_PT
        n = max(len(self.pages), 1)
        pages = self.pages or [""]

        page_obj_start = 3
        content_obj_start = page_obj_start + n
        font1 = content_obj_start + n
        font2 = font1 + 1

        objs = {}
        kids = " ".join(f"{page_obj_start + i} 0 R" for i in range(n))
        objs[1] = "<< /Type /Catalog /Pages 2 0 R >>"
        objs[2] = f"<< /Type /Pages /Kids [{kids}] /Count {n} >>"
        for i in range(n):
            objs[page_obj_start + i] = (
                f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w_pt:.2f} {page_h_pt:.2f}] "
                f"/Resources << /Font << /F1 {font1} 0 R /F2 {font2} 0 R >> >> "
                f"/Contents {content_obj_start + i} 0 R >>")
        for i, content in enumerate(pages):
            objs[content_obj_start + i] = ("stream", content.encode("latin-1", errors="replace"))
        objs[font1] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        objs[font2] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"

        buf = bytearray(b"%PDF-1.4\n")
        offsets = {}
        max_obj = font2
        for num in range(1, max_obj + 1):
            offsets[num] = len(buf)
            obj = objs.get(num)
            if obj is None:
                continue
            if isinstance(obj, tuple) and obj[0] == "stream":
                data = obj[1]
                buf += f"{num} 0 obj\n<< /Length {len(data)} >>\nstream\n".encode("latin-1")
                buf += data
                buf += b"\nendstream\nendobj\n"
            else:
                buf += f"{num} 0 obj\n{obj}\nendobj\n".encode("latin-1")
        xref_start = len(buf)
        buf += f"xref\n0 {max_obj + 1}\n".encode("latin-1")
        buf += b"0000000000 65535 f \n"
        for num in range(1, max_obj + 1):
            buf += f"{offsets.get(num, 0):010d} 00000 n \n".encode("latin-1")
        buf += (f"trailer\n<< /Size {max_obj + 1} /Root 1 0 R >>\nstartxref\n"
                f"{xref_start}\n%%EOF").encode("latin-1")

        with open(path, "wb") as f:
            f.write(buf)

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(APP_DIR, "service_center.db")
LOGO_DIR = os.path.join(APP_DIR, "assets")
os.makedirs(LOGO_DIR, exist_ok=True)

APP_ICON_PNG = os.path.join(LOGO_DIR, "app_icon.png")
APP_ICON_ICO = os.path.join(LOGO_DIR, "app_icon.ico")

APP_NAME = "RepairAdda"

STATUS_OPTIONS = ["Inward", "In Progress", "Waiting for Parts", "Job Done"]
OUTWARD_STATUS_OPTIONS = ["Ready for Delivery", "Delivered", "Cancelled"]

INWARD_STATUS_COLORS = {
    "Inward": "#1565c0",
    "In Progress": "#f9a825",
    "Waiting for Parts": "#8e24aa",
    "Job Done": "#2e7d32",
}
OUTWARD_STATUS_COLORS = {
    "Ready for Delivery": "#1565c0",
    "Delivered": "#2e7d32",
    "Cancelled": "#c62828",
}
AUTO_WHATSAPP_STATUSES = ("Inward", "Waiting for Parts")
PARTS_LIST = ["Processor", "Memory", "Motherboard", "Battery", "HDD/SSD", "Charger"]

# Extra parts only offered in Job Outward's "New Parts" checklist (not Job Inward's
# Parts Supplied) - laptop chassis/enclosure parts and desktop PSU.
PARTS_LIST_OUTWARD_EXTRA = ["Keyboard", "A+B+H", "C-Part", "D-Part", "Cabinet", "SMPS"]
PARTS_LIST_OUTWARD = PARTS_LIST + PARTS_LIST_OUTWARD_EXTRA

# Structured sub-fields per part type. Each tuple is (field_key, label).
# Motherboard's second field is labelled differently in Job Inward ("Part No.")
# vs Job Outward ("Model") even though it's the same underlying "model" column.
PART_FIELD_SPECS = {
    "Processor":   [("make", "Make"), ("sr_no", "Sr. No.")],
    "Memory":      [("make", "Make"), ("capacity", "Capacity"), ("sr_no", "Sr. No.")],
    "Motherboard": [("make", "Make"), ("model", "Part No.")],
    "Battery":     [("make", "Make"), ("model", "Model"), ("capacity", "Capacity"), ("sr_no", "Sr. No.")],
    "HDD/SSD":     [("make", "Make"), ("capacity", "Capacity"), ("sr_no", "Sr. No.")],
    "Charger":     [("make", "Make"), ("capacity", "Capacity"), ("sr_no", "Sr. No.")],
    "Keyboard":    [("make", "Make"), ("warranty", "Warranty")],
    "A+B+H":       [("make", "Make"), ("warranty", "Warranty")],
    "C-Part":      [("make", "Make"), ("warranty", "Warranty")],
    "D-Part":      [("make", "Make"), ("warranty", "Warranty")],
    "Cabinet":     [("make", "Make"), ("warranty", "Warranty")],
    "SMPS":        [("make", "Make"), ("warranty", "Warranty")],
}
MOTHERBOARD_FIELD2_LABEL = {"inward": "Part No.", "outward": "Model"}

RECORD_COLUMNS = [
    ("job_no", "Job No"),
    ("inward_date", "Inward Date"),
    ("customer_name", "Customer Name"),
    ("mobile_no", "Mobile No"),
    ("model_name", "Model Name"),
    ("sr_no", "Sr. No"),
    ("status", "Status"),
    ("delivery_date", "Delivery Date"),
    ("estimate_price", "Estimate Price"),
    ("remarks", "Remarks"),
]

# ---------------------------------------------------------------------
# Full backup (Export/Import CSV in All Records) - every table in the
# app, not just the jobs list. id columns are kept only where another
# table references them by id (partners.id <- job_sends.partner_id,
# job_sends.id <- partner_parts_supplied.job_send_id) so relationships
# survive a restore; everywhere else the natural key (job_no/name) is
# what other tables actually link against.
# ---------------------------------------------------------------------
BACKUP_COMPANY_PROFILE_COLUMNS = [
    "company_name", "address", "address_line2", "city", "state", "company_mobile",
    "prefix", "job_start_no", "digit_start_no", "current_counter", "theme",
]
BACKUP_JOBS_COLUMNS = [
    "job_no", "inward_date", "customer_name", "address", "mobile_no", "model_name", "sr_no",
    "issue_description", "physical_damage", "login_password", "estimate_price", "status",
    "delivery_date", "remarks", "outward_date", "pickup_name", "pickup_mobile", "outward_status",
    "outward_description", "outward_payment_mode", "outward_payment_details", "part_price",
]
BACKUP_CUSTOMERS_COLUMNS = ["name", "mobile_no", "address"]
BACKUP_PARTNERS_COLUMNS = ["id", "partner_name", "mobile_no", "address"]
BACKUP_JOB_SENDS_COLUMNS = [
    "id", "job_no", "partner_id", "partner_name", "partner_mobile", "model_name", "sr_no",
    "physical_damage", "send_date", "return_date", "repair_status", "payment_total", "payment_given",
    "payment_date", "payment_mode", "payment_details", "partner_bill_no",
]
BACKUP_DEALER_PURCHASES_COLUMNS = [
    "id", "job_no", "dealer_name", "dealer_bill", "purchase_date", "part_name", "part_sr_no",
    "warranty", "rate", "qty", "fare_charges", "total", "payment_date", "payment_mode",
    "payment_details", "amount_paid", "balance",
]
BACKUP_PARTNER_PARTS_SUPPLIED_COLUMNS = ["id", "job_send_id", "job_no", "part_name", "sr_no", "price", "warranty"]
BACKUP_JOB_PARTS_COLUMNS = [
    "id", "job_no", "part_name", "supplied", "description", "returned", "return_description",
    "make", "model", "capacity", "sr_no", "return_date", "part_back_date",
]
BACKUP_JOB_NEW_PARTS_COLUMNS = [
    "id", "job_no", "part_name", "supplied", "description", "make", "model", "capacity",
    "sr_no", "price", "warranty",
]

# (section name in the file, db table, column list) - order here is the order written/restored
BACKUP_SECTIONS = [
    ("JOBS", "jobs", BACKUP_JOBS_COLUMNS),
    ("CUSTOMERS", "customers", BACKUP_CUSTOMERS_COLUMNS),
    ("PARTNERS", "partners", BACKUP_PARTNERS_COLUMNS),
    ("JOB_SENDS", "job_sends", BACKUP_JOB_SENDS_COLUMNS),
    ("DEALER_PURCHASES", "dealer_purchases", BACKUP_DEALER_PURCHASES_COLUMNS),
    ("PARTNER_PARTS_SUPPLIED", "partner_parts_supplied", BACKUP_PARTNER_PARTS_SUPPLIED_COLUMNS),
    ("JOB_PARTS", "job_parts", BACKUP_JOB_PARTS_COLUMNS),
    ("JOB_NEW_PARTS", "job_new_parts", BACKUP_JOB_NEW_PARTS_COLUMNS),
]

# ---------------------------------------------------------------------
# Color palette / themes
# ---------------------------------------------------------------------
THEMES = {
    "Light": {
        "bg": "#f2f4f8", "fg": "#1a1a1a", "panel": "#ffffff",
        "header_bg": "#22345f", "header_fg": "#ffffff",
        "entry_bg": "#ffffff", "entry_fg": "#111111",
        "tree_bg": "#ffffff", "tree_fg": "#111111", "tree_head_bg": "#dbe2f0",
        "tab_bg": "#dfe6f2", "tab_fg": "#22345f",
        "tab_sel_bg": "#22345f", "tab_sel_fg": "#ffffff",
    },
    "Dark": {
        "bg": "#1c1d29", "fg": "#e9e9ef", "panel": "#262737",
        "header_bg": "#10111a", "header_fg": "#ffffff",
        "entry_bg": "#30324a", "entry_fg": "#f1f1f5",
        "tree_bg": "#262737", "tree_fg": "#eaeaf2", "tree_head_bg": "#3a3c58",
        "tab_bg": "#2b2c40", "tab_fg": "#cfd2e6",
        "tab_sel_bg": "#4a4fd6", "tab_sel_fg": "#ffffff",
    },
}
THEMES["System"] = THEMES["Light"]

# Fonts - bold, slightly larger than default, used everywhere in the app
FONT_BASE = ("Segoe UI", 10, "bold")
FONT_SMALL_BOLD = ("Segoe UI", 9, "bold")
FONT_HEADER = ("Segoe UI", 11, "bold")
FONT_TITLE = ("Segoe UI", 16, "bold")
FONT_TAB = ("Segoe UI", 11, "bold")


def detect_system_theme():
    """Best-effort detection of the Windows light/dark app theme. Falls back to Light elsewhere."""
    if sys.platform.startswith("win"):
        try:
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return "Light" if value == 1 else "Dark"
        except Exception:
            return "Light"
    return "Light"

# Distinct colors for action buttons so each stands out
BTN = {
    "new":      {"bg": "#3949ab", "fg": "white", "active": "#2c3480"},
    "save":     {"bg": "#2e7d32", "fg": "white", "active": "#245f27"},
    "update":   {"bg": "#ef6c00", "fg": "white", "active": "#c25a00"},
    "clear":    {"bg": "#757575", "fg": "white", "active": "#5b5b5b"},
    "whatsapp": {"bg": "#25d366", "fg": "white", "active": "#1ea955"},
    "pdf":      {"bg": "#8e24aa", "fg": "white", "active": "#6d1b83"},
    "load":     {"bg": "#1565c0", "fg": "white", "active": "#0d47a1"},
    "search":   {"bg": "#00838f", "fg": "white", "active": "#00636c"},
    "showall":  {"bg": "#6d4c41", "fg": "white", "active": "#543a31"},
    "import":   {"bg": "#5d4037", "fg": "white", "active": "#432b25"},
    "export":   {"bg": "#4527a0", "fg": "white", "active": "#341d7a"},
    "monthly":  {"bg": "#c2185b", "fg": "white", "active": "#960f45"},
    "browse":   {"bg": "#455a64", "fg": "white", "active": "#33444c"},
    "delete":   {"bg": "#c62828", "fg": "white", "active": "#8e1c1c"},
    "dealer":   {"bg": "#00695c", "fg": "white", "active": "#004d40"},
    "parts":    {"bg": "#558b2f", "fg": "white", "active": "#33691e"},
}


def colored_button(parent, text, command, kind, width=16):
    """A plain tk.Button styled with a solid distinct color (reliable on Windows)."""
    c = BTN.get(kind, BTN["clear"])
    b = tk.Button(parent, text=text, command=command, width=width,
                  bg=c["bg"], fg=c["fg"], activebackground=c["active"], activeforeground="white",
                  disabledforeground="#dddddd",
                  relief="flat", font=("Segoe UI", 10, "bold"), cursor="hand2",
                  padx=6, pady=6, bd=0)
    return b


# --------------------------------------------------------------------------
# Small pure-Tkinter calendar date picker (no external dependency needed)
# --------------------------------------------------------------------------
class CalendarPopup(tk.Toplevel):
    """A small popup month-grid calendar. Calling code passes a StringVar
    (format dd-mm-yyyy) that gets updated when a day is clicked."""

    def __init__(self, parent, target_var, theme=None):
        super().__init__(parent)
        self.target_var = target_var
        self.overrideredirect(True)
        self.attributes("-topmost", True)

        t = theme or {"bg": "#ffffff", "fg": "#000000", "entry_bg": "#ffffff", "entry_fg": "#000000"}
        self.configure(bg=t["bg"], highlightbackground="#888888", highlightthickness=1)

        try:
            existing = datetime.strptime(target_var.get().strip(), "%d-%m-%Y")
        except Exception:
            existing = datetime.today()
        self.cur_year = existing.year
        self.cur_month = existing.month

        header = tk.Frame(self, bg=t["bg"])
        header.pack(fill="x", padx=4, pady=(4, 2))
        tk.Button(header, text="<", width=3, command=self.prev_month, relief="flat",
                  bg=t["bg"], fg=t["fg"], cursor="hand2").pack(side="left")
        self.lbl_month = tk.Label(header, text="", bg=t["bg"], fg=t["fg"], font=("Segoe UI", 10, "bold"), width=16)
        self.lbl_month.pack(side="left", expand=True)
        tk.Button(header, text=">", width=3, command=self.next_month, relief="flat",
                  bg=t["bg"], fg=t["fg"], cursor="hand2").pack(side="left")

        self.grid_frame = tk.Frame(self, bg=t["bg"])
        self.grid_frame.pack(padx=4, pady=(0, 4))

        today_btn = tk.Button(self, text="Today", relief="flat", bg=t["entry_bg"], fg=t["entry_fg"],
                               cursor="hand2", command=self.pick_today)
        today_btn.pack(fill="x", padx=4, pady=(0, 4))

        self._theme = t
        self.render_month()
        self.bind("<FocusOut>", lambda e: self.destroy())
        self.focus_set()

    def render_month(self):
        for w in self.grid_frame.winfo_children():
            w.destroy()
        t = self._theme
        self.lbl_month.configure(text=f"{calendar_mod.month_name[self.cur_month]} {self.cur_year}")

        for i, wd in enumerate(["Mo", "Tu", "We", "Th", "Fr", "Sa", "Su"]):
            tk.Label(self.grid_frame, text=wd, width=3, bg=t["bg"], fg=t["fg"],
                     font=("Segoe UI", 8, "bold")).grid(row=0, column=i, padx=1, pady=1)

        cal = calendar_mod.Calendar(firstweekday=0)
        row = 1
        for week in cal.monthdayscalendar(self.cur_year, self.cur_month):
            for col, day in enumerate(week):
                if day == 0:
                    tk.Label(self.grid_frame, text="", width=3, bg=t["bg"]).grid(row=row, column=col, padx=1, pady=1)
                else:
                    b = tk.Button(self.grid_frame, text=str(day), width=3, relief="flat",
                                  bg=t["entry_bg"], fg=t["entry_fg"], cursor="hand2",
                                  command=lambda d=day: self.pick_day(d))
                    b.grid(row=row, column=col, padx=1, pady=1)
            row += 1

    def prev_month(self):
        self.cur_month -= 1
        if self.cur_month == 0:
            self.cur_month = 12
            self.cur_year -= 1
        self.render_month()

    def next_month(self):
        self.cur_month += 1
        if self.cur_month == 13:
            self.cur_month = 1
            self.cur_year += 1
        self.render_month()

    def pick_day(self, day):
        self.target_var.set(f"{day:02d}-{self.cur_month:02d}-{self.cur_year:04d}")
        self.destroy()

    def pick_today(self):
        t = date.today()
        self.target_var.set(t.strftime("%d-%m-%Y"))
        self.destroy()


def attach_calendar_button(parent, entry_widget, target_var, app):
    """Adds a small 'Cal' button next to a date Entry that opens CalendarPopup
    positioned right under the entry. `app` must expose current_theme/THEMES
    (the main ServiceCenterApp instance) so the popup matches the active theme."""
    def open_calendar():
        try:
            theme = THEMES.get(app.current_theme.get(), THEMES["Light"])
        except Exception:
            theme = THEMES["Light"]
        popup = CalendarPopup(app, target_var, theme=theme)
        x = entry_widget.winfo_rootx()
        y = entry_widget.winfo_rooty() + entry_widget.winfo_height()
        popup.geometry(f"+{x}+{y}")

    btn = tk.Button(parent, text="📅", width=3, command=open_calendar, relief="flat",
                     bg="#455a64", fg="white", cursor="hand2", font=("Segoe UI", 9))
    return btn


# --------------------------------------------------------------------------
# Database helpers
# --------------------------------------------------------------------------
def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS company_profile (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            company_name TEXT,
            address TEXT,
            address_line2 TEXT,
            city TEXT,
            state TEXT,
            prefix TEXT,
            job_start_no TEXT,
            digit_start_no TEXT,
            current_counter INTEGER,
            logo_path TEXT,
            theme TEXT
        )
    """)
    # Migration: add columns to any existing database created before they existed
    existing_cols = [r[1] for r in cur.execute("PRAGMA table_info(company_profile)").fetchall()]
    if "address_line2" not in existing_cols:
        cur.execute("ALTER TABLE company_profile ADD COLUMN address_line2 TEXT")
    if "theme" not in existing_cols:
        cur.execute("ALTER TABLE company_profile ADD COLUMN theme TEXT")
    if "company_mobile" not in existing_cols:
        cur.execute("ALTER TABLE company_profile ADD COLUMN company_mobile TEXT")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS jobs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_no TEXT UNIQUE,
            inward_date TEXT,
            customer_name TEXT,
            address TEXT,
            mobile_no TEXT,
            model_name TEXT,
            sr_no TEXT,
            issue_description TEXT,
            physical_damage TEXT,
            login_password TEXT,
            estimate_price TEXT,
            status TEXT,
            delivery_date TEXT,
            remarks TEXT,
            outward_date TEXT,
            pickup_name TEXT,
            pickup_mobile TEXT,
            outward_status TEXT,
            outward_description TEXT,
            outward_payment_mode TEXT,
            outward_payment_details TEXT
        )
    """)
    jobs_cols = [r[1] for r in cur.execute("PRAGMA table_info(jobs)").fetchall()]
    if "outward_payment_mode" not in jobs_cols:
        cur.execute("ALTER TABLE jobs ADD COLUMN outward_payment_mode TEXT")
    if "outward_payment_details" not in jobs_cols:
        cur.execute("ALTER TABLE jobs ADD COLUMN outward_payment_details TEXT")
    if "part_price" not in jobs_cols:
        cur.execute("ALTER TABLE jobs ADD COLUMN part_price TEXT")

    # Saved customers - so Job Inward can auto-suggest / auto-fill returning customers
    cur.execute("""
        CREATE TABLE IF NOT EXISTS customers (
            name TEXT PRIMARY KEY,
            mobile_no TEXT,
            address TEXT
        )
    """)

    # Repair partners (e.g. motherboard/chip-level repair vendors) - added once, reused everywhere
    cur.execute("""
        CREATE TABLE IF NOT EXISTS partners (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            partner_name TEXT,
            mobile_no TEXT,
            address TEXT
        )
    """)

    # Jobs sent out to a partner for repair, and their return/payment details
    cur.execute("""
        CREATE TABLE IF NOT EXISTS job_sends (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_no TEXT,
            partner_id INTEGER,
            partner_name TEXT,
            partner_mobile TEXT,
            model_name TEXT,
            sr_no TEXT,
            physical_damage TEXT,
            send_date TEXT,
            return_date TEXT,
            repair_status TEXT,
            payment_total TEXT,
            payment_given TEXT,
            payment_date TEXT,
            payment_mode TEXT,
            payment_details TEXT,
            partner_bill_no TEXT
        )
    """)
    job_sends_cols = [r[1] for r in cur.execute("PRAGMA table_info(job_sends)").fetchall()]
    if "partner_bill_no" not in job_sends_cols:
        cur.execute("ALTER TABLE job_sends ADD COLUMN partner_bill_no TEXT")

    # Dealer / parts-purchase records tied to a job (opened via the "Dealer"
    # button in Job Outward)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS dealer_purchases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_no TEXT,
            dealer_name TEXT,
            dealer_bill TEXT,
            purchase_date TEXT,
            part_name TEXT,
            part_sr_no TEXT,
            warranty TEXT,
            rate TEXT,
            qty TEXT,
            fare_charges TEXT,
            total TEXT,
            payment_date TEXT,
            payment_mode TEXT,
            payment_details TEXT,
            amount_paid TEXT,
            balance TEXT
        )
    """)
    dealer_purchases_cols = [r[1] for r in cur.execute("PRAGMA table_info(dealer_purchases)").fetchall()]
    if "amount_paid" not in dealer_purchases_cols:
        cur.execute("ALTER TABLE dealer_purchases ADD COLUMN amount_paid TEXT")
    if "balance" not in dealer_purchases_cols:
        cur.execute("ALTER TABLE dealer_purchases ADD COLUMN balance TEXT")

    # Parts a repair partner supplied for a job, recorded via the "Parts
    # Supplied" button in Job Return from Partner. Linked to the specific
    # job_sends row (one job can be sent to a partner more than once).
    cur.execute("""
        CREATE TABLE IF NOT EXISTS partner_parts_supplied (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_send_id INTEGER,
            job_no TEXT,
            part_name TEXT,
            sr_no TEXT,
            price TEXT,
            warranty TEXT
        )
    """)

    # Simple checklist of parts supplied on the job itself (Job Inward's
    # "Parts Supplied" button) - Processor, Memory, Motherboard, Battery,
    # HDD/SSD, Charger - each with a checkbox + description, and a
    # "returned while In Progress" flag.
    cur.execute("""
        CREATE TABLE IF NOT EXISTS job_parts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_no TEXT,
            part_name TEXT,
            supplied INTEGER DEFAULT 0,
            description TEXT,
            returned INTEGER DEFAULT 0,
            return_description TEXT,
            make TEXT,
            model TEXT,
            capacity TEXT,
            sr_no TEXT,
            UNIQUE(job_no, part_name)
        )
    """)
    job_parts_cols = [r[1] for r in cur.execute("PRAGMA table_info(job_parts)").fetchall()]
    for col in ("make", "model", "capacity", "sr_no", "return_date", "part_back_date"):
        if col not in job_parts_cols:
            cur.execute(f"ALTER TABLE job_parts ADD COLUMN {col} TEXT")

    # Second, independent parts checklist for Job Outward's "New Parts" button -
    # tracks parts actually used/replaced during the repair (same 6 categories,
    # same structured sub-fields), separate from job_parts (what came WITH the device).
    cur.execute("""
        CREATE TABLE IF NOT EXISTS job_new_parts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_no TEXT,
            part_name TEXT,
            supplied INTEGER DEFAULT 0,
            description TEXT,
            make TEXT,
            model TEXT,
            capacity TEXT,
            sr_no TEXT,
            price TEXT,
            warranty TEXT,
            UNIQUE(job_no, part_name)
        )
    """)
    job_new_parts_cols = [r[1] for r in cur.execute("PRAGMA table_info(job_new_parts)").fetchall()]
    if "price" not in job_new_parts_cols:
        cur.execute("ALTER TABLE job_new_parts ADD COLUMN price TEXT")
    if "warranty" not in job_new_parts_cols:
        cur.execute("ALTER TABLE job_new_parts ADD COLUMN warranty TEXT")

    cur.execute("SELECT COUNT(*) FROM company_profile")
    if cur.fetchone()[0] == 0:
        cur.execute("""
            INSERT INTO company_profile
            (id, company_name, address, address_line2, city, state, prefix, job_start_no,
             digit_start_no, current_counter, logo_path)
            VALUES (1, '', '', '', '', '', 'JOB', '1', '4', NULL, NULL)
        """)
    conn.commit()
    conn.close()


def get_profile():
    conn = get_conn()
    row = conn.execute("SELECT * FROM company_profile WHERE id = 1").fetchone()
    conn.close()
    return row


def save_profile(data):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""
        UPDATE company_profile SET
            company_name=?, address=?, address_line2=?, city=?, state=?, prefix=?,
            job_start_no=?, digit_start_no=?, logo_path=?, current_counter=?, company_mobile=?
        WHERE id=1
    """, (data["company_name"], data["address"], data["address_line2"], data["city"], data["state"],
          data["prefix"], data["job_start_no"], data["digit_start_no"],
          data["logo_path"], data["next_job_no"], data["company_mobile"]))
    conn.commit()
    conn.close()


def save_theme(name):
    conn = get_conn()
    conn.execute("UPDATE company_profile SET theme=? WHERE id=1", (name,))
    conn.commit()
    conn.close()


def upsert_customer(name, mobile_no, address):
    """Remember a customer's details so their name can be selected next time."""
    name = (name or "").strip()
    if not name:
        return
    conn = get_conn()
    conn.execute("""
        INSERT INTO customers (name, mobile_no, address) VALUES (?, ?, ?)
        ON CONFLICT(name) DO UPDATE SET mobile_no=excluded.mobile_no, address=excluded.address
    """, (name, mobile_no or "", address or ""))
    conn.commit()
    conn.close()


def get_all_customer_names():
    conn = get_conn()
    rows = conn.execute("SELECT name FROM customers ORDER BY name COLLATE NOCASE").fetchall()
    conn.close()
    return [r["name"] for r in rows]


def get_all_dealer_names():
    """Distinct dealer names already used across any job's dealer purchases, for autocomplete."""
    conn = get_conn()
    rows = conn.execute(
        "SELECT DISTINCT dealer_name FROM dealer_purchases WHERE dealer_name != '' "
        "ORDER BY dealer_name COLLATE NOCASE").fetchall()
    conn.close()
    return [r["dealer_name"] for r in rows]


def get_customer(name):
    conn = get_conn()
    row = conn.execute("SELECT * FROM customers WHERE name=?", (name,)).fetchone()
    conn.close()
    return row


def get_all_partners():
    conn = get_conn()
    rows = conn.execute("SELECT * FROM partners ORDER BY partner_name COLLATE NOCASE").fetchall()
    conn.close()
    return rows


def get_partner(partner_id):
    conn = get_conn()
    row = conn.execute("SELECT * FROM partners WHERE id=?", (partner_id,)).fetchone()
    conn.close()
    return row


def add_partner(partner_name, mobile_no, address):
    conn = get_conn()
    conn.execute("INSERT INTO partners (partner_name, mobile_no, address) VALUES (?, ?, ?)",
                 (partner_name, mobile_no, address))
    conn.commit()
    conn.close()


def delete_partner(partner_id):
    conn = get_conn()
    conn.execute("DELETE FROM partners WHERE id=?", (partner_id,))
    conn.commit()
    conn.close()


def get_job_parts(job_no):
    """Returns a dict {part_name: state} covering every part actually saved for this job -
    there's no fixed predefined list any more; parts only appear once added via 'Add Part'."""
    conn = get_conn()
    db_rows = conn.execute("SELECT * FROM job_parts WHERE job_no=? ORDER BY id", (job_no,)).fetchall()
    conn.close()
    result = {}
    for row in db_rows:
        result[row["part_name"]] = {
            "supplied": bool(row["supplied"]), "description": row["description"] or "",
            "returned": bool(row["returned"]), "return_description": row["return_description"] or "",
            "return_date": row["return_date"] or "", "part_back_date": row["part_back_date"] or "",
            "make": row["make"] or "", "model": row["model"] or "",
            "capacity": row["capacity"] or "", "sr_no": row["sr_no"] or ""}
    return result


def format_part_line_for_sheet(part_name, data):
    """One printable line for a supplied part, e.g. 'Battery (Make: HP, Sr No: X12) - swapped'."""
    bits = []
    for label, key in (("Make", "make"), ("Model", "model"), ("Capacity", "capacity"),
                        ("Sr No", "sr_no")):
        val = (data.get(key) or "").strip()
        if val:
            bits.append(f"{label}: {val}")
    line = part_name
    if bits:
        line += " (" + ", ".join(bits) + ")"
    desc = (data.get("description") or "").strip()
    if desc:
        line += f" - {desc}"
    return line


def save_job_part(job_no, part_name, supplied, description, make="", model="", capacity="", sr_no=""):
    """Saves the checkbox/description/sub-field state for one part. Re-supplying a part clears
    any earlier 'returned' flag, since it's being tracked as currently supplied again."""
    conn = get_conn()
    conn.execute("""
        INSERT INTO job_parts (job_no, part_name, supplied, description, returned, return_description,
                                make, model, capacity, sr_no)
        VALUES (?, ?, ?, ?, 0, '', ?, ?, ?, ?)
        ON CONFLICT(job_no, part_name) DO UPDATE SET
            supplied=excluded.supplied, description=excluded.description,
            returned=CASE WHEN excluded.supplied=1 THEN 0 ELSE returned END,
            return_description=CASE WHEN excluded.supplied=1 THEN '' ELSE return_description END,
            make=excluded.make, model=excluded.model, capacity=excluded.capacity, sr_no=excluded.sr_no
    """, (job_no, part_name, 1 if supplied else 0, description, make, model, capacity, sr_no))
    conn.commit()
    conn.close()


def mark_job_part_returned(job_no, part_name, return_description, return_date=""):
    conn = get_conn()
    conn.execute("""
        INSERT INTO job_parts (job_no, part_name, supplied, description, returned, return_description,
                                return_date)
        VALUES (?, ?, 0, '', 1, ?, ?)
        ON CONFLICT(job_no, part_name) DO UPDATE SET
            supplied=0, returned=1, return_description=excluded.return_description,
            return_date=excluded.return_date
    """, (job_no, part_name, return_description, return_date))
    conn.commit()
    conn.close()


def mark_job_part_resumed(job_no, part_name, back_date=""):
    """Brings a previously-returned part back into Parts Supplied - re-checks it as
    supplied, clears the returned/return_description/return_date, and records when it
    came back."""
    conn = get_conn()
    conn.execute("""
        UPDATE job_parts
        SET supplied=1, returned=0, return_description='', return_date='', part_back_date=?
        WHERE job_no=? AND part_name=?
    """, (back_date, job_no, part_name))
    conn.commit()
    conn.close()


def delete_job_parts(job_no):
    conn = get_conn()
    conn.execute("DELETE FROM job_parts WHERE job_no=?", (job_no,))
    conn.commit()
    conn.close()


def delete_job_part(job_no, part_name):
    """Deletes just one part's saved details (not the whole job's parts record)."""
    conn = get_conn()
    conn.execute("DELETE FROM job_parts WHERE job_no=? AND part_name=?", (job_no, part_name))
    conn.commit()
    conn.close()


def get_job_new_parts(job_no):
    """Same shape as get_job_parts, but for Job Outward's 'New Parts' checklist
    (parts actually used/replaced during the repair). Covers PARTS_LIST_OUTWARD,
    the extended list that includes chassis/enclosure parts only offered here,
    plus any custom parts previously added via the 'Add Parts' button for this job."""
    conn = get_conn()
    db_rows = conn.execute(
        "SELECT * FROM job_new_parts WHERE job_no=? ORDER BY id", (job_no,)).fetchall()
    conn.close()
    rows = {r["part_name"]: r for r in db_rows}
    result = {}
    for part in PARTS_LIST_OUTWARD:
        row = rows.get(part)
        if row:
            result[part] = {"supplied": bool(row["supplied"]), "description": row["description"] or "",
                             "make": row["make"] or "", "model": row["model"] or "",
                             "capacity": row["capacity"] or "", "sr_no": row["sr_no"] or "",
                             "price": row["price"] or "", "warranty": row["warranty"] or ""}
        else:
            result[part] = {"supplied": False, "description": "", "make": "", "model": "",
                             "capacity": "", "sr_no": "", "price": "", "warranty": ""}
    # Custom parts added on this job that aren't part of the fixed list
    for row in db_rows:
        if row["part_name"] not in result:
            result[row["part_name"]] = {
                "supplied": bool(row["supplied"]), "description": row["description"] or "",
                "make": row["make"] or "", "model": row["model"] or "",
                "capacity": row["capacity"] or "", "sr_no": row["sr_no"] or "",
                "price": row["price"] or "", "warranty": row["warranty"] or "", "custom": True}
    return result


def save_job_new_part(job_no, part_name, supplied, description, make="", model="", capacity="", sr_no="",
                       price="", warranty=""):
    conn = get_conn()
    conn.execute("""
        INSERT INTO job_new_parts (job_no, part_name, supplied, description, make, model, capacity, sr_no,
            price, warranty)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(job_no, part_name) DO UPDATE SET
            supplied=excluded.supplied, description=excluded.description,
            make=excluded.make, model=excluded.model, capacity=excluded.capacity, sr_no=excluded.sr_no,
            price=excluded.price, warranty=excluded.warranty
    """, (job_no, part_name, 1 if supplied else 0, description, make, model, capacity, sr_no, price, warranty))
    conn.commit()
    conn.close()


def delete_job_new_parts(job_no):
    conn = get_conn()
    conn.execute("DELETE FROM job_new_parts WHERE job_no=?", (job_no,))
    conn.commit()
    conn.close()


def peek_job_no(conn):
    """Return what the NEXT job number would be, WITHOUT advancing the counter.
    Safe to call as many times as you like (app restarts, opening the tab,
    clicking 'New Job' repeatedly while testing) - the previewed number never
    changes until it is actually consumed by consume_job_no()."""
    row = conn.execute("SELECT prefix, digit_start_no, job_start_no, current_counter "
                        "FROM company_profile WHERE id=1").fetchone()
    prefix = row["prefix"] or ""
    try:
        digits = int(row["digit_start_no"] or 4)
    except ValueError:
        digits = 4
    counter = row["current_counter"]
    if counter is None:
        try:
            counter = int(row["job_start_no"] or 1)
        except ValueError:
            counter = 1
    return f"{prefix}{str(counter).zfill(digits)}"


def consume_job_no(conn):
    """Actually advance the running counter by 1. Call this ONLY at the moment a
    brand-new job is saved for the first time - never just to preview/display a
    number - so the sequence never skips just from opening the app or clicking
    'New Job' without saving."""
    row = conn.execute("SELECT current_counter, job_start_no FROM company_profile "
                        "WHERE id=1").fetchone()
    counter = row["current_counter"]
    if counter is None:
        try:
            counter = int(row["job_start_no"] or 1)
        except ValueError:
            counter = 1
    conn.execute("UPDATE company_profile SET current_counter=? WHERE id=1", (counter + 1,))


def format_price_bold(price):
    """Wrap a price in WhatsApp's *bold* markdown, prefixed with the ₹ sign."""
    p = str(price or "").strip()
    if not p:
        return ""
    if not p.startswith("₹"):
        p = f"₹{p}"
    return f"*{p}*"


def compose_outward_message(status, job_no, customer_name, model_name, estimate_price, company,
                             description="", company_mobile=""):
    """Full-detail WhatsApp message for Job Outward - same level of detail as the
    Job Inward messages, not just the typed note."""
    customer_name = customer_name or "Customer"
    company = company or "Service Center"
    company_line = f"{company} Mo: {company_mobile}" if company_mobile else company
    price_bold = format_price_bold(estimate_price)

    lines = [f"Dear {customer_name},"]
    detail_bits = [f"Job No: {job_no}"]
    if model_name:
        detail_bits.append(f"Device: {model_name}")
    lines.append(" | ".join(detail_bits))

    if status == "Ready for Delivery":
        lines.append(f"Your job at {company_line} is ready for delivery.")
        if price_bold:
            lines.append(f"Amount to pay: {price_bold}")
    elif status == "Delivered":
        lines.append(f"Your job at {company_line} has been delivered. Thank you for choosing us!")
        if price_bold:
            lines.append(f"Amount paid: {price_bold}")
    elif status == "Cancelled":
        lines.append(f"Your job at {company_line} has been cancelled.")
        if price_bold:
            lines.append(f"Estimate was: {price_bold}")
    else:
        lines.append(f"Status update from {company_line}: {status}")
        if price_bold:
            lines.append(f"Estimate: {price_bold}")

    if description and description.strip():
        lines.append(description.strip())

    return "\n".join(lines)


# --------------------------------------------------------------------------
# WhatsApp helper
# --------------------------------------------------------------------------
def send_whatsapp(mobile_no, message):
    """Open WhatsApp (app or web) with the message pre-filled, ready to send."""
    digits = "".join(ch for ch in (mobile_no or "") if ch.isdigit())
    if not digits:
        messagebox.showwarning("WhatsApp", "No valid mobile number to send a WhatsApp message to.")
        return
    if len(digits) == 10:
        digits = "91" + digits  # default India country code
    url = f"https://wa.me/{digits}?text={urllib.parse.quote(message)}"
    webbrowser.open(url)


def compose_inward_message(status, customer_name, model_name, job_no, company, description="",
                            company_mobile=""):
    customer_name = customer_name or "Customer"
    company = company or "Service Center"
    company_line = f"{company} Mo: {company_mobile}" if company_mobile else company
    if status == "Waiting for Parts":
        if description and description.strip():
            return description.strip()
        return (f"Dear {customer_name}, your job {job_no} at {company_line} is currently "
                f"'Waiting for Parts'. We will inform you once the parts arrive.")
    if status == "Inward":
        return (f"Dear {customer_name}, your device {model_name or '-'} has been received "
                f"at {company_line}. Job No: {job_no}. We will update you on the progress.")
    if status == "In Progress":
        return f"Dear {customer_name}, your job {job_no} at {company_line} is currently in progress."
    if status == "Job Done":
        return (f"Dear {customer_name}, your job {job_no} at {company_line} is complete. "
                f"Please visit to collect your device.")
    return f"Dear {customer_name}, update on your job {job_no} at {company_line}: {status}."


# --------------------------------------------------------------------------
# Main Application
# --------------------------------------------------------------------------
class ServiceCenterApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.geometry("1200x760")
        self.minsize(1050, 680)
        self._set_window_icon()

        init_db()
        self.title(self.app_title_text())

        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass

        self._themed_text_widgets = []   # tk.Text widgets to re-color on theme change
        self._suppress_auto_whatsapp = False  # set True by "Return to Job Inward"; cleared by New Job
        self.current_theme = tk.StringVar(value="Light")

        self.build_header_bar()

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self.tab_profile = ttk.Frame(self.notebook)
        self.tab_inward = ttk.Frame(self.notebook)
        self.tab_records = ttk.Frame(self.notebook)
        self.tab_outward = ttk.Frame(self.notebook)
        self.tab_partner = ttk.Frame(self.notebook)
        self.tab_job_send = ttk.Frame(self.notebook)
        self.tab_job_return = ttk.Frame(self.notebook)

        self.notebook.add(self.tab_profile, text="Company Profile")
        self.notebook.add(self.tab_inward, text="Job Inward")
        self.notebook.add(self.tab_outward, text="Job Outward")
        self.notebook.add(self.tab_partner, text="Partner")
        self.notebook.add(self.tab_job_send, text="Job Send")
        self.notebook.add(self.tab_job_return, text="Job Return from Partner")
        self.notebook.add(self.tab_records, text="All Records")

        self.build_profile_tab()
        self.build_inward_tab()
        self.build_records_tab()
        self.build_outward_tab()
        self.build_partner_tab()
        self.build_job_send_tab()
        self.build_job_return_tab()

        self.refresh_records()
        self.refresh_outward_job_list()

        saved_theme = None
        try:
            profile_row = get_profile()
            if profile_row and profile_row["theme"]:
                saved_theme = profile_row["theme"]
        except Exception:
            pass
        self.apply_theme(saved_theme or "Light")

        # If the company profile is already filled in, skip straight to Job Inward
        profile = get_profile()
        if profile and (profile["company_name"] or "").strip():
            self.notebook.select(self.tab_inward)
        else:
            self.notebook.select(self.tab_profile)

    def app_title_text(self):
        return APP_NAME

    def refresh_app_title(self):
        text = self.app_title_text()
        self.title(text)
        if hasattr(self, "header_title"):
            self.header_title.configure(text=text)

    def _set_window_icon(self):
        """Set the window/taskbar icon from the bundled logo (assets/app_icon.*)."""
        try:
            if sys.platform.startswith("win") and os.path.exists(APP_ICON_ICO):
                self.iconbitmap(APP_ICON_ICO)
                return
        except Exception:
            pass
        try:
            if os.path.exists(APP_ICON_PNG):
                icon_img = tk.PhotoImage(file=APP_ICON_PNG)
                self.iconphoto(True, icon_img)
                self._icon_img_ref = icon_img  # keep a reference so it isn't garbage-collected
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Header bar (logo + title + theme switch)
    # ------------------------------------------------------------------
    def build_header_bar(self):
        self.header = tk.Frame(self, height=56)
        self.header.pack(fill="x", side="top")
        self.header.pack_propagate(False)

        left = tk.Frame(self.header)
        left.pack(side="left", padx=16)

        self.header_logo_label = tk.Label(left, bd=0)
        self.header_logo_label.pack(side="left", padx=(0, 10))
        self.refresh_header_logo()

        self.header_title = tk.Label(left, text=self.app_title_text(),
                                      font=FONT_TITLE)
        self.header_title.pack(side="left")

        theme_frame = tk.Frame(self.header)
        theme_frame.pack(side="right", padx=16)
        self.theme_label = tk.Label(theme_frame, text="Theme:", font=FONT_SMALL_BOLD)
        self.theme_label.pack(side="left", padx=(0, 6))

        self.theme_combo = ttk.Combobox(theme_frame, textvariable=self.current_theme,
                                         values=("Light", "Dark", "System"),
                                         state="readonly", width=10, font=FONT_SMALL_BOLD)
        self.theme_combo.pack(side="left")
        self.theme_combo.bind("<<ComboboxSelected>>", lambda e: self.apply_theme(self.current_theme.get()))

    def refresh_header_logo(self):
        """Show the company's own logo (from Company Profile) if set, otherwise the app's
        default bundled logo, as a small icon next to the app title."""
        path = None
        try:
            profile = get_profile()
            if profile and profile["logo_path"] and os.path.exists(profile["logo_path"]):
                path = profile["logo_path"]
        except Exception:
            pass
        if not path and os.path.exists(APP_ICON_PNG):
            path = APP_ICON_PNG

        if not path:
            self.header_logo_label.configure(image="", text="")
            return

        if PIL_AVAILABLE:
            try:
                img = Image.open(path).convert("RGBA")
                img.thumbnail((38, 38), Image.LANCZOS)
                photo = ImageTk.PhotoImage(img)
                self.header_logo_label.image = photo
                self.header_logo_label.configure(image=photo, text="")
                return
            except Exception:
                pass
        # Fallback if Pillow isn't installed: Tk PhotoImage only understands PNG/GIF natively
        if path.lower().endswith(".png"):
            try:
                photo = tk.PhotoImage(file=path)
                self.header_logo_label.image = photo
                self.header_logo_label.configure(image=photo, text="")
            except Exception:
                self.header_logo_label.configure(image="", text="")

    def apply_theme(self, name):
        resolved = detect_system_theme() if name == "System" else name
        t = THEMES.get(resolved, THEMES["Light"])
        self.current_theme.set(name)
        try:
            save_theme(name)
        except Exception:
            pass  # profile table might not exist yet on the very first call

        self.configure(bg=t["bg"])
        self.header.configure(bg=t["header_bg"])
        self.header_title.configure(bg=t["header_bg"], fg=t["header_fg"])
        self.header_logo_label.configure(bg=t["header_bg"])
        self.theme_label.configure(bg=t["header_bg"], fg=t["header_fg"])
        for frame in self.header.winfo_children():
            if isinstance(frame, tk.Frame):
                frame.configure(bg=t["header_bg"])

        style = self.style
        style.configure("TFrame", background=t["bg"])
        style.configure("TLabel", background=t["bg"], foreground=t["fg"], font=FONT_BASE)
        style.configure("Header.TLabel", background=t["bg"], foreground=t["fg"], font=FONT_HEADER)
        style.configure("Title.TLabel", background=t["bg"], foreground=t["fg"], font=FONT_TITLE)
        style.configure("TLabelframe", background=t["bg"], foreground=t["fg"])
        style.configure("TLabelframe.Label", background=t["bg"], foreground=t["fg"], font=FONT_HEADER)

        style.configure("TNotebook", background=t["bg"], borderwidth=0)
        style.configure("TNotebook.Tab", background=t["tab_bg"], foreground=t["tab_fg"],
                         font=FONT_TAB, padding=[24, 13])
        style.map("TNotebook.Tab",
                  background=[("selected", t["tab_sel_bg"])],
                  foreground=[("selected", t["tab_sel_fg"])])

        style.configure("Treeview", background=t["tree_bg"], fieldbackground=t["tree_bg"],
                         foreground=t["tree_fg"], rowheight=26, font=("Segoe UI", 10, "bold"))
        style.configure("Treeview.Heading", background=t["tree_head_bg"], foreground=t["fg"],
                         font=("Segoe UI", 10, "bold"))
        style.configure("TEntry", fieldbackground=t["entry_bg"], foreground=t["entry_fg"], font=FONT_BASE)
        style.configure("TCombobox", fieldbackground=t["entry_bg"], foreground=t["entry_fg"], font=FONT_BASE)
        self.option_add("*TCombobox*Listbox.font", FONT_BASE)

        # Outward Job No - amber highlight, so it stands out as the field to pick first
        style.configure("JobNoHighlight.TCombobox", fieldbackground="#fb8c00", foreground="white",
                         font=FONT_BASE)
        style.map("JobNoHighlight.TCombobox", fieldbackground=[("readonly", "#fb8c00")],
                   foreground=[("readonly", "white")])

        # Payment section (mode + transaction details) - teal highlight, grouped together visually
        style.configure("PaymentHighlight.TCombobox", fieldbackground="#00897b", foreground="white",
                         font=FONT_BASE)
        style.map("PaymentHighlight.TCombobox", fieldbackground=[("readonly", "#00897b")],
                   foreground=[("readonly", "white")])
        style.configure("PaymentHighlight.TEntry", fieldbackground="#e0f2f1", foreground="#00332e",
                         font=FONT_BASE)

        # Parts dropdown (CX Parts / New Parts) - purple highlight, distinct from Job No/Payment
        style.configure("PartsHighlight.TCombobox", fieldbackground="#6a1b9a", foreground="white",
                         font=FONT_BASE)
        style.map("PartsHighlight.TCombobox", fieldbackground=[("readonly", "#6a1b9a")],
                   foreground=[("readonly", "white")])

        for status, color in INWARD_STATUS_COLORS.items():
            style_name = f"Status_{status.replace(' ', '_')}.TCombobox"
            style.configure(style_name, fieldbackground=color, foreground="white", font=FONT_BASE)
            style.map(style_name, fieldbackground=[("readonly", color)], foreground=[("readonly", "white")])
        if hasattr(self, "_refresh_inward_status_style"):
            self._refresh_inward_status_style()

        for widget in self._themed_text_widgets:
            try:
                widget.configure(bg=t["entry_bg"], fg=t["entry_fg"], insertbackground=t["entry_fg"],
                                  font=FONT_BASE)
            except tk.TclError:
                pass

        if hasattr(self, "logo_preview_label"):
            self.logo_preview_label.configure(background=t["bg"])

        if hasattr(self, "_refresh_status_button_colors"):
            self._refresh_status_button_colors()

        if hasattr(self, "rec_tree"):
            self.rec_tree.tag_configure(
                "month_header", background=t["header_bg"], foreground="#ffffff",
                font=("Segoe UI", 11, "bold"))

    # ------------------------------------------------------------------
    # TAB 1 : Company Profile
    # ------------------------------------------------------------------
    def build_profile_tab(self):
        frame = self.tab_profile
        pad = {"padx": 8, "pady": 6}

        ttk.Label(frame, text="Company Profile", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", padx=8, pady=(16, 12))

        self.pf_company_name = tk.StringVar()
        self.pf_company_mobile = tk.StringVar()
        self.pf_address = tk.StringVar()
        self.pf_address_line2 = tk.StringVar()
        self.pf_city = tk.StringVar()
        self.pf_state = tk.StringVar()
        self.pf_prefix = tk.StringVar()
        self.pf_job_start_no = tk.StringVar()
        self.pf_digit_start_no = tk.StringVar()
        self.pf_next_job_no = tk.StringVar()
        self.pf_logo_path = tk.StringVar()

        r = 1
        ttk.Label(frame, text="Company Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_company_name, width=45).grid(
            row=r, column=1, columnspan=2, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Mobile No:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_company_mobile, width=20).grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="(shown as 'Mo: ...' in WhatsApp messages to customers)").grid(
            row=r, column=2, columnspan=2, sticky="w")

        r += 1
        ttk.Label(frame, text="Address:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_address, width=45).grid(
            row=r, column=1, columnspan=2, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Address Line 2:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_address_line2, width=45).grid(
            row=r, column=1, columnspan=2, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="City:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_city, width=25).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="State:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_state, width=25).grid(row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Prefix:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_prefix, width=15).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="(e.g. JOB -> JOB0001)").grid(row=r, column=2, columnspan=2, sticky="w")

        r += 1
        ttk.Label(frame, text="Job start No:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_job_start_no, width=15).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Digit start No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_digit_start_no, width=15).grid(row=r, column=3, sticky="w", **pad)
        ttk.Label(frame, text="(total digits to pad to - e.g. 3 -> 002, NOT the "
                              "number of zeros)").grid(
            row=r + 1, column=2, columnspan=2, sticky="w", padx=8)

        r += 1
        ttk.Label(frame, text="Next Job No:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pf_next_job_no, width=15).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="(the number the NEXT new job will use - edit and Save\n"
                              "Profile to correct it if it ever drifts)").grid(
            row=r, column=2, columnspan=2, sticky="w")

        r += 1
        ttk.Label(frame, text="Add Logo:").grid(row=r, column=0, sticky="e", **pad)
        colored_button(frame, "Browse...", self.browse_logo, "browse", width=12).grid(
            row=r, column=1, sticky="w", **pad)

        r += 1
        self.logo_preview_label = tk.Label(frame)
        self.logo_preview_label.grid(row=r, column=1, sticky="w", padx=8, pady=6)

        r += 1
        colored_button(frame, "Save Profile", self.on_save_profile, "save", width=16).grid(
            row=r, column=1, sticky="w", padx=8, pady=18)

        self.load_profile_into_form()

    def browse_logo(self):
        path = filedialog.askopenfilename(
            title="Select Logo Image",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.gif *.bmp"), ("All files", "*.*")])
        if not path:
            return
        try:
            dest = os.path.join(LOGO_DIR, "logo" + os.path.splitext(path)[1])
            shutil.copy(path, dest)
            self.pf_logo_path.set(dest)
            self.show_logo_preview(dest)
        except Exception as e:
            messagebox.showerror("Logo", f"Could not copy logo file:\n{e}")

    def show_logo_preview(self, path):
        if not path or not os.path.exists(path):
            self.logo_preview_label.configure(image="", text="")
            return
        if PIL_AVAILABLE:
            try:
                img = Image.open(path)
                img.thumbnail((120, 120))
                photo = ImageTk.PhotoImage(img)
                self.logo_preview_label.image = photo
                self.logo_preview_label.configure(image=photo, text="")
                return
            except Exception:
                pass
        self.logo_preview_label.configure(text=os.path.basename(path), image="")

    def load_profile_into_form(self):
        p = get_profile()
        if not p:
            return
        self.pf_company_name.set(p["company_name"] or "")
        self.pf_company_mobile.set(p["company_mobile"] or "")
        self.pf_address.set(p["address"] or "")
        self.pf_address_line2.set(p["address_line2"] or "")
        self.pf_city.set(p["city"] or "")
        self.pf_state.set(p["state"] or "")
        self.pf_prefix.set(p["prefix"] or "")
        self.pf_job_start_no.set(p["job_start_no"] or "")
        self.pf_digit_start_no.set(p["digit_start_no"] or "")
        next_no = p["current_counter"]
        if next_no is None:
            try:
                next_no = int(p["job_start_no"] or 1)
            except ValueError:
                next_no = 1
        self.pf_next_job_no.set(str(next_no))
        self.pf_logo_path.set(p["logo_path"] or "")
        if p["logo_path"]:
            self.show_logo_preview(p["logo_path"])

    def on_save_profile(self):
        next_job_str = self.pf_next_job_no.get().strip()
        try:
            next_job_no = int(next_job_str)
            if next_job_no < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("Company Profile",
                                  "Next Job No must be a whole number, 1 or higher.")
            return

        data = {
            "company_name": self.pf_company_name.get().strip(),
            "company_mobile": self.pf_company_mobile.get().strip(),
            "address": self.pf_address.get().strip(),
            "address_line2": self.pf_address_line2.get().strip(),
            "city": self.pf_city.get().strip(),
            "state": self.pf_state.get().strip(),
            "prefix": self.pf_prefix.get().strip(),
            "job_start_no": self.pf_job_start_no.get().strip() or "1",
            "digit_start_no": self.pf_digit_start_no.get().strip() or "4",
            "next_job_no": next_job_no,
            "logo_path": self.pf_logo_path.get().strip() or None,
        }
        save_profile(data)
        self.refresh_header_logo()
        self.refresh_app_title()
        self.load_profile_into_form()
        # Next Job No may have just been corrected - refresh the currently-displayed
        # (unsaved) preview in Job Inward to reflect it right away.
        if hasattr(self, "iw_job_no"):
            self.on_new_job()
        messagebox.showinfo("Company Profile", "Profile saved successfully.")
        if data["company_name"]:
            self.notebook.select(self.tab_inward)

    # ------------------------------------------------------------------
    # TAB 2 : Job Inward
    # ------------------------------------------------------------------
    def build_inward_tab(self):
        frame = self.tab_inward
        pad = {"padx": 8, "pady": 5}

        ttk.Label(frame, text="Job Inward", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", padx=8, pady=(16, 6))

        # Toolbar: New Job / Clear kept right at the top, near the title
        toolbar = tk.Frame(frame)
        toolbar.grid(row=1, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 10))
        colored_button(toolbar, "New Job", self.on_new_job, "new", width=12).pack(side="left", padx=3)
        colored_button(toolbar, "Clear", self.on_clear_inward, "clear", width=12).pack(side="left", padx=3)
        self.iw_save_btn = colored_button(toolbar, "Save Job", self.on_save_job, "save", width=12)
        self.iw_save_btn.pack(side="left", padx=3)
        colored_button(toolbar, "Update Status", self.on_update_status_inward, "update", width=14).pack(
            side="left", padx=3)
        colored_button(toolbar, "Parts Supplied", self.open_parts_supplied_dialog, "parts", width=15).pack(
            side="left", padx=3)
        colored_button(toolbar, "Send WhatsApp", self.on_send_whatsapp_inward, "whatsapp", width=15).pack(
            side="left", padx=3)
        colored_button(toolbar, "Print Job Sheet (PDF)", self.on_print_job_sheet, "pdf", width=20).pack(
            side="left", padx=3)

        self.iw_job_no = tk.StringVar()
        self.iw_inward_date = tk.StringVar()
        self.iw_customer_name = tk.StringVar()
        self.iw_address = tk.StringVar()
        self.iw_mobile_no = tk.StringVar()
        self.iw_model_name = tk.StringVar()
        self.iw_sr_no = tk.StringVar()
        self.iw_login_password = tk.StringVar()
        self.iw_estimate_price = tk.StringVar()
        self.iw_status = tk.StringVar(value=STATUS_OPTIONS[0])

        for var in (self.iw_customer_name, self.iw_address, self.iw_mobile_no,
                    self.iw_model_name, self.iw_sr_no, self.iw_login_password,
                    self.iw_estimate_price, self.iw_status):
            var.trace_add("write", self._mark_inward_dirty)
        self.iw_status.trace_add("write", self._refresh_inward_status_style)

        r = 2
        ttk.Label(frame, text="Job No:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.iw_job_no, width=20, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Inward Date:").grid(row=r, column=2, sticky="e", **pad)
        inward_date_frame = tk.Frame(frame)
        inward_date_frame.grid(row=r, column=3, sticky="w", **pad)
        inward_date_entry = ttk.Entry(inward_date_frame, textvariable=self.iw_inward_date, width=16,
                                       state="readonly")
        inward_date_entry.pack(side="left")
        attach_calendar_button(inward_date_frame, inward_date_entry, self.iw_inward_date, self).pack(
            side="left", padx=(4, 0))

        r += 1
        ttk.Label(frame, text="Customer Name:").grid(row=r, column=0, sticky="e", **pad)
        self.iw_customer_combo = ttk.Combobox(frame, textvariable=self.iw_customer_name, width=28)
        self.iw_customer_combo.grid(row=r, column=1, sticky="w", **pad)
        self.iw_customer_combo.bind("<<ComboboxSelected>>", self.on_customer_selected)
        self.iw_customer_combo.bind("<KeyRelease>", self.on_customer_name_keyrelease)
        ttk.Label(frame, text="Mobile No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.iw_mobile_no, width=20).grid(row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Address:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.iw_address, width=60).grid(
            row=r, column=1, columnspan=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Model Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.iw_model_name, width=30).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Sr. No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.iw_sr_no, width=20).grid(row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Description of\nIssue in System:").grid(row=r, column=0, sticky="ne", **pad)
        self.iw_issue_text = tk.Text(frame, width=60, height=4, relief="solid", bd=1, font=FONT_BASE)
        self.iw_issue_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self.iw_issue_text.bind("<KeyRelease>", self._mark_inward_dirty)
        self._themed_text_widgets.append(self.iw_issue_text)

        r += 1
        ttk.Label(frame, text="Physical Damage:").grid(row=r, column=0, sticky="ne", **pad)
        self.iw_damage_text = tk.Text(frame, width=60, height=3, relief="solid", bd=1, font=FONT_BASE)
        self.iw_damage_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self.iw_damage_text.bind("<KeyRelease>", self._mark_inward_dirty)
        self._themed_text_widgets.append(self.iw_damage_text)

        r += 1
        ttk.Label(frame, text="Login Password:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.iw_login_password, width=30).grid(row=r, column=1, sticky="w", **pad)

        ttk.Label(frame, text="Estimate Price:").grid(row=r, column=2, sticky="e", **pad)
        price_frame = ttk.Frame(frame)
        price_frame.grid(row=r, column=3, sticky="w")
        ttk.Label(price_frame, text="₹").pack(side="left")
        ttk.Entry(price_frame, textvariable=self.iw_estimate_price, width=17).pack(side="left")

        r += 1
        ttk.Label(frame, text="Status:").grid(row=r, column=0, sticky="e", **pad)
        self.iw_status_combo = ttk.Combobox(frame, textvariable=self.iw_status, values=STATUS_OPTIONS,
                                             state="readonly", width=27, style="StatusInward.TCombobox")
        self.iw_status_combo.grid(row=r, column=1, sticky="w", **pad)
        self.iw_status_combo.bind("<<ComboboxSelected>>", self.on_inward_status_change)

        r += 1
        ttk.Label(frame, text="Remarks/\nDescription:").grid(row=r, column=0, sticky="ne", **pad)
        self.iw_remarks_text = tk.Text(frame, width=60, height=3, relief="solid", bd=1, font=FONT_BASE)
        self.iw_remarks_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self.iw_remarks_text.bind("<KeyRelease>", self._mark_inward_dirty)
        self._themed_text_widgets.append(self.iw_remarks_text)

        self.on_new_job()

    def _refresh_inward_status_style(self, *args):
        if not hasattr(self, "iw_status_combo"):
            return
        status = self.iw_status.get()
        style_name = f"Status_{status.replace(' ', '_')}.TCombobox" if status in INWARD_STATUS_COLORS \
            else "TCombobox"
        self.iw_status_combo.configure(style=style_name)

    def _mark_inward_dirty(self, *args):
        """Called whenever any Job Inward field changes - re-enables Save Job so
        edits after a save (or after loading a job) can be saved again."""
        if hasattr(self, "iw_save_btn"):
            self.iw_save_btn.configure(state="normal")

    def on_new_job(self):
        self._suppress_auto_whatsapp = False
        conn = get_conn()
        job_no = peek_job_no(conn)
        conn.close()
        self.iw_job_no.set(job_no)
        self.iw_inward_date.set(date.today().strftime("%d-%m-%Y"))
        self.iw_customer_name.set("")
        self.iw_address.set("")
        self.iw_mobile_no.set("")
        self.iw_model_name.set("")
        self.iw_sr_no.set("")
        self.iw_login_password.set("")
        self.iw_estimate_price.set("")
        self.iw_status.set(STATUS_OPTIONS[0])
        self.iw_issue_text.delete("1.0", "end")
        self.iw_damage_text.delete("1.0", "end")
        self.iw_remarks_text.delete("1.0", "end")
        self.refresh_customer_list()

    def refresh_customer_list(self):
        if hasattr(self, "iw_customer_combo"):
            self.iw_customer_combo["values"] = get_all_customer_names()

    def on_customer_name_keyrelease(self, event=None):
        """Filter the Customer Name dropdown to matches as the user types, and pop
        it open automatically so returning customers show up without having to
        click the dropdown arrow."""
        if event is not None and event.keysym in (
                "Up", "Down", "Return", "Escape", "Tab", "ISO_Left_Tab"):
            return
        typed = self.iw_customer_name.get().strip()
        all_names = get_all_customer_names()
        matches = [n for n in all_names if typed.lower() in n.lower()] if typed else all_names
        self.iw_customer_combo["values"] = matches
        try:
            if typed and matches:
                self.iw_customer_combo.tk.call("ttk::combobox::Post", self.iw_customer_combo)
                self.iw_customer_combo.focus_set()
                self.iw_customer_combo.icursor("end")
            else:
                self.iw_customer_combo.tk.call("ttk::combobox::Unpost", self.iw_customer_combo)
        except tk.TclError:
            pass

    def on_customer_selected(self, event=None):
        """Auto-fill Mobile No / Address when an existing customer is picked from the dropdown."""
        name = self.iw_customer_name.get().strip()
        customer = get_customer(name)
        if customer:
            self.iw_mobile_no.set(customer["mobile_no"] or "")
            self.iw_address.set(customer["address"] or "")

    def on_clear_inward(self):
        """Clear the input fields but keep the current Job No / Inward Date unchanged
        (only the 'New Job' button generates a new job number)."""
        self.iw_customer_name.set("")
        self.iw_address.set("")
        self.iw_mobile_no.set("")
        self.iw_model_name.set("")
        self.iw_sr_no.set("")
        self.iw_login_password.set("")
        self.iw_estimate_price.set("")
        self.iw_status.set(STATUS_OPTIONS[0])
        self.iw_issue_text.delete("1.0", "end")
        self.iw_damage_text.delete("1.0", "end")
        self.iw_remarks_text.delete("1.0", "end")

    def _maybe_send_inward_whatsapp(self, status, customer_name, mobile_no, model_name, job_no, description=""):
        """Automatic trigger - only fires for Inward / Waiting for Parts, and only if a mobile no is present.
        Suppressed entirely while editing a job sent back via 'Return to Job Inward'."""
        if self._suppress_auto_whatsapp:
            return
        if status not in AUTO_WHATSAPP_STATUSES:
            return
        if not mobile_no:
            return
        profile = get_profile()
        company = profile["company_name"] if profile else ""
        company_mobile = profile["company_mobile"] if profile else ""
        msg = compose_inward_message(status, customer_name, model_name, job_no, company, description,
                                      company_mobile)
        send_whatsapp(mobile_no, msg)

    def on_inward_status_change(self, event=None):
        """Fires the moment the Status dropdown is changed in Job Inward."""
        status = self.iw_status.get()
        description = self.iw_remarks_text.get("1.0", "end").strip()
        self._maybe_send_inward_whatsapp(
            status, self.iw_customer_name.get().strip(), self.iw_mobile_no.get().strip(),
            self.iw_model_name.get().strip(), self.iw_job_no.get().strip(), description)

    def on_send_whatsapp_inward(self):
        """Manual 'Send WhatsApp' button - sends for whatever status is currently selected."""
        mobile_no = self.iw_mobile_no.get().strip()
        if not mobile_no:
            messagebox.showwarning("Send WhatsApp", "Please enter the customer's Mobile No first.")
            return
        profile = get_profile()
        company = profile["company_name"] if profile else ""
        company_mobile = profile["company_mobile"] if profile else ""
        description = self.iw_remarks_text.get("1.0", "end").strip()
        msg = compose_inward_message(self.iw_status.get(), self.iw_customer_name.get().strip(),
                                      self.iw_model_name.get().strip(), self.iw_job_no.get().strip(),
                                      company, description, company_mobile)
        send_whatsapp(mobile_no, msg)

    def on_update_status_inward(self):
        """Quickly update just the status (and remarks) of an already-saved job."""
        job_no = self.iw_job_no.get().strip()
        conn = get_conn()
        existing = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        if not existing:
            conn.close()
            messagebox.showwarning("Update Status", "This job has not been saved yet. Use 'Save Job' first.")
            return
        prior_status = existing["status"]
        status = self.iw_status.get()
        remarks = self.iw_remarks_text.get("1.0", "end").strip()
        conn.execute("UPDATE jobs SET status=?, remarks=? WHERE job_no=?", (status, remarks, job_no))
        conn.commit()
        conn.close()
        messagebox.showinfo("Update Status", f"Status for {job_no} updated to '{status}'.")
        # Only notify the customer when the status is actually CHANGING - re-saving
        # an already-'Inward'/'Waiting for Parts' job (e.g. just editing a detail)
        # should not resend a WhatsApp message that was already sent.
        if status != prior_status:
            self._maybe_send_inward_whatsapp(status, existing["customer_name"], existing["mobile_no"],
                                              existing["model_name"], job_no, remarks)
        self.refresh_records()
        self.refresh_outward_job_list()

    # ------------------------------------------------------------------
    # Dealer / Parts Purchase window (opened from the "Dealer" button
    # in Job Outward)
    # ------------------------------------------------------------------
    def on_open_dealer_window(self):
        job_no = self.ow_job_no.get().strip()
        conn = get_conn()
        job = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not job:
            messagebox.showwarning("Dealer", "Please load a job first.")
            return

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win = tk.Toplevel(self)
        win.title(f"Dealer / Parts Purchase - Job {job_no}")
        win.geometry("780x700")
        win.configure(bg=t["bg"])
        pad = {"padx": 8, "pady": 5}

        tk.Label(win, text=f"Dealer / Parts Purchase  -  Job No: {job_no}  ({job['customer_name']})",
                 font=("Segoe UI", 12, "bold"), bg=t["bg"], fg=t["fg"]).grid(
            row=0, column=0, columnspan=4, sticky="w", padx=10, pady=(12, 10))

        form = tk.Frame(win, bg=t["bg"])
        form.grid(row=1, column=0, columnspan=4, sticky="w", padx=6)

        dealer_name = tk.StringVar()
        dealer_bill = tk.StringVar()
        purchase_date = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        part_name = tk.StringVar()
        part_sr_no = tk.StringVar()
        warranty = tk.StringVar()
        rate = tk.StringVar()
        qty = tk.StringVar()
        fare_charges = tk.StringVar()
        total = tk.StringVar()
        payment_mode = tk.StringVar()
        payment_details = tk.StringVar()
        payment_date = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        amount_paid = tk.StringVar()
        balance = tk.StringVar()

        editing_id = {"value": None}  # None = new entry, else id of row being edited

        def recalc_total(*_):
            try:
                r = float(rate.get().strip() or 0)
                q = float(qty.get().strip() or 0)
                f = float(fare_charges.get().strip() or 0)
                total.set(f"{(r * q) + f:.2f}")
            except ValueError:
                pass
            recalc_balance()

        def recalc_balance(*_):
            try:
                tot = float(total.get().strip() or 0)
                paid = float(amount_paid.get().strip() or 0)
                balance.set(f"{tot - paid:.2f}")
            except ValueError:
                balance.set("")
            update_balance_visibility()

        rate.trace_add("write", recalc_total)
        qty.trace_add("write", recalc_total)
        fare_charges.trace_add("write", recalc_total)
        amount_paid.trace_add("write", recalc_balance)

        r = 0
        ttk.Label(form, text="Dealer Name:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        dealer_combo = ttk.Combobox(form, textvariable=dealer_name, width=23, font=FONT_BASE,
                                     values=get_all_dealer_names())
        dealer_combo.grid(row=r, column=1, sticky="w", **pad)

        def on_dealer_name_keyrelease(event=None):
            """Filter/pop the Dealer Name dropdown to matches as the user types -
            same auto-suggest behaviour as Customer Name in Job Inward."""
            if event is not None and event.keysym in (
                    "Up", "Down", "Return", "Escape", "Tab", "ISO_Left_Tab"):
                return
            typed = dealer_name.get().strip()
            all_names = get_all_dealer_names()
            matches = [n for n in all_names if typed.lower() in n.lower()] if typed else all_names
            dealer_combo["values"] = matches
            try:
                if typed and matches:
                    dealer_combo.tk.call("ttk::combobox::Post", dealer_combo)
                    dealer_combo.focus_set()
                    dealer_combo.icursor("end")
                else:
                    dealer_combo.tk.call("ttk::combobox::Unpost", dealer_combo)
            except tk.TclError:
                pass
        dealer_combo.bind("<KeyRelease>", on_dealer_name_keyrelease)

        ttk.Label(form, text="Dealer Bill No:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=dealer_bill, width=22, font=FONT_BASE).grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(form, text="Purchase Date:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        pd_frame = tk.Frame(form, bg=t["bg"])
        pd_frame.grid(row=r, column=1, sticky="w", **pad)
        pd_entry = tk.Entry(pd_frame, textvariable=purchase_date, width=16, font=FONT_BASE)
        pd_entry.pack(side="left")
        attach_calendar_button(pd_frame, pd_entry, purchase_date, self).pack(side="left", padx=(4, 0))

        ttk.Label(form, text="Warranty:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=warranty, width=22, font=FONT_BASE).grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(form, text="Part Name:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        tk.Entry(form, textvariable=part_name, width=25, font=FONT_BASE).grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(form, text="Part Sr No.:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=part_sr_no, width=22, font=FONT_BASE).grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(form, text="Qty.:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        tk.Entry(form, textvariable=qty, width=25, font=FONT_BASE).grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(form, text="Rate ₹:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=rate, width=22, font=FONT_BASE).grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(form, text="Total ₹:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        tk.Entry(form, textvariable=total, width=25, font=FONT_BASE, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(form, text="Fare Charges ₹:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=fare_charges, width=22, font=FONT_BASE).grid(
            row=r, column=3, sticky="w", **pad)

        # --- Payment section ---
        r += 1
        ttk.Label(form, text="Payment Done:", font=("Segoe UI", 10, "bold"), background=t["bg"],
                   foreground=t["fg"]).grid(row=r, column=0, sticky="e", padx=8, pady=(14, 4))
        pay_mode_combo = ttk.Combobox(form, textvariable=payment_mode, values=("UPI", "Bank", "Cash"),
                                       state="readonly", width=19)
        pay_mode_combo.grid(row=r, column=1, sticky="w", pady=(14, 4))

        ttk.Label(form, text="Payment Date:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", padx=8, pady=(14, 4))
        pay_date_frame = tk.Frame(form, bg=t["bg"])
        pay_date_frame.grid(row=r, column=3, sticky="w", pady=(14, 4))
        pay_date_entry = tk.Entry(pay_date_frame, textvariable=payment_date, width=14, font=FONT_BASE)
        pay_date_entry.pack(side="left")
        attach_calendar_button(pay_date_frame, pay_date_entry, payment_date, self).pack(side="left", padx=(4, 0))

        r += 1
        details_label = ttk.Label(form, text="Transaction Detail:", background=t["bg"], foreground=t["fg"])
        details_entry = tk.Entry(form, textvariable=payment_details, width=22, font=FONT_BASE)

        def on_payment_mode_change(event=None):
            if payment_mode.get() in ("Bank", "UPI"):
                details_label.grid(row=r, column=0, sticky="e", **pad)
                details_entry.grid(row=r, column=1, sticky="w", **pad)
            else:
                details_label.grid_remove()
                details_entry.grid_remove()
                payment_details.set("")

        pay_mode_combo.bind("<<ComboboxSelected>>", on_payment_mode_change)

        r += 1
        amount_paid_label = ttk.Label(form, text="Amount Paid:", background=t["bg"], foreground=t["fg"])
        amount_paid_label.grid(row=r, column=0, sticky="e", **pad)
        tk.Entry(form, textvariable=amount_paid, width=25, font=FONT_BASE).grid(
            row=r, column=1, sticky="w", **pad)

        balance_label = ttk.Label(form, text="Balance:", background=t["bg"], foreground="#c62828",
                                   font=("Segoe UI", 10, "bold"))
        balance_entry = tk.Entry(form, textvariable=balance, width=22, font=FONT_BASE, state="readonly")

        def update_balance_visibility():
            # Balance only shows once a payment has actually been entered against this part.
            try:
                paid_val = float(amount_paid.get().strip() or 0)
            except ValueError:
                paid_val = 0
            if paid_val > 0:
                balance_label.grid(row=r, column=2, sticky="e", **pad)
                balance_entry.grid(row=r, column=3, sticky="w", **pad)
            else:
                balance_label.grid_remove()
                balance_entry.grid_remove()

        # --- Save / Clear / Delete toolbar ---
        btn_row = tk.Frame(win, bg=t["bg"])
        btn_row.grid(row=2, column=0, columnspan=4, sticky="w", padx=10, pady=(16, 6))

        def clear_form():
            editing_id["value"] = None
            dealer_name.set(""); dealer_bill.set("")
            purchase_date.set(date.today().strftime("%d-%m-%Y"))
            part_name.set(""); part_sr_no.set(""); warranty.set("")
            rate.set(""); qty.set(""); fare_charges.set(""); total.set("")
            payment_mode.set(""); payment_details.set("")
            payment_date.set(date.today().strftime("%d-%m-%Y"))
            amount_paid.set(""); balance.set("")
            on_payment_mode_change()
            update_balance_visibility()
            save_btn.configure(text="Save Entry")
            dealer_combo["values"] = get_all_dealer_names()

        def save_entry():
            if not part_name.get().strip():
                messagebox.showwarning("Dealer", "Please enter at least the Part Name.")
                return
            conn = get_conn()
            values = (job_no, dealer_name.get().strip(), dealer_bill.get().strip(),
                      purchase_date.get().strip(), part_name.get().strip(), part_sr_no.get().strip(),
                      warranty.get().strip(), rate.get().strip(), qty.get().strip(),
                      fare_charges.get().strip(), total.get().strip(), payment_date.get().strip(),
                      payment_mode.get().strip(), payment_details.get().strip(),
                      amount_paid.get().strip(), balance.get().strip())
            if editing_id["value"] is None:
                conn.execute("""INSERT INTO dealer_purchases
                    (job_no, dealer_name, dealer_bill, purchase_date, part_name, part_sr_no, warranty,
                     rate, qty, fare_charges, total, payment_date, payment_mode, payment_details,
                     amount_paid, balance)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", values)
            else:
                conn.execute("""UPDATE dealer_purchases SET dealer_name=?, dealer_bill=?, purchase_date=?,
                    part_name=?, part_sr_no=?, warranty=?, rate=?, qty=?, fare_charges=?, total=?,
                    payment_date=?, payment_mode=?, payment_details=?, amount_paid=?, balance=? WHERE id=?""",
                    values[1:] + (editing_id["value"],))
            conn.commit()
            conn.close()
            clear_form()
            refresh_list()

        def load_row_for_edit(event=None):
            sel = tree.selection()
            if not sel:
                return
            row_id = int(sel[0])
            conn = get_conn()
            row = conn.execute("SELECT * FROM dealer_purchases WHERE id=?", (row_id,)).fetchone()
            conn.close()
            if not row:
                return
            editing_id["value"] = row["id"]
            dealer_name.set(row["dealer_name"] or "")
            dealer_bill.set(row["dealer_bill"] or "")
            purchase_date.set(row["purchase_date"] or "")
            part_name.set(row["part_name"] or "")
            part_sr_no.set(row["part_sr_no"] or "")
            warranty.set(row["warranty"] or "")
            rate.set(row["rate"] or "")
            qty.set(row["qty"] or "")
            fare_charges.set(row["fare_charges"] or "")
            total.set(row["total"] or "")
            payment_mode.set(row["payment_mode"] or "")
            payment_details.set(row["payment_details"] or "")
            payment_date.set(row["payment_date"] or date.today().strftime("%d-%m-%Y"))
            amount_paid.set(row["amount_paid"] or "")
            balance.set(row["balance"] or "")
            on_payment_mode_change()
            update_balance_visibility()
            save_btn.configure(text="Update Entry")

        def delete_selected():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Dealer", "Select a row to delete first.")
                return
            if not messagebox.askyesno("Delete Entry", "Delete this dealer/part entry?"):
                return
            conn = get_conn()
            conn.execute("DELETE FROM dealer_purchases WHERE id=?", (int(sel[0]),))
            conn.commit()
            conn.close()
            clear_form()
            refresh_list()

        save_btn = colored_button(btn_row, "Save Entry", save_entry, "save", width=14)
        save_btn.pack(side="left", padx=3)
        colored_button(btn_row, "Clear", clear_form, "clear", width=12).pack(side="left", padx=3)
        colored_button(btn_row, "Delete Selected", delete_selected, "delete", width=16).pack(side="left", padx=3)
        colored_button(btn_row, "Close", win.destroy, "clear", width=10).pack(side="left", padx=3)

        # --- List of existing entries for this job ---
        cols = ("dealer_name", "part_name", "qty", "rate", "fare_charges", "total", "purchase_date",
                "payment_mode", "amount_paid", "balance")
        headers = {"dealer_name": "Dealer", "part_name": "Part Name", "qty": "Qty", "rate": "Rate ₹",
                   "fare_charges": "Fare ₹", "total": "Total ₹", "purchase_date": "Purchase Date",
                   "payment_mode": "Paid By", "amount_paid": "Amount Paid", "balance": "Balance"}
        tree = ttk.Treeview(win, columns=cols, show="headings", height=8)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=80, anchor="w")
        tree.grid(row=3, column=0, columnspan=4, sticky="nsew", padx=10, pady=(10, 10))
        tree.bind("<<TreeviewSelect>>", load_row_for_edit)
        win.grid_rowconfigure(3, weight=1)

        def refresh_list():
            tree.delete(*tree.get_children())
            conn = get_conn()
            rows = conn.execute("SELECT * FROM dealer_purchases WHERE job_no=? ORDER BY id DESC",
                                 (job_no,)).fetchall()
            conn.close()
            for row in rows:
                tree.insert("", "end", iid=str(row["id"]), values=(
                    row["dealer_name"], row["part_name"], row["qty"], row["rate"], row["fare_charges"],
                    row["total"], row["purchase_date"], row["payment_mode"], row["amount_paid"],
                    row["balance"]))

        on_payment_mode_change()
        update_balance_visibility()
        refresh_list()

    def show_dealer_parts_window(self, job_no):
        """Read-only list of parts a dealer supplied for a job (entered via the
        'Dealer' button in Job Inward). Used by the 'Dealer' button in both
        Job Outward and All Records - editing still only happens in Job Inward."""
        if not job_no:
            messagebox.showwarning("Dealer", "Please load/select a job first.")
            return
        conn = get_conn()
        rows = conn.execute("SELECT * FROM dealer_purchases WHERE job_no=? ORDER BY id DESC",
                             (job_no,)).fetchall()
        conn.close()

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win = tk.Toplevel(self)
        win.title(f"Dealer / Parts Supplied - Job {job_no}")
        win.geometry("920x420")
        win.configure(bg=t["bg"])

        tk.Label(win, text=f"Parts Supplied by Dealer - Job No: {job_no}",
                 font=("Segoe UI", 12, "bold"), bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=12, pady=(12, 8))

        cols = ("dealer_name", "dealer_bill", "part_name", "job_no", "part_sr_no", "warranty", "qty", "rate",
                "total", "purchase_date", "payment_mode")
        headers = {"dealer_name": "Dealer", "dealer_bill": "Dealer Bill", "part_name": "Part Name",
                   "job_no": "Job No", "part_sr_no": "Part SR No", "warranty": "Warranty", "qty": "Qty",
                   "rate": "Rate ₹", "total": "Total ₹", "purchase_date": "Purchase Date",
                   "payment_mode": "Paid By"}

        tree_frame = tk.Frame(win, bg=t["bg"])
        tree_frame.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=12)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=95, anchor="w")
        hbar = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
        tree.configure(xscrollcommand=hbar.set)
        tree.pack(side="top", fill="both", expand=True)
        hbar.pack(side="bottom", fill="x")

        for row in rows:
            tree.insert("", "end", values=(row["dealer_name"], row["dealer_bill"], row["part_name"],
                                            row["job_no"], row["part_sr_no"], row["warranty"], row["qty"],
                                            row["rate"], row["total"], row["purchase_date"],
                                            row["payment_mode"]))

        if not rows:
            tk.Label(win, text="No dealer/part records found for this job (add them from the "
                                "'Dealer' button in Job Inward).", bg=t["bg"], fg=t["fg"]).pack(
                anchor="w", padx=12, pady=(0, 12))

    # ------------------------------------------------------------------
    # Parts Supplied dialog (checkbox + structured sub-fields + description
    # per part, plus part-return workflow)
    # ------------------------------------------------------------------
    def _make_uppercase_trace(self, var):
        """Forces everything typed into `var` to uppercase as the user types,
        without triggering an infinite set() loop."""
        def cb(*_args):
            cur = var.get()
            up = cur.upper()
            if cur != up:
                var.set(up)
        var.trace_add("write", cb)

    def _build_part_checklist_row(self, parent, t, part, data, context, custom_field_specs=None):
        """Builds one part's row (checkbox + structured sub-fields + description) inside
        `parent`. `context` is 'inward' or 'outward' (only affects Motherboard's 2nd-field
        label). `custom_field_specs`, if given, overrides the PART_FIELD_SPECS lookup - used
        for user-added custom parts that aren't one of the predefined names.
        Returns a dict of the row's vars/widgets for the caller to wire up."""
        cvar = tk.BooleanVar(value=data["supplied"])
        dvar = tk.StringVar(value=data["description"])
        self._make_uppercase_trace(dvar)

        field_specs = list(custom_field_specs) if custom_field_specs is not None else list(
            PART_FIELD_SPECS.get(part, [("make", "Make"), ("sr_no", "Sr No.")]))
        if context == "outward":
            field_specs.append(("price", "Price ₹"))
        sub_vars = {}
        sub_entries = {}

        row_wrap = tk.Frame(parent, bg=t["bg"], highlightbackground="#999999", highlightthickness=1)
        row_wrap.pack(fill="x", pady=4, padx=2)

        line1 = tk.Frame(row_wrap, bg=t["bg"])
        line1.pack(fill="x", padx=6, pady=(6, 2))

        cb = tk.Checkbutton(line1, text=part, variable=cvar, width=13, anchor="w",
                             bg=t["bg"], fg=t["fg"], selectcolor=t["entry_bg"], font=FONT_BASE)
        cb.pack(side="left")

        for field_key, label in field_specs:
            if part == "Motherboard" and field_key == "model":
                label = MOTHERBOARD_FIELD2_LABEL.get(context, label)
            svar = tk.StringVar(value=data.get(field_key, ""))
            sub_vars[field_key] = svar
            ttk.Label(line1, text=label + ":", background=t["bg"], foreground=t["fg"],
                      font=FONT_SMALL_BOLD).pack(side="left", padx=(8, 3))
            ent = tk.Entry(line1, textvariable=svar, width=12, font=FONT_BASE,
                            state=("normal" if data["supplied"] else "disabled"))
            ent.pack(side="left")
            sub_entries[field_key] = ent

        line2 = tk.Frame(row_wrap, bg=t["bg"])
        line2.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Label(line2, text="Description:", background=t["bg"], foreground=t["fg"],
                  font=FONT_SMALL_BOLD).pack(side="left", padx=(21, 4))
        desc_entry = tk.Entry(line2, textvariable=dvar, width=48, font=FONT_BASE,
                               state=("normal" if data["supplied"] else "disabled"))
        desc_entry.pack(side="left")

        status_lbl = tk.Label(line2, text="", bg=t["bg"], fg="#c62828", font=FONT_SMALL_BOLD)
        status_lbl.pack(side="left", padx=(8, 0))
        if data.get("returned"):
            return_date = data.get("return_date", "")
            date_part = f" {return_date}" if return_date else ""
            note = f"(returned{date_part}: {data['return_description']})" if data["return_description"] \
                else f"(returned{date_part})"
            status_lbl.configure(text=note)
        elif data.get("supplied") and data.get("part_back_date"):
            status_lbl.configure(text=f"(back on {data['part_back_date']})", fg="#2e7d32")

        def toggle_entry():
            state = "normal" if cvar.get() else "disabled"
            desc_entry.configure(state=state)
            for e in sub_entries.values():
                e.configure(state=state)
            if state == "disabled":
                dvar.set("")
                for v in sub_vars.values():
                    v.set("")
        cb.configure(command=toggle_entry)

        return {"checked": cvar, "description": dvar, "sub_vars": sub_vars, "sub_entries": sub_entries,
                "desc_entry": desc_entry, "checkbox": cb, "status_label": status_lbl,
                "toggle": toggle_entry, "frame": row_wrap}

    def open_parts_supplied_dialog(self):
        job_no = self.iw_job_no.get().strip()
        conn = get_conn()
        job = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not job:
            messagebox.showwarning("Parts Supplied", "This job has not been saved yet. Use 'Save Job' first.")
            return

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        RETURN_PLACEHOLDER = "Select from Parts Supplied"
        PART_FIELDS = [("make", "Make"), ("model", "Model"), ("sr_no", "Sr. No."), ("capacity", "Capacity")]

        win = tk.Toplevel(self)
        win.title(f"Parts Supplied - Job {job_no}")
        win.geometry("760x700")
        win.configure(bg=t["bg"])

        tk.Label(win, text=f"Parts Supplied  -  Job No: {job_no}  ({job['customer_name']})",
                 font=("Segoe UI", 12, "bold"), bg=t["bg"], fg=t["fg"]).pack(
            anchor="w", padx=14, pady=(14, 10))

        # No predefined checklist any more - the user adds only the parts relevant to
        # this job via "Add Part" below. Anything already saved for this job loads back in.
        rows_frame = tk.Frame(win, bg=t["bg"])
        rows_frame.pack(fill="x", padx=14)

        parts_data = get_job_parts(job_no)
        had_existing = len(parts_data) > 0
        part_rows = {}
        for part, data in parts_data.items():
            part_rows[part] = self._build_part_checklist_row(
                rows_frame, t, part, data, "inward", custom_field_specs=PART_FIELDS)
            part_rows[part]["returned_state"] = data.get("returned", False)

        # --- Save / Edit / Add Part / Delete Field / Clear / Close buttons ---
        btn_frame = tk.Frame(win, bg=t["bg"])
        btn_frame.pack(fill="x", padx=14, pady=(16, 10))

        def set_locked(locked):
            for part in list(part_rows.keys()):
                pr = part_rows[part]
                pr["checkbox"].configure(state="disabled" if locked else "normal")
                if locked:
                    pr["desc_entry"].configure(state="disabled")
                    for e in pr["sub_entries"].values():
                        e.configure(state="disabled")
                else:
                    pr["toggle"]()  # re-applies the correct enabled/disabled state per checkbox

        def do_add_part():
            name = simpledialog.askstring("Add Part", "Enter the part name:", parent=win)
            if not name:
                return
            name = name.strip()
            if not name:
                return
            existing_lower = {p.lower() for p in part_rows}
            if name.lower() in existing_lower:
                messagebox.showwarning("Add Part", f"'{name}' is already in the list.", parent=win)
                return
            blank_data = {"supplied": True, "description": "", "make": "", "model": "",
                           "capacity": "", "sr_no": "", "returned": False, "return_description": ""}
            part_rows[name] = self._build_part_checklist_row(
                rows_frame, t, name, blank_data, "inward", custom_field_specs=PART_FIELDS)
            part_rows[name]["checked"].set(True)
            part_rows[name]["toggle"]()
            save_btn.configure(state="normal")
            edit_btn.configure(state="disabled")
            refresh_return_combo()

        def do_save():
            """Saves the current checkbox/sub-field/description state for every part, then locks
            the form - click Edit to unlock it again for further changes."""
            for part in list(part_rows.keys()):
                pr = part_rows[part]
                sub = {k: v.get().strip() for k, v in pr["sub_vars"].items()}
                save_job_part(job_no, part, pr["checked"].get(), pr["description"].get().strip(),
                               make=sub.get("make", ""), model=sub.get("model", ""),
                               capacity=sub.get("capacity", ""), sr_no=sub.get("sr_no", ""))
            set_locked(True)
            save_btn.configure(state="disabled")
            edit_btn.configure(state="normal" if part_rows else "disabled")
            messagebox.showinfo("Parts Supplied", "Parts list saved.", parent=win)
            refresh_return_combo()

        def do_edit():
            """Unlocks the saved parts list so the checkbox/fields for any part can be edited again."""
            set_locked(False)
            save_btn.configure(state="normal")
            edit_btn.configure(state="disabled")

        def do_delete_field():
            """Deletes the saved details for whichever part(s) currently have their checkbox
            ticked, removing those rows entirely - not the whole record, just the selected part(s)."""
            selected_parts = [p for p in list(part_rows.keys()) if part_rows[p]["checked"].get()]
            if not selected_parts:
                messagebox.showwarning("Delete Field",
                                        "Tick the checkbox of the part(s) you want to delete first.",
                                        parent=win)
                return
            if not messagebox.askyesno("Delete Field",
                                        f"Delete the saved details for: {', '.join(selected_parts)}?",
                                        parent=win):
                return
            for part in selected_parts:
                delete_job_part(job_no, part)
                part_rows[part]["frame"].destroy()
                del part_rows[part]
            messagebox.showinfo("Delete Field", "Selected part details deleted.", parent=win)
            refresh_return_combo()

        def do_clear():
            for part in list(part_rows.keys()):
                pr = part_rows[part]
                pr["checked"].set(False)
                pr["description"].set("")
                for v in pr["sub_vars"].values():
                    v.set("")
                pr["toggle"]()

        save_btn = colored_button(btn_frame, "Save", do_save, "save", width=11)
        save_btn.pack(side="left", padx=3)
        edit_btn = colored_button(btn_frame, "Edit", do_edit, "update", width=11)
        edit_btn.pack(side="left", padx=3)
        colored_button(btn_frame, "Add Part", do_add_part, "new", width=11).pack(side="left", padx=3)
        colored_button(btn_frame, "Delete Field", do_delete_field, "delete", width=13).pack(
            side="left", padx=3)
        colored_button(btn_frame, "Clear", do_clear, "clear", width=11).pack(side="left", padx=3)
        colored_button(btn_frame, "Close", win.destroy, "clear", width=11).pack(side="left", padx=3)

        if had_existing:
            set_locked(True)
            save_btn.configure(state="disabled")
        else:
            save_btn.configure(state="disabled")
            edit_btn.configure(state="disabled")

        # --- Part Returned (while job is In Progress) - only checked/supplied parts are offered ---
        tk.Frame(win, bg="#999999", height=1).pack(fill="x", padx=14, pady=(6, 12))
        tk.Label(win, text="Part Returned (while job is In Progress)", font=FONT_HEADER,
                 bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=14, pady=(0, 8))

        return_frame = tk.Frame(win, bg=t["bg"])
        return_frame.pack(fill="x", padx=14)

        ttk.Label(return_frame, text="Select Part:", background=t["bg"], foreground=t["fg"],
                  font=FONT_SMALL_BOLD).grid(row=0, column=0, sticky="e", padx=(0, 6), pady=4)
        return_part_var = tk.StringVar(value=RETURN_PLACEHOLDER)
        return_combo = ttk.Combobox(return_frame, textvariable=return_part_var, width=28, state="readonly")
        return_combo.grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(return_frame, text="Return Date:", background=t["bg"], foreground=t["fg"],
                  font=FONT_SMALL_BOLD).grid(row=0, column=2, sticky="e", padx=(14, 6), pady=4)
        return_date_var = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        return_date_frame = tk.Frame(return_frame, bg=t["bg"])
        return_date_frame.grid(row=0, column=3, sticky="w", pady=4)
        return_date_entry = ttk.Entry(return_date_frame, textvariable=return_date_var, width=13)
        return_date_entry.pack(side="left")
        attach_calendar_button(return_date_frame, return_date_entry, return_date_var, self).pack(
            side="left", padx=(4, 0))

        ttk.Label(return_frame, text="Description:", background=t["bg"], foreground=t["fg"],
                  font=FONT_SMALL_BOLD).grid(row=1, column=0, sticky="e", padx=(0, 6), pady=4)
        return_desc_var = tk.StringVar()
        self._make_uppercase_trace(return_desc_var)
        tk.Entry(return_frame, textvariable=return_desc_var, width=42, font=FONT_BASE).grid(
            row=1, column=1, columnspan=3, sticky="w", pady=4)

        def refresh_return_combo():
            supplied_parts = [p for p in part_rows if part_rows[p]["checked"].get()]
            return_combo["values"] = [RETURN_PLACEHOLDER] + supplied_parts
            if return_part_var.get() not in supplied_parts:
                return_part_var.set(RETURN_PLACEHOLDER)

        def do_return_part():
            part = return_part_var.get().strip()
            if not part or part == RETURN_PLACEHOLDER:
                messagebox.showwarning("Part Returned", "Select which part is being returned.", parent=win)
                return
            description = return_desc_var.get().strip()
            return_date_val = return_date_var.get().strip()
            mark_job_part_returned(job_no, part, description, return_date_val)
            pr = part_rows[part]
            pr["checked"].set(False)
            pr["description"].set("")
            for v in pr["sub_vars"].values():
                v.set("")
            pr["toggle"]()
            date_part = f" {return_date_val}" if return_date_val else ""
            note = f"(returned{date_part}: {description})" if description else f"(returned{date_part})"
            pr["status_label"].configure(text=note)
            pr["returned_state"] = True
            return_desc_var.set("")
            return_date_var.set(date.today().strftime("%d-%m-%Y"))
            refresh_return_combo()
            refresh_back_combo()
            messagebox.showinfo("Part Returned", f"{part} marked as returned.", parent=win)

        colored_button(return_frame, "Return Part", do_return_part, "delete", width=14).grid(
            row=2, column=1, sticky="w", pady=(8, 0))

        refresh_return_combo()

        # --- Part Back - brings a previously-returned part back into Parts Supplied ---
        tk.Frame(win, bg="#999999", height=1).pack(fill="x", padx=14, pady=(14, 12))
        tk.Label(win, text="Part Back", font=FONT_HEADER, bg=t["bg"], fg=t["fg"]).pack(
            anchor="w", padx=14, pady=(0, 8))

        back_frame = tk.Frame(win, bg=t["bg"])
        back_frame.pack(fill="x", padx=14, pady=(0, 14))

        BACK_PLACEHOLDER = "Select from Returned Parts"
        ttk.Label(back_frame, text="Part Back:", background=t["bg"], foreground=t["fg"],
                  font=FONT_SMALL_BOLD).grid(row=0, column=0, sticky="e", padx=(0, 6), pady=4)
        back_part_var = tk.StringVar(value=BACK_PLACEHOLDER)
        back_combo = ttk.Combobox(back_frame, textvariable=back_part_var, width=28, state="readonly")
        back_combo.grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(back_frame, text="Date:", background=t["bg"], foreground=t["fg"],
                  font=FONT_SMALL_BOLD).grid(row=0, column=2, sticky="e", padx=(14, 6), pady=4)
        back_date_var = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        back_date_frame = tk.Frame(back_frame, bg=t["bg"])
        back_date_frame.grid(row=0, column=3, sticky="w", pady=4)
        back_date_entry = ttk.Entry(back_date_frame, textvariable=back_date_var, width=13)
        back_date_entry.pack(side="left")
        attach_calendar_button(back_date_frame, back_date_entry, back_date_var, self).pack(
            side="left", padx=(4, 0))

        def refresh_back_combo():
            returned_parts = [p for p in part_rows if part_rows[p].get("returned_state")]
            back_combo["values"] = [BACK_PLACEHOLDER] + returned_parts
            if back_part_var.get() not in returned_parts:
                back_part_var.set(BACK_PLACEHOLDER)

        def do_part_resumed():
            part = back_part_var.get().strip()
            if not part or part == BACK_PLACEHOLDER:
                messagebox.showwarning("Part Back", "Select which returned part is coming back.", parent=win)
                return
            back_date_val = back_date_var.get().strip()
            mark_job_part_resumed(job_no, part, back_date_val)
            pr = part_rows[part]
            pr["checked"].set(True)
            pr["toggle"]()
            pr["status_label"].configure(text=f"(back on {back_date_val})" if back_date_val else "",
                                          fg="#2e7d32")
            pr["returned_state"] = False
            back_date_var.set(date.today().strftime("%d-%m-%Y"))
            refresh_return_combo()
            refresh_back_combo()
            messagebox.showinfo("Part Back", f"{part} added back into Parts Supplied.", parent=win)

        colored_button(back_frame, "Part Resumed", do_part_resumed, "save", width=16).grid(
            row=1, column=1, sticky="w", pady=(8, 0))

        refresh_back_combo()

    def on_save_job(self):
        job_no = self.iw_job_no.get().strip()
        customer_name = self.iw_customer_name.get().strip()
        mobile_no = self.iw_mobile_no.get().strip()
        if not customer_name or not mobile_no:
            messagebox.showwarning("Job Inward", "Customer Name and Mobile No are required.")
            return

        status = self.iw_status.get()
        remarks = self.iw_remarks_text.get("1.0", "end").strip()
        data = dict(
            job_no=job_no,
            inward_date=self.iw_inward_date.get(),
            customer_name=customer_name,
            address=self.iw_address.get().strip(),
            mobile_no=mobile_no,
            model_name=self.iw_model_name.get().strip(),
            sr_no=self.iw_sr_no.get().strip(),
            issue_description=self.iw_issue_text.get("1.0", "end").strip(),
            physical_damage=self.iw_damage_text.get("1.0", "end").strip(),
            login_password=self.iw_login_password.get().strip(),
            estimate_price=self.iw_estimate_price.get().strip(),
            status=status,
            remarks=remarks,
        )

        conn = get_conn()
        existing = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        if existing:
            conn.execute("""
                UPDATE jobs SET inward_date=?, customer_name=?, address=?, mobile_no=?,
                    model_name=?, sr_no=?, issue_description=?, physical_damage=?,
                    login_password=?, estimate_price=?, status=?, remarks=?
                WHERE job_no=?
            """, (data["inward_date"], data["customer_name"], data["address"], data["mobile_no"],
                  data["model_name"], data["sr_no"], data["issue_description"], data["physical_damage"],
                  data["login_password"], data["estimate_price"], data["status"], data["remarks"],
                  job_no))
        else:
            conn.execute("""
                INSERT INTO jobs (job_no, inward_date, customer_name, address, mobile_no,
                    model_name, sr_no, issue_description, physical_damage, login_password,
                    estimate_price, status, remarks)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (data["job_no"], data["inward_date"], data["customer_name"], data["address"],
                  data["mobile_no"], data["model_name"], data["sr_no"], data["issue_description"],
                  data["physical_damage"], data["login_password"], data["estimate_price"],
                  data["status"], data["remarks"]))
            # Only a genuinely new job actually consumes/advances the job number
            # sequence - editing an already-saved job never should.
            consume_job_no(conn)
        conn.commit()
        conn.close()

        upsert_customer(customer_name, mobile_no, data["address"])
        self.refresh_customer_list()

        messagebox.showinfo("Job Inward", f"Job {job_no} saved successfully.")
        self.iw_save_btn.configure(state="disabled")

        # Only notify the customer via WhatsApp when this is a brand-new job being
        # created, or the status is actually CHANGING on an existing job - re-saving
        # an already-'Inward'/'Waiting for Parts' job (e.g. just editing a detail
        # loaded from All Records) should not resend a message that already went out.
        is_new_job = not existing
        status_changed = existing and existing["status"] != status
        if is_new_job or status_changed:
            self._maybe_send_inward_whatsapp(status, customer_name, mobile_no,
                                              data["model_name"], job_no, remarks)

        self.refresh_records()
        self.refresh_outward_job_list()

    def load_job_into_inward(self, job_row):
        self._suppress_auto_whatsapp = False
        self.iw_job_no.set(job_row["job_no"])
        self.iw_inward_date.set(job_row["inward_date"] or "")
        self.iw_customer_name.set(job_row["customer_name"] or "")
        self.iw_address.set(job_row["address"] or "")
        self.iw_mobile_no.set(job_row["mobile_no"] or "")
        self.iw_model_name.set(job_row["model_name"] or "")
        self.iw_sr_no.set(job_row["sr_no"] or "")
        self.iw_login_password.set(job_row["login_password"] or "")
        self.iw_estimate_price.set(job_row["estimate_price"] or "")
        self.iw_status.set(job_row["status"] or STATUS_OPTIONS[0])
        self.iw_issue_text.delete("1.0", "end")
        self.iw_issue_text.insert("1.0", job_row["issue_description"] or "")
        self.iw_damage_text.delete("1.0", "end")
        self.iw_damage_text.insert("1.0", job_row["physical_damage"] or "")
        self.iw_remarks_text.delete("1.0", "end")
        self.iw_remarks_text.insert("1.0", job_row["remarks"] or "")
        self.notebook.select(self.tab_inward)

    # ------------------------------------------------------------------
    # PDF Job Sheet
    # ------------------------------------------------------------------
    def on_print_job_sheet(self):
        job_no = self.iw_job_no.get().strip()
        if not job_no:
            messagebox.showwarning("Print Job Sheet", "No job loaded.")
            return

        profile = get_profile()
        company = (profile["company_name"] or "Service Center") if profile else "Service Center"
        company_mobile = (profile["company_mobile"] or "") if profile else ""
        addr_line = ""
        if profile:
            addr_line = ", ".join(filter(None, [profile["address"], profile["address_line2"],
                                                  profile["city"], profile["state"]]))

        pdf = FPDF() if FPDF_AVAILABLE else SimplePDF()
        pdf.add_page()

        # --- Letterhead: logo on the left, shop name / full address / mobile stacked to its right ---
        logo_placed = False
        if profile and profile["logo_path"] and os.path.exists(profile["logo_path"]):
            try:
                pdf.image(profile["logo_path"], x=10, y=8, w=26)
                logo_placed = True
            except Exception:
                pass
        text_x = 40 if logo_placed else 10

        pdf.set_x(text_x)
        pdf.set_font("Helvetica", "B", 16)
        pdf.cell(0, 8, company, ln=1)

        if addr_line:
            pdf.set_x(text_x)
            pdf.set_font("Helvetica", "", 10)
            pdf.cell(0, 6, addr_line, ln=1)

        pdf.set_x(text_x)
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(0, 6, f"Mobile No: {company_mobile}" if company_mobile else "Mobile No: -", ln=1)

        pdf.ln(3)
        pdf.set_draw_color(34, 52, 95)
        pdf.set_line_width(0.6)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(5)

        # --- Title ---
        pdf.set_font("Helvetica", "B", 15)
        pdf.cell(0, 9, "JOB SHEET INWARD", ln=1, align="C")
        pdf.ln(3)

        # --- Job No / Date / Status ---
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(28, 8, "Job No:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(52, 8, job_no)
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(20, 8, "Date:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(40, 8, self.iw_inward_date.get() or "-")
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(20, 8, "Status:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(0, 8, self.iw_status.get() or "-", ln=1)

        # --- Customer (left) / Mobile (right) ---
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(28, 8, "Customer:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(72, 8, self.iw_customer_name.get() or "-")
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(20, 8, "Mobile:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(0, 8, self.iw_mobile_no.get() or "-", ln=1)

        # --- Login Password (for Windows login) ---
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(28, 8, "Login Pass:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(72, 8, self.iw_login_password.get() or "-")
        pdf.set_font("Helvetica", "I", 9)
        pdf.cell(0, 8, "(for Windows login)", ln=1)

        # --- Model / Sr. No ---
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(28, 8, "Model:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(72, 8, self.iw_model_name.get() or "-")
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(20, 8, "Sr. No:")
        pdf.set_font("Helvetica", "", 11)
        pdf.cell(0, 8, self.iw_sr_no.get() or "-", ln=1)

        # --- Description of Issue ---
        pdf.ln(2)
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.multi_cell(190, 7, "Description of Issue:")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(190, 7, self.iw_issue_text.get("1.0", "end").strip() or "-")

        LINE_GAP = 8  # one printed line's worth of vertical space

        # --- Parts Supplied (own section, 3 lines of clear space above it) ---
        pdf.ln(LINE_GAP * 3)
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.multi_cell(190, 7, "Parts Supplied:")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 11)
        parts_data = get_job_parts(job_no)
        supplied_lines = [format_part_line_for_sheet(name, data)
                           for name, data in parts_data.items() if data.get("supplied")]
        pdf.multi_cell(190, 7, "\n".join(supplied_lines) if supplied_lines else "-")

        # --- Physical Damage (own section, 3 lines of clear space above it) ---
        pdf.ln(LINE_GAP * 3)
        pdf.set_x(10)
        pdf.set_font("Helvetica", "B", 11)
        pdf.multi_cell(190, 7, "Physical Damage:")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(190, 7, self.iw_damage_text.get("1.0", "end").strip() or "-")

        remarks = self.iw_remarks_text.get("1.0", "end").strip()
        if remarks:
            pdf.ln(2)
            pdf.set_x(10)
            pdf.set_font("Helvetica", "B", 11)
            pdf.multi_cell(190, 7, "Remarks:")
            pdf.set_x(10)
            pdf.set_font("Helvetica", "", 11)
            pdf.multi_cell(190, 7, remarks)

        # --- Estimate Charge - right side, bottom (own section, 3 lines of clear space above it) ---
        pdf.ln(LINE_GAP * 3)
        price = self.iw_estimate_price.get().strip()
        price_display = f"Rs. {price}" if price else "-"
        pdf.set_x(105)
        pdf.set_font("Helvetica", "B", 13)
        pdf.cell(48, 9, "Estimate Charge:")
        pdf.cell(0, 9, price_display, ln=1)

        pdf.ln(10)
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(190, 8, "Customer Signature: ______________________")

        default_name = f"JobSheet_{job_no}.pdf"
        path = filedialog.asksaveasfilename(title="Save Job Sheet", defaultextension=".pdf",
                                             initialfile=default_name,
                                             filetypes=[("PDF files", "*.pdf")])
        if not path:
            return
        try:
            pdf.output(path)
        except Exception as e:
            messagebox.showerror("Print Job Sheet", f"Failed to save PDF:\n{e}")
            return

        messagebox.showinfo("Print Job Sheet", f"Job sheet saved:\n{path}")
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # non-blocking on Windows
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            else:
                subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception:
            pass  # opening is a convenience only - the PDF is already saved either way

    # ------------------------------------------------------------------
    # TAB 3 : All Records
    # ------------------------------------------------------------------
    def build_records_tab(self):
        frame = self.tab_records

        top = tk.Frame(frame)
        top.pack(fill="x", padx=8, pady=12)

        ttk.Label(top, text="Search:").pack(side="left", padx=(0, 4))
        self.rec_search_var = tk.StringVar()
        search_entry = ttk.Entry(top, textvariable=self.rec_search_var, width=20)
        search_entry.pack(side="left", padx=4)
        search_entry.bind("<Return>", lambda e: self.on_search_records())

        colored_button(top, "Search", self.on_search_records, "search", width=10).pack(side="left", padx=3)
        colored_button(top, "Show All", self.refresh_records, "showall", width=10).pack(side="left", padx=3)
        colored_button(top, "Import Backup", self.on_import_csv, "import", width=13).pack(side="left", padx=(18, 3))
        colored_button(top, "Export Backup", self.on_export_csv, "export", width=13).pack(side="left", padx=3)
        colored_button(top, "Monthly Breakup", self.on_monthly_breakup, "monthly", width=15).pack(
            side="left", padx=(18, 3))
        self._build_partner_job_menu_button(top).pack(side="left", padx=3)

        self.rec_delete_btn = colored_button(top, "Delete", self.on_delete_record, "delete", width=10)
        self.rec_delete_btn.pack(side="left", padx=(18, 3))
        self.rec_delete_btn.configure(state="disabled")

        self.rec_dealer_btn = colored_button(top, "Dealer", self.on_view_dealer_parts_records, "dealer", width=10)
        self.rec_dealer_btn.pack(side="left", padx=3)
        self.rec_dealer_btn.configure(state="disabled")

        cols = [c[0] for c in RECORD_COLUMNS]
        self.rec_tree = ttk.Treeview(frame, columns=cols, show="tree headings", height=20)
        self.rec_tree.heading("#0", text="")
        self.rec_tree.column("#0", width=190, anchor="center")
        for key, label in RECORD_COLUMNS:
            self.rec_tree.heading(key, text=label)
            width = 140 if key in ("issue_description", "remarks", "customer_name") else 105
            self.rec_tree.column(key, width=width, anchor="w")
        self.rec_tree.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self.rec_tree.bind("<Double-1>", self.on_record_double_click)
        self.rec_tree.bind("<<TreeviewSelect>>", self.on_record_select)

        hint = ttk.Label(frame, foreground="#666",
                          text="Double-click a record to open it: 'Job Done' jobs open in Job Outward, "
                               "others open in Job Inward for editing. Select a row to enable Delete.")
        hint.pack(anchor="w", padx=8, pady=(0, 6))

    def _fetch_jobs(self, where="", params=()):
        conn = get_conn()
        query = "SELECT * FROM jobs" + (f" WHERE {where}" if where else "") + " ORDER BY id DESC"
        rows = conn.execute(query, params).fetchall()
        conn.close()
        return rows

    def refresh_records(self):
        rows = self._fetch_jobs()
        self._populate_records_tree(rows)

    def _populate_records_tree(self, rows):
        self.rec_tree.delete(*self.rec_tree.get_children())

        def natural_job_no_key(job_no):
            """Sort job numbers the way a human expects (MS-26-2 before MS-26-10),
            not plain text order (which would put MS-26-10 before MS-26-2)."""
            return [int(part) if part.isdigit() else part.lower()
                    for part in re.split(r"(\d+)", job_no or "")]

        def month_sort_key(item):
            key, dt = item
            if dt is None:
                return (0, "")  # unknown/unparsable dates sort last
            return (1, dt.strftime("%Y-%m"))

        groups = {}   # month label -> {"date": datetime or None, "rows": [row, ...]}
        for row in rows:
            d = row["inward_date"]
            dt = None
            label = "Unknown Date"
            if d:
                try:
                    dt = datetime.strptime(d, "%d-%m-%Y")
                    label = dt.strftime("%B %Y")
                except Exception:
                    pass
            g = groups.setdefault(label, {"date": dt, "rows": []})
            g["rows"].append(row)

        ordered_labels = sorted(
            groups.keys(),
            key=lambda label: month_sort_key((label, groups[label]["date"])),
            reverse=True)

        for label in ordered_labels:
            group_rows = groups[label]
            group_rows["rows"].sort(key=lambda r: natural_job_no_key(r["job_no"]))
            month_iid = f"__month__{label}"
            self.rec_tree.insert(
                "", "end", iid=month_iid, text=f"{label}  ({len(group_rows['rows'])} jobs)",
                values=[""] * len(RECORD_COLUMNS), tags=("month_header",), open=True)
            for row in group_rows["rows"]:
                values = [row[key] if row[key] is not None else "" for key, _ in RECORD_COLUMNS]
                if row["estimate_price"]:
                    idx = [c[0] for c in RECORD_COLUMNS].index("estimate_price")
                    price = str(row["estimate_price"])
                    values[idx] = price if price.startswith("₹") else f"₹{price}"
                self.rec_tree.insert(month_iid, "end", iid=row["job_no"], text="", values=values)

    def on_search_records(self):
        term = self.rec_search_var.get().strip()
        if not term:
            self.refresh_records()
            return
        like = f"%{term}%"
        rows = self._fetch_jobs(
            where="job_no LIKE ? OR customer_name LIKE ? OR mobile_no LIKE ? OR model_name LIKE ? "
                  "OR sr_no LIKE ? OR status LIKE ? OR remarks LIKE ? OR issue_description LIKE ?",
            params=(like, like, like, like, like, like, like, like))
        self._populate_records_tree(rows)

    def on_record_double_click(self, event):
        selected = self.rec_tree.selection()
        if not selected:
            return
        job_no = selected[0]
        if job_no.startswith("__month__"):
            return
        conn = get_conn()
        row = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not row:
            return
        if row["status"] == "Job Done":
            self.load_job_into_outward(row)
        else:
            self.load_job_into_inward(row)

    def on_record_select(self, event=None):
        selected = self.rec_tree.selection()
        if selected and selected[0].startswith("__month__"):
            self.rec_tree.selection_remove(selected[0])
            self.rec_delete_btn.configure(state="disabled")
            self.rec_dealer_btn.configure(state="disabled")
            return
        if selected:
            self.rec_delete_btn.configure(state="normal")
            self.rec_dealer_btn.configure(state="normal")
        else:
            self.rec_delete_btn.configure(state="disabled")
            self.rec_dealer_btn.configure(state="disabled")

    def on_view_dealer_parts_records(self):
        selected = self.rec_tree.selection()
        if not selected or selected[0].startswith("__month__"):
            messagebox.showinfo("Dealer", "Select a job row first.")
            return
        self.show_dealer_parts_window(selected[0])

    def on_delete_record(self):
        selected = self.rec_tree.selection()
        if not selected:
            return
        job_no = selected[0]
        if job_no.startswith("__month__"):
            return
        if not messagebox.askyesno("Delete Job",
                                    f"Are you sure you want to permanently delete job {job_no}?\n"
                                    f"This cannot be undone.", icon="warning"):
            return
        conn = get_conn()
        conn.execute("DELETE FROM jobs WHERE job_no=?", (job_no,))
        conn.commit()
        conn.close()
        messagebox.showinfo("Delete Job", f"Job {job_no} deleted.")
        self.refresh_records()
        self.refresh_outward_job_list()
        self.rec_delete_btn.configure(state="disabled")
        self.rec_dealer_btn.configure(state="disabled")

    def _read_backup_sections(self, path):
        """Parses a full-backup CSV into {SECTION_NAME: [header_row, data_row, data_row, ...]}.
        Uses a single csv.reader over the whole file (not manual line-splitting) so that fields
        with embedded newlines (e.g. a multi-line Remarks entry) are handled correctly - a marker
        row is any row with exactly one field starting with '### '."""
        sections = {}
        current = None
        with open(path, newline="", encoding="utf-8-sig") as f:
            for row in csv.reader(f):
                if not row or (len(row) == 1 and row[0].strip() == ""):
                    continue
                if len(row) == 1 and row[0].startswith("### "):
                    current = row[0][4:].strip()
                    sections[current] = []
                    continue
                if current is not None:
                    sections[current].append(row)
        return sections

    def on_import_csv(self):
        path = filedialog.askopenfilename(title="Import Backup (CSV)", filetypes=[("CSV files", "*.csv")])
        if not path:
            return
        if not messagebox.askyesno(
                "Import Backup",
                "This will REPLACE all current data - jobs (inward & outward), customers, partners, "
                "job sends, job returns from partner, dealer purchases, and parts records - with "
                "whatever is in this backup file. Company Profile (including the job number counter) "
                "will also be restored exactly as it was when the backup was made.\n\n"
                "This cannot be undone. Continue?"):
            return
        try:
            sections = self._read_backup_sections(path)
            if not sections:
                messagebox.showerror("Import Backup",
                                      "This doesn't look like a full backup file (no sections found).")
                return

            conn = get_conn()
            cur = conn.cursor()
            counts = {}

            # Company Profile - single row, restored in place (id is always 1)
            if "COMPANY_PROFILE" in sections and len(sections["COMPANY_PROFILE"]) >= 2:
                header = sections["COMPANY_PROFILE"][0]
                rec = dict(zip(header, sections["COMPANY_PROFILE"][1]))
                cur.execute("""
                    UPDATE company_profile SET company_name=?, address=?, address_line2=?, city=?,
                        state=?, company_mobile=?, prefix=?, job_start_no=?, digit_start_no=?,
                        current_counter=?, theme=?
                    WHERE id=1
                """, (rec.get("company_name", ""), rec.get("address", ""), rec.get("address_line2", ""),
                      rec.get("city", ""), rec.get("state", ""), rec.get("company_mobile", ""),
                      rec.get("prefix", ""), rec.get("job_start_no", ""), rec.get("digit_start_no", ""),
                      rec.get("current_counter") or 1, rec.get("theme", "")))

            # Every other table: wipe and restore exactly as exported
            for section_name, table, columns in BACKUP_SECTIONS:
                if section_name not in sections or not sections[section_name]:
                    counts[table] = 0
                    continue
                header, *data_rows = sections[section_name]
                cur.execute(f"DELETE FROM {table}")
                n = 0
                placeholders = ",".join("?" for _ in columns)
                col_list = ",".join(columns)
                for raw in data_rows:
                    rec = dict(zip(header, raw))
                    vals = [rec.get(c, "") for c in columns]
                    cur.execute(f"INSERT INTO {table} ({col_list}) VALUES ({placeholders})", vals)
                    n += 1
                counts[table] = n

            conn.commit()
            conn.close()

            # Refresh everything on screen so the restore is visible without restarting the app
            self.load_profile_into_form()
            self.refresh_app_title()
            self.refresh_header_logo()
            self.refresh_records()
            self.refresh_outward_job_list()
            self.refresh_customer_list()
            self.refresh_partner_list()
            self.refresh_job_send_list()
            self.refresh_pending_sends()
            self.refresh_job_return_list()

            messagebox.showinfo(
                "Import Backup",
                "Backup restored:\n"
                f"  Jobs: {counts.get('jobs', 0)}\n"
                f"  Customers: {counts.get('customers', 0)}\n"
                f"  Partners: {counts.get('partners', 0)}\n"
                f"  Job Sends / Returns: {counts.get('job_sends', 0)}\n"
                f"  Dealer Purchases: {counts.get('dealer_purchases', 0)}\n"
                f"  Partner Parts Supplied: {counts.get('partner_parts_supplied', 0)}\n"
                f"  Job Parts Supplied: {counts.get('job_parts', 0)}\n"
                f"  Job New Parts: {counts.get('job_new_parts', 0)}"
            )
        except Exception as e:
            messagebox.showerror("Import Backup", f"Failed to import backup:\n{e}")

    def on_export_csv(self):
        path = filedialog.asksaveasfilename(title="Export Backup (CSV)", defaultextension=".csv",
                                             filetypes=[("CSV files", "*.csv")], initialfile="Backup.csv")
        if not path:
            return
        try:
            conn = get_conn()

            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)

                def write_section(name, columns, rows):
                    w.writerow([f"### {name}"])
                    w.writerow(columns)
                    for row in rows:
                        w.writerow([row[c] if row[c] is not None else "" for c in columns])
                    w.writerow([])

                profile_row = conn.execute("SELECT * FROM company_profile WHERE id=1").fetchone()
                write_section("COMPANY_PROFILE", BACKUP_COMPANY_PROFILE_COLUMNS,
                               [profile_row] if profile_row else [])

                for section_name, table, columns in BACKUP_SECTIONS:
                    rows = conn.execute(f"SELECT * FROM {table} ORDER BY id" if table != "customers"
                                         else "SELECT * FROM customers ORDER BY name").fetchall()
                    write_section(section_name, columns, rows)

            conn.close()
            messagebox.showinfo("Export Backup", f"Full backup (all jobs, partners, job sends, dealer "
                                                   f"purchases, parts, and company profile) exported to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Backup", f"Failed to export backup:\n{e}")

    def _build_partner_job_menu_button(self, parent):
        """A single colored button ('Partner Job') that drops down to the two
        partner-related report windows, replacing the two separate buttons."""
        c = BTN.get("monthly", BTN["clear"])
        btn = tk.Menubutton(parent, text="Partner Job  \u25be", width=16,
                             bg=c["bg"], fg=c["fg"], activebackground=c["active"], activeforeground="white",
                             relief="flat", font=("Segoe UI", 10, "bold"), cursor="hand2",
                             padx=6, pady=6, bd=0)
        menu = tk.Menu(btn, tearoff=0, font=("Segoe UI", 10))
        menu.add_command(label="Pending With Partner", command=self.on_view_pending_with_partner)
        menu.add_command(label="Job Return from Partner", command=self.on_view_job_returns_from_partner)
        btn.configure(menu=menu)
        return btn

    def on_monthly_breakup(self):
        rows = self._fetch_jobs()
        summary = {}
        for row in rows:
            d = row["inward_date"]
            key = "Unknown"
            if d:
                try:
                    dt = datetime.strptime(d, "%d-%m-%Y")
                    key = dt.strftime("%B %Y")
                except Exception:
                    key = "Unknown"
            s = summary.setdefault(key, {"count": 0, "done": 0, "total": 0.0})
            s["count"] += 1
            if row["status"] == "Job Done":
                s["done"] += 1
            try:
                price_raw = str(row["estimate_price"] or "0").replace("₹", "").replace(",", "").strip()
                price = float(price_raw) if price_raw else 0.0
            except ValueError:
                price = 0.0
            s["total"] += price

        win = tk.Toplevel(self)
        win.title("Monthly Breakup")
        win.geometry("560x420")

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win.configure(bg=t["bg"])

        tk.Label(win, text="Monthly Breakup", font=("Segoe UI", 13, "bold"),
                 bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=12, pady=(12, 6))

        cols = ("month", "count", "done", "total")
        headers = {"month": "Month", "count": "Total Jobs", "done": "Job Done", "total": "Total Estimate"}
        tree = ttk.Treeview(win, columns=cols, show="headings", height=14)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=130, anchor="center")
        tree.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        def sort_key(item):
            try:
                return datetime.strptime(item[0], "%B %Y")
            except Exception:
                return datetime.min

        for month, s in sorted(summary.items(), key=sort_key, reverse=True):
            tree.insert("", "end", values=(month, s["count"], s["done"], f"₹{s['total']:.2f}"))

    def on_view_pending_with_partner(self):
        conn = get_conn()
        rows = conn.execute(
            "SELECT * FROM job_sends WHERE return_date IS NULL ORDER BY id DESC").fetchall()
        conn.close()

        win = tk.Toplevel(self)
        win.title("Pending With Partner")
        win.geometry("720x420")
        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win.configure(bg=t["bg"])
        tk.Label(win, text="Jobs Sent to Partner - Not Yet Returned", font=("Segoe UI", 13, "bold"),
                 bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=12, pady=(12, 6))

        cols = ("job_no", "partner_name", "model_name", "sr_no", "send_date")
        headers = {"job_no": "Job No", "partner_name": "Partner", "model_name": "Model Name",
                   "sr_no": "Sr. No", "send_date": "Send Date"}
        tree = ttk.Treeview(win, columns=cols, show="headings", height=14)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=130, anchor="w")
        tree.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        for row in rows:
            tree.insert("", "end", values=(row["job_no"], row["partner_name"], row["model_name"],
                                            row["sr_no"], row["send_date"]))

        if not rows:
            tk.Label(win, text="No jobs are currently pending with a partner.",
                     bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=12, pady=(0, 12))

    def on_view_job_returns_from_partner(self):
        conn = get_conn()
        rows = conn.execute(
            "SELECT * FROM job_sends WHERE return_date IS NOT NULL ORDER BY id DESC").fetchall()
        conn.close()

        win = tk.Toplevel(self)
        win.title("Job Return from Partner")
        win.geometry("820x420")
        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win.configure(bg=t["bg"])
        tk.Label(win, text="Jobs Returned from Partner", font=("Segoe UI", 13, "bold"),
                 bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=12, pady=(12, 6))

        cols = ("job_no", "partner_name", "model_name", "repair_status", "return_date", "payment_total",
                 "payment_given")
        headers = {"job_no": "Job No", "partner_name": "Partner", "model_name": "Model Name",
                   "repair_status": "Status", "return_date": "Return Date",
                   "payment_total": "Payment ₹", "payment_given": "Given ₹"}
        tree = ttk.Treeview(win, columns=cols, show="headings", height=14)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=115, anchor="w")
        tree.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        for row in rows:
            tree.insert("", "end", values=(row["job_no"], row["partner_name"], row["model_name"],
                                            row["repair_status"], row["return_date"],
                                            row["payment_total"], row["payment_given"]))

        if not rows:
            tk.Label(win, text="No jobs have been returned from a partner yet.",
                     bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=12, pady=(0, 12))

    # ------------------------------------------------------------------
    # TAB 4 : Job Outward
    # ------------------------------------------------------------------
    def build_outward_tab(self):
        frame = self.tab_outward
        pad = {"padx": 8, "pady": 5}

        ttk.Label(frame, text="Job Outward", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", padx=8, pady=(16, 6))

        toolbar = tk.Frame(frame)
        toolbar.grid(row=1, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 10))

        self.ow_job_no = tk.StringVar()
        self.ow_outward_date = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        self.ow_pickup_name = tk.StringVar()
        self.ow_pickup_mobile = tk.StringVar()
        self.ow_status = tk.StringVar(value="")
        self._current_outward_job = None

        ttk.Label(toolbar, text="Job No:").pack(side="left", padx=(0, 4))
        self.ow_job_combo = ttk.Combobox(toolbar, textvariable=self.ow_job_no, width=16, state="readonly",
                                          style="JobNoHighlight.TCombobox")
        self.ow_job_combo.pack(side="left", padx=4)
        self.ow_job_combo.bind("<<ComboboxSelected>>", lambda e: self.on_load_job_outward())
        colored_button(toolbar, "Load Job", self.on_load_job_outward, "load", width=11).pack(side="left", padx=3)
        colored_button(toolbar, "Clear", self.on_clear_outward, "clear", width=11).pack(side="left", padx=3)
        colored_button(toolbar, "Update Status", self.on_update_outward, "update", width=14).pack(
            side="left", padx=3)
        ttk.Label(toolbar, text="Parts:").pack(side="left", padx=(6, 4))
        self.ow_parts_menu_choice = tk.StringVar(value="Select Parts")
        self.ow_parts_menu_combo = ttk.Combobox(toolbar, textvariable=self.ow_parts_menu_choice, width=13,
                                                  state="readonly", values=["CX Parts", "New Parts"],
                                                  style="PartsHighlight.TCombobox")
        self.ow_parts_menu_combo.pack(side="left", padx=3)
        self.ow_parts_menu_combo.bind("<<ComboboxSelected>>", self.on_parts_menu_choice)
        colored_button(toolbar, "Dealer", self.on_open_dealer_window, "dealer", width=12).pack(
            side="left", padx=3)
        colored_button(toolbar, "Send WhatsApp", self.on_send_whatsapp_outward, "whatsapp", width=15).pack(
            side="left", padx=3)
        colored_button(toolbar, "Return to Job Inward", self.on_return_to_job_inward, "load", width=19).pack(
            side="left", padx=3)

        r = 2
        ttk.Label(frame, text="Outward Date:").grid(row=r, column=0, sticky="e", **pad)
        outward_date_frame = tk.Frame(frame)
        outward_date_frame.grid(row=r, column=1, sticky="w", **pad)
        outward_date_entry = ttk.Entry(outward_date_frame, textvariable=self.ow_outward_date, width=16)
        outward_date_entry.pack(side="left")
        attach_calendar_button(outward_date_frame, outward_date_entry, self.ow_outward_date, self).pack(
            side="left", padx=(4, 0))

        r += 1
        ttk.Label(frame, text="Pickup Person Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_pickup_name, width=25).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Pickup Mobile No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_pickup_mobile, width=20).grid(row=r, column=3, sticky="w", **pad)

        # --- Mirrored job-inward details (read-only), replacing the old plain text summary ---
        r += 1
        ttk.Label(frame, text="Job Details", style="Header.TLabel").grid(
            row=r, column=0, columnspan=4, sticky="w", padx=8, pady=(14, 4))

        self.ow_view_customer_name = tk.StringVar()
        self.ow_view_mobile_no = tk.StringVar()
        self.ow_view_address = tk.StringVar()
        self.ow_view_model_name = tk.StringVar()
        self.ow_view_sr_no = tk.StringVar()
        self.ow_view_inward_date = tk.StringVar()
        self.ow_view_estimate_price = tk.StringVar()

        r += 1
        ttk.Label(frame, text="Customer Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_view_customer_name, width=30, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Mobile No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_view_mobile_no, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Address:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_view_address, width=60, state="readonly").grid(
            row=r, column=1, columnspan=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Model Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_view_model_name, width=30, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Sr. No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_view_sr_no, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Inward Date:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_view_inward_date, width=20, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Estimate Price:").grid(row=r, column=2, sticky="e", **pad)
        estimate_price_entry = ttk.Entry(frame, textvariable=self.ow_view_estimate_price, width=20)
        estimate_price_entry.grid(row=r, column=3, sticky="w", **pad)
        estimate_price_entry.bind("<KeyRelease>", lambda e: self._recalc_outward_total())

        # Part Price + auto-computed Total Amount (Estimate + Part Price), right under Estimate Price
        r += 1
        self.ow_part_price = tk.StringVar()
        self.ow_total_amount = tk.StringVar()
        self.ow_part_replace_name = tk.StringVar()
        ttk.Label(frame, text="Part Replace:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_part_replace_name, width=20, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Part Price:").grid(row=r, column=2, sticky="e", **pad)
        part_price_frame = tk.Frame(frame)
        part_price_frame.grid(row=r, column=3, sticky="w", **pad)
        ttk.Label(part_price_frame, text="₹", font=("Segoe UI", 11, "bold")).pack(side="left")
        part_price_entry = ttk.Entry(part_price_frame, textvariable=self.ow_part_price, width=17)
        part_price_entry.pack(side="left")
        part_price_entry.bind("<KeyRelease>", lambda e: self._recalc_outward_total())

        r += 1
        ttk.Label(frame, text="Total Amount:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.ow_total_amount, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Description of\nIssue in System:").grid(row=r, column=0, sticky="ne", **pad)
        self.ow_view_issue_text = tk.Text(frame, width=60, height=3, relief="solid", bd=1, state="disabled", font=FONT_BASE)
        self.ow_view_issue_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self._themed_text_widgets.append(self.ow_view_issue_text)

        r += 1
        ttk.Label(frame, text="Physical Damage:").grid(row=r, column=0, sticky="ne", **pad)
        self.ow_view_damage_text = tk.Text(frame, width=60, height=2, relief="solid", bd=1, state="disabled", font=FONT_BASE)
        self.ow_view_damage_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self._themed_text_widgets.append(self.ow_view_damage_text)

        # --- Outward status ---
        r += 1
        ttk.Label(frame, text="Status:", style="Header.TLabel").grid(
            row=r, column=0, sticky="e", padx=8, pady=(14, 4))
        status_btn_frame = tk.Frame(frame)
        status_btn_frame.grid(row=r, column=1, columnspan=3, sticky="w", pady=(14, 4))

        self.ow_status_buttons = {}
        self._default_btn_bg = "#e6e6e6"
        self._default_btn_fg = "black"
        for opt in OUTWARD_STATUS_OPTIONS:
            b = tk.Button(status_btn_frame, text=opt, width=18, relief="flat", bd=0,
                          font=("Segoe UI", 9, "bold"), cursor="hand2",
                          command=lambda o=opt: self.on_select_outward_status(o))
            b.pack(side="left", padx=4)
            self.ow_status_buttons[opt] = b
        self._refresh_status_button_colors()

        r += 1
        ttk.Label(frame, text="Remarks/\nDescription:").grid(row=r, column=0, sticky="ne", **pad)
        self.ow_desc_text = tk.Text(frame, width=60, height=4, relief="solid", bd=1, font=FONT_BASE)
        self.ow_desc_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self._themed_text_widgets.append(self.ow_desc_text)

        # --- Payment (from customer) ---
        r += 1
        self._ow_payment_row = r
        ttk.Label(frame, text="Payment:", style="Header.TLabel").grid(
            row=r, column=0, sticky="e", padx=8, pady=(14, 4))
        self.ow_payment_mode = tk.StringVar()
        payment_combo = ttk.Combobox(frame, textvariable=self.ow_payment_mode,
                                      values=("Cash", "Bank", "UPI"), state="readonly", width=17,
                                      style="PaymentHighlight.TCombobox")
        payment_combo.grid(row=r, column=1, sticky="w", pady=(14, 4))
        payment_combo.bind("<<ComboboxSelected>>", self.on_outward_payment_mode_change)

        self.ow_payment_details_label = ttk.Label(frame, text="Transaction Details:")
        self.ow_payment_details_var = tk.StringVar()
        self.ow_payment_details_entry = ttk.Entry(frame, textvariable=self.ow_payment_details_var, width=30,
                                                    style="PaymentHighlight.TEntry")
        # placed with grid() dynamically in on_outward_payment_mode_change (hidden for Cash)

    def on_outward_payment_mode_change(self, event=None):
        mode = self.ow_payment_mode.get()
        if mode in ("Bank", "UPI"):
            self.ow_payment_details_label.grid(row=self._ow_payment_row, column=2, sticky="e",
                                                 padx=8, pady=(14, 4))
            self.ow_payment_details_entry.grid(row=self._ow_payment_row, column=3, sticky="w",
                                                 padx=8, pady=(14, 4))
        else:
            self.ow_payment_details_label.grid_remove()
            self.ow_payment_details_entry.grid_remove()
            self.ow_payment_details_var.set("")

    def _recalc_outward_total(self):
        """Total Amount = Estimate Price + Part Price, recalculated live as Part Price is typed."""
        def to_number(text):
            text = (text or "").replace("₹", "").replace(",", "").strip()
            try:
                return float(text)
            except ValueError:
                return 0.0
        estimate = to_number(self.ow_view_estimate_price.get())
        part_price = to_number(self.ow_part_price.get())
        self.ow_total_amount.set(f"₹{estimate + part_price:.2f}")

    def _refresh_part_replace_name(self, job_no):
        """Shows the name(s) of whatever part(s) are currently checked in New Parts for this
        job, right under Inward Date - updates whenever New Parts is saved/deleted or the job
        is (re)loaded."""
        parts_data = get_job_new_parts(job_no)
        checked = [p for p, d in parts_data.items() if d.get("supplied")]
        self.ow_part_replace_name.set(", ".join(checked))

    def refresh_outward_job_list(self):
        rows = self._fetch_jobs(where="status=?", params=("Job Done",))
        job_numbers = [row["job_no"] for row in rows]
        # Keep whatever job is currently loaded in the dropdown even if its status has moved
        # on past "Job Done" (e.g. Ready for Delivery/Delivered) - the Job No must stay
        # visible/selected throughout the whole outward workflow, not disappear mid-way.
        current = self.ow_job_no.get().strip() if hasattr(self, "ow_job_no") else ""
        if current and current not in job_numbers:
            job_numbers.append(current)
        self.ow_job_combo["values"] = job_numbers

    def on_select_outward_status(self, status):
        self.ow_status.set(status)
        self._refresh_status_button_colors()

    def _refresh_status_button_colors(self):
        if not hasattr(self, "ow_status_buttons"):
            return
        for opt, btn in self.ow_status_buttons.items():
            if opt == self.ow_status.get():
                bg = OUTWARD_STATUS_COLORS.get(opt, "#2e7d32")
                btn.configure(bg=bg, fg="white")
            else:
                btn.configure(bg=self._default_btn_bg, fg=self._default_btn_fg)

    def on_load_job_outward(self):
        job_no = self.ow_job_no.get().strip()
        if not job_no:
            messagebox.showwarning("Job Outward", "Please select a Job No first.")
            return
        conn = get_conn()
        row = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not row:
            messagebox.showerror("Job Outward", f"Job {job_no} not found.")
            return
        self.load_job_into_outward(row)

    def load_job_into_outward(self, row):
        self._current_outward_job = row["job_no"]
        self.ow_job_no.set(row["job_no"])
        self.ow_outward_date.set(row["outward_date"] or date.today().strftime("%d-%m-%Y"))
        self.ow_pickup_name.set(row["pickup_name"] or "")
        self.ow_pickup_mobile.set(row["pickup_mobile"] or "")
        self.ow_status.set(row["outward_status"] or "")
        self._refresh_status_button_colors()

        self.ow_desc_text.delete("1.0", "end")
        self.ow_desc_text.insert("1.0", row["outward_description"] or "")

        self.ow_payment_mode.set(row["outward_payment_mode"] or "")
        self.ow_payment_details_var.set(row["outward_payment_details"] or "")
        self.on_outward_payment_mode_change()

        # Mirror the same job-inward details
        self.ow_view_customer_name.set(row["customer_name"] or "")
        self.ow_view_mobile_no.set(row["mobile_no"] or "")
        self.ow_view_address.set(row["address"] or "")
        self.ow_view_model_name.set(row["model_name"] or "")
        self.ow_view_sr_no.set(row["sr_no"] or "")
        self.ow_view_inward_date.set(row["inward_date"] or "")
        price = row["estimate_price"] or ""
        if price and not str(price).startswith("₹"):
            price = f"₹{price}"
        self.ow_view_estimate_price.set(price)
        self.ow_part_price.set(row["part_price"] or "")
        self._recalc_outward_total()
        self._refresh_part_replace_name(row["job_no"])

        self.ow_view_issue_text.configure(state="normal")
        self.ow_view_issue_text.delete("1.0", "end")
        self.ow_view_issue_text.insert("1.0", row["issue_description"] or "")
        self.ow_view_issue_text.configure(state="disabled")

        self.ow_view_damage_text.configure(state="normal")
        self.ow_view_damage_text.delete("1.0", "end")
        self.ow_view_damage_text.insert("1.0", row["physical_damage"] or "")
        self.ow_view_damage_text.configure(state="disabled")

        self.notebook.select(self.tab_outward)

    def on_clear_outward(self):
        self._current_outward_job = None
        self.ow_job_no.set("")
        self.ow_outward_date.set(date.today().strftime("%d-%m-%Y"))
        self.ow_pickup_name.set("")
        self.ow_pickup_mobile.set("")
        self.ow_status.set("")
        self._refresh_status_button_colors()
        self.ow_desc_text.delete("1.0", "end")

        self.ow_payment_mode.set("")
        self.ow_payment_details_var.set("")
        self.on_outward_payment_mode_change()

        self.ow_view_customer_name.set("")
        self.ow_view_mobile_no.set("")
        self.ow_view_address.set("")
        self.ow_view_model_name.set("")
        self.ow_view_sr_no.set("")
        self.ow_view_inward_date.set("")
        self.ow_view_estimate_price.set("")
        self.ow_part_price.set("")
        self.ow_total_amount.set("")
        self.ow_part_replace_name.set("")
        self.ow_view_issue_text.configure(state="normal")
        self.ow_view_issue_text.delete("1.0", "end")
        self.ow_view_issue_text.configure(state="disabled")
        self.ow_view_damage_text.configure(state="normal")
        self.ow_view_damage_text.delete("1.0", "end")
        self.ow_view_damage_text.configure(state="disabled")

    def on_return_to_job_inward(self):
        """Sends the currently loaded outward job back to Job Inward for editing
        (same Job No - Save Job there will UPDATE it, not create a new one).
        While editing a job returned this way, status changes/saves must NOT
        auto-send WhatsApp for any status - the shop may just be correcting
        details, not actually notifying the customer of a new status."""
        job_no = self.ow_job_no.get().strip()
        if not job_no:
            messagebox.showwarning("Return to Job Inward", "Please load a job first.")
            return
        conn = get_conn()
        row = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not row:
            messagebox.showerror("Return to Job Inward", f"Job {job_no} could not be found.")
            return
        self.load_job_into_inward(row)
        self._suppress_auto_whatsapp = True

    def on_view_dealer_parts_outward(self):
        self.show_dealer_parts_window(self.ow_job_no.get().strip())

    def on_parts_menu_choice(self, event=None):
        """Handles the CX Parts / New Parts dropdown in Job Outward. Always resets back to
        the placeholder afterwards so the same option can be picked again to reopen it."""
        choice = self.ow_parts_menu_choice.get()
        job_no = self.ow_job_no.get().strip()
        if not job_no:
            messagebox.showwarning("Parts", "Please load a job first.")
            self.ow_parts_menu_choice.set("Select Parts")
            return
        if choice == "CX Parts":
            self.show_cx_parts_popup(job_no)
        elif choice == "New Parts":
            self.on_open_new_parts_dialog()
        self.ow_parts_menu_choice.set("Select Parts")

    def show_cx_parts_popup(self, job_no):
        """Read-only popup showing the parts that were checked/entered in Job Inward's
        Parts Supplied checklist for this job (i.e. what came WITH the device)."""
        conn = get_conn()
        job = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not job:
            messagebox.showerror("CX Parts", f"Job {job_no} could not be found.")
            return

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win = tk.Toplevel(self)
        win.title(f"CX Parts (Supplied with Device) - Job {job_no}")
        win.geometry("820x380")
        win.configure(bg=t["bg"])

        tk.Label(win, text=f"Parts Supplied with Device (Job Inward)  -  Job No: {job_no}  "
                            f"({job['customer_name']})",
                 font=("Segoe UI", 12, "bold"), bg=t["bg"], fg=t["fg"]).pack(
            anchor="w", padx=14, pady=(14, 10))

        parts_data = get_job_parts(job_no)
        supplied = [(p, d) for p, d in parts_data.items() if d["supplied"]]

        cols = ("part", "make", "model", "capacity", "sr_no", "description")
        headers = {"part": "Part", "make": "Make", "model": "Model/Part No.", "capacity": "Capacity",
                   "sr_no": "Sr. No.", "description": "Description"}

        tree_frame = tk.Frame(win, bg=t["bg"])
        tree_frame.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=10)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=110, anchor="w")
        hbar = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
        tree.configure(xscrollcommand=hbar.set)
        tree.pack(side="top", fill="both", expand=True)
        hbar.pack(side="bottom", fill="x")

        for part, d in supplied:
            tree.insert("", "end", values=(part, d.get("make", ""), d.get("model", ""),
                                            d.get("capacity", ""), d.get("sr_no", ""), d.get("description", "")))

        if not supplied:
            tk.Label(win, text="No parts were marked as supplied with the device in Job Inward "
                                "for this job.", bg=t["bg"], fg=t["fg"]).pack(anchor="w", padx=14, pady=(0, 14))

    # ------------------------------------------------------------------
    # New Parts dialog (Job Outward) - parts actually used/replaced during
    # the repair. Same structured checklist as Job Inward's Parts Supplied,
    # stored separately in job_new_parts. Save locks the form; Edit unlocks
    # it again; Delete clears the saved record entirely.
    # ------------------------------------------------------------------
    def on_open_new_parts_dialog(self):
        job_no = self.ow_job_no.get().strip()
        conn = get_conn()
        job = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not job:
            messagebox.showwarning("New Parts", "Please load a job first.")
            return

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win = tk.Toplevel(self)
        win.title(f"New Parts - Job {job_no}")
        win.geometry("780x680")
        win.configure(bg=t["bg"])

        tk.Label(win, text=f"New Parts (used in repair)  -  Job No: {job_no}  ({job['customer_name']})",
                 font=("Segoe UI", 12, "bold"), bg=t["bg"], fg=t["fg"]).pack(
            anchor="w", padx=14, pady=(14, 10))

        # Button bar is packed to the bottom FIRST so it always keeps its space,
        # then the scrollable rows area fills whatever room is left above it.
        btn_frame = tk.Frame(win, bg=t["bg"])
        btn_frame.pack(side="bottom", fill="x", padx=14, pady=(10, 14))

        scroll_area = tk.Frame(win, bg=t["bg"])
        scroll_area.pack(side="top", fill="both", expand=True, padx=14)

        canvas = tk.Canvas(scroll_area, bg=t["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(scroll_area, orient="vertical", command=canvas.yview)
        rows_frame = tk.Frame(canvas, bg=t["bg"])
        rows_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        # No predefined checklist here anymore - only parts already saved for this
        # job (added earlier via "Add Parts") are shown; the list starts empty otherwise.
        parts_data = get_job_new_parts(job_no)
        saved_parts = {p: d for p, d in parts_data.items() if d.get("custom") or d.get("supplied")}
        had_existing = len(saved_parts) > 0
        part_rows = {}
        for part, data in saved_parts.items():
            part_rows[part] = self._build_part_checklist_row(
                rows_frame, t, part, data, "outward",
                custom_field_specs=[("make", "Make"), ("sr_no", "Sr No.")])

        def refresh_scrollregion():
            rows_frame.update_idletasks()
            canvas.configure(scrollregion=canvas.bbox("all"))

        def set_locked(locked):
            for part in list(part_rows.keys()):
                pr = part_rows[part]
                pr["checkbox"].configure(state="disabled" if locked else "normal")
                if locked:
                    pr["desc_entry"].configure(state="disabled")
                    for e in pr["sub_entries"].values():
                        e.configure(state="disabled")
                else:
                    pr["toggle"]()  # re-applies the correct enabled/disabled state per checkbox

        def do_add_part():
            name = simpledialog.askstring("Add Part", "Enter the new part name:", parent=win)
            if not name:
                return
            name = name.strip()
            if not name:
                return
            existing_lower = {p.lower() for p in part_rows}
            if name.lower() in existing_lower:
                messagebox.showwarning("Add Part", f"'{name}' is already in the list.", parent=win)
                return
            blank_data = {"supplied": True, "description": "", "make": "", "model": "",
                           "capacity": "", "sr_no": "", "price": "", "warranty": ""}
            part_rows[name] = self._build_part_checklist_row(
                rows_frame, t, name, blank_data, "outward",
                custom_field_specs=[("make", "Make"), ("sr_no", "Sr No.")])
            part_rows[name]["checked"].set(True)
            part_rows[name]["toggle"]()
            refresh_scrollregion()
            canvas.yview_moveto(1.0)
            save_btn.configure(state="normal")
            edit_btn.configure(state="disabled")

        def do_save():
            total_price = 0.0
            for part in list(part_rows.keys()):
                pr = part_rows[part]
                sub = {k: v.get().strip() for k, v in pr["sub_vars"].items()}
                save_job_new_part(job_no, part, pr["checked"].get(), pr["description"].get().strip(),
                                   make=sub.get("make", ""), model=sub.get("model", ""),
                                   capacity=sub.get("capacity", ""), sr_no=sub.get("sr_no", ""),
                                   price=sub.get("price", ""), warranty=sub.get("warranty", ""))
                if pr["checked"].get():
                    try:
                        total_price += float(sub.get("price", "") or 0)
                    except ValueError:
                        pass
            # Every checked part's price feeds into Job Outward's Part Price -> Total Amount
            self.ow_part_price.set(f"{total_price:.2f}" if total_price else "")
            self._recalc_outward_total()
            self._refresh_part_replace_name(job_no)
            set_locked(True)
            save_btn.configure(state="disabled")
            edit_btn.configure(state="normal" if part_rows else "disabled")
            messagebox.showinfo("New Parts", "Saved.", parent=win)

        def do_edit():
            set_locked(False)
            save_btn.configure(state="normal")
            edit_btn.configure(state="disabled")

        def do_delete():
            if not part_rows:
                messagebox.showinfo("New Parts", "Nothing to delete.", parent=win)
                return
            if not messagebox.askyesno("New Parts", "Delete the entire New Parts record for this job?",
                                        parent=win):
                return
            delete_job_new_parts(job_no)
            # Actually remove the row widgets too, not just blank out their fields,
            # so the dialog goes back to a genuinely empty list.
            for part in list(part_rows.keys()):
                part_rows[part]["frame"].destroy()
                del part_rows[part]
            refresh_scrollregion()
            self.ow_part_price.set("")
            self._recalc_outward_total()
            self._refresh_part_replace_name(job_no)
            save_btn.configure(state="disabled")
            edit_btn.configure(state="disabled")
            messagebox.showinfo("New Parts", "Deleted.", parent=win)

        def do_clear():
            for part in list(part_rows.keys()):
                pr = part_rows[part]
                pr["checked"].set(False)
                pr["description"].set("")
                for v in pr["sub_vars"].values():
                    v.set("")
                pr["toggle"]()

        save_btn = colored_button(btn_frame, "Save", do_save, "save", width=12)
        save_btn.pack(side="left", padx=3)
        edit_btn = colored_button(btn_frame, "Edit", do_edit, "update", width=12)
        edit_btn.pack(side="left", padx=3)
        colored_button(btn_frame, "Add Parts", do_add_part, "new", width=12).pack(side="left", padx=3)
        colored_button(btn_frame, "Delete", do_delete, "delete", width=12).pack(side="left", padx=3)
        colored_button(btn_frame, "Clear", do_clear, "clear", width=12).pack(side="left", padx=3)

        if had_existing:
            set_locked(True)
            save_btn.configure(state="disabled")
        else:
            save_btn.configure(state="disabled")
            edit_btn.configure(state="disabled")

    def on_send_whatsapp_outward(self):
        mobile = self.ow_view_mobile_no.get().strip()
        if not mobile:
            messagebox.showwarning("Send WhatsApp", "Load a job first (no mobile number available).")
            return
        description = self.ow_desc_text.get("1.0", "end").strip()
        status = self.ow_status.get() or "Update"
        job_no = self.ow_job_no.get().strip()
        profile = get_profile()
        company = profile["company_name"] if profile else ""
        company_mobile = profile["company_mobile"] if profile else ""
        msg = compose_outward_message(status, job_no, self.ow_view_customer_name.get().strip(),
                                       self.ow_view_model_name.get().strip(),
                                       self.ow_view_estimate_price.get().strip(), company, description,
                                       company_mobile)
        send_whatsapp(mobile, msg)

    def on_update_outward(self):
        job_no = self.ow_job_no.get().strip()
        if not job_no:
            messagebox.showwarning("Job Outward", "Please load a job first.")
            return
        status = self.ow_status.get()
        if not status:
            messagebox.showwarning("Job Outward", "Please select a status "
                                    "(Ready for Delivery / Delivered / Cancelled).")
            return

        description = self.ow_desc_text.get("1.0", "end").strip()
        outward_date = self.ow_outward_date.get().strip()

        conn = get_conn()
        row = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        if not row:
            conn.close()
            messagebox.showerror("Job Outward", f"Job {job_no} not found.")
            return

        delivery_date = row["delivery_date"]
        if status == "Delivered":
            delivery_date = outward_date

        payment_mode = self.ow_payment_mode.get().strip()
        payment_details = self.ow_payment_details_var.get().strip() if payment_mode in ("Bank", "UPI") else ""
        part_price = self.ow_part_price.get().strip()
        estimate_price = self.ow_view_estimate_price.get().strip().replace("₹", "").strip()

        conn.execute("""
            UPDATE jobs SET outward_date=?, pickup_name=?, pickup_mobile=?,
                outward_status=?, outward_description=?, delivery_date=?,
                outward_payment_mode=?, outward_payment_details=?, part_price=?, estimate_price=?
            WHERE job_no=?
        """, (outward_date, self.ow_pickup_name.get().strip(), self.ow_pickup_mobile.get().strip(),
              status, description, delivery_date, payment_mode, payment_details, part_price,
              estimate_price, job_no))
        conn.commit()
        conn.close()

        messagebox.showinfo("Job Outward", f"Job {job_no} updated ({status}).")

        if status in ("Ready for Delivery", "Cancelled"):
            mobile = row["mobile_no"]
            profile = get_profile()
            company = profile["company_name"] if profile else ""
            company_mobile = profile["company_mobile"] if profile else ""
            msg = compose_outward_message(status, job_no, row["customer_name"], row["model_name"],
                                           estimate_price, company, description, company_mobile)
            send_whatsapp(mobile, msg)

        self.refresh_records()
        self.refresh_outward_job_list()

    # ------------------------------------------------------------------
    # TAB : Partner (master list - added once, reused via dropdown elsewhere)
    # ------------------------------------------------------------------
    def build_partner_tab(self):
        frame = self.tab_partner
        pad = {"padx": 8, "pady": 6}

        ttk.Label(frame, text="Partner", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", padx=8, pady=(16, 12))

        self.pt_partner_name = tk.StringVar()
        self.pt_mobile_no = tk.StringVar()
        self.pt_address = tk.StringVar()

        r = 1
        ttk.Label(frame, text="Partner Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pt_partner_name, width=30).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Mo No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pt_mobile_no, width=20).grid(row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Partner Add.:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.pt_address, width=60).grid(
            row=r, column=1, columnspan=3, sticky="w", **pad)

        r += 1
        btn_frame = tk.Frame(frame)
        btn_frame.grid(row=r, column=1, sticky="w", padx=8, pady=12)
        colored_button(btn_frame, "Add Partner", self.on_add_partner, "save", width=14).pack(side="left", padx=3)
        self.pt_delete_btn = colored_button(btn_frame, "Delete", self.on_delete_partner, "delete", width=10)
        self.pt_delete_btn.pack(side="left", padx=3)
        self.pt_delete_btn.configure(state="disabled")

        r += 1
        ttk.Label(frame, text="Saved Partners", style="Header.TLabel").grid(
            row=r, column=0, columnspan=4, sticky="w", padx=8, pady=(10, 4))

        r += 1
        cols = ("partner_name", "mobile_no", "address")
        self.pt_tree = ttk.Treeview(frame, columns=cols, show="headings", height=10)
        for key, label, width in (("partner_name", "Partner Name", 220), ("mobile_no", "Mo No", 140),
                                   ("address", "Partner Address", 400)):
            self.pt_tree.heading(key, text=label)
            self.pt_tree.column(key, width=width, anchor="w")
        self.pt_tree.grid(row=r, column=0, columnspan=4, sticky="nsew", padx=8, pady=(0, 8))
        frame.grid_rowconfigure(r, weight=1)
        frame.grid_columnconfigure(3, weight=1)
        self.pt_tree.bind("<<TreeviewSelect>>", self.on_partner_select)

        self.refresh_partner_list()

    def refresh_partner_list(self):
        partners = get_all_partners()
        if hasattr(self, "pt_tree"):
            self.pt_tree.delete(*self.pt_tree.get_children())
            for p in partners:
                self.pt_tree.insert("", "end", iid=str(p["id"]),
                                     values=(p["partner_name"], p["mobile_no"], p["address"]))
        # Keep the Job Send tab's partner dropdown in sync too
        if hasattr(self, "js_partner_combo"):
            self._partner_lookup = {f"{p['partner_name']} ({p['mobile_no']})": p for p in partners}
            self.js_partner_combo["values"] = list(self._partner_lookup.keys())

    def on_add_partner(self):
        name = self.pt_partner_name.get().strip()
        mobile = self.pt_mobile_no.get().strip()
        address = self.pt_address.get().strip()
        if not name:
            messagebox.showwarning("Partner", "Partner Name is required.")
            return
        add_partner(name, mobile, address)
        messagebox.showinfo("Partner", f"Partner '{name}' added. You can now select them in Job Send.")
        self.pt_partner_name.set("")
        self.pt_mobile_no.set("")
        self.pt_address.set("")
        self.refresh_partner_list()

    def on_partner_select(self, event=None):
        if self.pt_tree.selection():
            self.pt_delete_btn.configure(state="normal")
        else:
            self.pt_delete_btn.configure(state="disabled")

    def on_delete_partner(self):
        selected = self.pt_tree.selection()
        if not selected:
            return
        partner_id = int(selected[0])
        if not messagebox.askyesno("Delete Partner", "Remove this partner from the saved list?"):
            return
        delete_partner(partner_id)
        self.refresh_partner_list()
        self.pt_delete_btn.configure(state="disabled")

    # ------------------------------------------------------------------
    # TAB : Job Send (send a job out to a repair partner)
    # ------------------------------------------------------------------
    def build_job_send_tab(self):
        frame = self.tab_job_send
        pad = {"padx": 8, "pady": 6}

        ttk.Label(frame, text="Job Send", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", padx=8, pady=(16, 12))

        self.js_job_no = tk.StringVar()
        self.js_model_name = tk.StringVar()
        self.js_sr_no = tk.StringVar()
        self.js_partner_choice = tk.StringVar()
        self.js_send_date = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        self._partner_lookup = {}

        r = 1
        ttk.Label(frame, text="Select Job No:").grid(row=r, column=0, sticky="e", **pad)
        self.js_job_combo = ttk.Combobox(frame, textvariable=self.js_job_no, width=22, state="readonly")
        self.js_job_combo.grid(row=r, column=1, sticky="w", **pad)
        self.js_job_combo.bind("<<ComboboxSelected>>", self.on_job_send_job_selected)
        colored_button(frame, "Clear", self.on_clear_job_send, "clear", width=11).grid(
            row=r, column=2, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Model Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.js_model_name, width=30, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Sr. No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.js_sr_no, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Physical Damage:").grid(row=r, column=0, sticky="ne", **pad)
        self.js_damage_text = tk.Text(frame, width=60, height=3, relief="solid", bd=1,
                                       state="disabled", font=FONT_BASE)
        self.js_damage_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self._themed_text_widgets.append(self.js_damage_text)

        r += 1
        ttk.Label(frame, text="Select Partner:").grid(row=r, column=0, sticky="e", **pad)
        self.js_partner_combo = ttk.Combobox(frame, textvariable=self.js_partner_choice, width=28,
                                              state="readonly")
        self.js_partner_combo.grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Send Date:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.js_send_date, width=20).grid(row=r, column=3, sticky="w", **pad)

        r += 1
        colored_button(frame, "Send Job", self.on_send_job, "save", width=14).grid(
            row=r, column=1, sticky="w", padx=8, pady=16)

        r += 1
        ttk.Label(frame, text="Pending With Partner (not yet returned)", style="Header.TLabel").grid(
            row=r, column=0, columnspan=4, sticky="w", padx=8, pady=(10, 4))

        r += 1
        cols = ("job_no", "partner_name", "model_name", "send_date")
        self.js_pending_tree = ttk.Treeview(frame, columns=cols, show="headings", height=8)
        for key, label, width in (("job_no", "Job No", 120), ("partner_name", "Partner", 180),
                                   ("model_name", "Model Name", 160), ("send_date", "Send Date", 120)):
            self.js_pending_tree.heading(key, text=label)
            self.js_pending_tree.column(key, width=width, anchor="w")
        self.js_pending_tree.grid(row=r, column=0, columnspan=4, sticky="nsew", padx=8, pady=(0, 8))
        frame.grid_rowconfigure(r, weight=1)

        self.refresh_job_send_list()
        self.refresh_pending_sends()

    def refresh_job_send_list(self):
        rows = self._fetch_jobs()
        self.js_job_combo["values"] = [row["job_no"] for row in rows]
        self.refresh_partner_list()

    def on_job_send_job_selected(self, event=None):
        job_no = self.js_job_no.get().strip()
        if not job_no:
            return
        conn = get_conn()
        row = conn.execute("SELECT * FROM jobs WHERE job_no=?", (job_no,)).fetchone()
        conn.close()
        if not row:
            return
        self.js_model_name.set(row["model_name"] or "")
        self.js_sr_no.set(row["sr_no"] or "")
        self.js_damage_text.configure(state="normal")
        self.js_damage_text.delete("1.0", "end")
        self.js_damage_text.insert("1.0", row["physical_damage"] or "")
        self.js_damage_text.configure(state="disabled")

    def on_clear_job_send(self):
        self.js_job_no.set("")
        self.js_model_name.set("")
        self.js_sr_no.set("")
        self.js_damage_text.configure(state="normal")
        self.js_damage_text.delete("1.0", "end")
        self.js_damage_text.configure(state="disabled")
        self.js_partner_choice.set("")
        self.js_send_date.set(date.today().strftime("%d-%m-%Y"))

    def on_send_job(self):
        job_no = self.js_job_no.get().strip()
        partner_key = self.js_partner_choice.get().strip()
        if not job_no:
            messagebox.showwarning("Job Send", "Please select a Job No.")
            return
        if not partner_key or partner_key not in self._partner_lookup:
            messagebox.showwarning("Job Send", "Please select a Partner "
                                    "(add one first in the Partner tab if the list is empty).")
            return
        partner = self._partner_lookup[partner_key]
        conn = get_conn()
        conn.execute("""
            INSERT INTO job_sends (job_no, partner_id, partner_name, partner_mobile,
                model_name, sr_no, physical_damage, send_date)
            VALUES (?,?,?,?,?,?,?,?)
        """, (job_no, partner["id"], partner["partner_name"], partner["mobile_no"],
              self.js_model_name.get(), self.js_sr_no.get(),
              self.js_damage_text.get("1.0", "end").strip(), self.js_send_date.get().strip()))
        conn.commit()
        conn.close()
        messagebox.showinfo("Job Send", f"Job {job_no} sent to {partner['partner_name']}.")
        self.on_clear_job_send()
        self.refresh_pending_sends()
        self.refresh_job_return_list()

    def refresh_pending_sends(self):
        conn = get_conn()
        rows = conn.execute("SELECT * FROM job_sends WHERE return_date IS NULL ORDER BY id DESC").fetchall()
        conn.close()
        if hasattr(self, "js_pending_tree"):
            self.js_pending_tree.delete(*self.js_pending_tree.get_children())
            for row in rows:
                self.js_pending_tree.insert("", "end", iid=str(row["id"]),
                                             values=(row["job_no"], row["partner_name"],
                                                     row["model_name"], row["send_date"]))

    # ------------------------------------------------------------------
    # TAB : Job Return from Partner
    # ------------------------------------------------------------------
    def build_job_return_tab(self):
        frame = self.tab_job_return
        pad = {"padx": 8, "pady": 6}

        ttk.Label(frame, text="Job Return from Partner", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", padx=8, pady=(16, 12))

        self.jr_send_choice = tk.StringVar()
        self._job_return_lookup = {}
        self._current_job_send_id = None

        r = 1
        ttk.Label(frame, text="Job No of Partner:").grid(row=r, column=0, sticky="e", **pad)
        self.jr_send_combo = ttk.Combobox(frame, textvariable=self.jr_send_choice, width=40, state="readonly")
        self.jr_send_combo.grid(row=r, column=1, columnspan=2, sticky="w", **pad)
        self.jr_send_combo.bind("<<ComboboxSelected>>", lambda e: self.on_select_job_return())
        colored_button(frame, "Job Return (Select)", self.on_select_job_return, "load", width=18).grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        self.jr_partner_bill_no = tk.StringVar()
        ttk.Label(frame, text="Bill No of Partner:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_partner_bill_no, width=40).grid(
            row=r, column=1, columnspan=2, sticky="w", **pad)

        # --- Read-only details of the sent job ---
        r += 1
        ttk.Label(frame, text="Job Details", style="Header.TLabel").grid(
            row=r, column=0, columnspan=4, sticky="w", padx=8, pady=(14, 4))

        self.jr_view_job_no = tk.StringVar()
        self.jr_view_model_name = tk.StringVar()
        self.jr_view_sr_no = tk.StringVar()
        self.jr_view_partner_name = tk.StringVar()
        self.jr_view_partner_mobile = tk.StringVar()
        self.jr_view_send_date = tk.StringVar()

        r += 1
        ttk.Label(frame, text="Job No:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_view_job_no, width=20, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Send Date:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_view_send_date, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Model Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_view_model_name, width=30, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Sr. No:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_view_sr_no, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Partner Name:").grid(row=r, column=0, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_view_partner_name, width=30, state="readonly").grid(
            row=r, column=1, sticky="w", **pad)
        ttk.Label(frame, text="Partner Mobile:").grid(row=r, column=2, sticky="e", **pad)
        ttk.Entry(frame, textvariable=self.jr_view_partner_mobile, width=20, state="readonly").grid(
            row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(frame, text="Physical Damage:").grid(row=r, column=0, sticky="ne", **pad)
        self.jr_view_damage_text = tk.Text(frame, width=60, height=3, relief="solid", bd=1,
                                            state="disabled", font=FONT_BASE)
        self.jr_view_damage_text.grid(row=r, column=1, columnspan=3, sticky="w", **pad)
        self._themed_text_widgets.append(self.jr_view_damage_text)

        # --- Status ---
        r += 1
        ttk.Label(frame, text="Status:", style="Header.TLabel").grid(
            row=r, column=0, sticky="e", padx=8, pady=(14, 4))
        self.jr_status = tk.StringVar()
        status_combo = ttk.Combobox(frame, textvariable=self.jr_status, values=("Fixed", "Not Repairable"),
                                     state="readonly", width=20)
        status_combo.grid(row=r, column=1, sticky="w", pady=(14, 4))
        status_combo.bind("<<ComboboxSelected>>", self.on_job_return_status_change)

        # --- Payment to Partner (only shown when status = Fixed) ---
        r += 1
        self.jr_payment_title_row = r
        self.jr_payment_title = ttk.Label(frame, text="Payment to Partner", style="Header.TLabel")

        self.jr_payment_total = tk.StringVar()
        self.jr_payment_given = tk.StringVar()
        self.jr_payment_balance = tk.StringVar(value="₹0")
        self.jr_payment_date = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        self.jr_payment_mode = tk.StringVar()
        self.jr_payment_details = tk.StringVar()
        self.jr_payment_total.trace_add("write", self._recalc_partner_balance)
        self.jr_payment_given.trace_add("write", self._recalc_partner_balance)

        self.jr_payment_widgets = []  # everything to show/hide together

        row_a = r + 1
        lbl = ttk.Label(frame, text="Payment ₹:")
        ent = ttk.Entry(frame, textvariable=self.jr_payment_total, width=20)
        lbl2 = ttk.Label(frame, text="Payment Date:")
        ent2 = ttk.Entry(frame, textvariable=self.jr_payment_date, width=20)
        self.jr_payment_widgets += [(lbl, row_a, 0), (ent, row_a, 1), (lbl2, row_a, 2), (ent2, row_a, 3)]

        row_b = r + 2
        lbl3 = ttk.Label(frame, text="Payment Send By:")
        mode_combo = ttk.Combobox(frame, textvariable=self.jr_payment_mode, values=("Cash", "Bank", "UPI"),
                                   state="readonly", width=17)
        mode_combo.bind("<<ComboboxSelected>>", self.on_partner_payment_mode_change)
        self.jr_payment_mode_details_label = ttk.Label(frame, text="Transaction Details:")
        self.jr_payment_mode_details_entry = ttk.Entry(frame, textvariable=self.jr_payment_details, width=25)
        self.jr_payment_widgets += [(lbl3, row_b, 0), (mode_combo, row_b, 1)]

        row_c = r + 3
        lbl4 = ttk.Label(frame, text="Given Amount ₹:")
        ent4 = ttk.Entry(frame, textvariable=self.jr_payment_given, width=20)
        lbl5 = ttk.Label(frame, text="Balance Amount:")
        ent5 = ttk.Entry(frame, textvariable=self.jr_payment_balance, width=20, state="readonly")
        self.jr_payment_widgets += [(lbl4, row_c, 0), (ent4, row_c, 1), (lbl5, row_c, 2), (ent5, row_c, 3)]

        self._jr_payment_mode_row = row_b

        r = row_c + 1
        colored_button(frame, "Update Job Return", self.on_update_job_return, "update", width=18).grid(
            row=r, column=1, sticky="w", padx=8, pady=16)
        colored_button(frame, "Parts Supplied", self.on_open_partner_parts_window, "dealer", width=16).grid(
            row=r, column=2, sticky="w", padx=8, pady=16)

        self.on_job_return_status_change()  # start hidden
        self.refresh_job_return_list()

    def refresh_job_return_list(self):
        conn = get_conn()
        rows = conn.execute("SELECT * FROM job_sends WHERE return_date IS NULL ORDER BY id DESC").fetchall()
        conn.close()
        self._job_return_lookup = {
            f"{row['job_no']}  ->  {row['partner_name']}  (sent {row['send_date']})": row["id"]
            for row in rows
        }
        if hasattr(self, "jr_send_combo"):
            self.jr_send_combo["values"] = list(self._job_return_lookup.keys())

    def on_select_job_return(self):
        key = self.jr_send_choice.get().strip()
        if not key or key not in self._job_return_lookup:
            messagebox.showwarning("Job Return", "Please select a job from the dropdown first.")
            return
        send_id = self._job_return_lookup[key]
        conn = get_conn()
        row = conn.execute("SELECT * FROM job_sends WHERE id=?", (send_id,)).fetchone()
        conn.close()
        if not row:
            messagebox.showerror("Job Return", "That sent job record could not be found.")
            return

        self._current_job_send_id = send_id
        self.jr_view_job_no.set(row["job_no"] or "")
        self.jr_partner_bill_no.set(row["partner_bill_no"] or "")
        self.jr_view_model_name.set(row["model_name"] or "")
        self.jr_view_sr_no.set(row["sr_no"] or "")
        self.jr_view_partner_name.set(row["partner_name"] or "")
        self.jr_view_partner_mobile.set(row["partner_mobile"] or "")
        self.jr_view_send_date.set(row["send_date"] or "")

        self.jr_view_damage_text.configure(state="normal")
        self.jr_view_damage_text.delete("1.0", "end")
        self.jr_view_damage_text.insert("1.0", row["physical_damage"] or "")
        self.jr_view_damage_text.configure(state="disabled")

        self.jr_status.set(row["repair_status"] or "")
        self.jr_payment_total.set(row["payment_total"] or "")
        self.jr_payment_given.set(row["payment_given"] or "")
        self.jr_payment_date.set(row["payment_date"] or date.today().strftime("%d-%m-%Y"))
        self.jr_payment_mode.set(row["payment_mode"] or "")
        self.jr_payment_details.set(row["payment_details"] or "")
        self.on_job_return_status_change()
        self.on_partner_payment_mode_change()

    def on_open_partner_parts_window(self):
        """'Parts Supplied' button - records parts the partner sent back with the
        repaired device: Part Name, SR No., Price, Warranty. Tied to the specific
        job_sends row currently loaded (Job Return (Select) must be used first)."""
        if not self._current_job_send_id:
            messagebox.showwarning("Parts Supplied", "Please select a job first (Job Return (Select)).")
            return
        job_send_id = self._current_job_send_id
        job_no = self.jr_view_job_no.get().strip()

        t = THEMES.get(self.current_theme.get(), THEMES["Light"])
        win = tk.Toplevel(self)
        win.title(f"Parts Supplied by Partner - Job {job_no}")
        win.geometry("640x520")
        win.configure(bg=t["bg"])
        pad = {"padx": 8, "pady": 5}

        tk.Label(win, text=f"Parts Supplied by Partner  -  Job No: {job_no}",
                 font=("Segoe UI", 12, "bold"), bg=t["bg"], fg=t["fg"]).grid(
            row=0, column=0, columnspan=4, sticky="w", padx=10, pady=(12, 10))

        form = tk.Frame(win, bg=t["bg"])
        form.grid(row=1, column=0, columnspan=4, sticky="w", padx=6)

        part_name = tk.StringVar()
        sr_no = tk.StringVar()
        price = tk.StringVar()
        warranty = tk.StringVar()
        editing_id = {"value": None}

        r = 0
        ttk.Label(form, text="Part Name:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        tk.Entry(form, textvariable=part_name, width=25, font=FONT_BASE).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(form, text="SR No.:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=sr_no, width=22, font=FONT_BASE).grid(row=r, column=3, sticky="w", **pad)

        r += 1
        ttk.Label(form, text="Price ₹:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=0, sticky="e", **pad)
        tk.Entry(form, textvariable=price, width=25, font=FONT_BASE).grid(row=r, column=1, sticky="w", **pad)
        ttk.Label(form, text="Warranty:", background=t["bg"], foreground=t["fg"]).grid(
            row=r, column=2, sticky="e", **pad)
        tk.Entry(form, textvariable=warranty, width=22, font=FONT_BASE).grid(row=r, column=3, sticky="w", **pad)

        btn_row = tk.Frame(win, bg=t["bg"])
        btn_row.grid(row=2, column=0, columnspan=4, sticky="w", padx=10, pady=(14, 6))

        def clear_form():
            editing_id["value"] = None
            part_name.set(""); sr_no.set(""); price.set(""); warranty.set("")
            save_btn.configure(text="Save Entry")

        def save_entry():
            if not part_name.get().strip():
                messagebox.showwarning("Parts Supplied", "Please enter at least the Part Name.")
                return
            conn = get_conn()
            values = (part_name.get().strip(), sr_no.get().strip(), price.get().strip(),
                      warranty.get().strip())
            if editing_id["value"] is None:
                conn.execute("""INSERT INTO partner_parts_supplied
                    (job_send_id, job_no, part_name, sr_no, price, warranty)
                    VALUES (?,?,?,?,?,?)""", (job_send_id, job_no) + values)
            else:
                conn.execute("""UPDATE partner_parts_supplied SET part_name=?, sr_no=?, price=?, warranty=?
                    WHERE id=?""", values + (editing_id["value"],))
            conn.commit()
            conn.close()
            clear_form()
            refresh_list()

        def load_row_for_edit(event=None):
            sel = tree.selection()
            if not sel:
                return
            row_id = int(sel[0])
            conn = get_conn()
            row = conn.execute("SELECT * FROM partner_parts_supplied WHERE id=?", (row_id,)).fetchone()
            conn.close()
            if not row:
                return
            editing_id["value"] = row["id"]
            part_name.set(row["part_name"] or "")
            sr_no.set(row["sr_no"] or "")
            price.set(row["price"] or "")
            warranty.set(row["warranty"] or "")
            save_btn.configure(text="Update Entry")

        def delete_selected():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Parts Supplied", "Select a row to delete first.")
                return
            if not messagebox.askyesno("Delete Entry", "Delete this part entry?"):
                return
            conn = get_conn()
            conn.execute("DELETE FROM partner_parts_supplied WHERE id=?", (int(sel[0]),))
            conn.commit()
            conn.close()
            clear_form()
            refresh_list()

        save_btn = colored_button(btn_row, "Save Entry", save_entry, "save", width=14)
        save_btn.pack(side="left", padx=3)
        colored_button(btn_row, "Clear", clear_form, "clear", width=12).pack(side="left", padx=3)
        colored_button(btn_row, "Delete Selected", delete_selected, "delete", width=16).pack(side="left", padx=3)
        colored_button(btn_row, "Close", win.destroy, "clear", width=10).pack(side="left", padx=3)

        cols = ("part_name", "sr_no", "price", "warranty")
        headers = {"part_name": "Part Name", "sr_no": "SR No.", "price": "Price ₹", "warranty": "Warranty"}
        tree = ttk.Treeview(win, columns=cols, show="headings", height=10)
        for c in cols:
            tree.heading(c, text=headers[c])
            tree.column(c, width=130, anchor="w")
        tree.grid(row=3, column=0, columnspan=4, sticky="nsew", padx=10, pady=(10, 10))
        tree.bind("<<TreeviewSelect>>", load_row_for_edit)
        win.grid_rowconfigure(3, weight=1)

        def refresh_list():
            tree.delete(*tree.get_children())
            conn = get_conn()
            rows = conn.execute("SELECT * FROM partner_parts_supplied WHERE job_send_id=? ORDER BY id DESC",
                                 (job_send_id,)).fetchall()
            conn.close()
            for row in rows:
                tree.insert("", "end", iid=str(row["id"]), values=(
                    row["part_name"], row["sr_no"], row["price"], row["warranty"]))

        refresh_list()

    def on_job_return_status_change(self, event=None):
        show = self.jr_status.get() == "Fixed"
        if show:
            self.jr_payment_title.grid(row=self.jr_payment_title_row, column=0, columnspan=4,
                                        sticky="w", padx=8, pady=(14, 4))
            for widget, row_n, col_n in self.jr_payment_widgets:
                widget.grid(row=row_n, column=col_n, sticky="w", padx=8, pady=5)
            self.on_partner_payment_mode_change()
        else:
            self.jr_payment_title.grid_remove()
            for widget, row_n, col_n in self.jr_payment_widgets:
                widget.grid_remove()
            self.jr_payment_mode_details_label.grid_remove()
            self.jr_payment_mode_details_entry.grid_remove()

    def on_partner_payment_mode_change(self, event=None):
        if self.jr_status.get() == "Fixed" and self.jr_payment_mode.get() in ("Bank", "UPI"):
            self.jr_payment_mode_details_label.grid(row=self._jr_payment_mode_row, column=2,
                                                      sticky="e", padx=8, pady=5)
            self.jr_payment_mode_details_entry.grid(row=self._jr_payment_mode_row, column=3,
                                                      sticky="w", padx=8, pady=5)
        else:
            self.jr_payment_mode_details_label.grid_remove()
            self.jr_payment_mode_details_entry.grid_remove()
            if self.jr_payment_mode.get() == "Cash":
                self.jr_payment_details.set("")

    def _recalc_partner_balance(self, *args):
        def to_num(s):
            try:
                return float(str(s).replace("₹", "").replace(",", "").strip() or 0)
            except ValueError:
                return 0.0
        total = to_num(self.jr_payment_total.get())
        given = to_num(self.jr_payment_given.get())
        balance = total - given
        self.jr_payment_balance.set(f"₹{balance:.2f}")

    def on_update_job_return(self):
        if not self._current_job_send_id:
            messagebox.showwarning("Job Return", "Please select a sent job first.")
            return
        status = self.jr_status.get()
        if not status:
            messagebox.showwarning("Job Return", "Please select a Status (Fixed / Not Repairable).")
            return

        payment_total = self.jr_payment_total.get().strip() if status == "Fixed" else ""
        payment_given = self.jr_payment_given.get().strip() if status == "Fixed" else ""
        payment_date = self.jr_payment_date.get().strip() if status == "Fixed" else ""
        payment_mode = self.jr_payment_mode.get().strip() if status == "Fixed" else ""
        payment_details = self.jr_payment_details.get().strip() if (
            status == "Fixed" and payment_mode in ("Bank", "UPI")) else ""

        conn = get_conn()
        conn.execute("""
            UPDATE job_sends SET return_date=?, repair_status=?, payment_total=?, payment_given=?,
                payment_date=?, payment_mode=?, payment_details=?, partner_bill_no=?
            WHERE id=?
        """, (date.today().strftime("%d-%m-%Y"), status, payment_total, payment_given,
              payment_date, payment_mode, payment_details, self.jr_partner_bill_no.get().strip(),
              self._current_job_send_id))
        conn.commit()
        conn.close()

        messagebox.showinfo("Job Return", f"Job {self.jr_view_job_no.get()} marked as returned ({status}).")
        self._current_job_send_id = None
        self.jr_send_choice.set("")
        self.jr_view_job_no.set("")
        self.jr_partner_bill_no.set("")
        self.jr_view_model_name.set("")
        self.jr_view_sr_no.set("")
        self.jr_view_partner_name.set("")
        self.jr_view_partner_mobile.set("")
        self.jr_view_send_date.set("")
        self.jr_view_damage_text.configure(state="normal")
        self.jr_view_damage_text.delete("1.0", "end")
        self.jr_view_damage_text.configure(state="disabled")
        self.jr_status.set("")
        self.jr_payment_total.set("")
        self.jr_payment_given.set("")
        self.jr_payment_date.set(date.today().strftime("%d-%m-%Y"))
        self.jr_payment_mode.set("")
        self.jr_payment_details.set("")
        self.on_job_return_status_change()

        self.refresh_job_return_list()
        self.refresh_pending_sends()


if __name__ == "__main__":
    app = ServiceCenterApp()
    app.mainloop()
