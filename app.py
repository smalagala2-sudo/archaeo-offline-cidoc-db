import sqlite3
import shutil
import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from datetime import datetime, date
import bcrypt
import time
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
import matplotlib
matplotlib.use('TkAgg')
import numpy as np
import tempfile
import subprocess
import re
import textwrap
from legacy_excel_import import parse_legacy_archaeology_workbook

MATERIAL_COLOR_MAP = [
    # (keywords to match in material name — lowercase, color hex, label)
    (["copper", "bronze", "තඹ", "ලෝකඩ"],            "#2ECC71", "Copper/Bronze — Green (Patina)"),
    (["iron", "යකඩ"],                                  "#2C2C2C", "Iron — Black/Dark Grey"),
    (["gold", "රන්"],                                  "#F1C40F", "Gold — Yellow/Golden"),
    (["silver", "රිදී"],                               "#D5D8DC", "Silver — Light Grey/White"),
    (["pottery", "brick", "tile", "terracotta",
      "clay", "ceramic", "මැටි", "ගඩොල්", "උළු"],       "#C0392B", "Pottery/Brick/Tile — Red/Terracotta"),
    (["unbaked", "raw clay"],                          "#C9A876", "Unbaked Clay — Light Brown"),
    (["stone", "lithic", "ගල්"],                        "#95A5A6", "Stone — Grey"),
    (["quartz", "crystal", "පළිඟු", "ස්ඵටික"],          "#FDFEFE", "Quartz/Crystal — White/Translucent"),
    (["bone", "ivory", "අස්ථි", "ඇත්දළ"],               "#FFF3C4", "Bone/Ivory — Cream"),
    (["wood", "ලී", "දැව"],                             "#8B5E3C", "Wood — Brown"),
    (["charcoal", "අඟුරු"],                             "#1A1A1A", "Charcoal — Dark Black"),
    (["glass", "වීදුරු"],                               "#3498DB", "Glass — Blue"),
]

def _get_material_color(material_name):
    """Match a material string against MATERIAL_COLOR_MAP keywords.
    Returns hex color or None if no match found."""
    if not material_name:
        return None
    name_lower = str(material_name).lower()
    for keywords, color, _label in MATERIAL_COLOR_MAP:
        for kw in keywords:
            if kw.lower() in name_lower:
                return color
    return None


def _generate_distinct_colors(n):
    """Generate n visually distinct hex colors with maximum separation
    between adjacent list entries (avoids similar-looking neighbours)."""
    import colorsys
    if n <= 0:
        return []

    golden_ratio_conjugate = 0.618033988749895
    hue = 0.15  # starting point (avoids starting on red)
    colors = []
    for i in range(n):
        hue = (hue + golden_ratio_conjugate) % 1.0
        # vary saturation/value slightly to add more separation for large n
        sat = 0.65 + 0.25 * ((i * 7) % 3) / 2
        val = 0.85 + 0.10 * ((i * 5) % 2)
        r, g, b = colorsys.hsv_to_rgb(hue, sat, val)
        colors.append('#%02x%02x%02x' % (int(r*255), int(g*255), int(b*255)))
    return colors

try:
    from ai_assistant import open_ai_assistant_window
except Exception:
    open_ai_assistant_window = None

try:
    from seriation_composer import add_seriation_composer_tab
    _seriation_import_error = None
except Exception as _e:
    add_seriation_composer_tab = None
    _seriation_import_error = str(_e)

try:
    from progress_presentation import add_progress_presentation_tab
    _progress_pres_import_error = None
except Exception as _e:
    add_progress_presentation_tab = None
    _progress_pres_import_error = str(_e)

try:
    from tkcalendar import Calendar
except ImportError:
    Calendar = None
try:
    import qrcode
    from PIL import Image, ImageTk
except ImportError:
    qrcode = None
    Image = None
    ImageTk = None

APP_ROOT = os.path.dirname(os.path.abspath(__file__))
if APP_ROOT not in sys.path:
    sys.path.insert(0, APP_ROOT)
if os.path.exists("D:\\"):
    DATA_FOLDER = os.path.join("D:\\", "Archaeology_System", "data")
    BACKUP_FOLDER = os.path.join("D:\\", "Archaeology_System", "backups")
else:
    DATA_FOLDER = os.path.join(APP_ROOT, "data")
    BACKUP_FOLDER = os.path.join(APP_ROOT, "backups")
os.makedirs(DATA_FOLDER, exist_ok=True)
os.makedirs(BACKUP_FOLDER, exist_ok=True)
DB_PATH = os.path.join(DATA_FOLDER, "archaeology.db")

current_user = {"username": "", "role": "", "login_time": None}
login_attempts = {}
SESSION_TIMEOUT = 30 * 60


def get_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def add_context_menu(widget):
    menu = tk.Menu(widget, tearoff=0)
    menu.add_command(label="Cut", command=lambda: widget.event_generate("<<Cut>>"))
    menu.add_command(label="Copy", command=lambda: widget.event_generate("<<Copy>>"))
    menu.add_command(label="Paste", command=lambda: widget.event_generate("<<Paste>>"))
    menu.add_separator()
    menu.add_command(label="Select All", command=lambda: widget.event_generate("<<SelectAll>>"))
    def show_menu(event):
        menu.tk_popup(event.x_root, event.y_root)
    widget.bind("<Button-3>", show_menu)


def init_database():
    os.makedirs(BACKUP_FOLDER, exist_ok=True)
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS artifacts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            reg_number TEXT NOT NULL UNIQUE,
            reg_date TEXT,
            year_code TEXT,
            year TEXT,
            project TEXT,
            excavation_site TEXT,
            site_code TEXT,
            name_en TEXT,
            location TEXT,
            period TEXT,
            material TEXT,
            color TEXT,
            quantity TEXT,
            weight TEXT,
            length_x REAL,
            width_y REAL,
            height_z REAL,
            radius REAL,
            thickness REAL,
            condition TEXT,
            storage TEXT,
            description TEXT,
            grid_ref TEXT,
            layer TEXT,
            found_date TEXT,
            researcher TEXT,
            data_entry TEXT,
            plans TEXT,
            photo_path TEXT,
            added_by TEXT,
            date_added TEXT
        )
    """)
    cursor.execute("PRAGMA table_info(artifacts)")
    columns = [row[1] for row in cursor.fetchall()]
    for col, ctype in [("reg_date","TEXT"),("year_code","TEXT"),("year","TEXT"),
                        ("project","TEXT"),("excavation_site","TEXT"),("site_code","TEXT"),
                        ("radius","REAL"),("thickness","REAL"),("found_date","TEXT"),
                        ("researcher","TEXT"),("data_entry","TEXT"),("plans","TEXT"),
                        ("photo_path","TEXT"),("quantity","TEXT"),("grid_ref","TEXT"),
                        ("layer","TEXT"),("context","TEXT"),("description","TEXT"),
                        ("coin_type","TEXT"),("sub_type","TEXT"),("artifact_length","REAL"),("artifact_width","REAL"),
                        ("shape","TEXT"),
                        ("munsell_color","TEXT"),("rack_number","TEXT"),("box_number","TEXT"),
                        ("gps_lat","REAL"),("gps_lon","REAL"),("altitude_m","REAL"),
                        ("artifact_height","REAL"),("permit_number","TEXT"),
                        ("legal_status","TEXT"),("site_plan_path","TEXT"),
                        ("photo_editing_notes","TEXT"),("gps_site_plan","TEXT"),
                        ("context_number","TEXT")]:
        if col not in columns:
            cursor.execute(f"ALTER TABLE artifacts ADD COLUMN {col} {ctype}")

    # ── Performance indexes ───────────────────────────────────────────────────
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_year_code ON artifacts(year_code)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_excavation_site ON artifacts(excavation_site)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_material ON artifacts(material)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_project ON artifacts(project)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_reg_number ON artifacts(reg_number)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_date_added ON artifacts(date_added)")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS materials (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE
        )
    """)
    for mat in ["Clay","Metal","Stone","Wood","Gold","Ivory","Other","Glass","Bronze","Iron","Ceramic","Crystal","Terracotta","Minerals","Shell"]:
        cursor.execute("INSERT OR IGNORE INTO materials (name) VALUES (?)", (mat,))

    # ── Dropdown lookup tables ────────────────────────────────────────────────
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_projects (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_exc_sites (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_site_codes (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_types (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_subtypes (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_colors (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_conditions (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_storages (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_researchers (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_data_entries (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_years (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_disposal_reasons (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_disposal_modes (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")
    cursor.execute("""CREATE TABLE IF NOT EXISTS dd_contexts (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)""")

    for cond in ["Good","Fair","Damaged","Corroded","Fragmented","Intact","Restored"]:
        cursor.execute("INSERT OR IGNORE INTO dd_conditions (name) VALUES (?)", (cond,))
    for col in ["Colorless","Reddish-brown","Metallic black","Off-White","Dark Blue","Yellow","Green","Brown","Black","White","Gold"]:
        cursor.execute("INSERT OR IGNORE INTO dd_colors (name) VALUES (?)", (col,))
    for reason in ["Decayed / Disintegrated (ක්ෂය වී විනාශ වීම)",
                   "Damaged Beyond Repair (අලුත්වැඩියා කළ නොහැකි ලෙස හානි වීම)",
                   "Fungal / Biological Decomposition (දිරාපත් වීම)",
                   "Religious / Cultural Requirement (ආගමික හේතුවක් මත)",
                   "Determined Non-Authentic (අව්‍යාජ බව තහවුරු වීම)",
                   "Other"]:
        cursor.execute("INSERT OR IGNORE INTO dd_disposal_reasons (name) VALUES (?)", (reason,))
    for mode in ["Ceremonial Reburial at Original Site (චාරිත්‍රානුකූලව මුල් ස්ථානයේ භූමදානය)",
                 "Ceremonial Reburial — Other Location (වෙනත් ස්ථානයක භූමදානය)",
                 "Returned to Earth / Natural Disposal (ස්වභාවික ලෙස භූමියට අයත් කිරීම)",
                 "Destroyed per Departmental Procedure (දෙපාර්තමේන්තු ක්‍රමවේදය අනුව විනාශ කිරීම)",
                 "Other"]:
        cursor.execute("INSERT OR IGNORE INTO dd_disposal_modes (name) VALUES (?)", (mode,))
    
    # ── Default contexts for stratigraphy ──────────────────────────────────────
    for ctx in ["Surface","Rubble","Ash Layer","Clay Layer","Sand Layer","Gravel",
                "Burial Context","Feature Context","Refuse","Habitation","Foundation",
                "Collapse","Fill","Mixed","Undisturbed","Other"]:
        cursor.execute("INSERT OR IGNORE INTO dd_contexts (name) VALUES (?)", (ctx,))
    
    # ── Default sub types for artifacts ────────────────────────────────────────
    for stype in ["Domestic","Ritual/Religious","Military","Trade","Adornment",
                  "Tool","Weapon","Ceramic Ware","Decorative","Architectural",
                  "Numismatic","Faunal","Floral","Bone/Ivory Work","Other"]:
        cursor.execute("INSERT OR IGNORE INTO dd_subtypes (name) VALUES (?)", (stype,))

    # ── Transfer / Loan table ─────────────────────────────────────────────────
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS transfers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            artifact_id INTEGER NOT NULL,
            reg_number TEXT,
            transfer_type TEXT,
            destination TEXT,
            purpose TEXT,
            sent_date TEXT,
            expected_return TEXT,
            returned_date TEXT,
            status TEXT DEFAULT 'Sent',
            notes TEXT,
            sent_by TEXT,
            received_by TEXT,
            created_by TEXT,
            created_at TEXT,
            FOREIGN KEY (artifact_id) REFERENCES artifacts(id)
        )
    """)

    # ── Multiple photos & sketches per artifact ───────────────────────────────
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS artifact_media (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            artifact_id INTEGER NOT NULL,
            reg_number TEXT,
            media_type TEXT DEFAULT 'photo',
            file_path TEXT NOT NULL,
            caption TEXT,
            file_size_kb REAL,
            added_by TEXT,
            added_at TEXT,
            FOREIGN KEY (artifact_id) REFERENCES artifacts(id)
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS reburied_artifacts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            reg_number TEXT,
            found_date TEXT,
            reburied_date TEXT,
            reason TEXT,
            mode TEXT,
            notes TEXT,
            recorded_by TEXT,
            recorded_at TEXT
        )
    """)
    cursor.execute("PRAGMA table_info(reburied_artifacts)")
    rb_columns = [row[1] for row in cursor.fetchall()]
    for col, ctype in [("artifact_id","INTEGER"), ("name_en","TEXT"), ("material","TEXT"),
                        ("condition_at_disposal","TEXT"),
                        ("removed_from_collection","INTEGER DEFAULT 0")]:
        if col not in rb_columns:
            cursor.execute(f"ALTER TABLE reburied_artifacts ADD COLUMN {col} {ctype}")

    # ── Conservation Records table ────────────────────────────────────────────
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS conservation_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            artifact_id INTEGER NOT NULL,
            reg_number TEXT,
            treatment_type TEXT,
            materials_used TEXT,
            conservator TEXT,
            treatment_date TEXT,
            condition_before TEXT,
            condition_after TEXT,
            humidity_pct REAL,
            temperature_c REAL,
            notes TEXT,
            next_review_date TEXT,
            created_by TEXT,
            created_at TEXT,
            FOREIGN KEY (artifact_id) REFERENCES artifacts(id)
        )
    """)

    # ── Location Movement History table ───────────────────────────────────────
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS location_movements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            artifact_id INTEGER NOT NULL,
            reg_number TEXT,
            from_location TEXT,
            to_location TEXT,
            from_rack TEXT,
            to_rack TEXT,
            from_box TEXT,
            to_box TEXT,
            moved_by TEXT,
            moved_date TEXT,
            reason TEXT,
            authorized_by TEXT,
            created_at TEXT,
            FOREIGN KEY (artifact_id) REFERENCES artifacts(id)
        )
    """)

    # ── Analytical / Sample Records table ─────────────────────────────────────
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS sample_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            artifact_id INTEGER NOT NULL,
            reg_number TEXT,
            analysis_type TEXT,
            sample_date TEXT,
            lab_name TEXT,
            analyst TEXT,
            sample_description TEXT,
            result_summary TEXT,
            result_date TEXT,
            result_pdf_path TEXT,
            is_destructive INTEGER DEFAULT 0,
            sample_weight_g REAL,
            sample_location TEXT,
            notes TEXT,
            created_by TEXT,
            created_at TEXT,
            FOREIGN KEY (artifact_id) REFERENCES artifacts(id)
        )
    """)

    # ── Publications / Citation Register table ────────────────────────────────
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS publications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            pub_type TEXT,
            pub_year TEXT,
            title TEXT NOT NULL,
            authors TEXT,
            journal_source TEXT,
            doi_isbn TEXT,
            artifacts_referenced TEXT,
            page_numbers TEXT,
            abstract TEXT,
            file_path TEXT,
            added_by TEXT,
            added_at TEXT
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password TEXT NOT NULL,
            role TEXT NOT NULL
        )
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT,
            action TEXT,
            details TEXT,
            timestamp TEXT
        )
    """)
    cursor.execute("SELECT username FROM users WHERE username='admin'")
    if not cursor.fetchone():
        # First run: create ONE admin account with a random one-time password.
        import secrets as _secrets
        _pwd = _secrets.token_urlsafe(10)
        cursor.execute("INSERT INTO users (username, password, role) VALUES (?,?,?)",
            ('admin', bcrypt.hashpw(_pwd.encode(), bcrypt.gensalt()).decode(), 'admin'))
        try:
            _cred = os.path.join(DATA_FOLDER, "FIRST_RUN_CREDENTIALS.txt")
            with open(_cred, "w", encoding="utf-8") as _f:
                _f.write("username: admin\npassword: %s\n"
                         "Log in, change this password, then DELETE this file.\n" % _pwd)
            print("[first run] admin credentials written to", _cred)
        except OSError:
            print("[first run] admin password:", _pwd)
    conn.commit()
    conn.close()


# ── Dropdown loader helpers ───────────────────────────────────────────────────
def _load_dd(table):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(f"SELECT name FROM {table} ORDER BY name")
    vals = [r[0] for r in cursor.fetchall()]
    conn.close()
    return vals

def _add_dd(table, name):
    if not name or not name.strip():
        return
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(f"INSERT OR IGNORE INTO {table} (name) VALUES (?)", (name.strip(),))
    conn.commit()
    conn.close()

def get_next_year_code(prefix):
    """Return the next year-code in sequence for a given year prefix.
    Example: prefix='2026' -> '2026/01', then '2026/02', etc.
    """
    prefix = str(prefix).strip()
    if not prefix:
        prefix = str(date.today().year)
    if '/' in prefix:
        prefix = prefix.split('/')[0]

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT year_code FROM artifacts WHERE year_code LIKE ?", (f"{prefix}/%",))
    existing = [r[0] for r in cursor.fetchall() if r[0]]
    conn.close()

    nums = []
    for year_code in existing:
        parts = year_code.split('/')
        if len(parts) == 2 and parts[0] == prefix and parts[1].isdigit():
            nums.append(int(parts[1]))
    next_num = max(nums) + 1 if nums else 1
    return f"{prefix}/{next_num:02d}"


def _sync_dd_from_artifacts():
    """Sync all dropdown tables from existing artifact data"""
    conn = get_connection()
    cursor = conn.cursor()
    mappings = [
        ("project",        "dd_projects"),
        ("excavation_site","dd_exc_sites"),
        ("site_code",      "dd_site_codes"),
        ("coin_type",      "dd_types"),
        ("color",          "dd_colors"),
        ("condition",      "dd_conditions"),
        ("storage",        "dd_storages"),
        ("researcher",     "dd_researchers"),
        ("data_entry",     "dd_data_entries"),
        ("year",           "dd_years"),
    ]
    for col, tbl in mappings:
        cursor.execute(f"SELECT DISTINCT {col} FROM artifacts WHERE {col} IS NOT NULL AND {col} != ''")
        for (val,) in cursor.fetchall():
            cursor.execute(f"INSERT OR IGNORE INTO {tbl} (name) VALUES (?)", (val,))
    conn.commit()
    conn.close()



# ── Photo compression helper ──────────────────────────────────────────────────
def compress_and_save_photo(src_path, max_width=1200, max_height=1200, quality=82):
    """
    Compress an image file and save to the app's media folder.
    Returns (dest_path, original_kb, compressed_kb) or (None, 0, 0) on error.
    Requires Pillow.
    """
    try:
        from PIL import Image as PilImage
    except ImportError:
        # No Pillow — just copy as-is
        import shutil
        media_dir = os.path.join(DATA_FOLDER, "media")
        os.makedirs(media_dir, exist_ok=True)
        dest = os.path.join(media_dir, os.path.basename(src_path))
        shutil.copy2(src_path, dest)
        kb = os.path.getsize(dest) / 1024
        return dest, kb, kb

    media_dir = os.path.join(DATA_FOLDER, "media")
    os.makedirs(media_dir, exist_ok=True)

    orig_kb = os.path.getsize(src_path) / 1024
    base    = os.path.splitext(os.path.basename(src_path))[0]
    dest    = os.path.join(media_dir, f"{base}_{int(orig_kb)}kb.jpg")

    try:
        img = PilImage.open(src_path).convert("RGB")
        img.thumbnail((max_width, max_height), PilImage.LANCZOS)
        img.save(dest, "JPEG", quality=quality, optimize=True)
        comp_kb = os.path.getsize(dest) / 1024
        return dest, orig_kb, comp_kb
    except Exception as e:
        print(f"Compress error: {e}")
        import shutil
        shutil.copy2(src_path, dest)
        kb = os.path.getsize(dest) / 1024
        return dest, orig_kb, kb


# ── Photo Editor (Crop + Resize/Resolution + Rotate) ──────────────────────────
def open_photo_editor(media_id, file_path, parent_win=None, on_save_callback=None):
    """
    Simple built-in photo editor for one artifact_media record.
    Features: drag-to-crop, resize to exact pixels or % scale, rotate left/right,
    reset to original, and save either by overwriting the original file or as
    a brand-new photo copy (original kept untouched).
    """
    try:
        from PIL import Image as PilImage, ImageTk as PilImageTk
    except ImportError:
        messagebox.showerror("Library Missing", "Please install Pillow:\npip install pillow")
        return

    try:
        orig_img = PilImage.open(file_path)
        if orig_img.mode not in ("RGB", "RGBA"):
            orig_img = orig_img.convert("RGB")
    except Exception as e:
        messagebox.showerror("Error", f"Cannot open image:\n{e}")
        return

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT artifact_id, reg_number, media_type, caption FROM artifact_media WHERE id=?",
                   (media_id,))
    media_row = cursor.fetchone()
    conn.close()
    if not media_row:
        messagebox.showerror("Error", "Media record not found.")
        return
    artifact_id, reg_number, media_type, caption = media_row

    win = tk.Toplevel(parent_win)
    win.title(f"Edit Photo — {reg_number}")
    win.geometry("940x740")
    win.configure(bg="#f0f0f0")
    win.grab_set()

    tk.Label(win, text=f"📷  Photo Editor — {reg_number}",
             font=("Arial", 11, "bold"), bg="#1A5276", fg="white").pack(fill="x")

    MAX_DISP_W, MAX_DISP_H = 760, 480

    state = {"work_img": orig_img.copy(), "scale": 1.0, "rect_id": None,
             "rect_start": None, "tk_img": None}

    info_lbl = tk.Label(win, text="", bg="#EBF5FB", fg="#1A5276",
                        font=("Arial", 9), anchor="w")
    info_lbl.pack(fill="x", padx=8, pady=(6, 2))

    canvas_outer = tk.Frame(win, bg="#f0f0f0")
    canvas_outer.pack(padx=8, pady=4)
    canvas_frame = tk.Frame(canvas_outer, bg="#2C3E50", relief="sunken", bd=1)
    canvas_frame.pack()
    img_canvas = tk.Canvas(canvas_frame, bg="#2C3E50", highlightthickness=0,
                           width=MAX_DISP_W, height=MAX_DISP_H)
    img_canvas.pack()

    def _estimate_kb(img):
        import io
        buf = io.BytesIO()
        try:
            tmp = img.convert("RGB")
            tmp.save(buf, "JPEG", quality=85)
            return buf.tell() / 1024
        except Exception:
            return 0

    def refresh_canvas():
        w, h = state["work_img"].size
        scale = min(MAX_DISP_W / w, MAX_DISP_H / h, 1.0)
        state["scale"] = scale
        disp_w, disp_h = max(1, int(w * scale)), max(1, int(h * scale))
        disp_img = state["work_img"].resize((disp_w, disp_h), PilImage.LANCZOS)
        tk_img = PilImageTk.PhotoImage(disp_img)
        state["tk_img"] = tk_img
        img_canvas.config(width=disp_w, height=disp_h)
        img_canvas.delete("all")
        img_canvas.create_image(0, 0, anchor="nw", image=tk_img)
        state["rect_id"] = None
        kb = _estimate_kb(state["work_img"])
        ow, oh = orig_img.size
        info_lbl.config(
            text=f"Current size: {w} × {h} px   |   Est. JPEG size: ~{kb:.0f} KB   |   "
                 f"Original: {ow} × {oh} px   |   Drag on the photo below to select a crop area.")

    # ── Crop (drag rectangle) ─────────────────────────────────────────────────
    def on_press(event):
        state["rect_start"] = (event.x, event.y)
        if state["rect_id"]:
            img_canvas.delete(state["rect_id"])
            state["rect_id"] = None

    def on_drag(event):
        if not state["rect_start"]:
            return
        x0, y0 = state["rect_start"]
        if state["rect_id"]:
            img_canvas.coords(state["rect_id"], x0, y0, event.x, event.y)
        else:
            state["rect_id"] = img_canvas.create_rectangle(
                x0, y0, event.x, event.y, outline="#FFD700", width=2, dash=(4, 2))

    img_canvas.bind("<ButtonPress-1>", on_press)
    img_canvas.bind("<B1-Motion>", on_drag)

    def apply_crop():
        if not state["rect_id"]:
            messagebox.showinfo("Crop", "Drag a rectangle on the photo first to select the crop area.")
            return
        coords = img_canvas.coords(state["rect_id"])
        if len(coords) != 4:
            return
        x0, y0, x1, y1 = coords
        x0, x1 = sorted((x0, x1))
        y0, y1 = sorted((y0, y1))
        scale = state["scale"]
        box = (int(x0 / scale), int(y0 / scale), int(x1 / scale), int(y1 / scale))
        w, h = state["work_img"].size
        box = (max(0, box[0]), max(0, box[1]), min(w, box[2]), min(h, box[3]))
        if box[2] - box[0] < 5 or box[3] - box[1] < 5:
            messagebox.showwarning("Crop", "Selected crop area is too small.")
            return
        state["work_img"] = state["work_img"].crop(box)
        refresh_canvas()
        fill_current_dims()

    def reset_image():
        state["work_img"] = orig_img.copy()
        refresh_canvas()
        fill_current_dims()

    def rotate_left():
        state["work_img"] = state["work_img"].rotate(90, expand=True)
        refresh_canvas()
        fill_current_dims()

    def rotate_right():
        state["work_img"] = state["work_img"].rotate(-90, expand=True)
        refresh_canvas()
        fill_current_dims()

    # ── Resize / Resolution controls ─────────────────────────────────────────
    resize_frame = tk.LabelFrame(win, text="  📐  Resize / Resolution  ",
                                 bg="#f0f0f0", font=("Arial", 9, "bold"), fg="#1A5276")
    resize_frame.pack(fill="x", padx=8, pady=4)

    rf_inner = tk.Frame(resize_frame, bg="#f0f0f0")
    rf_inner.pack(padx=8, pady=6)

    tk.Label(rf_inner, text="Width (px):", bg="#f0f0f0").grid(row=0, column=0, padx=4)
    width_var = tk.StringVar()
    tk.Entry(rf_inner, textvariable=width_var, width=8).grid(row=0, column=1, padx=4)

    tk.Label(rf_inner, text="Height (px):", bg="#f0f0f0").grid(row=0, column=2, padx=4)
    height_var = tk.StringVar()
    tk.Entry(rf_inner, textvariable=height_var, width=8).grid(row=0, column=3, padx=4)

    keep_ratio = tk.BooleanVar(value=True)
    tk.Checkbutton(rf_inner, text="Keep aspect ratio", variable=keep_ratio,
                   bg="#f0f0f0", selectcolor="#D6EAF8").grid(row=0, column=4, padx=8)

    def fill_current_dims():
        w, h = state["work_img"].size
        width_var.set(str(w))
        height_var.set(str(h))
    fill_current_dims()

    def apply_resize():
        try:
            new_w = int(width_var.get())
            new_h = int(height_var.get())
        except ValueError:
            messagebox.showwarning("Resize", "Enter valid whole numbers for width/height.")
            return
        if new_w <= 0 or new_h <= 0:
            messagebox.showwarning("Resize", "Width/height must be greater than zero.")
            return
        if keep_ratio.get():
            w, h = state["work_img"].size
            ratio = w / h if h else 1
            new_h = max(1, int(new_w / ratio))
        state["work_img"] = state["work_img"].resize((new_w, new_h), PilImage.LANCZOS)
        refresh_canvas()
        fill_current_dims()

    def apply_percent(pct):
        w, h = state["work_img"].size
        new_w, new_h = max(1, int(w * pct)), max(1, int(h * pct))
        state["work_img"] = state["work_img"].resize((new_w, new_h), PilImage.LANCZOS)
        refresh_canvas()
        fill_current_dims()

    pct_frame = tk.Frame(resize_frame, bg="#f0f0f0")
    pct_frame.pack(pady=(0, 6))
    tk.Label(pct_frame, text="Quick scale:", bg="#f0f0f0",
             font=("Arial", 8, "italic")).pack(side="left", padx=4)
    for lbl, pct in [("25%", 0.25), ("50%", 0.5), ("75%", 0.75), ("100%", 1.0)]:
        tk.Button(pct_frame, text=lbl, width=6, bg="#5F5E5A", fg="white",
                  font=("Arial", 8), command=lambda p=pct: apply_percent(p)).pack(side="left", padx=2)

    # ── Toolbar (crop / rotate / reset / resize) ───────────────────────────────
    tools_frame = tk.Frame(win, bg="#f0f0f0")
    tools_frame.pack(fill="x", padx=8, pady=4)
    TBTN = dict(fg="white", font=("Arial", 9), width=15)
    tk.Button(tools_frame, text="✂️  Apply Crop", bg="#B7950B",
              command=apply_crop, **TBTN).pack(side="left", padx=3)
    tk.Button(tools_frame, text="↺ Rotate Left", bg="#5F5E5A",
              command=rotate_left, **TBTN).pack(side="left", padx=3)
    tk.Button(tools_frame, text="↻ Rotate Right", bg="#5F5E5A",
              command=rotate_right, **TBTN).pack(side="left", padx=3)
    tk.Button(tools_frame, text="📐  Apply Resize", bg="#1E8449",
              command=apply_resize, **TBTN).pack(side="left", padx=3)
    tk.Button(tools_frame, text="↺  Reset to Original", bg="#922B21",
              command=reset_image, **TBTN).pack(side="left", padx=3)

    # ── Save controls ─────────────────────────────────────────────────────────
    save_frame = tk.Frame(win, bg="#f0f0f0")
    save_frame.pack(fill="x", padx=8, pady=(8, 10))

    quality_var = tk.IntVar(value=90)
    tk.Label(save_frame, text="JPEG Quality:", bg="#f0f0f0",
             font=("Arial", 9, "bold")).pack(side="left", padx=(4, 2))
    tk.Spinbox(save_frame, from_=40, to=100, textvariable=quality_var, width=5).pack(side="left", padx=(0, 14))

    def _save_to_path(dest_path):
        img_to_save = state["work_img"]
        ext = os.path.splitext(dest_path)[1].lower()
        if ext in (".jpg", ".jpeg"):
            img_to_save.convert("RGB").save(dest_path, "JPEG", quality=quality_var.get(), optimize=True)
        elif ext == ".png":
            img_to_save.save(dest_path, "PNG", optimize=True)
        else:
            img_to_save.convert("RGB").save(dest_path)
        return os.path.getsize(dest_path) / 1024

    def save_overwrite():
        if not messagebox.askyesno("Confirm",
                "This will permanently overwrite the original photo file.\nContinue?"):
            return
        try:
            kb = _save_to_path(file_path)
        except Exception as e:
            messagebox.showerror("Error", f"Save failed:\n{e}")
            return
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("UPDATE artifact_media SET file_size_kb=? WHERE id=?",
                       (round(kb, 1), media_id))
        conn.commit()
        conn.close()
        log_action("MEDIA_EDIT", f"Edited & overwrote photo for {reg_number} (id={media_id})")
        messagebox.showinfo("Saved ✓", f"Photo updated.\nNew size: {kb:.0f} KB")
        if on_save_callback:
            on_save_callback()
        win.destroy()

    def save_as_new():
        media_dir = os.path.join(DATA_FOLDER, "media")
        os.makedirs(media_dir, exist_ok=True)
        base = os.path.splitext(os.path.basename(file_path))[0]
        ts = datetime.now().strftime("%Y%m%d%H%M%S")
        dest = os.path.join(media_dir, f"{base}_edit_{ts}.jpg")
        try:
            kb = _save_to_path(dest)
        except Exception as e:
            messagebox.showerror("Error", f"Save failed:\n{e}")
            return
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""INSERT INTO artifact_media
            (artifact_id, reg_number, media_type, file_path, caption,
             file_size_kb, added_by, added_at)
            VALUES (?,?,?,?,?,?,?,?)""",
            (artifact_id, reg_number, media_type, dest,
             (caption or "") + " (edited copy)",
             round(kb, 1), current_user["username"],
             datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
        log_action("MEDIA_EDIT_COPY", f"New edited copy for {reg_number}")
        messagebox.showinfo("Saved ✓",
            f"Saved as new photo.\nFile: {os.path.basename(dest)}\nSize: {kb:.0f} KB")
        if on_save_callback:
            on_save_callback()
        win.destroy()

    tk.Button(save_frame, text="💾  Overwrite Original", bg="#185FA5", fg="white",
              font=("Arial", 9, "bold"), width=20, command=save_overwrite).pack(side="left", padx=4)
    tk.Button(save_frame, text="📋  Save As New Copy", bg="#27AE60", fg="white",
              font=("Arial", 9, "bold"), width=20, command=save_as_new).pack(side="left", padx=4)
    tk.Button(save_frame, text="✖  Cancel", bg="#5F5E5A", fg="white",
              font=("Arial", 9), width=10, command=win.destroy).pack(side="right", padx=4)

    refresh_canvas()


def open_media_manager(artifact_id, reg_number, parent_win=None):
    """
    Full-featured media manager window for one artifact.
    Tabs: Photos | Sketches/Drawings
    Features: add (with compress), view full-size, edit (crop/resize/rotate),
    delete, caption edit.
    """
    try:
        from PIL import Image as PilImage, ImageTk as PilImageTk
        HAS_PIL = True
    except ImportError:
        HAS_PIL = False

    win = tk.Toplevel(parent_win)
    win.title(f"Media Manager — {reg_number}")
    win.geometry("900x620")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text=f"Photos & Sketches — {reg_number}",
             font=("Arial", 11, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)

    nb = ttk.Notebook(win)
    nb.pack(fill="both", expand=True, padx=8, pady=8)

    def make_media_tab(media_type, label_text):
        """Build one tab (photos or sketches)."""
        tab = tk.Frame(nb, bg="#f0f0f0")
        nb.add(tab, text=f"  {label_text}  ")

        # ── Toolbar ───────────────────────────────────────────────────────────
        toolbar = tk.Frame(tab, bg="#f0f0f0")
        toolbar.pack(fill="x", pady=4, padx=6)

        status_lbl = tk.Label(toolbar, text="", bg="#f0f0f0",
                              font=("Arial", 8, "italic"), fg="#555")
        status_lbl.pack(side="right", padx=8)

        # ── Thumbnail canvas (scrollable) ─────────────────────────────────────
        canvas_frame = tk.Frame(tab, bg="#e8e8e8", relief="sunken", bd=1)
        canvas_frame.pack(fill="both", expand=True, padx=6, pady=4)

        thumb_canvas = tk.Canvas(canvas_frame, bg="#2C3E50",
                                 highlightthickness=0)
        vsb = ttk.Scrollbar(canvas_frame, orient="vertical",
                             command=thumb_canvas.yview)
        hsb = ttk.Scrollbar(canvas_frame, orient="horizontal",
                             command=thumb_canvas.xview)
        thumb_canvas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right",  fill="y")
        hsb.pack(side="bottom", fill="x")
        thumb_canvas.pack(fill="both", expand=True)

        inner = tk.Frame(thumb_canvas, bg="#2C3E50")
        inner_id = thumb_canvas.create_window((0,0), window=inner, anchor="nw")
        inner.bind("<Configure>",
                   lambda e: thumb_canvas.configure(
                       scrollregion=thumb_canvas.bbox("all")))

        thumb_refs = []   # keep PhotoImage refs alive
        selected_id = [None]
        selected_path = [None]

        # ── Caption bar ───────────────────────────────────────────────────────
        cap_frame = tk.Frame(tab, bg="#f0f0f0")
        cap_frame.pack(fill="x", padx=6, pady=(0,4))
        tk.Label(cap_frame, text="Caption:", bg="#f0f0f0",
                 font=("Arial",9,"bold")).pack(side="left")
        cap_var = tk.StringVar()
        cap_entry = tk.Entry(cap_frame, textvariable=cap_var, width=50)
        cap_entry.pack(side="left", padx=6)

        def load_media():
            for w in inner.winfo_children():
                w.destroy()
            thumb_refs.clear()
            selected_id[0] = None
            selected_path[0] = None
            cap_var.set("")

            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""SELECT id, file_path, caption, file_size_kb
                              FROM artifact_media
                              WHERE artifact_id=? AND media_type=?
                              ORDER BY id""",
                           (artifact_id, media_type))
            items = cursor.fetchall()
            conn.close()

            if not items:
                tk.Label(inner, text=f"No {label_text.lower()} yet.\nClick '+ Add' to upload.",
                         bg="#2C3E50", fg="#AEB6BF",
                         font=("Arial",11), justify="center").pack(pady=40)
                status_lbl.config(text=f"0 files")
                return

            THUMB_W, THUMB_H = 160, 130
            cols = max(1, (thumb_canvas.winfo_width() or 800) // (THUMB_W + 12))

            for idx, (mid, fpath, caption, fsize) in enumerate(items):
                cell = tk.Frame(inner, bg="#1C2833", relief="ridge", bd=2,
                                cursor="hand2")
                cell.grid(row=idx // cols, column=idx % cols,
                          padx=6, pady=6, sticky="nw")

                # Thumbnail image
                if HAS_PIL and fpath and os.path.exists(fpath):
                    try:
                        img = PilImage.open(fpath)
                        img.thumbnail((THUMB_W, THUMB_H), PilImage.LANCZOS)
                        tk_img = PilImageTk.PhotoImage(img)
                        thumb_refs.append(tk_img)
                        img_lbl = tk.Label(cell, image=tk_img, bg="#1C2833",
                                           cursor="hand2")
                        img_lbl.pack()
                    except Exception:
                        tk.Label(cell, text="⚠ Cannot\nload image",
                                 bg="#1C2833", fg="#E74C3C",
                                 width=18, height=6).pack()
                else:
                    icon = "🖼" if media_type == "photo" else "✏️"
                    tk.Label(cell, text=f"{icon}\n{os.path.basename(fpath or '?')}",
                             bg="#1C2833", fg="#AEB6BF",
                             width=18, height=6, wraplength=140).pack()

                # Caption label
                cap_text = (caption or "")[:28]
                size_text = f"{fsize:.0f} KB" if fsize else ""
                tk.Label(cell, text=f"{cap_text}\n{size_text}",
                         bg="#1C2833", fg="#AEB6BF",
                         font=("Arial",7), wraplength=155).pack()

                # Click to select
                def on_click(m_id=mid, cap=caption or "", path=fpath):
                    selected_id[0] = m_id
                    selected_path[0] = path
                    cap_var.set(cap)
                    # highlight
                    for c in inner.winfo_children():
                        c.configure(bg="#1C2833")
                        for w in c.winfo_children():
                            w.configure(bg="#1C2833")
                    cell.configure(bg="#2E86C1")
                    for w in cell.winfo_children():
                        try: w.configure(bg="#2E86C1")
                        except: pass

                cell.bind("<Button-1>", lambda e, f=on_click: f())
                for child in cell.winfo_children():
                    child.bind("<Button-1>", lambda e, f=on_click: f())

            status_lbl.config(text=f"{len(items)} file(s)")

        def add_media():
            if media_type == "photo":
                filetypes = [("Image Files", "*.png *.jpg *.jpeg *.bmp *.gif *.tiff *.webp")]
                title = "Select Photo"
            else:
                filetypes = [("Drawing/Sketch Files",
                              "*.png *.jpg *.jpeg *.bmp *.pdf *.svg *.tiff")]
                title = "Select Sketch or Drawing"

            paths = filedialog.askopenfilenames(title=title, filetypes=filetypes)
            if not paths:
                return

            compress = (media_type == "photo")
            added = 0
            report = []

            for src in paths:
                if compress and HAS_PIL:
                    # Ask quality once
                    if added == 0:
                        qual = simpledialog.askinteger(
                            "Compress Quality",
                            "JPEG quality (50=small file, 95=best quality):\n"
                            "Recommended: 80",
                            initialvalue=80, minvalue=30, maxvalue=99)
                        qual = qual or 80
                    dest, orig_kb, comp_kb = compress_and_save_photo(
                        src, quality=qual)
                    report.append(
                        f"{os.path.basename(src)}: "
                        f"{orig_kb:.0f}KB → {comp_kb:.0f}KB "
                        f"({100-int(comp_kb/orig_kb*100) if orig_kb else 0}% saved)")
                else:
                    import shutil
                    media_dir = os.path.join(DATA_FOLDER, "media")
                    os.makedirs(media_dir, exist_ok=True)
                    dest = os.path.join(media_dir, os.path.basename(src))
                    shutil.copy2(src, dest)
                    comp_kb = os.path.getsize(dest) / 1024

                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("""INSERT INTO artifact_media
                    (artifact_id, reg_number, media_type, file_path,
                     file_size_kb, added_by, added_at)
                    VALUES (?,?,?,?,?,?,?)""",
                    (artifact_id, reg_number, media_type, dest,
                     round(comp_kb, 1), current_user["username"],
                     datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                conn.commit()
                conn.close()
                added += 1

            log_action("MEDIA_ADD", f"{added} {media_type}(s) for {reg_number}")
            if report:
                messagebox.showinfo("Added ✓",
                    f"Added {added} file(s).\n\n" + "\n".join(report))
            load_media()

        def view_full():
            if not selected_id[0]:
                messagebox.showwarning("Select", "Click a thumbnail first.")
                return
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT file_path FROM artifact_media WHERE id=?",
                           (selected_id[0],))
            row = cursor.fetchone()
            conn.close()
            if row and os.path.exists(row[0]):
                if sys.platform == "win32":
                    os.startfile(row[0])
                else:
                    import subprocess
                    subprocess.Popen(["xdg-open", row[0]])

        def edit_photo():
            if not selected_id[0]:
                messagebox.showwarning("Select", "Click a thumbnail first.")
                return
            path = selected_path[0]
            if not path:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("SELECT file_path FROM artifact_media WHERE id=?",
                               (selected_id[0],))
                row = cursor.fetchone()
                conn.close()
                path = row[0] if row else None
            if not path or not os.path.exists(path):
                messagebox.showerror("Error", "File not found on disk.")
                return
            open_photo_editor(selected_id[0], path, win, load_media)

        def save_caption():
            if not selected_id[0]:
                messagebox.showwarning("Select", "Click a thumbnail first.")
                return
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("UPDATE artifact_media SET caption=? WHERE id=?",
                           (cap_var.get().strip(), selected_id[0]))
            conn.commit()
            conn.close()
            load_media()

        def delete_media():
            if not selected_id[0]:
                messagebox.showwarning("Select", "Click a thumbnail first.")
                return
            if messagebox.askyesno("Confirm", "Delete this file record?\n(File on disk kept)"):
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("DELETE FROM artifact_media WHERE id=?",
                               (selected_id[0],))
                conn.commit()
                conn.close()
                log_action("MEDIA_DELETE", f"id={selected_id[0]}")
                load_media()

        # ── Toolbar buttons ───────────────────────────────────────────────────
        BTN = dict(fg="white", font=("Arial",9), width=14)
        tk.Button(toolbar, text="➕  Add Files", bg="#1E8449",
                  command=add_media, **BTN).pack(side="left", padx=3)
        tk.Button(toolbar, text="🔍  View Full Size", bg="#2E86C1",
                  command=view_full, **BTN).pack(side="left", padx=3)
        tk.Button(toolbar, text="✏️  Edit Photo", bg="#D35400",
                  command=edit_photo, **BTN).pack(side="left", padx=3)
        tk.Button(toolbar, text="💬  Save Caption", bg="#B7950B",
                  command=save_caption, **BTN).pack(side="left", padx=3)
        tk.Button(toolbar, text="🗑️  Delete", bg="#922B21",
                  command=delete_media, **BTN).pack(side="left", padx=3)
        tk.Button(toolbar, text="🔄  Refresh", bg="#5F5E5A",
                  command=load_media, **BTN).pack(side="left", padx=3)

        # Load on tab show
        nb.bind("<<NotebookTabChanged>>", lambda e: load_media())
        tab.after(200, load_media)
        return tab

    make_media_tab("photo",   "📷  Photos")
    make_media_tab("sketch",  "✏️  Sketches & Drawings")

    # Info bar
    info = tk.Label(win,
        text="ℹ️  Photos are auto-compressed on import to save disk space.  "
             "Use 'Edit Photo' to crop, resize or rotate.  "
             "Media stored in: " + os.path.join(DATA_FOLDER, "media"),
        bg="#EBF5FB", fg="#1A5276", font=("Arial",8),
        wraplength=880, justify="left")
    info.pack(fill="x", padx=8, pady=(0,6))


def open_bulk_photo_import(parent_win=None):
    """
    Bulk import artifact photos: select many files at once, auto-match each
    to an artifact by Reg Number or Year Code found in the filename.
    """
    win = tk.Toplevel(parent_win)
    win.title("Bulk Photo Import — Auto-Match by Reg Number")
    win.geometry("980x620")
    win.configure(bg="#f0f0f0")
    win.grab_set()

    tk.Label(win, text="📥  Bulk Photo Import — Match Photos to Artifacts by Reg Number",
             font=("Arial",11,"bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)
    tk.Label(win,
             text="Name your photo files with the artifact's Reg Number or Year Code "
                  "(e.g. INOB6037.jpg, 2026-249.jpg). The system will auto-match each "
                  "photo to the correct artifact.",
             bg="#EBF5FB", fg="#1A5276", font=("Arial",8,"italic"),
             wraplength=940, justify="left").pack(fill="x", padx=8, pady=4)

    toolbar = tk.Frame(win, bg="#f0f0f0")
    toolbar.pack(fill="x", padx=8, pady=4)

    status_lbl = tk.Label(toolbar, text="No files selected.", bg="#f0f0f0",
                          font=("Arial",9,"italic"), fg="#555")
    status_lbl.pack(side="right", padx=8)

    table_frame = tk.Frame(win)
    table_frame.pack(fill="both", expand=True, padx=8, pady=4)
    table_frame.grid_rowconfigure(0, weight=1)
    table_frame.grid_columnconfigure(0, weight=1)

    cols = ("File", "Matched Reg No", "Artifact Name", "Status")
    vsb = ttk.Scrollbar(table_frame, orient="vertical")
    tree = ttk.Treeview(table_frame, columns=cols, show="headings",
                        yscrollcommand=vsb.set, selectmode="extended", height=16)
    vsb.configure(command=tree.yview)
    col_w = {"File":260, "Matched Reg No":140, "Artifact Name":260, "Status":160}
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width=col_w.get(c,120), stretch=(c in ("File","Artifact Name")))
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")

    tree.tag_configure("matched",   background="#D5F5E3")
    tree.tag_configure("weak",      background="#FEF9E7")
    tree.tag_configure("unmatched", background="#FADBD8")

    file_data = {}

    def normalize(s):
        return re.sub(r'[^A-Za-z0-9]', '', str(s)).upper()

    def load_artifact_lookup():
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT id, reg_number, name_en, year_code FROM artifacts")
        rows = cursor.fetchall()
        conn.close()
        return rows

    artifact_lookup = load_artifact_lookup()

    def auto_match(filename):
        base = os.path.splitext(os.path.basename(filename))[0]
        tokens = [t for t in re.split(r'[^A-Za-z0-9]+', base) if t]
        tokens_upper = [t.upper() for t in tokens]
        clean_name = normalize(base)

        # Try to extract a YEAR + SEQUENCE pattern from the filename
        # e.g. "2026_12" -> year=2026, seq=12  |  "2026-249" -> year=2026, seq=249
        year_seq_match = re.search(r'(20\d{2})[^0-9]{0,2}(\d{1,4})(?!\d)', base)
        file_year = file_seq = None
        if year_seq_match:
            file_year = year_seq_match.group(1)
            file_seq  = year_seq_match.group(2).lstrip('0') or '0'

        strong_matches = []
        weak_matches = []
        for art_id, reg_no, name_en, year_code in artifact_lookup:
            reg_upper = str(reg_no).upper()

            # 1) Exact Reg Number token match (strongest)
            if reg_upper in tokens_upper:
                strong_matches.append((art_id, reg_no, name_en))
                continue

            # 2) Exact Year + Sequence number match (precise, avoids substring bugs)
            if year_code and '/' in str(year_code) and file_year and file_seq:
                yc_year, yc_seq = str(year_code).split('/', 1)
                yc_seq_norm = yc_seq.lstrip('0') or '0'
                if yc_year == file_year and yc_seq_norm == file_seq:
                    strong_matches.append((art_id, reg_no, name_en))
                    continue

            # 3) Substring fallback on Reg Number only (weak, safe — reg numbers are unique alnum codes)
            if normalize(reg_no) and normalize(reg_no) in clean_name:
                weak_matches.append((art_id, reg_no, name_en))

        strong_matches = list({m[0]: m for m in strong_matches}.values())
        weak_matches   = list({m[0]: m for m in weak_matches}.values())

        if len(strong_matches) == 1:
            return strong_matches[0], "matched"
        if len(strong_matches) > 1:
            return None, "ambiguous"
        if len(weak_matches) == 1:
            return weak_matches[0], "weak"
        if len(weak_matches) > 1:
            return None, "ambiguous"
        return None, "unmatched"
    
    def get_existing_photo_count(artifact_id):
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT COUNT(*) FROM artifact_media
                          WHERE artifact_id=? AND media_type='photo'""", (artifact_id,))
        count = cursor.fetchone()[0]
        conn.close()
        return count

    def refresh_table():
        for r in tree.get_children():
            tree.delete(r)
        matched_n = weak_n = unmatched_n = 0
        for fp, data in file_data.items():
            fname = os.path.basename(fp)
            status = data["status"]
            reg_no = data.get("reg_number") or "—"
            name_en = data.get("name_en") or "—"
            if status == "matched":
                tag = "matched"; status_txt = "✓ Matched"; matched_n += 1
            elif status == "weak":
                tag = "weak"; status_txt = "⚠ Weak match — verify"; weak_n += 1
            elif status == "ambiguous":
                tag = "unmatched"; status_txt = "⚠ Ambiguous — pick manually"; unmatched_n += 1
            else:
                tag = "unmatched"; status_txt = "✗ Not matched"; unmatched_n += 1
            tree.insert("", "end", iid=fp, values=(fname, reg_no, name_en, status_txt), tags=(tag,))
        status_lbl.config(
            text=f"{len(file_data)} files  |  Matched {matched_n}  |  "
                 f"Weak {weak_n}  |  Unmatched {unmatched_n}")

    def select_files():
        paths = filedialog.askopenfilenames(
            title="Select Artifact Photos",
            filetypes=[("Image Files","*.png *.jpg *.jpeg *.bmp *.gif *.tiff *.webp")])
        if not paths:
            return
        for fp in paths:
            if fp in file_data:
                continue
            match, status = auto_match(fp)
            if match:
                art_id, reg_no, name_en = match
                file_data[fp] = {"artifact_id": art_id, "reg_number": reg_no,
                                 "name_en": name_en, "status": status}
            else:
                file_data[fp] = {"artifact_id": None, "reg_number": None,
                                 "name_en": None, "status": status}
        refresh_table()

    def select_folder():
        folder = filedialog.askdirectory(title="Select Folder Containing Photos")
        if not folder:
            return
        exts = (".png",".jpg",".jpeg",".bmp",".gif",".tiff",".webp")
        added = 0
        for fname in os.listdir(folder):
            if fname.lower().endswith(exts):
                fp = os.path.join(folder, fname)
                if fp in file_data:
                    continue
                match, status = auto_match(fp)
                if match:
                    art_id, reg_no, name_en = match
                    file_data[fp] = {"artifact_id": art_id, "reg_number": reg_no,
                                     "name_en": name_en, "status": status}
                else:
                    file_data[fp] = {"artifact_id": None, "reg_number": None,
                                     "name_en": None, "status": status}
                added += 1
        refresh_table()
        if added == 0:
            messagebox.showinfo("No Files", "No image files found in that folder.")

    def manual_assign():
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Select", "Select one or more files first.")
            return
        reg_query = simpledialog.askstring(
            "Assign Reg Number",
            "Enter the exact Reg Number to assign to the selected file(s):")
        if not reg_query:
            return
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT id, reg_number, name_en FROM artifacts WHERE reg_number=?",
                       (reg_query.strip(),))
        row = cursor.fetchone()
        conn.close()
        if not row:
            messagebox.showerror("Not Found", f"No artifact found with Reg Number '{reg_query}'.")
            return
        art_id, reg_no, name_en = row
        for fp in sel:
            file_data[fp] = {"artifact_id": art_id, "reg_number": reg_no,
                             "name_en": name_en, "status": "matched"}
        refresh_table()

    def remove_selected():
        sel = tree.selection()
        for fp in sel:
            file_data.pop(fp, None)
        refresh_table()

    def clear_all():
        file_data.clear()
        refresh_table()

    tk.Button(toolbar, text="➕  Select Photos", bg="#1E8449", fg="white",
              font=("Arial",9,"bold"), command=select_files).pack(side="left", padx=3)
    tk.Button(toolbar, text="📁  Select Folder", bg="#117A65", fg="white",
              font=("Arial",9,"bold"), command=select_folder).pack(side="left", padx=3)
    tk.Button(toolbar, text="✏  Manually Assign Reg No", bg="#B7950B", fg="white",
              font=("Arial",9), command=manual_assign).pack(side="left", padx=3)
    tk.Button(toolbar, text="🗑  Remove Selected", bg="#922B21", fg="white",
              font=("Arial",9), command=remove_selected).pack(side="left", padx=3)
    tk.Button(toolbar, text="✖  Clear All", bg="#5F5E5A", fg="white",
              font=("Arial",9), command=clear_all).pack(side="left", padx=3)

    tree.bind("<Double-1>", lambda e: manual_assign())

    bottom = tk.Frame(win, bg="#f0f0f0")
    bottom.pack(fill="x", padx=8, pady=8)

    def do_import():
        matched_items = [(fp, d) for fp, d in file_data.items() if d["status"] in ("matched","weak")]
        if not matched_items:
            messagebox.showwarning("Nothing to Import", "No matched files to import.")
            return

        # Check which artifacts already have photos
        dup_warnings = []
        for fp, d in matched_items:
            existing = get_existing_photo_count(d["artifact_id"])
            if existing > 0:
                dup_warnings.append(f"  {d['reg_number']} — already has {existing} photo(s)")

        confirm_msg = f"Import {len(matched_items)} photo(s) into their matched artifacts?"
        if dup_warnings:
            shown = dup_warnings[:10]
            confirm_msg += (
                f"\n\n⚠ {len(dup_warnings)} artifact(s) already have photo(s):\n"
                + "\n".join(shown)
                + ("\n  ..." if len(dup_warnings) > 10 else "")
                + "\n\nThese will be added as ADDITIONAL photos (not replacements). Continue?"
            )
        if not messagebox.askyesno("Confirm Import", confirm_msg):
            return

        qual = simpledialog.askinteger(
            "Compress Quality",
            "JPEG quality (50=small file, 95=best quality):\nRecommended: 80",
            initialvalue=80, minvalue=30, maxvalue=99)
        qual = qual or 80

        imported = 0
        skipped_dup = 0
        failed = []
        for fp, d in matched_items:
            try:
                # Skip if a photo with the exact same filename is already linked to this artifact
                conn = get_connection()
                cursor = conn.cursor()
                base_name = os.path.basename(fp)
                cursor.execute("""SELECT file_path FROM artifact_media
                                  WHERE artifact_id=? AND media_type='photo'""",
                               (d["artifact_id"],))
                existing_paths = [os.path.basename(r[0]) for r in cursor.fetchall() if r[0]]
                conn.close()

                # crude duplicate-name check (ignoring the auto-added _NNkb suffix)
                base_stub = os.path.splitext(base_name)[0]
                is_dup = any(base_stub in ep for ep in existing_paths)
                if is_dup:
                    skipped_dup += 1
                    continue

                dest, orig_kb, comp_kb = compress_and_save_photo(fp, quality=qual)
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("""INSERT INTO artifact_media
                    (artifact_id, reg_number, media_type, file_path,
                     file_size_kb, added_by, added_at)
                    VALUES (?,?,?,?,?,?,?)""",
                    (d["artifact_id"], d["reg_number"], "photo", dest,
                     round(comp_kb,1), current_user["username"],
                     datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                conn.commit()
                conn.close()
                imported += 1
            except Exception as ex:
                failed.append((os.path.basename(fp), str(ex)))

        log_action("BULK_PHOTO_IMPORT",
                   f"{imported} photos imported, {skipped_dup} skipped as duplicates")
        msg = f"Imported {imported} photo(s) successfully."
        if skipped_dup:
            msg += f"\n{skipped_dup} skipped — a photo with the same filename already existed for that artifact."
        if failed:
            msg += f"\n\n{len(failed)} failed:\n" + "\n".join(f"  {n}: {e}" for n,e in failed[:5])
        messagebox.showinfo("Import Complete", msg)

        for fp, d in matched_items:
            file_data.pop(fp, None)
        refresh_table()

    tk.Button(bottom, text="📥  Import All Matched Photos", bg="#1A5276", fg="white",
              font=("Arial",10,"bold"), width=28, command=do_import).pack(side="left", padx=4)
    tk.Button(bottom, text="✖  Close", bg="#5F5E5A", fg="white",
              font=("Arial",9), width=12, command=win.destroy).pack(side="right", padx=4)

    legend = tk.Frame(win, bg="#f0f0f0")
    legend.pack(pady=(0,6))
    for color, text in [("#D5F5E3","Strong match — Reg No or Year Code found in filename"),
                         ("#FEF9E7","Weak match — please verify"),
                         ("#FADBD8","Unmatched/Ambiguous — double-click to assign manually")]:
        tk.Label(legend, text=text, bg=color, font=("Arial",8),
                 relief="solid", bd=1, padx=6).pack(side="left", padx=4)
def make_combo_with_add(parent, var, table, width=38, bg="#f0f0f0"):
    """
    Returns a frame containing: Combobox + '+ Add' button.
    Combobox values come from the given lookup table.
    Clicking '+ Add' inserts a new item and refreshes the combo.
    """
    frame = tk.Frame(parent, bg=bg)
    cb = ttk.Combobox(frame, textvariable=var, width=width, values=_load_dd(table))
    cb.pack(side="left", fill="x", expand=True)

    def add_new():
        new_val = simpledialog.askstring("Add New", f"Enter new value:")
        if new_val and new_val.strip():
            _add_dd(table, new_val.strip())
            cb["values"] = _load_dd(table)
            var.set(new_val.strip())

    tk.Button(frame, text="+ Add", command=add_new,
              bg="#3B6D11", fg="white", width=7, font=("Arial",8)).pack(side="left", padx=4)
    return frame


def log_action(action, details=""):
    try:
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("INSERT INTO audit_log (username, action, details, timestamp) VALUES (?,?,?,?)",
            (current_user["username"], action, details, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
    except:
        pass


def load_materials():
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM materials ORDER BY name")
    mats = [row[0] for row in cursor.fetchall()]
    conn.close()
    return mats


def add_material(name):
    if not name:
        return
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("INSERT OR IGNORE INTO materials (name) VALUES (?)", (name.strip(),))
    conn.commit()
    conn.close()

def format_weight_value(val):
    """Format weight: single-digit numbers get a leading zero, default unit 'g' if missing."""
    val = (val or "").strip()
    if not val:
        return val
    m = re.match(r'^(\d+(?:\.\d+)?)\s*([a-zA-Z]*)$', val)
    if not m:
        return val  # non-standard format (e.g. "approx 5g each") — leave untouched
    num_str, unit = m.groups()
    unit = unit.strip() or "g"
    # pad only whole-number single digits (e.g. "8" -> "08", but "8.5" stays as-is)
    if '.' not in num_str and len(num_str) == 1:
        num_str = num_str.zfill(2)
    return f"{num_str}{unit}"

def format_number_padding(val):
    """Pad single-digit whole numbers with a leading zero (e.g. '1' -> '01'). No unit added."""
    val = (val or "").strip()
    if not val:
        return val
    if re.match(r'^\d$', val):  # exactly one digit, no decimal, no letters
        return val.zfill(2)
    return val

def pick_date(target_var):
    if Calendar is None:
        date_str = simpledialog.askstring("Select Date", "Enter date (YYYY-MM-DD):")
        if date_str:
            target_var.set(date_str)
        return
    cal_win = tk.Toplevel()
    cal_win.title("Select Date")
    cal_win.grab_set()
    calendar = Calendar(cal_win, selectmode="day", date_pattern="yyyy-mm-dd")
    calendar.pack(padx=10, pady=10)
    def choose_date():
        target_var.set(calendar.get_date())
        cal_win.destroy()
    tk.Button(cal_win, text="OK", command=choose_date, bg="#3B6D11", fg="white").pack(pady=5)


def check_session_timeout():
    if current_user["login_time"]:
        if time.time() - current_user["login_time"] > SESSION_TIMEOUT:
            return True
    return False


def verify_user_password(username, password):
    """Re-checks a password against the stored bcrypt hash for the given username."""
    if not username or not password:
        return False
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT password FROM users WHERE username=?", (username,))
    row = cursor.fetchone()
    conn.close()
    if not row:
        return False
    try:
        return bcrypt.checkpw(password.encode(), row[0].encode())
    except Exception:
        return False


def confirm_with_password(parent_win, title, warning_text):
    """
    Shows a modal password-confirmation dialog for irreversible/sensitive actions.
    Re-verifies the CURRENTLY LOGGED-IN user's own password.
    Returns True only if the password is correct and the user clicks Confirm.
    """
    result = {"ok": False}

    dlg = tk.Toplevel(parent_win)
    dlg.title(title)
    dlg.geometry("440x320")
    dlg.configure(bg="#f0f0f0")
    dlg.grab_set()
    dlg.resizable(False, False)

    tk.Label(dlg, text="⚠️  " + title, font=("Arial", 11, "bold"),
             bg="#A32D2D", fg="white").pack(fill="x", pady=0)

    tk.Label(dlg, text=warning_text, bg="#f0f0f0", fg="#7B241C",
             font=("Arial", 9), wraplength=400, justify="left").pack(padx=15, pady=(12, 8), anchor="w")

    tk.Label(dlg, text=f"Confirm by entering the password for: {current_user['username']}",
             bg="#f0f0f0", font=("Arial", 9, "bold")).pack(padx=15, pady=(4, 2), anchor="w")

    pw_var = tk.StringVar()
    pw_entry = tk.Entry(dlg, textvariable=pw_var, show="*", width=30, font=("Arial", 11))
    pw_entry.pack(padx=15, pady=4, anchor="w")
    add_context_menu(pw_entry)
    pw_entry.focus_set()

    status_lbl = tk.Label(dlg, text="", bg="#f0f0f0", fg="#A32D2D", font=("Arial", 9))
    status_lbl.pack(padx=15, pady=(2, 6), anchor="w")

    def do_confirm():
        if verify_user_password(current_user["username"], pw_var.get()):
            result["ok"] = True
            dlg.destroy()
        else:
            status_lbl.config(text="Incorrect password. Please try again.")
            pw_var.set("")
            pw_entry.focus_set()

    def do_cancel():
        result["ok"] = False
        dlg.destroy()

    btn_f = tk.Frame(dlg, bg="#f0f0f0")
    btn_f.pack(pady=14)
    tk.Button(btn_f, text="✔  Confirm", bg="#A32D2D", fg="white", width=14,
              font=("Arial", 9, "bold"), command=do_confirm).pack(side="left", padx=6)
    tk.Button(btn_f, text="✖  Cancel", bg="#5F5E5A", fg="white", width=14,
              font=("Arial", 9), command=do_cancel).pack(side="left", padx=6)

    pw_entry.bind("<Return>", lambda e: do_confirm())
    dlg.wait_window()
    return result["ok"]


def get_artifact_by_id(artifact_id):
    conn = get_connection()
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM artifacts WHERE id = ?", (artifact_id,))
    row = cursor.fetchone()
    conn.close()
    return row


def get_artifact_by_reg(reg_number):
    conn = get_connection()
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM artifacts WHERE reg_number = ?", (reg_number,))
    row = cursor.fetchone()
    conn.close()
    return row


def show_login():
    login_win = tk.Tk()
    login_win.title("Archaeological Artifacts Management System")
    login_win.geometry("420x320")
    login_win.configure(bg="#f0f0f0")
    login_win.resizable(False, False)

    tk.Label(login_win, text="Archaeological Artifacts",
             font=("Arial", 14, "bold"), bg="#185FA5", fg="white").pack(fill="x", pady=8)
    tk.Label(login_win, text="Management System",
             font=("Arial", 11), bg="#185FA5", fg="white").pack(fill="x", pady=2)

    frame = tk.Frame(login_win, bg="#f0f0f0")
    frame.pack(padx=40, pady=20)

    tk.Label(frame, text="Username:", bg="#f0f0f0").grid(row=0, column=0, sticky="w", pady=8)
    username_var = tk.StringVar()
    u_entry = tk.Entry(frame, textvariable=username_var, width=25)
    u_entry.grid(row=0, column=1, padx=10)
    add_context_menu(u_entry)

    tk.Label(frame, text="Password:", bg="#f0f0f0").grid(row=1, column=0, sticky="w", pady=8)
    password_var = tk.StringVar()
    p_entry = tk.Entry(frame, textvariable=password_var, show="*", width=25)
    p_entry.grid(row=1, column=1, padx=10)
    add_context_menu(p_entry)

    status_label = tk.Label(frame, text="", bg="#f0f0f0", fg="#A32D2D", font=("Arial", 9))
    status_label.grid(row=2, column=0, columnspan=2, pady=5)

    def do_login():
        username = username_var.get().strip()
        password = password_var.get().strip()
        if username in login_attempts:
            attempts, lockout_time = login_attempts[username]
            if attempts >= 5:
                remaining = int(300 - (time.time() - lockout_time))
                if remaining > 0:
                    status_label.config(text=f"Account locked! Try again in {remaining} seconds.")
                    return
                else:
                    login_attempts[username] = (0, 0)
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT username, password, role FROM users WHERE username=?", (username,))
        user = cursor.fetchone()
        conn.close()
        if user and bcrypt.checkpw(password.encode(), user[1].encode()):
            login_attempts[username] = (0, 0)
            current_user["username"] = user[0]
            current_user["role"] = user[2]
            current_user["login_time"] = time.time()
            log_action("LOGIN", "Login successful")
            login_win.destroy()
            show_main()
        else:
            attempts = login_attempts.get(username, (0, 0))[0] + 1
            login_attempts[username] = (attempts, time.time())
            remaining = 5 - attempts
            if remaining > 0:
                status_label.config(text=f"Invalid credentials! {remaining} attempts remaining.")
            else:
                status_label.config(text="Account locked for 5 minutes!")

    tk.Button(frame, text="Login", command=do_login,
              bg="#185FA5", fg="white", width=20).grid(row=3, column=0, columnspan=2, pady=10)
    login_win.bind("<Return>", lambda e: do_login())
    login_win.mainloop()


def get_stats():
    try:
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM artifacts")
        total = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM artifacts WHERE date_added=?", (str(date.today()),))
        today_count = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM artifacts WHERE date_added >= date('now','-7 days')")
        week_count = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM artifacts WHERE date_added >= date('now','-30 days')")
        month_count = cursor.fetchone()[0]
        cursor.execute("SELECT material, COUNT(*) FROM artifacts GROUP BY material ORDER BY COUNT(*) DESC LIMIT 8")
        materials_data = cursor.fetchall()
        cursor.execute("SELECT excavation_site, COUNT(*) FROM artifacts GROUP BY excavation_site ORDER BY COUNT(*) DESC LIMIT 8")
        sites_data = cursor.fetchall()
        cursor.execute("SELECT coin_type, COUNT(*) FROM artifacts WHERE coin_type IS NOT NULL AND coin_type!='' GROUP BY coin_type ORDER BY COUNT(*) DESC LIMIT 8")
        types_data = cursor.fetchall()
        cursor.execute("SELECT condition, COUNT(*) FROM artifacts WHERE condition IS NOT NULL AND condition!='' GROUP BY condition ORDER BY COUNT(*) DESC")
        condition_data = cursor.fetchall()
        cursor.execute("SELECT reg_number, name_en, excavation_site, date_added FROM artifacts ORDER BY id DESC LIMIT 8")
        recent_data = cursor.fetchall()
        cursor.execute("SELECT project, COUNT(*) FROM artifacts GROUP BY project ORDER BY COUNT(*) DESC LIMIT 10")
        project_summary = cursor.fetchall()
        cursor.execute("SELECT COUNT(*) FROM transfers WHERE status='Sent'")
        transfers_out = cursor.fetchone()[0]
        cursor.execute("""SELECT year, COUNT(*) FROM artifacts
                          WHERE year IS NOT NULL AND year!=''
                          GROUP BY year ORDER BY CAST(year AS INTEGER) ASC""")
        yearly_data = cursor.fetchall()
        conn.close()
        return (total, today_count, week_count, month_count,
                materials_data, sites_data, types_data, condition_data,
                recent_data, project_summary, transfers_out, yearly_data)
    except Exception as e:
        print(f"Stats Error: {e}")
        return 0, 0, 0, 0, [], [], [], [], [], [], 0, []


def show_dashboard(notebook):
    try:
        import matplotlib
        matplotlib.use('TkAgg')
        import matplotlib.pyplot as plt
        import matplotlib.patches as mpatches
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        from matplotlib.gridspec import GridSpec
        import numpy as np
        from collections import Counter
    except ImportError:
        pass

    try:
        for tab in notebook.tabs():
            if "Dashboard" in notebook.tab(tab, "text"):
                notebook.forget(tab)

        tab0 = tk.Frame(notebook, bg="#1C2833")
        notebook.insert(0, tab0, text=" Dashboard ")

        # ── Scrollable wrapper ────────────────────────────────────────────────
        _dash_canvas = tk.Canvas(tab0, bg="#1C2833", highlightthickness=0)
        _dash_vsb    = ttk.Scrollbar(tab0, orient="vertical",
                                     command=_dash_canvas.yview)
        _dash_canvas.configure(yscrollcommand=_dash_vsb.set)
        _dash_vsb.pack(side="right", fill="y")
        _dash_canvas.pack(side="left", fill="both", expand=True)

        # inner frame — all dashboard widgets go inside here
        _dash_inner = tk.Frame(_dash_canvas, bg="#1C2833")
        _dash_win_id = _dash_canvas.create_window(
            (0, 0), window=_dash_inner, anchor="nw")

        def _dash_configure(event):
            _dash_canvas.configure(
                scrollregion=_dash_canvas.bbox("all"))
            # make inner frame fill full width of canvas
            _dash_canvas.itemconfig(_dash_win_id,
                                    width=_dash_canvas.winfo_width())
        _dash_inner.bind("<Configure>", _dash_configure)
        _dash_canvas.bind("<Configure>",
            lambda e: _dash_canvas.itemconfig(_dash_win_id,
                                              width=e.width))

        def _on_dash_mw(event):
            _dash_canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        _dash_canvas.bind_all("<MouseWheel>", _on_dash_mw)

        # alias so all existing code that packs into tab0 now packs into inner frame
        tab0 = _dash_inner

        (total, today_count, week_count, month_count,
         materials_data, sites_data, types_data, condition_data,
         recent_data, project_summary, transfers_out, yearly_data) = get_stats()

        # ── PALETTE ───────────────────────────────────────────────────────────
        PALETTE  = ['#2E86C1','#1E8449','#B7950B','#922B21','#6C3483',
                    '#117A65','#784212','#1F618D','#4D5656','#2471A3']
        BG_DARK  = "#1C2833"
        BG_MID   = "#212F3D"
        BG_CARD  = "#1A2535"
        TXT_WH   = "#ECF0F1"
        TXT_GR   = "#AEB6BF"

        # ── KPI CARDS ROW ─────────────────────────────────────────────────────
        kpi_frame = tk.Frame(tab0, bg=BG_DARK)
        kpi_frame.pack(fill="x", padx=12, pady=(10,4))

        kpi_data = [
            ("🏺", str(total),        "Total Artifacts",   "#2E86C1"),
            ("📅", str(today_count),  "Added Today",       "#1E8449"),
            ("📆", str(week_count),   "This Week",         "#B7950B"),
            ("🗓", str(month_count),  "This Month",        "#6C3483"),
            ("📤", str(transfers_out),"Transfers Out",     "#922B21"),
        ]
        for i, (icon, val, lbl, col) in enumerate(kpi_data):
            kpi_frame.columnconfigure(i, weight=1)
            card = tk.Frame(kpi_frame, bg=col, relief="flat", bd=0)
            card.grid(row=0, column=i, padx=6, pady=4, sticky="nsew")
            tk.Label(card, text=icon, font=("Segoe UI Emoji",18),
                     bg=col, fg=TXT_WH).pack(pady=(10,0))
            tk.Label(card, text=val,  font=("Arial",22,"bold"),
                     bg=col, fg="white").pack()
            tk.Label(card, text=lbl,  font=("Arial",8),
                     bg=col, fg="#D6EAF8").pack(pady=(0,10))

        # ── Dashboard Quick Actions ─────────────────────────────────────────
        action_bar = tk.Frame(tab0, bg=BG_DARK)
        action_bar.pack(fill="x", padx=12, pady=(6,10))

        tk.Label(action_bar, text="Global Search:", bg=BG_DARK, fg=TXT_WH,
                 font=("Arial", 10, "bold")).pack(side="left", padx=(0,6))
        search_var = tk.StringVar()
        search_entry = tk.Entry(action_bar, textvariable=search_var, width=30)
        search_entry.pack(side="left", padx=(0,6))
        add_context_menu(search_entry)

        def do_dashboard_search():
            keyword = search_var.get().strip()
            if not keyword:
                messagebox.showinfo("Search", "Enter a Reg number, name or site to search.")
                return
            conn = get_connection()
            cursor = conn.cursor()
            keyword_lower = keyword.lower()
            year_exact = keyword_lower if '/' in keyword_lower else None
            like_term = f"%{keyword_lower}%"
            query = """
                SELECT reg_number, name_en, excavation_site, project, year_code, grid_ref
                FROM artifacts
                WHERE lower(reg_number) LIKE ?
                   OR lower(name_en) LIKE ?
                   OR lower(excavation_site) LIKE ?
                   OR lower(material) LIKE ?
            """
            params = [like_term, like_term, like_term, like_term]
            if year_exact:
                query += "\n                   OR lower(year_code) = ?"
                params.append(year_exact)
            else:
                query += "\n                   OR lower(year_code) LIKE ?"
                params.append(like_term)
            query += "\n                ORDER BY year_code, reg_number"
            cursor.execute(query, params)
            hits = cursor.fetchall()
            conn.close()
            if not hits:
                messagebox.showinfo("Search", "No matching artifacts found.")
                return
            result_win = tk.Toplevel(tab0)
            result_win.title(f"Search Results: {keyword}")
            result_win.geometry("940x420")
            result_win.configure(bg="#f0f0f0")
            result_win.grab_set()
            tk.Label(result_win, text=f"Search results for: {keyword}",
                     font=("Arial", 11, "bold"), bg="#1A5276", fg="white").pack(fill="x")
            cols = ("Reg No","Artifact","Site","Project","Year Code","Grid")
            tree = ttk.Treeview(result_win, columns=cols, show="headings", height=15)
            for col in cols:
                tree.heading(col, text=col)
                tree.column(col, width=140 if col != "Artifact" else 220)
            for row in hits:
                tree.insert("", "end", values=row)
            tree.pack(fill="both", expand=True, padx=8, pady=8)
            vsb = ttk.Scrollbar(result_win, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=vsb.set)
            vsb.pack(side="right", fill="y")

        tk.Button(action_bar, text="Search", bg="#2E86C1", fg="white",
                  width=10, command=do_dashboard_search).pack(side="left", padx=4)
        tk.Button(action_bar, text="Export Excel", bg="#1E8449", fg="white",
                  width=12, command=lambda: export_excel()).pack(side="left", padx=4)
        tk.Button(action_bar, text="Export PDF", bg="#B7950B", fg="white",
                  width=12, command=lambda: generate_pdf()).pack(side="left", padx=4)

        # ── CHARTS ROW 1: Material | Type | Site  (enlarged) ────────────────
        chart_frame = tk.Frame(tab0, bg=BG_DARK)
        chart_frame.pack(fill="both", expand=True, padx=12, pady=4)

        def _responsive_fig(fig, master, min_width=4.5, min_height=3.5):
            canv = FigureCanvasTkAgg(fig, master=master)
            widget = canv.get_tk_widget()
            widget.pack(fill="both", expand=True, padx=4, pady=2)

            def _resize(event):
                width = max(min_width, event.width / fig.dpi)
                height = max(min_height, event.height / fig.dpi)
                fig.set_size_inches(width, height, forward=True)
                canv.draw_idle()

            master.bind("<Configure>", _resize)
            canv.draw()
            return canv

        chart_top = tk.Frame(chart_frame, bg=BG_DARK)
        chart_top.pack(fill="both", expand=True)
        chart_bottom = tk.Frame(chart_frame, bg=BG_DARK)
        chart_bottom.pack(fill="both", expand=True, pady=(8,0))
        site_material_frame = tk.Frame(chart_frame, bg=BG_DARK)
        site_material_frame.pack(fill="both", expand=True, pady=(8,0))

        plt.rcParams.update({
            'axes.facecolor':  BG_MID,
            'figure.facecolor': BG_CARD,
            'axes.labelcolor': TXT_GR,
            'xtick.color':     TXT_GR,
            'ytick.color':     TXT_GR,
            'text.color':      TXT_WH,
            'axes.spines.top':   False,
            'axes.spines.right': False,
            'axes.spines.left':  True,
            'axes.spines.bottom':True,
            'axes.edgecolor':  '#4D5656',
            'grid.color':      '#2C3E50',
            'grid.linestyle':  '--',
            'grid.alpha':      0.5,
        })

        # ── Chart 1: Material — 3D-style bar ─────────────────────────────────
        if materials_data:
            fig1, ax1 = plt.subplots(figsize=(6.0, 3.8), dpi=100)
            names  = [m[0][:14] if m[0] else "Other" for m in materials_data]
            counts = [m[1] for m in materials_data]
            x = range(len(names))
            for xi, (n, c, col) in enumerate(zip(x, counts, PALETTE[:len(names)])):
                ax1.bar(xi + 0.06, c, color='#0a0a0a', alpha=0.35, width=0.55, zorder=1)
                ax1.bar(xi,        c, color=col,      alpha=0.92, width=0.55, zorder=2,
                        edgecolor='white', linewidth=0.5)
                ax1.text(xi, c + max(counts)*0.02, str(c),
                         ha='center', va='bottom', fontsize=9,
                         color='white', fontweight='bold', zorder=3)
            ax1.set_xticks(list(x))
            ax1.set_xticklabels(names, rotation=28, ha='right', fontsize=9)
            ax1.set_title("Artifacts by Material", fontsize=11, fontweight='bold',
                          color=TXT_WH, pad=10)
            ax1.yaxis.grid(True)
            ax1.set_axisbelow(True)
            fig1.tight_layout()
            c1 = FigureCanvasTkAgg(fig1, master=chart_top)
            c1.get_tk_widget().pack(side="left", fill="both", expand=True, padx=4)
            plt.close(fig1)

        # ── Chart 2: Artifact Type — Donut chart ─────────────────────────────
        if types_data:
            fig2, ax2 = plt.subplots(figsize=(5.8, 4.0), dpi=100)
            t_names = [t[0][:16] if t[0] else "Other" for t in types_data]
            t_vals  = [t[1] for t in types_data]
            wedges, texts, autotexts = ax2.pie(
                t_vals, labels=None, autopct=lambda pct: f'{pct:.1f}%' if pct >= 4 else '',
                startangle=90, colors=PALETTE[:len(t_names)], pctdistance=0.78,
                wedgeprops={'linewidth': 2, 'edgecolor': BG_CARD, 'width': 0.6}
            )
            for at in autotexts:
                at.set_fontsize(8.5)
                at.set_color('white')
                at.set_weight('bold')
            ax2.text(0, 0, f"{sum(t_vals)}\nTotal", ha='center', va='center',
                     fontsize=12, fontweight='bold', color=TXT_WH)
            legend_cols = 1 if len(t_names) > 6 else 2
            ax2.legend(wedges, [f"{n} ({v})" for n, v in zip(t_names, t_vals)],
                       loc='center left', bbox_to_anchor=(1.02, 0.5),
                       ncol=legend_cols, fontsize=8, frameon=False, labelcolor=TXT_GR)
            ax2.set_title("Artifact Types (Donut)", fontsize=11, fontweight='bold',
                          color=TXT_WH, pad=10)
            ax2.axis('equal')
            fig2.subplots_adjust(left=0.05, right=0.76, top=0.92, bottom=0.08)
            fig2.tight_layout()
            c2 = FigureCanvasTkAgg(fig2, master=chart_top)
            c2.get_tk_widget().pack(side="left", fill="both", expand=True, padx=4)
            plt.close(fig2)

        # ── Chart 3: Excavation Site — Horizontal bar ────────────────────────
        if sites_data:
            def _short_site(name):
                if not name:
                    return "Unknown"
                name = " ".join(str(name).split())
                name = name.replace("Excavation", "Exc.")
                name = name.replace("excavation", "Exc.")
                name = textwrap.shorten(name, width=48, placeholder="...")
                return textwrap.fill(
                    name, width=24, max_lines=2, placeholder="..."
                )

            site_chart_height = max(5.4, len(sites_data) * 0.72)
            fig3, ax3 = plt.subplots(
                figsize=(8.5, site_chart_height), dpi=100
            )
            s_names = [_short_site(s[0]) for s in sites_data][::-1]
            s_vals  = [s[1] for s in sites_data][::-1]
            cols3   = PALETTE[:len(s_names)][::-1]
            bars3 = ax3.barh(s_names, s_vals, color=cols3,
                             edgecolor='white', linewidth=0.5, height=0.72)
            for bar, col in zip(bars3, cols3):
                ax3.barh(bar.get_y() - 0.04, bar.get_width(),
                         color='black', alpha=0.20, height=0.72, left=0)
            for bar, val in zip(bars3, s_vals):
                if val > 0:
                    ax3.text(val + max(s_vals)*0.01, bar.get_y() + bar.get_height()/2,
                             f' {val}', va='center', fontsize=8,
                             color='white', fontweight='bold')
            ax3.set_title("By Excavation Site", fontsize=12, fontweight='bold',
                          color=TXT_WH, pad=10)
            ax3.xaxis.grid(True)
            ax3.set_axisbelow(True)
            ax3.tick_params(axis='y', labelsize=8)
            ax3.tick_params(axis='x', labelsize=8)
            fig3.subplots_adjust(left=0.32, right=0.96, top=0.90, bottom=0.12)
            fig3.tight_layout()
            c3 = _responsive_fig(
                fig3, chart_bottom, min_width=6.5,
                min_height=site_chart_height,
            )
            plt.close(fig3)

            # ── Site vs Material Breakdown (stacked bar for top sites) ───────
            conn_sm = get_connection()
            cursor_sm = conn_sm.cursor()
            top_sites = [s[0] for s in sites_data[:3] if s[0]]
            if len(top_sites) >= 2:
                query = f"SELECT excavation_site, material, COUNT(*) FROM artifacts WHERE excavation_site IN ({','.join('?' for _ in top_sites)}) GROUP BY excavation_site, material"
                cursor_sm.execute(query, top_sites)
                material_rows = cursor_sm.fetchall()
            else:
                material_rows = []
            conn_sm.close()

            site_material = {s: Counter() for s in top_sites}
            for site, material, count in material_rows:
                site_material[site][material or 'Unknown'] += count
            total_materials = Counter()
            for counts in site_material.values():
                total_materials.update(counts)
            selected_materials = [m for m, _ in total_materials.most_common(6)]

            if len(top_sites) >= 2 and selected_materials:
                fig_sm, ax_sm = plt.subplots(figsize=(8.5, 3.6), dpi=100)
                y_pos = list(range(len(top_sites)))
                bottom = np.zeros(len(top_sites))
                for mat_idx, mat in enumerate(selected_materials):
                    values = [site_material[s].get(mat, 0) for s in top_sites]
                    ax_sm.barh(y_pos, values, left=bottom, color=PALETTE[mat_idx % len(PALETTE)], edgecolor='white', height=0.6, label=mat)
                    bottom += np.array(values)
                for i, site in enumerate(top_sites):
                    if bottom[i] > 0:
                        ax_sm.text(bottom[i] + max(bottom)*0.01, y_pos[i], str(int(bottom[i])), va='center', fontsize=8, color='white', fontweight='bold')
                ax_sm.set_yticks(y_pos)
                ax_sm.set_yticklabels([textwrap.fill(s, width=18) for s in top_sites], fontsize=8)
                ax_sm.set_xlabel('Artifact Count', fontsize=9, color=TXT_GR)
                ax_sm.set_title('Site-wise Material Breakdown', fontsize=11, fontweight='bold', color=TXT_WH, pad=10)
                ax_sm.invert_yaxis()
                ax_sm.legend(fontsize=8, loc='lower center', bbox_to_anchor=(0.5, -0.25), ncol=2, frameon=False, labelcolor=TXT_WH)
                ax_sm.grid(axis='x', alpha=0.3, linestyle='--')
                ax_sm.set_axisbelow(True)
                fig_sm.subplots_adjust(left=0.22, right=0.96, top=0.88, bottom=0.18)
                fig_sm.tight_layout()
                c_sm = FigureCanvasTkAgg(fig_sm, master=site_material_frame)
                c_sm.get_tk_widget().pack(fill='both', expand=True, padx=4)
                plt.close(fig_sm)

        # ── CHARTS ROW 2: Yearly trend + Condition + Recent/Project ──────────
        bottom = tk.Frame(tab0, bg=BG_DARK)
        bottom.pack(fill="both", expand=True, padx=12, pady=(4,8))

        # ── Chart 4: Yearly Cumulative + Annual Bar (dual-axis) ───────────────
        if yearly_data:
            yr_lf = tk.LabelFrame(bottom, text="  📅  Artifacts Added by Year  ",
                                  bg=BG_MID, fg=TXT_WH,
                                  font=("Arial",9,"bold"), relief="flat", bd=1)
            yr_lf.pack(side="left", fill="both", expand=True, padx=(0,4))

            years  = [str(r[0]) for r in yearly_data]
            y_vals = [r[1] for r in yearly_data]
            cumul  = []
            running = 0
            for v in y_vals:
                running += v
                cumul.append(running)

            figsize_w = max(6.0, min(10.0, len(years) * 0.6))
            figsize_h = 3.8
            fig5, ax5 = plt.subplots(figsize=(figsize_w, figsize_h), dpi=100)
            x5 = list(range(len(years)))
            ax5_twin = ax5.twinx()
            ax5_twin.spines['right'].set_color('#E67E22')
            ax5_twin.tick_params(axis='y', colors='#E67E22', labelsize=8)

            bars5 = ax5.bar(x5, y_vals, color=PALETTE[0], alpha=0.85,
                            width=0.6, zorder=2, edgecolor='white', linewidth=0.5,
                            label='Annual Count')
            line5, = ax5_twin.plot(x5, cumul, color='#E67E22', marker='o',
                                   linewidth=2.2, markersize=6, zorder=3, label='Cumulative')

            for bar, val in zip(bars5, y_vals):
                if val > 0:
                    ax5.text(bar.get_x() + bar.get_width()/2,
                             bar.get_height() + max(y_vals) * 0.02,
                             str(val), ha='center', va='bottom',
                             fontsize=8, color=TXT_WH, fontweight='bold')

            for xi, cv in enumerate(cumul):
                ax5_twin.text(xi, cv + max(cumul) * 0.02, str(cv),
                              ha='center', va='bottom', fontsize=7.5,
                              color='#E67E22', fontweight='bold')

            if len(years) > 12:
                step = max(1, len(years) // 12)
                xticks = x5[::step]
                ax5.set_xticks(xticks)
                ax5.set_xticklabels([years[i] for i in xticks], rotation=30, ha='right', fontsize=8.5)
            else:
                ax5.set_xticks(x5)
                ax5.set_xticklabels(years, rotation=30, ha='right', fontsize=8.5)

            ax5.set_ylabel("Annual Count", fontsize=8.5, color=TXT_GR)
            ax5_twin.set_ylabel("Cumulative Total", fontsize=8.5, color='#E67E22')
            ax5.set_title("Artifacts Added per Year  (bars = annual  |  line = cumulative)",
                          fontsize=9.5, fontweight='bold', color=TXT_WH, pad=8)
            ax5.yaxis.grid(True, alpha=0.4)
            ax5.set_axisbelow(True)
            ax5.legend([bars5, line5], ['Annual Count', 'Cumulative'],
                       fontsize=8, loc='upper left', frameon=False,
                       labelcolor=TXT_WH)
            fig5.subplots_adjust(left=0.14, right=0.96, top=0.90, bottom=0.22)
            fig5.tight_layout()
            c5 = FigureCanvasTkAgg(fig5, master=yr_lf)
            c5.get_tk_widget().pack(fill="both", expand=True, padx=2, pady=2)
            plt.close(fig5)

        # ── Condition pie + Project summary ───────────────────────────────────
        right_col = tk.Frame(bottom, bg=BG_DARK)
        right_col.pack(side="left", fill="both", expand=True)

        # Recent Artifacts mini-table (top right)
        rec_lf = tk.LabelFrame(right_col, text="  🕐  Recent Artifacts  ",
                               bg=BG_MID, fg=TXT_WH,
                               font=("Arial",9,"bold"), relief="flat", bd=1)
        rec_lf.pack(fill="both", expand=True, pady=(0,4))

        style_dash = ttk.Style()
        style_dash.configure("Dash.Treeview",
                             background=BG_MID, foreground=TXT_WH,
                             fieldbackground=BG_MID, rowheight=22,
                             font=("Arial",9))
        style_dash.configure("Dash.Treeview.Heading",
                             background="#2E86C1", foreground="white",
                             font=("Arial",9,"bold"))

        rtree = ttk.Treeview(rec_lf, columns=("Reg","Name","Site","Date"),
                             show="headings", height=5, style="Dash.Treeview")
        for col, w in [("Reg",90),("Name",140),("Site",150),("Date",90)]:
            rtree.heading(col, text=col)
            rtree.column(col, width=w)
        rtree.tag_configure("odd",  background="#212F3D")
        rtree.tag_configure("even", background="#1A2535")
        for i, r in enumerate(recent_data):
            rtree.insert("", "end", values=r, tags=("odd" if i%2 else "even",))
        rtree.pack(fill="both", expand=True, padx=4, pady=4)

        # Bottom-right: Condition pie + Project table side by side
        bottom_right = tk.Frame(right_col, bg=BG_DARK)
        bottom_right.pack(fill="both", expand=True)

        if condition_data:
            cond_lf = tk.LabelFrame(bottom_right, text="  📊  Condition  ",
                                    bg=BG_MID, fg=TXT_WH,
                                    font=("Arial",9,"bold"), relief="flat", bd=1)
            cond_lf.pack(side="left", fill="both", expand=True, padx=(0,4))
            fig4, ax4 = plt.subplots(figsize=(4.2, 3.0), dpi=100)
            c_names = [c[0][:14] for c in condition_data]
            c_vals  = [c[1] for c in condition_data]
            cond_colors = ['#1E8449','#B7950B','#922B21','#2E86C1','#6C3483',
                           '#117A65','#E67E22','#1F618D']
            wedges, _, autotexts = ax4.pie(
                c_vals,
                labels=None,
                autopct=lambda pct: f'{pct:.0f}%' if pct > 5 else '',
                colors=cond_colors[:len(c_names)],
                startangle=90,
                pctdistance=0.75,
                wedgeprops={'linewidth':1.5,'edgecolor':BG_CARD},
            )
            for at in autotexts:
                at.set_fontsize(8)
                at.set_color('white')
                at.set_weight('bold')
            ax4.legend(
                wedges,
                [f"{n} ({v})" for n, v in zip(c_names, c_vals)],
                loc='lower center',
                bbox_to_anchor=(0.5, -0.32),
                ncol=2,
                fontsize=7.5,
                frameon=False,
                labelcolor=TXT_GR
            )
            ax4.set_title("Condition Status", fontsize=9.5, fontweight='bold',
                          color=TXT_WH, pad=6)
            fig4.tight_layout()
            c4 = FigureCanvasTkAgg(fig4, master=cond_lf)
            c4.get_tk_widget().pack(fill="both", expand=True, padx=2, pady=2)
            plt.close(fig4)

        proj_lf = tk.LabelFrame(bottom_right, text="  📁  Project Summary  ",
                                bg=BG_MID, fg=TXT_WH,
                                font=("Arial",9,"bold"), relief="flat", bd=1)
        proj_lf.pack(side="left", fill="both", expand=True)
        ptree = ttk.Treeview(proj_lf, columns=("Proj","Count"),
                             show="headings", height=5, style="Dash.Treeview")
        ptree.heading("Proj",  text="Project Name")
        ptree.heading("Count", text="Count")
        ptree.column("Proj",  width=150)
        ptree.column("Count", width=55, anchor="center")
        ptree.tag_configure("odd",  background="#212F3D")
        ptree.tag_configure("even", background="#1A2535")
        for i, p in enumerate(project_summary):
            ptree.insert("", "end",
                         values=(p[0] if p[0] else "General", p[1]),
                         tags=("odd" if i%2 else "even",))
        ptree.pack(fill="both", expand=True, padx=4, pady=4)

        notebook.select(0)
    except Exception as e:
        import traceback
        print(f"Dashboard Error: {e}")
        traceback.print_exc()

def show_main():
    root = tk.Tk()
    root.title("Archaeological Artifacts Management System")
    root.geometry("1300x750")
    root.configure(bg="#f0f0f0")
    root.resizable(True, True)
    root.minsize(1000, 650)
    try:
        root.state("zoomed")   # Windows — start maximized
    except Exception:
        try:
            root.attributes("-zoomed", True)  # Linux fallback
        except Exception:
            pass

    style = ttk.Style(root)
    try:
        style.theme_use("default")
    except:
        pass
    style.configure("Treeview",
                    font=("Arial", 9), rowheight=26,
                    fieldbackground="#F8FAFB", background="#F8FAFB",
                    foreground="#1C2833")
    style.configure("Treeview.Heading",
                    font=("Arial", 9, "bold"),
                    background="#1A5276", foreground="white",
                    relief="flat", padding=6)
    style.map("Treeview.Heading",
              background=[("active", "#2E86C1")])
    style.map("Treeview",
              background=[("selected", "#2E86C1")],
              foreground=[("selected", "white")])

    # Ensure notebook tabs are visible across themes
    style.configure("TNotebook", background="#f0f0f0", borderwidth=0)
    style.configure("TNotebook.Tab",
                    background="#ffffff", foreground="#1C2833",
                    padding=[6, 3], font=("Arial", 9, "bold"), borderwidth=1)
    style.map("TNotebook.Tab",
              background=[("selected", "#D6EAF8"), ("active", "#D6EAF8")],
              foreground=[("selected", "#1C2833")])

    def check_timeout():
        if check_session_timeout():
            messagebox.showwarning("Session Expired", "Your session has expired!")
            root.destroy()
            show_login()
        else:
            root.after(60000, check_timeout)
    root.after(60000, check_timeout)

    top_bar = tk.Frame(root, bg="#185FA5")
    top_bar.pack(fill="x")
    tk.Label(top_bar, text="Archaeological Artifacts Management System",
             font=("Arial", 13, "bold"), bg="#185FA5", fg="white").pack(side="left", padx=15, pady=8)

    def _open_selected_artifact_ai():
        if open_ai_assistant_window is None:
            messagebox.showerror("AI Assistant", "AI assistant module is not available.")
            return
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("No Artifact Selected",
                                   "Please select an artifact from the Artifacts tab first.")
            return
        item = tree.item(selected[0])
        values = item.get("values", [])
        if not values:
            messagebox.showerror("AI Assistant", "Unable to determine the selected artifact.")
            return
        artifact_id = values[-1]
        artifact = get_artifact_by_id(artifact_id)
        if not artifact:
            messagebox.showerror("AI Assistant", "Selected artifact not found in the database.")
            return
        open_ai_assistant_window(
            artifact_id, artifact["reg_number"], root,
            get_artifact_by_id_fn=get_artifact_by_id,
            log_action_fn=log_action,
            get_connection_fn=get_connection,
            add_context_menu_fn=add_context_menu)

    if open_ai_assistant_window is not None:
        tk.Button(top_bar, text="🤖 AI Assistant", bg="#8E44AD", fg="white",
                  font=("Arial",8), relief="flat", cursor="hand2",
                  command=_open_selected_artifact_ai
                  ).pack(side="right", padx=4, pady=6)

    # Change password + logout buttons in top bar
    tk.Button(top_bar, text="🔑 My Password", bg="#6D3A08", fg="white",
              font=("Arial",8), relief="flat", cursor="hand2",
              command=lambda: _change_password_dialog(current_user["username"])
              ).pack(side="right", padx=4, pady=6)
    tk.Label(top_bar, text=f"User: {current_user['username']} ({current_user['role']})",
             font=("Arial", 10), bg="#185FA5", fg="white").pack(side="right", padx=8)

    info_bar = tk.Frame(root, bg="#E6F1FB")
    info_bar.pack(fill="x")
    tk.Label(info_bar, text="Prepared by: Sameera Malagala, Archaeology Officer",
             font=("Arial", 10), bg="#E6F1FB", fg="#333333").pack(side="left", padx=15, pady=4)
    datetime_label = tk.Label(info_bar, text="", font=("Arial", 10), bg="#E6F1FB", fg="#333333")
    datetime_label.pack(side="right", padx=15, pady=4)

    def refresh_datetime():
        datetime_label.config(text=f"Date / Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        root.after(1000, refresh_datetime)
    refresh_datetime()

    notebook = ttk.Notebook(root)
    notebook.pack(fill="both", expand=True, padx=10, pady=10)

    # ======== TAB 1 - ARTIFACTS ========
    tab1 = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab1, text=" Artifacts ")

    sf = tk.Frame(tab1, bg="#f0f0f0")
    sf.pack(fill="x", padx=10, pady=10)

    # Row 1 — keyword + year code + material + condition
    tk.Label(sf, text="Search:", bg="#f0f0f0").pack(side="left")
    search_var = tk.StringVar()
    s_entry = tk.Entry(sf, textvariable=search_var, width=30)
    s_entry.pack(side="left", padx=6)
    add_context_menu(s_entry)

    tk.Label(sf, text="Year Code:", bg="#f0f0f0").pack(side="left", padx=(12,0))
    year_code_var = tk.StringVar(value="All")
    year_code_combo = ttk.Combobox(sf, textvariable=year_code_var, width=12, values=["All"])
    year_code_combo.pack(side="left", padx=6)

    tk.Label(sf, text="Material:", bg="#f0f0f0").pack(side="left", padx=(12,0))
    material_var = tk.StringVar(value="All")
    ttk.Combobox(sf, textvariable=material_var, width=16,
                 values=["All"]+load_materials()).pack(side="left", padx=6)

    tk.Label(sf, text="Condition:", bg="#f0f0f0").pack(side="left", padx=(12,0))
    condition_var = tk.StringVar(value="All")
    ttk.Combobox(sf, textvariable=condition_var, width=16,
                 values=["All","Good","Fair","Damaged","Corroded","Fragmented"]).pack(side="left", padx=6)

    def do_search():
        search_artifacts(search_var, material_var, condition_var,
                         year_code_var, tree,
                         search_field_vars=search_field_vars)

    def do_clear():
        search_var.set("")
        material_var.set("All")
        condition_var.set("All")
        year_code_var.set("All")
        load_artifacts(tree)

    def refresh_year_code_combo():
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT DISTINCT year_code FROM artifacts
                          WHERE year_code IS NOT NULL AND year_code != ''
                          ORDER BY
                            CAST(CASE WHEN instr(year_code,'/')>0
                                 THEN substr(year_code,1,instr(year_code,'/')-1)
                                 ELSE year_code END AS INTEGER) ASC,
                            CAST(CASE WHEN instr(year_code,'/')>0
                                 THEN substr(year_code,instr(year_code,'/')+1)
                                 ELSE '0' END AS INTEGER) ASC""")
        vals = ["All"] + [r[0] for r in cursor.fetchall()]
        conn.close()
        year_code_combo["values"] = vals

    refresh_year_code_combo()

    tk.Button(sf, text="Search", bg="#185FA5", fg="white",
              command=do_search).pack(side="left", padx=5)
    tk.Button(sf, text="Clear", bg="#5F5E5A", fg="white",
              command=do_clear).pack(side="left", padx=3)
    tk.Button(sf, text="Show All", bg="#5F5E5A", fg="white",
              command=lambda: load_artifacts(tree)).pack(side="left", padx=3)
    tk.Button(sf, text="↻ YrCode", bg="#854F0B", fg="white",
              command=refresh_year_code_combo).pack(side="left", padx=3)

    # Bind Enter key to search
    s_entry.bind("<Return>", lambda e: do_search())
# ── Search Fields + Column Visibility Panel ───────────────────────────────
    col_panel = tk.LabelFrame(tab1,
                              text="  🔍 Search Fields  |  👁 Visible Columns  ",
                              bg="#f0f0f0", font=("Arial", 8, "bold"), fg="#1A5276",
                              relief="groove", bd=1)
    col_panel.pack(fill="x", padx=5, pady=(0, 3))

    tk.Label(col_panel, text="🔍  Search in:", bg="#f0f0f0",
             font=("Arial", 8, "bold"), fg="#1A5276").pack(anchor="w", padx=6, pady=(4,0))
    sf_cb_row = tk.Frame(col_panel, bg="#f0f0f0")
    sf_cb_row.pack(fill="x", padx=6, pady=(1,0))

    SEARCH_FIELD_DEFS = [
        ("Artifact Name", "name_en"),   ("Reg No",    "reg_number"),
        ("Project",       "project"),   ("Exc. Site", "excavation_site"),
        ("Site Code",     "site_code"), ("Material",  "material"),
        ("Year Code",     "year_code"), ("Type",      "coin_type"),
        ("Grid",          "grid_ref"),  ("Layer",     "layer"),
        ("Researcher",    "researcher"),("Description","description"),
    ]
    DEFAULT_SF = {"name_en","reg_number","project","excavation_site",
                  "site_code","material","year_code","coin_type"}
    search_field_vars = {}
    for lbl, col_id in SEARCH_FIELD_DEFS:
        var = tk.BooleanVar(value=(col_id in DEFAULT_SF))
        search_field_vars[col_id] = var
        tk.Checkbutton(sf_cb_row, text=lbl, variable=var,
                       bg="#f0f0f0", font=("Arial", 8), fg="#1A5276",
                       selectcolor="#D6EAF8", activebackground="#f0f0f0",
                       pady=0).pack(side="left", padx=3)

    sf_btn_row = tk.Frame(col_panel, bg="#f0f0f0")
    sf_btn_row.pack(fill="x", padx=6, pady=(1,2))
    tk.Button(sf_btn_row, text="✅ All Fields", bg="#1E8449", fg="white",
              font=("Arial",7), height=1,
              command=lambda: [v.set(True) for v in search_field_vars.values()]
              ).pack(side="left", padx=2)
    tk.Button(sf_btn_row, text="❌ Clear Fields", bg="#922B21", fg="white",
              font=("Arial",7), height=1,
              command=lambda: [v.set(False) for v in search_field_vars.values()]
              ).pack(side="left", padx=2)
    tk.Button(sf_btn_row, text="↺ Default Fields", bg="#5F5E5A", fg="white",
              font=("Arial",7), height=1,
              command=lambda: [search_field_vars[c].set(c in DEFAULT_SF)
                               for _, c in SEARCH_FIELD_DEFS]
              ).pack(side="left", padx=2)

    tk.Frame(col_panel, bg="#BDC3C7", height=1).pack(fill="x", padx=6, pady=2)

    tk.Label(col_panel, text="👁  Show Columns:", bg="#f0f0f0",
             font=("Arial", 8, "bold"), fg="#1A5276").pack(anchor="w", padx=6, pady=(2,0))
    cv_cb_row = tk.Frame(col_panel, bg="#f0f0f0")
    cv_cb_row.pack(fill="x", padx=6, pady=(1,0))

    COL_VIS_DEFS = [
        ("Year Code","Year Code",80),   ("Year","Year",60),
        ("Reg No","Reg No",110),        ("Reg Date","Reg Date",90),
        ("Project","Project",120),      ("Exc. Site","Excavation Site",150),
        ("Site Code","Site Code",110),  ("Grid","Grid Number",110),
        ("Artifact","Artifact",150),    ("Type","Type",100),
        ("Material","Material",100),    ("Qty","Quantity",70),
        ("Color","Color",90),           ("Weight","Weight",80),
        ("Art.L","Length(cm)",80),      ("Art.W","Width(cm)",80),
        ("X","X(cm)",70),("Y","Y(cm)",70),("Z","Z(cm)",70),
        ("Radius","Radius",70),         ("Thick.","Thickness",75),
        ("Layer","Layer",70),           ("Researcher","Researcher",120),
        ("Data Entry","Data Entry",110),
    ]
    DEFAULT_VISIBLE_COLS = {
        "Year Code","Reg No","Reg Date","Project","Excavation Site",
        "Site Code","Grid Number","Artifact","Type","Material",
        "Quantity","Color","Weight","Layer","Researcher"
    }
    col_vis_vars = {}
    _pending_col_vis = []
    for short_lbl, col_id, col_w in COL_VIS_DEFS:
        var = tk.BooleanVar(value=(col_id in DEFAULT_VISIBLE_COLS))
        col_vis_vars[col_id] = (var, col_w)
        _pending_col_vis.append((short_lbl, col_id, col_w, var))
        tk.Checkbutton(cv_cb_row, text=short_lbl, variable=var,
                       bg="#f0f0f0", font=("Arial", 8), fg="#333",
                       selectcolor="#D5F5E3", activebackground="#f0f0f0",
                       pady=0).pack(side="left", padx=2)

    cv_btn_row = tk.Frame(col_panel, bg="#f0f0f0")
    cv_btn_row.pack(fill="x", padx=6, pady=(1,4))
    _show_all_ref = [None]; _hide_all_ref = [None]; _reset_ref = [None]
    tk.Button(cv_btn_row, text="✅ Show All Cols", bg="#1E8449", fg="white",
              font=("Arial",7), height=1,
              command=lambda: _show_all_ref[0] and _show_all_ref[0]()
              ).pack(side="left", padx=2)
    tk.Button(cv_btn_row, text="❌ Hide All Cols", bg="#922B21", fg="white",
              font=("Arial",7), height=1,
              command=lambda: _hide_all_ref[0] and _hide_all_ref[0]()
              ).pack(side="left", padx=2)
    tk.Button(cv_btn_row, text="↺ Default View", bg="#5F5E5A", fg="white",
              font=("Arial",7), height=1,
              command=lambda: _reset_ref[0] and _reset_ref[0]()
              ).pack(side="left", padx=2)
    bf = tk.Frame(tab1, bg="#f0f0f0")
    bf.pack(fill="x", padx=5, pady=3)
    if current_user["role"] in ["admin", "editor"]:
        tk.Button(bf, text="+ Add New", bg="#3B6D11", fg="white",
                  command=lambda: open_add_window(tree)).pack(side="left", padx=3)
    tk.Button(bf, text="View Details", bg="#854F0B", fg="white",
              command=lambda: view_artifact(tree)).pack(side="left", padx=3)
    tk.Button(bf, text="📷 Media", bg="#6C3483", fg="white",
              command=lambda: _open_media_from_tree(tree)).pack(side="left", padx=3)
    tk.Button(bf, text="Print QR Label", bg="#1D9E75", fg="white",
              command=lambda: print_artifact_qr(tree)).pack(side="left", padx=3)
    if current_user["role"] in ["admin", "editor"]:
        tk.Button(bf, text="✏ Bulk Edit", bg="#1F618D", fg="white",
                  command=lambda: open_bulk_edit(tree)).pack(side="left", padx=3)
    if current_user["role"] == "admin":
        tk.Button(bf, text="Delete", bg="#A32D2D", fg="white",
                  command=lambda: delete_artifact(tree)).pack(side="left", padx=3)
        tk.Button(bf, text="📥 Bulk Photo Import", bg="#8E44AD", fg="white",
              command=lambda: open_bulk_photo_import(root)).pack(side="left", padx=3)

    # ── Date range search row ─────────────────────────────────────────────────
    date_sf = tk.Frame(tab1, bg="#f0f0f0")
    date_sf.pack(fill="x", padx=5, pady=(0,2))
    tk.Label(date_sf, text="Found Date From:", bg="#f0f0f0", font=("Arial",8)).pack(side="left")
    date_from_var = tk.StringVar()
    tk.Entry(date_sf, textvariable=date_from_var, width=12).pack(side="left", padx=2)
    tk.Button(date_sf, text="📅", bg="#854F0B", fg="white", width=3,
              command=lambda: pick_date(date_from_var)).pack(side="left")
    tk.Label(date_sf, text=" To:", bg="#f0f0f0", font=("Arial",8)).pack(side="left", padx=(6,0))
    date_to_var = tk.StringVar()
    tk.Entry(date_sf, textvariable=date_to_var, width=12).pack(side="left", padx=2)
    tk.Button(date_sf, text="📅", bg="#854F0B", fg="white", width=3,
              command=lambda: pick_date(date_to_var)).pack(side="left")
    tk.Label(date_sf, text="  Weight (g) ≥", bg="#f0f0f0", font=("Arial",8)).pack(side="left", padx=(8,0))
    weight_min_var = tk.StringVar()
    tk.Entry(date_sf, textvariable=weight_min_var, width=7).pack(side="left", padx=2)
    tk.Label(date_sf, text="≤", bg="#f0f0f0", font=("Arial",8)).pack(side="left")
    weight_max_var = tk.StringVar()
    tk.Entry(date_sf, textvariable=weight_max_var, width=7).pack(side="left", padx=2)
    tk.Label(date_sf, text="  GPS only:", bg="#f0f0f0", font=("Arial",8)).pack(side="left", padx=(8,0))
    gps_only_var = tk.BooleanVar(value=False)
    tk.Checkbutton(date_sf, variable=gps_only_var, bg="#f0f0f0",
                   selectcolor="#D5F5E3").pack(side="left")
    tk.Button(date_sf, text="Advanced Search", bg="#1A5276", fg="white",
              font=("Arial",8), command=lambda: do_advanced_search()).pack(side="left", padx=8)

    columns = ("Year Code", "Year", "Reg No", "Reg Date", "Project",
               "Excavation Site", "Site Code", "Grid Number", "Artifact",
               "Type", "Material", "Quantity", "Color", "Weight",
               "Length(cm)", "Width(cm)", "X(cm)", "Y(cm)", "Z(cm)",
               "Radius", "Thickness", "Layer", "Researcher", "Data Entry", "ID")

    col_widths = {
        "Year Code":80, "Year":60, "Reg No":110, "Reg Date":90,
        "Project":120, "Excavation Site":150, "Site Code":110,
        "Grid Number":110, "Artifact":150, "Type":100, "Material":100,
        "Quantity":70, "Color":90, "Weight":80,
        "Length(cm)":80, "Width(cm)":80, "X(cm)":70, "Y(cm)":70,
        "Z(cm)":70, "Radius":70, "Thickness":75,
        "Layer":70, "Researcher":120, "Data Entry":110, "ID":0,
    }

    tree_container = tk.Frame(tab1)
    tree_container.pack(fill="both", expand=True, padx=5, pady=2)
    tree_container.grid_rowconfigure(0, weight=1)
    tree_container.grid_columnconfigure(0, weight=1)

    vsb = ttk.Scrollbar(tree_container, orient="vertical")
    hsb = ttk.Scrollbar(tree_container, orient="horizontal")

    tree = ttk.Treeview(tree_container, columns=columns, show="headings",
                        selectmode="extended",
                        yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    vsb.configure(command=tree.yview)
    hsb.configure(command=tree.xview)

    for col in columns:
        w = col_widths.get(col, 90)
        anchor = "center" if col in ("Year Code","Year","Quantity","Radius","Thickness",
                                     "X(cm)","Y(cm)","Z(cm)","Length(cm)","Width(cm)") else "w"
        tree.heading(col, text=col)
        tree.column(col, width=w, stretch=False, anchor=anchor)
    tree.column("ID", width=0, stretch=False)

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")

    tree.bind("<Double-1>", lambda e: view_artifact(tree))

    # Alternating row colours for depth effect
    tree.tag_configure("odd",  background="#F0F4F8", foreground="#1C2833")
    tree.tag_configure("even", background="#FFFFFF", foreground="#1C2833")
# Wire column visibility after tree is created
    cb_widgets = cv_cb_row.winfo_children()
    for i, (short_lbl, col_id, col_w, var) in enumerate(_pending_col_vis):
        if i < len(cb_widgets):
            def make_toggle(cid, cw, v):
                def toggle():
                    if v.get(): tree.column(cid, width=cw, stretch=False, minwidth=10)
                    else: tree.column(cid, width=0, stretch=False, minwidth=0)
                return toggle
            cb_widgets[i].configure(command=make_toggle(col_id, col_w, var))

    for col_id, (var, cw) in col_vis_vars.items():
        if not var.get():
            tree.column(col_id, width=0, stretch=False, minwidth=0)

    def _cv_show_all():
        for cid, (var, cw) in col_vis_vars.items():
            var.set(True); tree.column(cid, width=cw, stretch=False, minwidth=10)
    def _cv_hide_all():
        for cid, (var, cw) in col_vis_vars.items():
            var.set(False); tree.column(cid, width=0, stretch=False, minwidth=0)
    def _cv_reset():
        for cid, (var, cw) in col_vis_vars.items():
            vis = cid in DEFAULT_VISIBLE_COLS
            var.set(vis)
            tree.column(cid, width=cw if vis else 0,
                        stretch=False, minwidth=0 if not vis else 10)
    _show_all_ref[0] = _cv_show_all
    _hide_all_ref[0] = _cv_hide_all
    _reset_ref[0]    = _cv_reset

    

    # ── Pagination state ──────────────────────────────────────────────────────
    PAGE_SIZE = 500
    _page_state = {"current": 0, "total": 0, "query": "", "params": [],
                   "mode": "all"}   # mode: "all" | "search" | "advanced"

    # ── Pagination bar ────────────────────────────────────────────────────────
    page_bar = tk.Frame(tab1, bg="#E6F1FB")
    page_bar.pack(fill="x", padx=5, pady=(0,2))
    page_lbl = tk.Label(page_bar, text="", bg="#E6F1FB", fg="#1A5276",
                        font=("Arial",9,"bold"))
    page_lbl.pack(side="left", padx=8)
    count_lbl = tk.Label(page_bar, text="", bg="#E6F1FB", fg="#555",
                         font=("Arial",8,"italic"))
    count_lbl.pack(side="left", padx=4)

    def _page_load(page_num):
        _page_state["current"] = page_num
        offset = page_num * PAGE_SIZE
        for row in tree.get_children():
            tree.delete(row)
        conn = get_connection()
        cursor = conn.cursor()
        # Count
        count_q = _page_state["query"].replace(
            "SELECT year_code, year, reg_number, reg_date, project,",
            "SELECT COUNT(*) FROM (SELECT year_code, year, reg_number, reg_date, project,",
            1)
        try:
            cursor.execute(f"SELECT COUNT(*) FROM ({_page_state['query']}) _t",
                           _page_state["params"])
            total = cursor.fetchone()[0]
        except Exception:
            total = 0
        _page_state["total"] = total
        total_pages = max(1, (total + PAGE_SIZE - 1) // PAGE_SIZE)

        paged_q = _page_state["query"] + f" LIMIT {PAGE_SIZE} OFFSET {offset}"
        cursor.execute(paged_q, _page_state["params"])
        for i, row in enumerate(cursor.fetchall()):
            tree.insert("", "end", values=row, tags=("odd" if i%2 else "even",))
        conn.close()

        page_lbl.config(text=f"Page {page_num+1} / {total_pages}")
        showing_start = offset + 1
        showing_end   = min(offset + PAGE_SIZE, total)
        count_lbl.config(
            text=f"Showing {showing_start}–{showing_end} of {total} artifacts")

        prev_btn.config(state="normal" if page_num > 0 else "disabled")
        next_btn.config(state="normal" if page_num < total_pages-1 else "disabled")

    def _goto_page(delta):
        _page_load(_page_state["current"] + delta)

    prev_btn = tk.Button(page_bar, text="◀ Prev", bg="#1A5276", fg="white",
                         font=("Arial",8), state="disabled",
                         command=lambda: _goto_page(-1))
    prev_btn.pack(side="left", padx=3)
    next_btn = tk.Button(page_bar, text="Next ▶", bg="#1A5276", fg="white",
                         font=("Arial",8), state="disabled",
                         command=lambda: _goto_page(1))
    next_btn.pack(side="left", padx=3)
    tk.Button(page_bar, text="⤒ First", bg="#5F5E5A", fg="white",
              font=("Arial",8), command=lambda: _goto_page(-_page_state["current"])
              ).pack(side="left", padx=2)

    def _set_query_and_load(q, p):
        _page_state["query"]  = q
        _page_state["params"] = p
        _page_load(0)

    BASE_QUERY = """
        SELECT year_code, year, reg_number, reg_date, project,
               excavation_site, site_code, grid_ref, name_en,
               coin_type, material, quantity, color, weight,
               artifact_length, artifact_width,
               length_x, width_y, height_z,
               radius, thickness, layer, researcher,
               data_entry, id
        FROM artifacts WHERE 1=1
        ORDER BY
            CAST(CASE WHEN instr(year_code,'/') > 0
                 THEN substr(year_code, 1, instr(year_code,'/')-1)
                 ELSE year_code END AS INTEGER) ASC,
            CAST(CASE WHEN instr(year_code,'/') > 0
                 THEN substr(year_code, instr(year_code,'/')+1)
                 ELSE '0' END AS INTEGER) ASC,
            CAST(CASE WHEN instr(reg_number,'/') > 0
                 THEN substr(reg_number, instr(reg_number,'/')+1)
                 ELSE '0' END AS INTEGER) ASC,
            reg_number ASC"""

    def do_advanced_search():
        """Advanced search with date range, weight range, GPS filter."""
        q = """SELECT year_code, year, reg_number, reg_date, project,
               excavation_site, site_code, grid_ref, name_en,
               coin_type, material, quantity, color, weight,
               artifact_length, artifact_width, length_x, width_y, height_z,
               radius, thickness, layer, researcher, data_entry, id
               FROM artifacts WHERE 1=1"""
        p = []
        kw = search_var.get().strip().lower()
        if kw:
            active = [c for c, v in search_field_vars.items() if v.get()] or ["name_en","reg_number"]
            clauses = " OR ".join([f"lower({f}) LIKE ?" for f in active])
            q += f" AND ({clauses})"; p += [f"%{kw}%"] * len(active)
        if material_var.get() != "All":
            q += " AND material=?"; p.append(material_var.get())
        if condition_var.get() != "All":
            q += " AND condition=?"; p.append(condition_var.get())
        if year_code_var.get() != "All":
            q += " AND year_code=?"; p.append(year_code_var.get())
        df = date_from_var.get().strip()
        dt = date_to_var.get().strip()
        if df: q += " AND found_date >= ?"; p.append(df)
        if dt: q += " AND found_date <= ?"; p.append(dt)
        wmin = weight_min_var.get().strip()
        wmax = weight_max_var.get().strip()
        if wmin:
            q += " AND CAST(weight AS REAL) >= ?"; p.append(float(wmin))
        if wmax:
            q += " AND CAST(weight AS REAL) <= ?"; p.append(float(wmax))
        if gps_only_var.get():
            q += " AND gps_lat IS NOT NULL AND gps_lat != ''"
        q += """ ORDER BY CAST(CASE WHEN instr(year_code,'/') > 0
                 THEN substr(year_code,1,instr(year_code,'/')-1)
                 ELSE year_code END AS INTEGER) ASC, reg_number ASC"""
        _set_query_and_load(q, p)

    # patch do_search and do_clear to use pagination
    def do_search():
        keyword   = search_var.get().strip().lower()
        material  = material_var.get()
        condition = condition_var.get()
        year_code = year_code_var.get()
        q = """SELECT year_code, year, reg_number, reg_date, project,
               excavation_site, site_code, grid_ref, name_en,
               coin_type, material, quantity, color, weight,
               artifact_length, artifact_width, length_x, width_y, height_z,
               radius, thickness, layer, researcher, data_entry, id
               FROM artifacts WHERE 1=1"""
        params = []
        if keyword:
            active = [c for c, v in search_field_vars.items() if v.get()] or ["name_en","reg_number"]
            clauses = " OR ".join([f"lower({f}) LIKE ?" for f in active])
            q += f" AND ({clauses})"; params += [f"%{keyword}%"] * len(active)
        if material  != "All": q += " AND material=?";   params.append(material)
        if condition != "All": q += " AND condition=?";  params.append(condition)
        if year_code != "All": q += " AND year_code=?";  params.append(year_code)
        q += """ ORDER BY CAST(CASE WHEN instr(year_code,'/') > 0
                 THEN substr(year_code,1,instr(year_code,'/')-1)
                 ELSE year_code END AS INTEGER) ASC, reg_number ASC"""
        _set_query_and_load(q, params)

    def do_clear():
        search_var.set(""); material_var.set("All")
        condition_var.set("All"); year_code_var.set("All")
        date_from_var.set(""); date_to_var.set("")
        weight_min_var.set(""); weight_max_var.set("")
        gps_only_var.set(False)
        _set_query_and_load(BASE_QUERY, [])

    # initial load
    _set_query_and_load(BASE_QUERY, [])

    # ======== TAB 2 - REPORTS ========
    tab2 = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab2, text=" Reports ")
    tk.Label(tab2, text="Generate Reports", font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=8)

    content_frame = tk.Frame(tab2, bg="#f0f0f0")
    content_frame.pack(fill="both", expand=True)

    left_frame = tk.Frame(content_frame, bg="#f0f0f0")
    left_frame.pack(side="left", fill="both", expand=True)

    right_frame = tk.Frame(content_frame, bg="#f0f0f0", width=280)
    right_frame.pack(side="right", fill="y", padx=(0,20), pady=6)
    right_frame.pack_propagate(False)

    tk.Label(right_frame, text="Report Actions", font=("Arial", 10, "bold"), bg="#f0f0f0").pack(pady=(8,4))

    rf = tk.Frame(left_frame, bg="#f0f0f0")
    rf.pack(padx=20, pady=3, fill="x")

    # Row 0 — Keyword | Year Code
    tk.Label(rf, text="Keyword:", bg="#f0f0f0", font=("Arial",9)).grid(row=0, column=0, sticky="w", pady=4)
    r_keyword = tk.StringVar()
    r_kw_e = tk.Entry(rf, textvariable=r_keyword, width=22)
    r_kw_e.grid(row=0, column=1, padx=8, sticky="w")
    add_context_menu(r_kw_e)
    tk.Label(rf, text="Year Code:", bg="#f0f0f0", font=("Arial",9)).grid(row=0, column=2, sticky="w", pady=4, padx=(15,0))
    r_year = tk.StringVar(value="All")
    r_year_combo = ttk.Combobox(rf, textvariable=r_year, width=14, values=["All"])
    # Row 1 — Month | Project
    tk.Label(rf, text="Month:", bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=0, sticky="w", pady=4)
    r_month = tk.StringVar(value="All")
    month_values = ["All","01 - January","02 - February","03 - March","04 - April",
                    "05 - May","06 - June","07 - July","08 - August",
                    "09 - September","10 - October","11 - November","12 - December"]
    r_month_combo = ttk.Combobox(rf, textvariable=r_month, width=22, values=month_values, state="readonly")
    r_month_combo.grid(row=1, column=1, padx=8, sticky="w")
    tk.Label(rf, text="Project:", bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=2, sticky="w", pady=4, padx=(15,0))
    r_project = tk.StringVar(value="All")
    r_project_combo = ttk.Combobox(rf, textvariable=r_project, width=14, values=["All"])
    r_project_combo.grid(row=1, column=3, padx=8, sticky="w")

    # Row 2 — Artifact Type | Excavation Site
    tk.Label(rf, text="Artifact Type:", bg="#f0f0f0", font=("Arial",9)).grid(row=2, column=0, sticky="w", pady=4)
    r_artifact_type = tk.StringVar(value="All")
    r_type_combo = ttk.Combobox(rf, textvariable=r_artifact_type, width=22, values=["All"])
    r_type_combo.grid(row=2, column=1, padx=8, sticky="w")
    tk.Label(rf, text="Excavation Site:", bg="#f0f0f0", font=("Arial",9)).grid(row=2, column=2, sticky="w", pady=4, padx=(15,0))
    r_exc_site = tk.StringVar(value="All")
    r_exc_site_combo = ttk.Combobox(rf, textvariable=r_exc_site, width=30, values=["All"])
    r_exc_site_combo.grid(row=2, column=3, padx=8, sticky="w")

    # Row 3 — Material | Site Code
    tk.Label(rf, text="Material:", bg="#f0f0f0", font=("Arial",9)).grid(row=3, column=0, sticky="w", pady=4)
    r_material = tk.StringVar(value="All")
    r_material_combo = ttk.Combobox(rf, textvariable=r_material, width=22, values=["All"]+load_materials())
    r_material_combo.grid(row=3, column=1, padx=8, sticky="w")
    tk.Label(rf, text="Site Code:", bg="#f0f0f0", font=("Arial",9)).grid(row=3, column=2, sticky="w", pady=4, padx=(15,0))
    r_site_code = tk.StringVar(value="All")
    r_site_code_combo = ttk.Combobox(rf, textvariable=r_site_code, width=14, values=["All"])
    r_site_code_combo.grid(row=3, column=3, padx=8, sticky="w")

    # Row 4 — Condition | Artifact Name | Page Size
    tk.Label(rf, text="Condition:", bg="#f0f0f0", font=("Arial",9)).grid(row=4, column=0, sticky="w", pady=4)
    r_condition = tk.StringVar(value="All")
    ttk.Combobox(rf, textvariable=r_condition, width=22,
                 values=["All","Good","Fair","Damaged","Corroded","Fragmented","Intact","Restored"],
                 state="readonly").grid(row=4, column=1, padx=8, sticky="w")
    tk.Label(rf, text="Artifact Name:", bg="#f0f0f0", font=("Arial",9)).grid(row=4, column=2, sticky="w", pady=4, padx=(15,0))
    r_artifact_name = tk.StringVar()
    r_art_name_e = tk.Entry(rf, textvariable=r_artifact_name, width=16)
    r_art_name_e.grid(row=4, column=3, padx=8, sticky="w")
    add_context_menu(r_art_name_e)

    # Row 5 — Page Size selector
    tk.Label(rf, text="Page Size:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=5, column=0, sticky="w", pady=4)
    r_page_size = tk.StringVar(value="A4 Landscape")
    ttk.Combobox(rf, textvariable=r_page_size, width=22, state="readonly",
                 values=["A4 Landscape","A4 Portrait","A3 Landscape","A3 Portrait"]
                 ).grid(row=5, column=1, padx=8, sticky="w")

    def refresh_filter_options():
        r_year_combo["values"]      = get_filter_options("year_code")
        r_project_combo["values"]   = get_filter_options("project")
        r_exc_site_combo["values"]  = get_filter_options("excavation_site")
        r_site_code_combo["values"] = get_filter_options("site_code")
        r_type_combo["values"]      = get_filter_options("coin_type")
        r_material_combo["values"]  = ["All"] + load_materials()
    refresh_filter_options()

    def get_month_num():
        v = r_month.get()
        return v[:2] if v != "All" else "All"

    chart_sel_frame = tk.LabelFrame(left_frame, text="  📊 Select Charts for Analytics Report  ",
                                    bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276")
    chart_sel_frame.pack(fill="x", padx=20, pady=(0,6))

    chart_monthly = tk.BooleanVar(value=True)
    chart_type = tk.BooleanVar(value=True)
    chart_material = tk.BooleanVar(value=True)
    chart_site = tk.BooleanVar(value=True)
    chart_crosstab = tk.BooleanVar(value=True)

    tk.Checkbutton(chart_sel_frame, text="Monthly Trend", variable=chart_monthly,
                   bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                   selectcolor="#D6EAF8", activebackground="#f0f0f0").grid(row=0, column=0, sticky="w", padx=8, pady=2)
    tk.Checkbutton(chart_sel_frame, text="Type Distribution", variable=chart_type,
                   bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                   selectcolor="#D6EAF8", activebackground="#f0f0f0").grid(row=0, column=1, sticky="w", padx=8, pady=2)
    tk.Checkbutton(chart_sel_frame, text="Material Composition", variable=chart_material,
                   bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                   selectcolor="#D6EAF8", activebackground="#f0f0f0").grid(row=0, column=2, sticky="w", padx=8, pady=2)
    tk.Checkbutton(chart_sel_frame, text="Site Distribution", variable=chart_site,
                   bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                   selectcolor="#D6EAF8", activebackground="#f0f0f0").grid(row=1, column=0, sticky="w", padx=8, pady=2)
    tk.Checkbutton(chart_sel_frame, text="Cross-tab Summary", variable=chart_crosstab,
                   bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                   selectcolor="#D6EAF8", activebackground="#f0f0f0").grid(row=1, column=1, sticky="w", padx=8, pady=2)

    site_full_frame = tk.LabelFrame(left_frame, text="  🏛️ Site Full Report — Complete Site Documentation  ",
                                    bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276")
    site_full_frame.pack(fill="x", padx=20, pady=(0,6))

    sfr_top = tk.Frame(site_full_frame, bg="#f0f0f0")
    sfr_top.pack(fill="x", padx=8, pady=(6,4))

    tk.Label(sfr_top, text="Excavation Site:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=0, sticky="w", padx=(0,4))
    sfr_site_var = tk.StringVar(value="All")
    sfr_site_combo = ttk.Combobox(sfr_top, textvariable=sfr_site_var, width=32, values=["All"])
    sfr_site_combo.grid(row=0, column=1, padx=(0,15))

    tk.Label(sfr_top, text="Year:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=2, sticky="w", padx=(0,4))
    sfr_year_var = tk.StringVar(value="All")
    sfr_year_combo = ttk.Combobox(sfr_top, textvariable=sfr_year_var, width=8, values=["All"])
    sfr_year_combo.grid(row=0, column=3, padx=(0,15))

    tk.Label(sfr_top, text="Max Photos:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=4, sticky="w", padx=(0,4))
    sfr_maxphoto_var = tk.StringVar(value="30")
    sfr_maxphoto_entry = tk.Entry(sfr_top, textvariable=sfr_maxphoto_var, width=6)
    sfr_maxphoto_entry.grid(row=0, column=5)

    sfr_unlimited_var = tk.BooleanVar(value=False)

    def _sfr_toggle_unlimited():
        sfr_maxphoto_entry.config(state="disabled" if sfr_unlimited_var.get() else "normal")

    def _sfr_get_max_photos():
        if sfr_unlimited_var.get():
            return None
        try:
            return int(sfr_maxphoto_var.get() or 30)
        except ValueError:
            return 30

    tk.Checkbutton(sfr_top, text="Unlimited", variable=sfr_unlimited_var, bg="#f0f0f0",
                   font=("Arial",8,"bold"), fg="#922B21", selectcolor="#FADBD8",
                   command=_sfr_toggle_unlimited).grid(row=0, column=6, padx=(6,0))
    _sfr_toggle_unlimited()

    def refresh_sfr_sites():
        sfr_site_combo["values"] = get_filter_options("excavation_site")
        conn = get_connection(); cursor = conn.cursor()
        cursor.execute("""SELECT DISTINCT CASE WHEN instr(year_code,'/')>0
                          THEN substr(year_code,1,instr(year_code,'/')-1) ELSE year_code END
                          FROM artifacts WHERE year_code IS NOT NULL AND year_code!='' ORDER BY 1""")
        yrs = [r[0] for r in cursor.fetchall() if r[0]]
        conn.close()
        sfr_year_combo["values"] = ["All"] + yrs
    refresh_sfr_sites()

    sfr_chk_summary  = tk.BooleanVar(value=True)
    sfr_chk_material = tk.BooleanVar(value=True)
    sfr_chk_type     = tk.BooleanVar(value=True)
    sfr_chk_list     = tk.BooleanVar(value=True)
    sfr_chk_photos   = tk.BooleanVar(value=True)
    sfr_chk_gps      = tk.BooleanVar(value=True)
    sfr_chk_layers   = tk.BooleanVar(value=True)
    sfr_chk_team     = tk.BooleanVar(value=True)
    sfr_chk_condition= tk.BooleanVar(value=True)

    chk_row = tk.Frame(site_full_frame, bg="#f0f0f0")
    chk_row.pack(fill="x", padx=8, pady=(2,4))
    tk.Label(chk_row, text="Include:", bg="#f0f0f0", font=("Arial",8,"italic")).pack(side="left", padx=(0,4))
    tk.Checkbutton(chk_row, text="Site Summary", variable=sfr_chk_summary, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=6)
    tk.Checkbutton(chk_row, text="Material Breakdown", variable=sfr_chk_material, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=6)
    tk.Checkbutton(chk_row, text="Type Breakdown", variable=sfr_chk_type, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=6)
    tk.Checkbutton(chk_row, text="Full Artifact List", variable=sfr_chk_list, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=6)
    tk.Checkbutton(chk_row, text="Photo Gallery", variable=sfr_chk_photos, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=6)

    detail_row = tk.Frame(site_full_frame, bg="#f0f0f0")
    detail_row.pack(fill="x", padx=8, pady=(0,4))
    tk.Label(detail_row, text="Site Summary details:", bg="#f0f0f0", font=("Arial",8,"italic")).pack(side="left", padx=(0,4))
    tk.Checkbutton(detail_row, text="GPS", variable=sfr_chk_gps, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=4)
    tk.Checkbutton(detail_row, text="Layer", variable=sfr_chk_layers, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=4)
    tk.Checkbutton(detail_row, text="Team", variable=sfr_chk_team, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=4)
    tk.Checkbutton(detail_row, text="Condition", variable=sfr_chk_condition, bg="#f0f0f0",
                   font=("Arial",8), selectcolor="#D6EAF8").pack(side="left", padx=4)

    sfr_order_frame = tk.Frame(site_full_frame, bg="#f0f0f0")
    sfr_order_frame.pack(fill="x", padx=8, pady=(4,8))
    tk.Label(sfr_order_frame, text="Section Order (click a row, then ▲▼):",
             bg="#f0f0f0", font=("Arial",8)).grid(row=0, column=0, sticky="w")
    sfr_lb = tk.Listbox(sfr_order_frame, height=5, exportselection=False, width=30)
    sfr_lb.grid(row=1, column=0, rowspan=4, padx=(0,6), sticky="w")
    for s in ["Summary", "Material", "Type", "Artifact List", "Photos"]:
        sfr_lb.insert("end", s)
    sfr_lb.selection_set(0)

    def sfr_move_up():
        sel = sfr_lb.curselection()
        if not sel:
            sfr_lb.selection_set(0)
            return
        i = sel[0]
        if i == 0:
            return
        txt = sfr_lb.get(i)
        sfr_lb.delete(i)
        sfr_lb.insert(i-1, txt)
        sfr_lb.selection_set(i-1)

    def sfr_move_down():
        sel = sfr_lb.curselection()
        if not sel:
            sfr_lb.selection_set(0)
            return
        i = sel[0]
        if i >= sfr_lb.size()-1:
            return
        txt = sfr_lb.get(i)
        sfr_lb.delete(i)
        sfr_lb.insert(i+1, txt)
        sfr_lb.selection_set(i+1)

    sfr_btns = tk.Frame(sfr_order_frame, bg="#f0f0f0")
    sfr_btns.grid(row=1, column=1, sticky="ns")
    tk.Button(sfr_btns, text="▲", width=3, command=sfr_move_up).pack(pady=2)
    tk.Button(sfr_btns, text="▼", width=3, command=sfr_move_down).pack(pady=2)

    def get_sfr_order():
        return [sfr_lb.get(i) for i in range(sfr_lb.size())]

    def get_sfr_max_photos():
        if sfr_unlimited_var.get():
            return None
        try:
            return int(sfr_maxphoto_var.get() or 30)
        except ValueError:
            return 30

    sfr_btn_row = tk.Frame(site_full_frame, bg="#f0f0f0")
    sfr_btn_row.pack(fill="x", padx=8, pady=(0,8))
    tk.Button(sfr_btn_row, text="📄  Generate PDF", bg="#1A5276", fg="white",
              font=("Arial",9,"bold"), width=18,
              command=lambda: generate_site_full_report_pdf(
                  sfr_site_var.get(), sfr_year_var.get(),
                  sfr_chk_summary.get(), sfr_chk_material.get(), sfr_chk_type.get(),
                  sfr_chk_list.get(), sfr_chk_photos.get(),
                  get_sfr_order(),
                  get_sfr_max_photos(),
                  sfr_chk_gps.get(), sfr_chk_layers.get(), sfr_chk_team.get(), sfr_chk_condition.get())).pack(side="left", padx=4)
    tk.Button(sfr_btn_row, text="📝  Export to Word", bg="#2E86C1", fg="white",
              font=("Arial",9,"bold"), width=18,
              command=lambda: generate_site_full_report_word(
                  sfr_site_var.get(), sfr_year_var.get(),
                  sfr_chk_summary.get(), sfr_chk_material.get(), sfr_chk_type.get(),
                  sfr_chk_list.get(), sfr_chk_photos.get(),
                  get_sfr_order(),
                  get_sfr_max_photos(),
                  sfr_chk_gps.get(), sfr_chk_layers.get(), sfr_chk_team.get(), sfr_chk_condition.get())).pack(side="left", padx=4)
    tk.Button(sfr_btn_row, text="🔄  Refresh Sites", bg="#5F5E5A", fg="white",
              font=("Arial",9), command=refresh_sfr_sites).pack(side="left", padx=4)

    def clear_report_filters():
        r_keyword.set("")
        r_year.set("All")
        r_month.set("All")
        r_project.set("All")
        r_artifact_type.set("All")
        r_exc_site.set("All")
        r_material.set("All")
        r_site_code.set("All")
        r_condition.set("All")
        r_artifact_name.set("")

    # ---- Column Selector ----
    col_sel_frame = tk.LabelFrame(left_frame, text="  ✅  Select Columns for PDF Report  ",
                                   bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276")
    col_sel_frame.pack(fill="x", padx=20, pady=(0,4))

    ALL_COLUMNS = [
        ("Reg No",         True),  ("Year Code",    True),  ("Year",         False),
        ("Reg Date",       True),  ("Project",      True),  ("Excavation Site", True),
        ("Site Code",      True),  ("Artifact Name",True),  ("Type",         True),
        ("Material",       True),  ("Quantity",     True),  ("Weight",       True),
        ("Length",         False), ("Width",        False), ("Height",       False),
        ("Grid",           True),  ("Layer",        True),  ("Found Date",   True),
        ("Researcher",     True),  ("Condition",    True),  ("Storage",      True),
        ("Description",   True),  ("Date Added",   False),
    ]
    col_vars = {}
    cf_inner = tk.Frame(col_sel_frame, bg="#f0f0f0")
    cf_inner.pack(fill="x", padx=8, pady=4)

    PER_ROW = 7
    for i, (col_name, default) in enumerate(ALL_COLUMNS):
        var = tk.BooleanVar(value=default)
        col_vars[col_name] = var
        cb = tk.Checkbutton(cf_inner, text=col_name, variable=var,
                            bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                            selectcolor="#D6EAF8", activebackground="#f0f0f0")
        cb.grid(row=i // PER_ROW, column=i % PER_ROW, sticky="w", padx=6, pady=1)

    def select_all_cols():
        for v in col_vars.values(): v.set(True)
    def deselect_all_cols():
        for v in col_vars.values(): v.set(False)
    def reset_default_cols():
        for name, default in ALL_COLUMNS:
            col_vars[name].set(default)

    col_btn_f = tk.Frame(col_sel_frame, bg="#f0f0f0")
    col_btn_f.pack(pady=(0,4))
    tk.Button(col_btn_f, text="✅ Select All", bg="#1E8449", fg="white",
              font=("Arial",8), command=select_all_cols).pack(side="left", padx=4)
    tk.Button(col_btn_f, text="❌ Deselect All", bg="#922B21", fg="white",
              font=("Arial",8), command=deselect_all_cols).pack(side="left", padx=4)
    tk.Button(col_btn_f, text="↺ Reset Default", bg="#5F5E5A", fg="white",
              font=("Arial",8), command=reset_default_cols).pack(side="left", padx=4)

    def get_selected_cols():
        return [name for name, _ in ALL_COLUMNS if col_vars[name].get()]

   
    # ---- Buttons: fixed sidebar on the right ----
    btn_outer_container = tk.Frame(right_frame, bg="#f0f0f0")
    btn_outer_container.pack(pady=6, fill="y", expand=False)

    btn_fixed = tk.Frame(btn_outer_container, bg="#f0f0f0")
    btn_fixed.pack(padx=12, pady=6, fill="y")
    btn_fixed.columnconfigure(0, weight=1)
    btn_fixed.columnconfigure(1, weight=1)

    BTN_FONT = ("Arial", 9)

    btn_defs = [
        ("📄  Generate PDF Report", "#3B6D11", lambda: generate_pdf(
            r_material.get(), r_condition.get(), r_keyword.get(),
            r_artifact_type.get(), get_month_num(), r_artifact_name.get(),
            page_size=r_page_size.get(), selected_columns=get_selected_cols())),
        ("📦  Quantity Summary Report", "#117864", lambda: generate_quantity_summary_pdf(
            r_material.get(), r_condition.get(), r_keyword.get(),
            r_artifact_type.get(), get_month_num(), r_artifact_name.get(),
            r_year.get(), r_project.get(), r_exc_site.get(), r_site_code.get())),
        ("📥  Export to Excel", "#185FA5", lambda: export_excel(r_material.get(), r_condition.get(), r_keyword.get())),
    
        ("🖨  Print Report", "#1D9E75", lambda: print_report(
            r_material.get(), r_condition.get(), r_keyword.get(), selected_columns=get_selected_cols())),
        ("📊  Statistical Analysis Report", "#6C3483", lambda: generate_summary_analytics_report(
            r_year.get(), r_project.get(), r_exc_site.get(), r_material.get(),
            r_artifact_type.get(), get_month_num(), include_monthly=chart_monthly.get(),
            include_type=chart_type.get(), include_material=chart_material.get(),
            include_site=chart_site.get(), include_crosstab=chart_crosstab.get())),
        ("📤  Import from Excel", "#854F0B", lambda: import_excel(tree)),
        ("📈  Analysis Report (Year/Site)", "#B8860B", lambda: generate_analysis_pdf(
            r_year.get(), r_project.get(), r_exc_site.get(), r_site_code.get())),
        ("   Spell Checker", "#E74C3C", lambda: check_spelling(root)),
        ("📋  Annual Report", "#2980B9", lambda: generate_annual_report(root)),
        (" 🔄  Refresh Filters", "#5F5E5A", refresh_filter_options),
        ("🗺  Dept Report (Landscape)", "#27ae60", lambda: generate_dept_landscape_report(
            r_year.get(), r_project.get(), r_exc_site.get())),
        ("✖  Clear All Filters", "#A32D2D", clear_report_filters),
        ("🌐  CIDOC-CRM Export (JSON/XML)", "#1A5276", lambda: export_cidoc_crm(root)),
    ]

    for idx, (label, bg, command) in enumerate(btn_defs):
        row = idx
        btn = tk.Button(btn_fixed, text=label, bg=bg, fg="white", font=BTN_FONT,
                        command=command, width=26)
        btn.grid(row=row, column=0, padx=6, pady=6, sticky="ew")

    # ======== TAB 3 - DEPT REPORT ========
    tab_dept = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_dept, text=" Dept Report ")

    tk.Label(tab_dept, text="DEPARTMENT ARCHAEOLOGY REPORT",
             font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=8)

    dept_rf = tk.Frame(tab_dept, bg="#f0f0f0")
    dept_rf.pack(padx=20, pady=6, fill="x")

    tk.Label(dept_rf, text="Year:", bg="#f0f0f0").grid(row=0, column=0, sticky="w", pady=5)
    dept_year = tk.StringVar(value="All")
    dept_year_combo = ttk.Combobox(dept_rf, textvariable=dept_year, width=20, height=10, values=["All"])
    dept_year_combo.grid(row=0, column=1, padx=10)

    tk.Label(dept_rf, text="Project:", bg="#f0f0f0").grid(row=0, column=2, sticky="w", pady=5, padx=(20,0))
    dept_project = tk.StringVar(value="All")
    dept_project_combo = ttk.Combobox(dept_rf, textvariable=dept_project, width=20, height=10, values=["All"])
    dept_project_combo.grid(row=0, column=3, padx=10)

    tk.Label(dept_rf, text="Excavation Site:", bg="#f0f0f0").grid(row=1, column=0, sticky="w", pady=5)
    dept_exc_site = tk.StringVar(value="All")
    dept_exc_site_combo = ttk.Combobox(dept_rf, textvariable=dept_exc_site, width=45, height=10, values=["All"])
    dept_exc_site_combo.grid(row=1, column=1, padx=10)

    tk.Label(dept_rf, text="Report Type:", bg="#f0f0f0").grid(row=2, column=0, sticky="w", pady=12)
    report_type = tk.StringVar(value="Descriptive List of Remaining Artifacts")
    report_type_combo = ttk.Combobox(dept_rf, textvariable=report_type, width=70, height=6, state="readonly", values=[
        "Descriptive List of Remaining Artifacts",
        "According to regulation 15(1)-C",
        "Register of Reburied Artifacts After Recording",
        "Summary of Remaining Artifacts"
    ])
    report_type_combo.grid(row=2, column=1, columnspan=3, sticky="w", padx=10)

    def refresh_dept_filters():
        dept_year_combo["values"]    = get_filter_options("year")
        dept_project_combo["values"] = get_filter_options("project")
        dept_exc_site_combo["values"]= get_filter_options("excavation_site")
    refresh_dept_filters()

    def generate_selected_dept_report():
        selected = report_type.get()
        y, p, e = dept_year.get(), dept_project.get(), dept_exc_site.get()
        if selected == "Descriptive List of Remaining Artifacts":
            generate_dept_landscape_report(y, p, e)
        elif selected == "According to regulation 15(1)-C":
            generate_form04_report(y, p, e)
        elif selected == "Register of Reburied Artifacts After Recording":
            generate_reburied_report(y, p, e)
        elif selected == "Summary of Remaining Artifacts":
            generate_type_summary_report(y, p, e)

    def export_selected_dept_word():
        selected = report_type.get()
        y, p, e = dept_year.get(), dept_project.get(), dept_exc_site.get()
        if selected == "Descriptive List of Remaining Artifacts":
            generate_dept_word_report(y, p, e)
        elif selected == "According to regulation 15(1)-C":
            generate_form04_word_report(y, p, e)
        elif selected == "Register of Reburied Artifacts After Recording":
            generate_reburied_word_report(y, p, e)
        elif selected == "Summary of Remaining Artifacts":
            generate_type_summary_word_report(y, p, e)

    def export_selected_dept_excel():
        selected = report_type.get()
        y, p, e = dept_year.get(), dept_project.get(), dept_exc_site.get()
        generate_dept_excel_report(selected, y, p, e)

    dept_btn_f = tk.Frame(tab_dept, bg="#f0f0f0")
    dept_btn_f.pack(pady=16)

    tk.Button(dept_btn_f, text="📄  Generate PDF Report", width=30, bg="#27ae60", fg="white",
              font=("Arial", 10, "bold"), command=generate_selected_dept_report).pack(pady=4)
    tk.Button(dept_btn_f, text="📝  Export to Word (.docx)", width=30, bg="#2E86C1", fg="white",
              font=("Arial", 10, "bold"), command=export_selected_dept_word).pack(pady=4)
    tk.Button(dept_btn_f, text="📊  Export to Excel (.xlsx)", width=30, bg="#1D8348", fg="white",
              font=("Arial", 10, "bold"), command=export_selected_dept_excel).pack(pady=4)
    tk.Button(dept_btn_f, text="🔄  Refresh Filters", width=30, bg="#5F5E5A", fg="white",
              font=("Arial", 10), command=refresh_dept_filters).pack(pady=4)

    # ======== TAB - SETTINGS (groups Backup / Audit Log / Users / Data Manager / DB Maintenance) ========
    tab_settings = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_settings, text=" ⚙ Settings ")
    settings_notebook = ttk.Notebook(tab_settings)
    settings_notebook.pack(fill="both", expand=True, padx=6, pady=6)

    # ======== TAB 4 - BACKUP ========
    tab3 = tk.Frame(settings_notebook, bg="#f0f0f0")
    settings_notebook.add(tab3, text="  💾 Backup  ")
    tk.Label(tab3, text="Data Backup & Restore", font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=10)
    try:
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM artifacts")
        art_count = cursor.fetchone()[0]
        conn.close()
        db_size = f"{os.path.getsize(DB_PATH)/1024:.1f} KB"
    except:
        art_count = 0
        db_size = "0 KB"
    stats_f = tk.Frame(tab3, bg="#E6F1FB", relief="ridge", bd=1)
    stats_f.pack(padx=20, pady=5, fill="x")
    tk.Label(stats_f, text=f"Total Artifacts: {art_count}  |  DB Size: {db_size}  |  Backup: {BACKUP_FOLDER}",
             bg="#E6F1FB", font=("Arial", 10)).pack(pady=8)

    backup_btns = tk.Frame(tab3, bg="#f0f0f0")
    backup_btns.pack(pady=10)
    tk.Button(backup_btns, text="Create Backup Now", width=18, bg="#3B6D11", fg="white",
              command=lambda: [do_auto_backup(), load_backups(b_tree)]).pack(side="left", padx=5)
    tk.Button(backup_btns, text="Save Backup As...", width=18, bg="#185FA5", fg="white",
              command=lambda: do_manual_backup()).pack(side="left", padx=5)
    tk.Button(backup_btns, text="Restore from File...", width=18, bg="#854F0B", fg="white",
              command=lambda: do_restore()).pack(side="left", padx=5)
    b_cols = ("Date & Time", "File Name", "Size")
    b_tree = ttk.Treeview(tab3, columns=b_cols, show="headings", height=10)
    for col in b_cols:
        b_tree.heading(col, text=col)
    b_tree.column("Date & Time", width=160)
    b_tree.column("File Name", width=300)
    b_tree.column("Size", width=80)
    b_tree.pack(fill="both", expand=True, padx=15, pady=5)
    bb_f = tk.Frame(tab3, bg="#f0f0f0")
    bb_f.pack(pady=5)
    tk.Button(bb_f, text="Restore Selected", bg="#854F0B", fg="white",
              command=lambda: restore_selected_backup(b_tree)).pack(side="left", padx=5)
    tk.Button(bb_f, text="Delete Selected", bg="#A32D2D", fg="white",
              command=lambda: delete_selected_backup(b_tree)).pack(side="left", padx=5)
    tk.Button(bb_f, text="Refresh", bg="#5F5E5A", fg="white",
              command=lambda: load_backups(b_tree)).pack(side="left", padx=5)
    load_backups(b_tree)

    # ======== TAB 5 - AUDIT LOG ========
    tab4 = tk.Frame(settings_notebook, bg="#f0f0f0")
    settings_notebook.add(tab4, text="  🔒 Audit Log  ")
    tk.Label(tab4, text="Audit Log", font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=10)
    log_cols = ("Timestamp", "Username", "Action", "Details")
    log_tree = ttk.Treeview(tab4, columns=log_cols, show="headings", height=20)
    for col in log_cols:
        log_tree.heading(col, text=col)
    log_tree.column("Timestamp", width=150)
    log_tree.column("Username", width=120)
    log_tree.column("Action", width=130)
    log_tree.column("Details", width=400)
    log_vsb = ttk.Scrollbar(tab4, orient="vertical", command=log_tree.yview)
    log_tree.configure(yscrollcommand=log_vsb.set)
    log_tree.pack(fill="both", expand=True, padx=15, pady=5)
    log_vsb.pack(side="right", fill="y")

    def load_audit_log():
        for row in log_tree.get_children():
            log_tree.delete(row)
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT timestamp, username, action, details FROM audit_log ORDER BY id DESC")
        for row in cursor.fetchall():
            log_tree.insert("", "end", values=row)
        conn.close()

    tk.Button(tab4, text="Refresh Log", bg="#185FA5", fg="white", command=load_audit_log).pack(pady=5)
    load_audit_log()

    # ======== TAB 6 - USERS ========
    if current_user["role"] == "admin":
        tab5 = tk.Frame(settings_notebook, bg="#f0f0f0")
        settings_notebook.add(tab5, text="  👤 Users  ")
        tk.Label(tab5, text="User Management", font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=10)
        u_cols = ("ID", "Username", "Role")
        u_tree = ttk.Treeview(tab5, columns=u_cols, show="headings", height=10)
        for col in u_cols:
            u_tree.heading(col, text=col)
        u_tree.column("ID", width=50)
        u_tree.column("Username", width=200)
        u_tree.column("Role", width=150)
        u_tree.pack(padx=15, pady=5)

        def load_users():
            for row in u_tree.get_children():
                u_tree.delete(row)
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT id, username, role FROM users")
            for row in cursor.fetchall():
                u_tree.insert("", "end", values=row)
            conn.close()

        def add_user():
            win = tk.Toplevel()
            win.title("Add New User")
            win.geometry("350x280")
            win.configure(bg="#f0f0f0")
            tk.Label(win, text="Add New User", font=("Arial", 12, "bold"),
                     bg="#185FA5", fg="white").pack(fill="x", pady=5)
            frame = tk.Frame(win, bg="#f0f0f0")
            frame.pack(padx=20, pady=10)
            tk.Label(frame, text="Username:", bg="#f0f0f0").grid(row=0, column=0, sticky="w", pady=5)
            new_user = tk.StringVar()
            nu_e = tk.Entry(frame, textvariable=new_user, width=20)
            nu_e.grid(row=0, column=1, padx=10)
            add_context_menu(nu_e)
            tk.Label(frame, text="Password:", bg="#f0f0f0").grid(row=1, column=0, sticky="w", pady=5)
            new_pass = tk.StringVar()
            np_e = tk.Entry(frame, textvariable=new_pass, show="*", width=20)
            np_e.grid(row=1, column=1, padx=10)
            add_context_menu(np_e)
            tk.Label(frame, text="Role:", bg="#f0f0f0").grid(row=2, column=0, sticky="w", pady=5)
            new_role = tk.StringVar(value="viewer")
            ttk.Combobox(frame, textvariable=new_role, width=17,
                         values=["admin","editor","viewer"]).grid(row=2, column=1, padx=10)

            def save_new_user():
                if not new_user.get() or not new_pass.get():
                    messagebox.showwarning("Warning", "Please fill all fields!")
                    return
                hashed = bcrypt.hashpw(new_pass.get().encode(), bcrypt.gensalt()).decode()
                conn = get_connection()
                cursor = conn.cursor()
                try:
                    cursor.execute("INSERT INTO users (username, password, role) VALUES (?,?,?)",
                                  (new_user.get(), hashed, new_role.get()))
                    conn.commit()
                    log_action("USER_ADDED", f"New user: {new_user.get()}")
                    messagebox.showinfo("Success!", "User added!")
                    load_users()
                    win.destroy()
                except:
                    messagebox.showerror("Error", "Username already exists!")
                conn.close()

            tk.Button(frame, text="Save User", command=save_new_user,
                      bg="#185FA5", fg="white", width=15).grid(row=3, column=0, columnspan=2, pady=15)

        def delete_user():
            selected = u_tree.selection()
            if not selected:
                messagebox.showwarning("Warning", "Please select a user!")
                return
            item = u_tree.item(selected[0])
            username = item["values"][1]
            if username == "admin":
                messagebox.showerror("Error", "Cannot delete admin user!")
                return
            if messagebox.askyesno("Confirm", f"Delete user: {username}?"):
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("DELETE FROM users WHERE username=?", (username,))
                conn.commit()
                conn.close()
                log_action("USER_DELETED", f"Deleted: {username}")
                load_users()

        u_btn_f = tk.Frame(tab5, bg="#f0f0f0")
        u_btn_f.pack(pady=5)
        tk.Button(u_btn_f, text="+ Add User", bg="#3B6D11", fg="white", command=add_user).pack(side="left", padx=5)
        tk.Button(u_btn_f, text="Delete User", bg="#A32D2D", fg="white", command=delete_user).pack(side="left", padx=5)
        tk.Button(u_btn_f, text="Refresh", bg="#5F5E5A", fg="white", command=load_users).pack(side="left", padx=5)

        def change_password_selected():
            sel = u_tree.selection()
            uname = u_tree.item(sel[0])["values"][1] if sel else current_user["username"]
            _change_password_dialog(uname)

        tk.Button(u_btn_f, text="🔑 Change Password", bg="#854F0B", fg="white",
                  command=change_password_selected).pack(side="left", padx=5)
        load_users()

    # ── Change Password (accessible from top bar for all users) ───────────────
    def _change_password_dialog(target_username=None):
        uname = target_username or current_user["username"]
        dlg = tk.Toplevel(root)
        dlg.title(f"Change Password — {uname}")
        dlg.geometry("380x300")
        dlg.configure(bg="#f0f0f0")
        dlg.resizable(False, False)
        dlg.grab_set()

        tk.Label(dlg, text=f"🔑  Change Password — {uname}",
                 font=("Arial",11,"bold"), bg="#854F0B", fg="white").pack(fill="x", pady=0)

        cf = tk.Frame(dlg, bg="#f0f0f0"); cf.pack(padx=20, pady=12, fill="both")
        LBOLD = ("Arial",9,"bold")

        # Only admins can change others' passwords without old-password check
        is_self = (uname == current_user["username"])

        if is_self or current_user["role"] != "admin":
            tk.Label(cf, text="Current Password:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(4,1))
            old_pw = tk.StringVar()
            old_e = tk.Entry(cf, textvariable=old_pw, show="*", width=32)
            old_e.pack(fill="x"); add_context_menu(old_e)
        else:
            old_pw = None

        tk.Label(cf, text="New Password:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(8,1))
        new_pw = tk.StringVar()
        new_e = tk.Entry(cf, textvariable=new_pw, show="*", width=32)
        new_e.pack(fill="x"); add_context_menu(new_e)

        tk.Label(cf, text="Confirm New Password:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        conf_pw = tk.StringVar()
        conf_e = tk.Entry(cf, textvariable=conf_pw, show="*", width=32)
        conf_e.pack(fill="x"); add_context_menu(conf_e)

        # Password strength indicator
        strength_lbl = tk.Label(cf, text="", bg="#f0f0f0", font=("Arial",8,"italic"))
        strength_lbl.pack(anchor="w", pady=(2,0))

        def check_strength(*_):
            pw = new_pw.get()
            score = sum([len(pw) >= 8, any(c.isupper() for c in pw),
                         any(c.islower() for c in pw), any(c.isdigit() for c in pw),
                         any(c in "!@#$%^&*()_+-=[]{}|;:,.<>?" for c in pw)])
            labels = ["","⚠ Very Weak","⚠ Weak","🟡 Fair","✅ Strong","✅ Very Strong"]
            colors = ["","#E74C3C","#E67E22","#B7950B","#1E8449","#117A65"]
            strength_lbl.config(text=labels[score], fg=colors[score])
        new_pw.trace_add("write", check_strength)

        err_lbl = tk.Label(cf, text="", bg="#f0f0f0", fg="#A32D2D", font=("Arial",8))
        err_lbl.pack(anchor="w")

        def do_change():
            npw = new_pw.get()
            cpw = conf_pw.get()

            if old_pw is not None:
                if not verify_user_password(uname, old_pw.get()):
                    err_lbl.config(text="❌ Current password is incorrect.")
                    return

            if len(npw) < 6:
                err_lbl.config(text="❌ New password must be at least 6 characters.")
                return
            if npw != cpw:
                err_lbl.config(text="❌ New passwords do not match.")
                return

            hashed = bcrypt.hashpw(npw.encode(), bcrypt.gensalt()).decode()
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("UPDATE users SET password=? WHERE username=?", (hashed, uname))
            conn.commit(); conn.close()
            log_action("PASSWORD_CHANGE", f"Password changed for: {uname}")
            messagebox.showinfo("✅ Done", f"Password changed successfully for '{uname}'!")
            dlg.destroy()

        tk.Button(cf, text="🔑  Change Password", command=do_change,
                  bg="#854F0B", fg="white", font=("Arial",10,"bold"), width=22).pack(pady=10)
        if is_self:
            old_e.focus_set()
        else:
            new_e.focus_set()
        dlg.bind("<Return>", lambda e: do_change())
    if current_user["role"] == "admin":
        tab_ddm = tk.Frame(settings_notebook, bg="#f0f0f0")
        settings_notebook.add(tab_ddm, text="  🗂 Data Manager  ")

        # ── Title ─────────────────────────────────────────────────────────────
        tk.Label(tab_ddm, text="Dropdown Data Manager — Edit, Replace & Clean Values",
                 font=("Arial", 12, "bold"), bg="#f0f0f0", fg="#1A5276").pack(pady=(8,4))

        # ── Top controls ──────────────────────────────────────────────────────
        ddm_top = tk.Frame(tab_ddm, bg="#f0f0f0", relief="groove", bd=1)
        ddm_top.pack(fill="x", padx=12, pady=(0,6))

        DD_TABLES = [
            ("Year",             "dd_years",        "year"),
            ("Project Name",     "dd_projects",     "project"),
            ("Excavation Site",  "dd_exc_sites",    "excavation_site"),
            ("Site Code",        "dd_site_codes",   "site_code"),
            ("Artifact Type",    "dd_types",        "coin_type"),
            ("Material",         "materials",       "material"),
            ("Color",            "dd_colors",       "color"),
            ("Condition",        "dd_conditions",   "condition"),
            ("Storage Location", "dd_storages",     "storage"),
            ("Researcher",       "dd_researchers",  "researcher"),
            ("Data Entry",       "dd_data_entries", "data_entry"),
        ]

        # Row 0: Field selector + Case normalise
        tk.Label(ddm_top, text="Select Field:", bg="#f0f0f0",
                 font=("Arial",9,"bold")).grid(row=0, column=0, sticky="w", padx=8, pady=6)
        dd_field_var = tk.StringVar(value=DD_TABLES[0][0])
        dd_field_combo = ttk.Combobox(ddm_top, textvariable=dd_field_var,
                                      values=[d[0] for d in DD_TABLES],
                                      width=20, state="readonly")
        dd_field_combo.grid(row=0, column=1, padx=6, pady=6, sticky="w")

        tk.Label(ddm_top, text="Normalise Case:", bg="#f0f0f0",
                 font=("Arial",9,"bold")).grid(row=0, column=2, sticky="w", padx=(20,4), pady=6)
        norm_var = tk.StringVar(value="Title Case")
        ttk.Combobox(ddm_top, textvariable=norm_var, width=14, state="readonly",
                     values=["Title Case","UPPER CASE","lower case","Sentence case"]
                     ).grid(row=0, column=3, padx=6, pady=6, sticky="w")

        # Row 1: Find & Replace bar
        tk.Label(ddm_top, text="Find (exact):", bg="#f0f0f0",
                 font=("Arial",9,"bold")).grid(row=1, column=0, sticky="w", padx=8, pady=4)
        find_var = tk.StringVar()
        find_entry = tk.Entry(ddm_top, textvariable=find_var, width=28)
        find_entry.grid(row=1, column=1, padx=6, pady=4, sticky="w")

        tk.Label(ddm_top, text="Replace with:", bg="#f0f0f0",
                 font=("Arial",9,"bold")).grid(row=1, column=2, sticky="w", padx=(20,4), pady=4)
        replace_var = tk.StringVar()
        replace_entry = tk.Entry(ddm_top, textvariable=replace_var, width=28)
        replace_entry.grid(row=1, column=3, padx=6, pady=4, sticky="w")

        # ── Batch Replace trigger button in TOP bar ───────────────────────────
        tk.Button(ddm_top, text="🔁 Replace", bg="#2E86C1", fg="white",
                  font=("Arial",9,"bold"),
                  command=lambda: _run_batch_replace()
                  ).grid(row=1, column=4, padx=8, pady=4)

        def _run_batch_replace():
            find_v    = find_var.get().strip()
            replace_v = replace_var.get().strip()
            if not find_v:
                messagebox.showwarning("Warning", "Enter a value in the 'Find' field.")
                return
            tbl, lbl, art_col = get_current_table()
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute(f"SELECT id, name FROM {tbl} WHERE name=?", (find_v,))
            dd_rows = cursor.fetchall()
            art_count = 0
            if art_col:
                cursor.execute(
                    f"SELECT COUNT(*) FROM artifacts WHERE {art_col}=?", (find_v,))
                art_count = cursor.fetchone()[0]
            conn.close()
            if not dd_rows and art_count == 0:
                messagebox.showwarning("Not Found",
                    f"'{find_v}' not found in {lbl} or any artifact.\n"
                    "Make sure you type the EXACT value (case-sensitive).")
                return
            confirm_msg = (
                f"BATCH REPLACE:\n\n"
                f"  Find:    '{find_v}'\n"
                f"  Replace: '{replace_v}'\n\n"
                f"  Dropdown matches: {len(dd_rows)}\n"
                f"  Artifacts affected: {art_count}\n\nProceed?"
            )
            if not messagebox.askyesno("Confirm Batch Replace", confirm_msg):
                return
            conn = get_connection()
            cursor = conn.cursor()
            for row_id, _ in dd_rows:
                cursor.execute(f"UPDATE {tbl} SET name=? WHERE id=?", (replace_v, row_id))
            if art_col and art_count > 0:
                cursor.execute(
                    f"UPDATE artifacts SET {art_col}=? WHERE {art_col}=?",
                    (replace_v, find_v))
            conn.commit()
            conn.close()
            log_action("DD_BATCH_REPLACE",
                       f"'{find_v}' → '{replace_v}' in {tbl} ({art_count} artifacts)")
            find_var.set("")
            replace_var.set("")
            load_ddm_list()
            messagebox.showinfo("Done ✓",
                f"Replaced '{find_v}' → '{replace_v}'\n{art_count} artifact(s) updated.")

        find_entry.bind("<Return>", lambda e: replace_entry.focus_set())
        replace_entry.bind("<Return>", lambda e: _run_batch_replace())

        # ── List frame ────────────────────────────────────────────────────────
        ddm_mid = tk.Frame(tab_ddm, bg="#f0f0f0")
        ddm_mid.pack(fill="both", expand=True, padx=12, pady=2)
        ddm_mid.grid_rowconfigure(0, weight=1)
        ddm_mid.grid_columnconfigure(0, weight=1)

        # Left: value list
        list_frame = tk.Frame(ddm_mid, bg="#f0f0f0")
        list_frame.grid(row=0, column=0, sticky="nsew", padx=(0,6))
        list_frame.grid_rowconfigure(0, weight=1)
        list_frame.grid_columnconfigure(0, weight=1)
        ddm_mid.grid_columnconfigure(0, weight=3)

        ddm_vsb = ttk.Scrollbar(list_frame, orient="vertical")
        ddm_tree = ttk.Treeview(
            list_frame,
            columns=("ID", "Current Value", "Artifacts"),
            show="headings",
            yscrollcommand=ddm_vsb.set,
            selectmode="extended",   # multi-select with Ctrl/Shift
            height=18,
        )
        ddm_vsb.configure(command=ddm_tree.yview)
        ddm_tree.heading("ID",            text="ID")
        ddm_tree.heading("Current Value", text="Current Value  (click to select)")
        ddm_tree.heading("Artifacts",     text="# Artifacts")
        ddm_tree.column("ID",            width=45,  anchor="center", stretch=False)
        ddm_tree.column("Current Value", width=360, anchor="w")
        ddm_tree.column("Artifacts",     width=80,  anchor="center", stretch=False)
        ddm_tree.grid(row=0, column=0, sticky="nsew")
        ddm_vsb.grid(row=0, column=1, sticky="ns")

        ddm_tree.tag_configure("unused",  background="#FEF9E7", foreground="#7B241C")
        ddm_tree.tag_configure("used",    background="#EBF5FB", foreground="#1A5276")
        ddm_tree.tag_configure("heavy",   background="#D5F5E3", foreground="#1E6B3A")
        ddm_tree.tag_configure("selected_hi", background="#2E86C1", foreground="white")

        # Right: inline edit + preview panel
        right_frame = tk.LabelFrame(ddm_mid, text=" ✏️  Edit Selected Value ",
                                    bg="#f0f0f0", font=("Arial",9,"bold"),
                                    fg="#1A5276", relief="groove")
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6,0))
        ddm_mid.grid_columnconfigure(1, weight=2)

        tk.Label(right_frame, text="Selected value:", bg="#f0f0f0",
                 font=("Arial",8,"italic"), fg="#555").pack(anchor="w", padx=10, pady=(10,0))
        old_val_lbl = tk.Label(right_frame, text="—", bg="#EBF5FB",
                               font=("Arial",10,"bold"), fg="#1A5276",
                               wraplength=280, justify="left", relief="sunken", bd=1)
        old_val_lbl.pack(fill="x", padx=10, pady=4)

        tk.Label(right_frame, text="New value:", bg="#f0f0f0",
                 font=("Arial",9,"bold")).pack(anchor="w", padx=10, pady=(8,0))
        new_val_var = tk.StringVar()
        new_val_entry = tk.Entry(right_frame, textvariable=new_val_var,
                                 font=("Arial",11), width=30)
        new_val_entry.pack(fill="x", padx=10, pady=4)

        affected_lbl = tk.Label(right_frame, text="", bg="#f0f0f0",
                                font=("Arial",8,"italic"), fg="#555", wraplength=280, justify="left")
        affected_lbl.pack(anchor="w", padx=10)

        def on_tree_select(event=None):
            # Small delay to let Treeview update selection first
            ddm_tree.after(50, _do_update_panel)

        def _do_update_panel():
            sel = ddm_tree.selection()
            if not sel:
                old_val_lbl.config(text="—")
                new_val_var.set("")
                affected_lbl.config(text="")
                return
            if len(sel) == 1:
                vals = ddm_tree.item(sel[0])["values"]
                old_v   = str(vals[1])
                art_cnt = int(vals[2]) if vals[2] else 0
                old_val_lbl.config(text=old_v)
                new_val_var.set(old_v)
                new_val_entry.focus_set()
                new_val_entry.select_range(0, "end")
                affected_lbl.config(
                    text=f"✏ Used in {art_cnt} artifact(s).\nSave will update ALL of them.")
            else:
                old_val_lbl.config(text=f"({len(sel)} items selected)")
                new_val_var.set("")
                try:
                    total = sum(int(ddm_tree.item(s)["values"][2]) for s in sel)
                except:
                    total = 0
                affected_lbl.config(
                    text=f"Total {total} artifact(s) will be affected.\n"
                         f"Use 'Normalise Case' or 'Batch Replace' to update all.")

        ddm_tree.bind("<<TreeviewSelect>>", on_tree_select)
        ddm_tree.bind("<Button-1>",         lambda e: ddm_tree.after(80, _do_update_panel))
        ddm_tree.bind("<Double-Button-1>",  lambda e: (ddm_tree.after(80, _do_update_panel),
                                                        new_val_entry.focus_set()))

        def get_current_table():
            label = dd_field_var.get()
            for lbl, tbl, art_col in DD_TABLES:
                if lbl == label:
                    return tbl, lbl, art_col
            return DD_TABLES[0]

        def load_ddm_list(*_):
            for r in ddm_tree.get_children():
                ddm_tree.delete(r)
            tbl, _, art_col = get_current_table()
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute(f"SELECT id, name FROM {tbl} ORDER BY name")
            rows = cursor.fetchall()
            for row_id, val in rows:
                use_count = 0
                if art_col:
                    cursor.execute(
                        f"SELECT COUNT(*) FROM artifacts WHERE {art_col}=?", (val,))
                    use_count = cursor.fetchone()[0]
                if use_count == 0:
                    tag = "unused"
                elif use_count >= 10:
                    tag = "heavy"
                else:
                    tag = "used"
                ddm_tree.insert("", "end", values=(row_id, val, use_count), tags=(tag,))
            conn.close()
            old_val_lbl.config(text="—")
            new_val_var.set("")
            affected_lbl.config(text="")

        dd_field_combo.bind("<<ComboboxSelected>>", load_ddm_list)
        load_ddm_list()

        # ── Action: Save single edit ──────────────────────────────────────────
        def ddm_save_edit():
            sel = ddm_tree.selection()
            if not sel or len(sel) != 1:
                messagebox.showwarning("Warning",
                    "Select exactly ONE value to edit.\n"
                    "For multiple, use Normalise or Batch Replace.")
                return
            vals    = ddm_tree.item(sel[0])["values"]
            row_id  = vals[0]
            old_v   = str(vals[1])
            new_v   = new_val_var.get().strip()
            if not new_v:
                messagebox.showwarning("Warning", "New value cannot be empty.")
                return
            if new_v == old_v:
                messagebox.showinfo("No change", "Value is the same — nothing to update.")
                return
            tbl, lbl, art_col = get_current_table()
            art_count = int(vals[2])
            confirm_msg = (
                f"Change:\n  '{old_v}'  →  '{new_v}'\n\n"
                f"This will also update {art_count} artifact(s) that use this value."
            )
            if not messagebox.askyesno("Confirm Edit", confirm_msg):
                return
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute(f"UPDATE {tbl} SET name=? WHERE id=?", (new_v, row_id))
            if art_col:
                cursor.execute(
                    f"UPDATE artifacts SET {art_col}=? WHERE {art_col}=?", (new_v, old_v))
            conn.commit()
            conn.close()
            log_action("DD_EDIT", f"'{old_v}' → '{new_v}' in {tbl} ({art_count} artifacts)")
            load_ddm_list()
            messagebox.showinfo("Saved ✓",
                f"'{old_v}'  →  '{new_v}'\n{art_count} artifact(s) updated.")

        # ── Action: Batch Replace (Find & Replace) ────────────────────────────
        def ddm_batch_replace():
            _run_batch_replace()

        # ── Action: Delete selected ───────────────────────────────────────────
        def ddm_delete_selected():
            sel = ddm_tree.selection()
            if not sel:
                messagebox.showwarning("Warning", "Select value(s) to delete.")
                return
            tbl, lbl, art_col = get_current_table()
            to_delete = []
            total_art = 0
            for s in sel:
                v = ddm_tree.item(s)["values"]
                to_delete.append((v[0], str(v[1]), int(v[2])))
                total_art += int(v[2])
            names = "\n".join(f"  • {d[1]} ({d[2]} artifacts)" for d in to_delete)
            msg = (f"Delete {len(to_delete)} value(s) from {lbl}?\n\n"
                   f"{names}\n\n"
                   f"Total {total_art} artifact(s) will have this field cleared.")
            if not messagebox.askyesno("Confirm Delete", msg):
                return
            conn = get_connection()
            cursor = conn.cursor()
            for row_id, val, cnt in to_delete:
                cursor.execute(f"DELETE FROM {tbl} WHERE id=?", (row_id,))
                if art_col and cnt > 0:
                    cursor.execute(
                        f"UPDATE artifacts SET {art_col}='' WHERE {art_col}=?", (val,))
            conn.commit()
            conn.close()
            log_action("DD_DELETE",
                       f"Deleted {len(to_delete)} values from {tbl}")
            load_ddm_list()

        # ── Action: Normalise case ────────────────────────────────────────────
        def ddm_normalise_selected():
            sel   = ddm_tree.selection()
            items = sel if sel else ddm_tree.get_children()
            if not items:
                return
            tbl, lbl, art_col = get_current_table()
            mode = norm_var.get()
            conn = get_connection()
            cursor = conn.cursor()
            changed = 0
            for item in items:
                vals    = ddm_tree.item(item)["values"]
                row_id  = vals[0]
                old_v   = str(vals[1])
                if mode == "Title Case":
                    new_v = old_v.title()
                elif mode == "UPPER CASE":
                    new_v = old_v.upper()
                elif mode == "lower case":
                    new_v = old_v.lower()
                elif mode == "Sentence case":
                    s = old_v.lower()
                    new_v = s[0].upper() + s[1:] if s else s
                else:
                    new_v = old_v
                if new_v != old_v:
                    cursor.execute(f"UPDATE {tbl} SET name=? WHERE id=?", (new_v, row_id))
                    if art_col:
                        cursor.execute(
                            f"UPDATE artifacts SET {art_col}=? WHERE {art_col}=?",
                            (new_v, old_v))
                    changed += 1
            conn.commit()
            conn.close()
            log_action("DD_NORMALISE", f"{changed} values → {mode} in {tbl}")
            load_ddm_list()
            messagebox.showinfo("Done ✓", f"{changed} value(s) normalised to {mode}.")

        # ── Action: Sync from artifacts ───────────────────────────────────────
        def ddm_sync_from_db():
            _sync_dd_from_artifacts()
            load_ddm_list()
            messagebox.showinfo("Done ✓", "Dropdown values synced from artifact database.")

        # ── Inline edit button ────────────────────────────────────────────────
        save_btn = tk.Button(right_frame, text="💾  Save Edit  (updates all artifacts)",
                             command=ddm_save_edit,
                             bg="#1E8449", fg="white",
                             font=("Arial",10,"bold"), cursor="hand2")
        save_btn.pack(fill="x", padx=10, pady=(12,4))

        # Bind Enter key in new_val_entry to save
        new_val_entry.bind("<Return>", lambda e: ddm_save_edit())

        # Divider
        tk.Label(right_frame, text="─"*35, bg="#f0f0f0", fg="#BDC3C7").pack(pady=4)

        # Find & Replace trigger in right panel too
        tk.Label(right_frame, text="Batch Replace (Find → Replace above):",
                 bg="#f0f0f0", font=("Arial",8,"italic"), fg="#555").pack(anchor="w", padx=10)
        tk.Button(right_frame, text="🔁  Run Batch Replace",
                  command=ddm_batch_replace,
                  bg="#2E86C1", fg="white",
                  font=("Arial",9,"bold"), cursor="hand2").pack(fill="x", padx=10, pady=4)

        # ── Bottom button bar ─────────────────────────────────────────────────
        ddm_btn_f = tk.Frame(tab_ddm, bg="#f0f0f0")
        ddm_btn_f.pack(pady=(4,2))

        BTN = dict(fg="white", width=18, font=("Arial",9))
        tk.Button(ddm_btn_f, text="🔄 Refresh",
                  bg="#5F5E5A", command=load_ddm_list, **BTN).pack(side="left", padx=3)
        tk.Button(ddm_btn_f, text="🔡 Normalise Case",
                  bg="#6C3483", command=ddm_normalise_selected, **BTN).pack(side="left", padx=3)
        tk.Button(ddm_btn_f, text="🗑️  Delete Selected",
                  bg="#922B21", command=ddm_delete_selected, **BTN).pack(side="left", padx=3)
        tk.Button(ddm_btn_f, text="⬆️  Sync from DB",
                  bg="#117A65", command=ddm_sync_from_db, **BTN).pack(side="left", padx=3)

        # Legend
        legend = tk.Frame(tab_ddm, bg="#f0f0f0")
        legend.pack(pady=(0,6))
        for color, text in [("#FEF9E7","🔴 0 artifacts — safe to delete"),
                             ("#EBF5FB","🔵 1–9 artifacts"),
                             ("#D5F5E3","🟢 10+ artifacts")]:
            tk.Label(legend, text=text, bg=color, font=("Arial",8),
                     relief="solid", bd=1, padx=6).pack(side="left", padx=4)
        tk.Label(legend,
                 text="  Ctrl+Click / Shift+Click = multi-select  |  "
                      "Double-click = jump to edit box",
                 bg="#f0f0f0", font=("Arial",8,"italic"), fg="#555").pack(side="left", padx=8)

    # ======== TAB - TRANSFERS / LOANS ========
    tab_tr = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_tr, text=" Transfers ")

    tk.Label(tab_tr, text="Artifact Transfer & Loan Register",
             font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=8)

    # ── Filter bar ────────────────────────────────────────────────────────────
    tr_filter = tk.Frame(tab_tr, bg="#f0f0f0")
    tr_filter.pack(fill="x", padx=10, pady=4)

    tk.Label(tr_filter, text="Status:", bg="#f0f0f0").pack(side="left")
    tr_status_var = tk.StringVar(value="All")
    ttk.Combobox(tr_filter, textvariable=tr_status_var, width=12,
                 values=["All","Sent","Returned","Permanent"],
                 state="readonly").pack(side="left", padx=4)
    tk.Label(tr_filter, text="Type:", bg="#f0f0f0").pack(side="left")
    tr_type_var = tk.StringVar(value="All")
    ttk.Combobox(tr_filter, textvariable=tr_type_var, width=14,
                 values=["All","Laboratory","Museum","Research Institute","Other"],
                 state="readonly").pack(side="left", padx=4)
    tk.Label(tr_filter, text="Keyword:", bg="#f0f0f0").pack(side="left")
    tr_kw_var = tk.StringVar()
    tr_kw_e = tk.Entry(tr_filter, textvariable=tr_kw_var, width=18)
    tr_kw_e.pack(side="left", padx=4)

    # ── Treeview ──────────────────────────────────────────────────────────────
    tr_cols = ("ID","Reg No","Artifact","Transfer Type","Destination",
               "Purpose","Sent Date","Expected Return","Returned Date",
               "Status","Sent By","Notes")
    tr_frame = tk.Frame(tab_tr)
    tr_frame.pack(fill="both", expand=True, padx=8, pady=4)
    tr_frame.grid_rowconfigure(0, weight=1)
    tr_frame.grid_columnconfigure(0, weight=1)

    tr_vsb = ttk.Scrollbar(tr_frame, orient="vertical")
    tr_hsb = ttk.Scrollbar(tr_frame, orient="horizontal")
    tr_tree = ttk.Treeview(tr_frame, columns=tr_cols, show="headings",
                            yscrollcommand=tr_vsb.set, xscrollcommand=tr_hsb.set, height=16)
    tr_vsb.configure(command=tr_tree.yview)
    tr_hsb.configure(command=tr_tree.xview)
    tr_col_w = {"ID":40,"Reg No":90,"Artifact":130,"Transfer Type":110,
                "Destination":150,"Purpose":130,"Sent Date":90,
                "Expected Return":100,"Returned Date":100,"Status":80,
                "Sent By":100,"Notes":200}
    for c in tr_cols:
        tr_tree.heading(c, text=c)
        tr_tree.column(c, width=tr_col_w.get(c,90), stretch=False)
    tr_tree.grid(row=0, column=0, sticky="nsew")
    tr_vsb.grid(row=0, column=1, sticky="ns")
    tr_hsb.grid(row=1, column=0, sticky="ew")

    # colour pending returns red
    tr_tree.tag_configure("overdue",  background="#FADBD8")
    tr_tree.tag_configure("returned", background="#D5F5E3")
    tr_tree.tag_configure("sent",     background="#FEF9E7")
    tr_tree.tag_configure("permanent",background="#EBF5FB")

    def load_transfers():
        for r in tr_tree.get_children():
            tr_tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        query = """
            SELECT t.id, t.reg_number, a.name_en, t.transfer_type, t.destination,
                   t.purpose, t.sent_date, t.expected_return, t.returned_date,
                   t.status, t.sent_by, t.notes
            FROM transfers t
            LEFT JOIN artifacts a ON t.artifact_id = a.id
            WHERE 1=1
        """
        params = []
        if tr_status_var.get() != "All":
            query += " AND t.status=?"
            params.append(tr_status_var.get())
        if tr_type_var.get() != "All":
            query += " AND t.transfer_type=?"
            params.append(tr_type_var.get())
        if tr_kw_var.get().strip():
            kw = f"%{tr_kw_var.get().strip()}%"
            query += " AND (t.reg_number LIKE ? OR t.destination LIKE ? OR a.name_en LIKE ?)"
            params += [kw, kw, kw]
        query += " ORDER BY t.id DESC"
        cursor.execute(query, params)
        today_str = str(date.today())
        for row in cursor.fetchall():
            status = row[9] or "Sent"
            exp_ret = row[7] or ""
            tag = "sent"
            if status == "Returned":
                tag = "returned"
            elif status == "Permanent":
                tag = "permanent"
            elif exp_ret and exp_ret < today_str and status == "Sent":
                tag = "overdue"
            tr_tree.insert("", "end", values=row, tags=(tag,))
        conn.close()

    def open_send_dialog():
        """Send artifact to lab / museum / research institute"""
        d = tk.Toplevel()
        d.title("Send Artifact")
        d.geometry("520x620")
        d.configure(bg="#f0f0f0")
        tk.Label(d, text="Send Artifact to External Institution",
                 font=("Arial", 11, "bold"), bg="#185FA5", fg="white").pack(fill="x", pady=6)

        cf = tk.Frame(d, bg="#f0f0f0")
        cf.pack(padx=20, pady=10, fill="x")
        LBOLD = ("Arial", 9, "bold")

        def row(label, widget_fn, **kw):
            tk.Label(cf, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
            return widget_fn(cf, **kw)

        # Select artifact by Reg No
        tk.Label(cf, text="Reg Number (search):", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        reg_var = tk.StringVar()
        reg_frame = tk.Frame(cf, bg="#f0f0f0")
        reg_frame.pack(fill="x")
        reg_entry = tk.Entry(reg_frame, textvariable=reg_var, width=30)
        reg_entry.pack(side="left")
        artifact_id_var = tk.IntVar(value=0)
        artifact_name_lbl = tk.Label(reg_frame, text="", bg="#f0f0f0",
                                     fg="#1A5276", font=("Arial",9,"italic"))
        artifact_name_lbl.pack(side="left", padx=8)

        def find_artifact_by_reg(*_):
            art = get_artifact_by_reg(reg_var.get().strip())
            if art:
                artifact_id_var.set(art["id"])
                artifact_name_lbl.config(text=f"✓ {art['name_en'] or '—'}", fg="#1E8449")
            else:
                artifact_id_var.set(0)
                artifact_name_lbl.config(text="Not found", fg="#C0392B")
        reg_entry.bind("<FocusOut>", find_artifact_by_reg)
        reg_entry.bind("<Return>", find_artifact_by_reg)

        tr_type_v = tk.StringVar(value="Laboratory")
        tk.Label(cf, text="Transfer Type:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        ttk.Combobox(cf, textvariable=tr_type_v, width=40, state="readonly",
                     values=["Laboratory","Museum","Research Institute","Other"]).pack(fill="x")

        dest_v = tk.StringVar()
        tk.Label(cf, text="Destination (Institution Name):", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        tk.Entry(cf, textvariable=dest_v, width=45).pack(fill="x")

        purpose_v = tk.StringVar()
        tk.Label(cf, text="Purpose:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        tk.Entry(cf, textvariable=purpose_v, width=45).pack(fill="x")

        sent_v = tk.StringVar(value=str(date.today()))
        tk.Label(cf, text="Sent Date:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        df1 = tk.Frame(cf, bg="#f0f0f0")
        df1.pack(fill="x")
        tk.Entry(df1, textvariable=sent_v, width=20).pack(side="left")
        tk.Button(df1, text="📅", command=lambda: pick_date(sent_v),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        exp_v = tk.StringVar()
        tk.Label(cf, text="Expected Return Date (leave blank if permanent):", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        df2 = tk.Frame(cf, bg="#f0f0f0")
        df2.pack(fill="x")
        tk.Entry(df2, textvariable=exp_v, width=20).pack(side="left")
        tk.Button(df2, text="📅", command=lambda: pick_date(exp_v),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        sent_by_v = tk.StringVar(value=current_user["username"])
        tk.Label(cf, text="Sent By:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        tk.Entry(cf, textvariable=sent_by_v, width=45).pack(fill="x")

        notes_v = tk.StringVar()
        tk.Label(cf, text="Notes:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        tk.Entry(cf, textvariable=notes_v, width=45).pack(fill="x")

        def save_transfer():
            if not artifact_id_var.get():
                messagebox.showwarning("Warning", "Please enter a valid Reg Number and press Enter/Tab.")
                return
            if not dest_v.get().strip():
                messagebox.showwarning("Warning", "Please enter destination.")
                return
            status = "Permanent" if not exp_v.get().strip() else "Sent"
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO transfers
                (artifact_id, reg_number, transfer_type, destination, purpose,
                 sent_date, expected_return, status, sent_by, notes,
                 created_by, created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                artifact_id_var.get(), reg_var.get().strip(),
                tr_type_v.get(), dest_v.get().strip(), purpose_v.get().strip(),
                sent_v.get(), exp_v.get().strip(), status,
                sent_by_v.get().strip(), notes_v.get().strip(),
                current_user["username"], datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ))
            conn.commit()
            conn.close()
            log_action("TRANSFER_SEND", f"{reg_var.get()} → {dest_v.get()} [{tr_type_v.get()}]")
            messagebox.showinfo("Sent!", f"Transfer recorded for {reg_var.get()}")
            load_transfers()
            d.destroy()

        tk.Button(cf, text="📤  Record Transfer", command=save_transfer,
                  bg="#185FA5", fg="white", font=("Arial",10,"bold"), width=24).pack(pady=12)

    def mark_returned():
        sel = tr_tree.selection()
        if not sel:
            messagebox.showwarning("Warning", "Select a transfer record first.")
            return
        vals = tr_tree.item(sel[0])["values"]
        tr_id = vals[0]
        status = vals[9]
        if status == "Returned":
            messagebox.showinfo("Info", "Already marked as returned.")
            return
        ret_date = simpledialog.askstring("Return Date",
            "Enter return date (YYYY-MM-DD):", initialvalue=str(date.today()))
        if not ret_date:
            return
        received = simpledialog.askstring("Received By", "Received by (name):",
                                          initialvalue=current_user["username"])
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""UPDATE transfers SET status='Returned', returned_date=?,
                          received_by=? WHERE id=?""", (ret_date, received or "", tr_id))
        conn.commit()
        conn.close()
        log_action("TRANSFER_RETURN", f"Transfer ID {tr_id} returned on {ret_date}")
        load_transfers()
        messagebox.showinfo("Returned!", "Return date recorded.")

    def delete_transfer():
        sel = tr_tree.selection()
        if not sel:
            return
        tr_id = tr_tree.item(sel[0])["values"][0]
        if messagebox.askyesno("Confirm", "Delete this transfer record?"):
            conn = get_connection()
            conn.execute("DELETE FROM transfers WHERE id=?", (tr_id,))
            conn.commit()
            conn.close()
            load_transfers()

    def generate_transfer_report():
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""
            SELECT t.reg_number, a.name_en, t.transfer_type, t.destination,
                   t.purpose, t.sent_date, t.expected_return,
                   t.returned_date, t.status, t.sent_by, t.notes
            FROM transfers t
            LEFT JOIN artifacts a ON t.artifact_id = a.id
            ORDER BY t.sent_date DESC
        """)
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            messagebox.showwarning("No Data", "No transfer records found.")
            return

        filename = os.path.join(os.path.expanduser("~"), "Documents",
                                f"Transfer_Report_{date.today()}.pdf")
        from reportlab.lib.units import cm
        doc = SimpleDocTemplate(filename, pagesize=landscape(A4),
                                leftMargin=1.5*cm, rightMargin=1.5*cm,
                                topMargin=1.5*cm, bottomMargin=1.5*cm)
        W = landscape(A4)[0] - 3*cm
        elements = []
        styles = getSampleStyleSheet()

        hdr_st = ParagraphStyle('TH', fontName='Helvetica-Bold', fontSize=9,
                                alignment=1, textColor=colors.white)
        cell_st = ParagraphStyle('TC', fontName='Helvetica', fontSize=9,
                                 leading=12, alignment=0)
        cell_c  = ParagraphStyle('TCC', fontName='Helvetica', fontSize=9,
                                 leading=12, alignment=1)

        title_block = Table([[Paragraph(
            "ARTIFACT TRANSFER & LOAN REGISTER", hdr_st)],
            [Paragraph(
            f"Generated: {date.today()}  |  By: {current_user['username']}  "
            f"|  Total Records: {len(rows)}", cell_c)
        ]], colWidths=[W])
        title_block.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
            ('BACKGROUND',(0,1),(-1,1),colors.HexColor('#2471A3')),
            ('TOPPADDING',(0,0),(-1,-1),7),
            ('BOTTOMPADDING',(0,0),(-1,-1),7),
        ]))
        elements.append(title_block)
        elements.append(Spacer(1, 10))

        hdrs = ["Reg No","Artifact Name","Transfer\nType","Destination",
                "Purpose","Sent Date","Expected\nReturn","Returned\nDate",
                "Status","Sent By","Notes"]
        cws = [2.2*cm,3.2*cm,2*cm,3.5*cm,2.8*cm,2*cm,2*cm,2*cm,1.8*cm,2.2*cm,3.3*cm]

        def _p(t, st=cell_st):
            return Paragraph(str(t) if t else "-", st)

        data = [[_p(h, hdr_st) for h in hdrs]]
        for row in rows:
            data.append([_p(row[0], cell_c), _p(row[1]), _p(row[2], cell_c),
                         _p(row[3]), _p(row[4]),
                         _p(row[5], cell_c), _p(row[6], cell_c), _p(row[7], cell_c),
                         _p(row[8], cell_c), _p(row[9]), _p(row[10])])

        tbl = Table(data, colWidths=cws, repeatRows=1)
        tbl.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
            ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white, colors.HexColor('#EBF5FB')]),
            ('GRID',(0,0),(-1,-1),0.4,colors.HexColor('#BDC3C7')),
            ('TOPPADDING',(0,0),(-1,-1),4),
            ('BOTTOMPADDING',(0,0),(-1,-1),4),
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
        ]))
        elements.append(tbl)
        doc.build(elements)
        log_action("TRANSFER_REPORT", f"{len(rows)} records")
        if messagebox.askyesno("Success!", f"Report saved!\n{filename}\n\nOpen now?"):
            os.startfile(filename)


    # ── Buttons ───────────────────────────────────────────────────────────────
    tr_btn_f = tk.Frame(tab_tr, bg="#f0f0f0")
    tr_btn_f.pack(pady=6)

    tk.Button(tr_filter, text="Search", bg="#185FA5", fg="white",
              command=load_transfers).pack(side="left", padx=5)
    tk.Button(tr_filter, text="Clear", bg="#5F5E5A", fg="white",
              command=lambda: [tr_status_var.set("All"), tr_type_var.set("All"),
                               tr_kw_var.set(""), load_transfers()]).pack(side="left", padx=3)

    if current_user["role"] in ["admin","editor"]:
        tk.Button(tr_btn_f, text="📤  Send Artifact", bg="#185FA5", fg="white",
                  width=20, command=open_send_dialog).pack(side="left", padx=5)
        tk.Button(tr_btn_f, text="📥  Mark as Returned", bg="#1E8449", fg="white",
                  width=20, command=mark_returned).pack(side="left", padx=5)
    tk.Button(tr_btn_f, text="🖨  Transfer Report (PDF)", bg="#6C3483", fg="white",
              width=22, command=generate_transfer_report).pack(side="left", padx=5)
    tk.Button(tr_btn_f, text="🔄  Refresh", bg="#5F5E5A", fg="white",
              width=12, command=load_transfers).pack(side="left", padx=5)
    if current_user["role"] == "admin":
        tk.Button(tr_btn_f, text="🗑  Delete", bg="#A32D2D", fg="white",
                  width=10, command=delete_transfer).pack(side="left", padx=5)

    load_transfers()

    # ======== TAB - DISPOSAL / REBURIAL REGISTER ========
    tab_disp = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_disp, text=" 🪦 Disposal Register ")

    disp_hdr = tk.Frame(tab_disp, bg="#7B241C")
    disp_hdr.pack(fill="x")
    tk.Label(disp_hdr, text="Decayed / Destroyed Artifact — Disposal & Reburial Register",
             font=("Arial", 12, "bold"), bg="#7B241C", fg="white").pack(fill="x", pady=(8,2))
    tk.Label(disp_hdr,
             text="පුරාවස්තු ක්ෂය වී විනාශ වූ විට, ඒවා එකතුවෙන් ඉවත් කර, ගෞරවනීය ලෙස වාර්තා කිරීම සඳහා.",
             font=("Arial", 9, "italic"), bg="#7B241C", fg="#F5D5D0").pack(fill="x", pady=(0,8))

    disp_filter = tk.Frame(tab_disp, bg="#f0f0f0")
    disp_filter.pack(fill="x", padx=10, pady=6)
    tk.Label(disp_filter, text="Search:", bg="#f0f0f0").pack(side="left")
    disp_kw_var = tk.StringVar()
    disp_kw_e = tk.Entry(disp_filter, textvariable=disp_kw_var, width=22)
    disp_kw_e.pack(side="left", padx=4)
    add_context_menu(disp_kw_e)

    disp_cols = ("ID","Reg No","Artifact Name","Material","Found Date",
                 "Disposal/Reburial Date","Reason","Mode","Notes",
                 "Recorded By","Recorded At")
    disp_frame = tk.Frame(tab_disp)
    disp_frame.pack(fill="both", expand=True, padx=10, pady=4)
    disp_frame.grid_rowconfigure(0, weight=1)
    disp_frame.grid_columnconfigure(0, weight=1)

    disp_vsb = ttk.Scrollbar(disp_frame, orient="vertical")
    disp_hsb = ttk.Scrollbar(disp_frame, orient="horizontal")
    disp_tree = ttk.Treeview(disp_frame, columns=disp_cols, show="headings",
                             yscrollcommand=disp_vsb.set, xscrollcommand=disp_hsb.set, height=14)
    disp_vsb.configure(command=disp_tree.yview)
    disp_hsb.configure(command=disp_tree.xview)
    disp_col_w = {"ID":40,"Reg No":90,"Artifact Name":140,"Material":90,"Found Date":90,
                  "Disposal/Reburial Date":130,"Reason":220,"Mode":220,"Notes":180,
                  "Recorded By":100,"Recorded At":130}
    for c in disp_cols:
        disp_tree.heading(c, text=c)
        disp_tree.column(c, width=disp_col_w.get(c,100), stretch=False)
    disp_tree.grid(row=0, column=0, sticky="nsew")
    disp_vsb.grid(row=0, column=1, sticky="ns")
    disp_hsb.grid(row=1, column=0, sticky="ew")
    disp_tree.tag_configure("odd",  background="#FBEEEE")
    disp_tree.tag_configure("even", background="#FFFFFF")

    def load_disposal_list():
        for r in disp_tree.get_children():
            disp_tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        query = """SELECT id, reg_number, name_en, material, found_date,
                          reburied_date, reason, mode, notes, recorded_by, recorded_at
                   FROM reburied_artifacts WHERE 1=1"""
        params = []
        kw = disp_kw_var.get().strip()
        if kw:
            query += """ AND (reg_number LIKE ? OR name_en LIKE ? OR reason LIKE ?
                        OR mode LIKE ? OR notes LIKE ?)"""
            params += [f"%{kw}%"] * 5
        query += " ORDER BY id DESC"
        cursor.execute(query, params)
        for i, row in enumerate(cursor.fetchall()):
            disp_tree.insert("", "end", values=row, tags=("odd" if i % 2 else "even",))
        conn.close()

    tk.Button(disp_filter, text="Search", bg="#A32D2D", fg="white",
              command=load_disposal_list).pack(side="left", padx=5)
    tk.Button(disp_filter, text="Clear", bg="#5F5E5A", fg="white",
              command=lambda: [disp_kw_var.set(""), load_disposal_list()]).pack(side="left", padx=3)
    disp_kw_e.bind("<Return>", lambda e: load_disposal_list())

    def open_disposal_dialog():
        """Record a decayed / destroyed artifact for removal & reburial, with password confirmation."""
        if current_user["role"] not in ["admin", "editor"]:
            messagebox.showerror("Permission Denied",
                "You do not have permission to record artifact disposal.")
            return

        d = tk.Toplevel()
        d.title("Record Disposal / Reburial")
        d.geometry("540x700")
        d.configure(bg="#f0f0f0")
        d.grab_set()
        tk.Label(d, text="Record Decayed / Destroyed Artifact for Reburial",
                 font=("Arial", 11, "bold"), bg="#7B241C", fg="white").pack(fill="x", pady=6)

        cf = tk.Frame(d, bg="#f0f0f0")
        cf.pack(padx=20, pady=10, fill="both", expand=True)
        LBOLD = ("Arial", 9, "bold")

        tk.Label(cf, text="Reg Number (search):", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        reg_var = tk.StringVar()
        reg_frame = tk.Frame(cf, bg="#f0f0f0")
        reg_frame.pack(fill="x")
        reg_entry = tk.Entry(reg_frame, textvariable=reg_var, width=30)
        reg_entry.pack(side="left")
        add_context_menu(reg_entry)
        found_artifact = {"row": None}
        artifact_info_lbl = tk.Label(reg_frame, text="", bg="#f0f0f0",
                                     fg="#1A5276", font=("Arial",9,"italic"))
        artifact_info_lbl.pack(side="left", padx=8)

        def find_artifact(*_):
            art = get_artifact_by_reg(reg_var.get().strip())
            if art:
                found_artifact["row"] = art
                artifact_info_lbl.config(
                    text=f"✓ {art['name_en'] or '—'}  |  {art['material'] or '—'}",
                    fg="#1E8449")
                found_date_var.set(art["found_date"] or "")
            else:
                found_artifact["row"] = None
                artifact_info_lbl.config(text="Not found", fg="#C0392B")
        reg_entry.bind("<FocusOut>", find_artifact)
        reg_entry.bind("<Return>", find_artifact)

        tk.Label(cf, text="Found Date:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        found_date_var = tk.StringVar()
        fd_frame = tk.Frame(cf, bg="#f0f0f0")
        fd_frame.pack(fill="x")
        tk.Entry(fd_frame, textvariable=found_date_var, width=20).pack(side="left")
        tk.Button(fd_frame, text="📅", command=lambda: pick_date(found_date_var),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        tk.Label(cf, text="Disposal / Reburial Date:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        disp_date_var = tk.StringVar(value=str(date.today()))
        dd_frame = tk.Frame(cf, bg="#f0f0f0")
        dd_frame.pack(fill="x")
        tk.Entry(dd_frame, textvariable=disp_date_var, width=20).pack(side="left")
        tk.Button(dd_frame, text="📅", command=lambda: pick_date(disp_date_var),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        tk.Label(cf, text="Reason for Removal:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        reason_var = tk.StringVar()
        reason_frame = make_combo_with_add(cf, reason_var, "dd_disposal_reasons", width=45)
        reason_frame.pack(fill="x")

        tk.Label(cf, text="Mode of Disposal / Reburial:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        mode_var = tk.StringVar()
        mode_frame = make_combo_with_add(cf, mode_var, "dd_disposal_modes", width=45)
        mode_frame.pack(fill="x")

        tk.Label(cf, text="Notes:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        notes_text = tk.Text(cf, height=4, width=50, wrap="word")
        notes_text.pack(fill="x")
        add_context_menu(notes_text)

        remove_var = tk.BooleanVar(value=True)
        tk.Checkbutton(cf, text="Remove this artifact from the active collection now",
                       variable=remove_var, bg="#f0f0f0", font=("Arial",9,"bold"),
                       fg="#7B241C", selectcolor="#FADBD8").pack(anchor="w", pady=(10,2))
        tk.Label(cf, text="(A permanent record is always kept in this Disposal Register,\n"
                          "even if you leave this unchecked.)",
                 bg="#f0f0f0", font=("Arial",8,"italic"), fg="#888",
                 justify="left").pack(anchor="w")

        def save_disposal():
            art = found_artifact["row"]
            if not art:
                messagebox.showwarning("Warning", "Please enter a valid Reg Number and press Enter/Tab.")
                return
            if not reason_var.get().strip():
                messagebox.showwarning("Warning", "Please select or enter a reason.")
                return
            if not mode_var.get().strip():
                messagebox.showwarning("Warning", "Please select or enter a mode of disposal/reburial.")
                return

            warn_text = (
                f"You are about to record artifact '{art['reg_number']}' "
                f"({art['name_en'] or 'unnamed'}) as decayed/destroyed and remove it "
                f"from the active collection.\n\nThis action is PERMANENT and will be "
                f"logged with your username and the current time. Please confirm your "
                f"identity to proceed."
            ) if remove_var.get() else (
                f"You are about to add a Disposal Register record for artifact "
                f"'{art['reg_number']}' ({art['name_en'] or 'unnamed'}), without removing "
                f"it from the active collection yet.\n\nPlease confirm your identity to proceed."
            )

            if not confirm_with_password(d, "Confirm Disposal / Reburial", warn_text):
                return

            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""INSERT INTO reburied_artifacts
                (reg_number, found_date, reburied_date, reason, mode, notes,
                 recorded_by, recorded_at, artifact_id, name_en, material,
                 condition_at_disposal, removed_from_collection)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (art["reg_number"], found_date_var.get().strip(), disp_date_var.get().strip(),
                 reason_var.get().strip(), mode_var.get().strip(),
                 notes_text.get("1.0","end").strip(),
                 current_user["username"], datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                 art["id"], art["name_en"], art["material"], art["condition"],
                 1 if remove_var.get() else 0))

            if remove_var.get():
                cursor.execute("DELETE FROM artifacts WHERE id=?", (art["id"],))

            conn.commit()
            conn.close()

            log_action("ARTIFACT_DISPOSAL",
                       f"{art['reg_number']} — reason: {reason_var.get().strip()} — "
                       f"mode: {mode_var.get().strip()} — "
                       f"removed_from_collection={remove_var.get()}")
            messagebox.showinfo("Recorded ✓",
                f"Disposal/reburial recorded for '{art['reg_number']}'."
                + ("\nIt has been removed from the active collection." if remove_var.get() else ""))
            load_disposal_list()
            load_artifacts(tree)
            d.destroy()

        tk.Button(cf, text="🪦  Record Disposal / Reburial", command=save_disposal,
                  bg="#A32D2D", fg="white", font=("Arial",10,"bold"), width=30).pack(pady=14)

    def delete_disposal_record():
        if current_user["role"] != "admin":
            messagebox.showerror("Permission Denied", "Only an admin can delete a disposal record.")
            return
        sel = disp_tree.selection()
        if not sel:
            messagebox.showwarning("Warning", "Select a disposal record first.")
            return
        rec_id = disp_tree.item(sel[0])["values"][0]
        reg_no = disp_tree.item(sel[0])["values"][1]
        if not confirm_with_password(tab_disp, "Confirm Delete Disposal Record",
                f"You are about to permanently delete the disposal register entry for "
                f"'{reg_no}'. This does not restore the artifact to the active collection. "
                f"Please confirm your identity to proceed."):
            return
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("DELETE FROM reburied_artifacts WHERE id=?", (rec_id,))
        conn.commit()
        conn.close()
        log_action("DISPOSAL_RECORD_DELETE", f"Deleted disposal record id={rec_id} ({reg_no})")
        load_disposal_list()

    disp_btn_f = tk.Frame(tab_disp, bg="#f0f0f0")
    disp_btn_f.pack(pady=8)
    if current_user["role"] in ["admin", "editor"]:
        tk.Button(disp_btn_f, text="🪦  Record Disposal / Reburial", bg="#A32D2D", fg="white",
                  width=26, font=("Arial",9,"bold"), command=open_disposal_dialog).pack(side="left", padx=5)
    tk.Button(disp_btn_f, text="📄  Generate Report (PDF)", bg="#6C3483", fg="white",
              width=22, command=lambda: generate_reburied_report("All","All","All")).pack(side="left", padx=5)
    tk.Button(disp_btn_f, text="📝  Export to Word", bg="#2E86C1", fg="white",
              width=18, command=lambda: generate_reburied_word_report("All","All","All")).pack(side="left", padx=5)
    tk.Button(disp_btn_f, text="🔄  Refresh", bg="#5F5E5A", fg="white",
              width=12, command=load_disposal_list).pack(side="left", padx=5)
    if current_user["role"] == "admin":
        tk.Button(disp_btn_f, text="🗑  Delete Record", bg="#922B21", fg="white",
                  width=14, command=delete_disposal_record).pack(side="left", padx=5)

    load_disposal_list()

    # ======== TAB - RESEARCH ANALYSIS ========
    tab_ra = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_ra, text=" 🔬 Research Analysis ")

    tk.Label(tab_ra, text="Archaeological Research Analysis",
             font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)
    tk.Label(tab_ra,
             text="Stratigraphic  |  Spatial  |  Material-Condition  |  Typological  |  Temporal  |  Word Export",
             font=("Arial", 8, "italic"), bg="#EBF5FB", fg="#1A5276").pack(fill="x", pady=(0,0))

    # ── Filter bar ────────────────────────────────────────────────────────────
    ra_filter_outer = tk.LabelFrame(tab_ra, text="  🔍  Filters  ",
                                    bg="#f0f0f0", font=("Arial",8,"bold"), fg="#1A5276",
                                    relief="groove", bd=1)
    ra_filter_outer.pack(fill="x", padx=8, pady=4)
    ra_ff = tk.Frame(ra_filter_outer, bg="#f0f0f0")
    ra_ff.pack(fill="x", padx=8, pady=6)

    tk.Label(ra_ff, text="Year:", bg="#f0f0f0", font=("Arial",8,"bold")).grid(row=0,column=0,padx=4,sticky="w")
    ra_year_var = tk.StringVar(value="All")
    ra_year_cb  = ttk.Combobox(ra_ff, textvariable=ra_year_var, width=10, values=["All"])
    ra_year_cb.grid(row=0, column=1, padx=4)

    tk.Label(ra_ff, text="Site:", bg="#f0f0f0", font=("Arial",8,"bold")).grid(row=0,column=2,padx=4,sticky="w")
    ra_site_var = tk.StringVar(value="All")
    ra_site_cb  = ttk.Combobox(ra_ff, textvariable=ra_site_var, width=28, values=["All"])
    ra_site_cb.grid(row=0, column=3, padx=4)

    tk.Label(ra_ff, text="Project:", bg="#f0f0f0", font=("Arial",8,"bold")).grid(row=0,column=4,padx=4,sticky="w")
    ra_proj_var = tk.StringVar(value="All")
    ra_proj_cb  = ttk.Combobox(ra_ff, textvariable=ra_proj_var, width=18, values=["All"])
    ra_proj_cb.grid(row=0, column=5, padx=4)

    tk.Label(ra_ff, text="Material:", bg="#f0f0f0", font=("Arial",8,"bold")).grid(row=0,column=6,padx=4,sticky="w")
    ra_mat_var = tk.StringVar(value="All")
    ra_mat_cb  = ttk.Combobox(ra_ff, textvariable=ra_mat_var, width=14,
                               values=["All"]+load_materials())
    ra_mat_cb.grid(row=0, column=7, padx=4)

    def refresh_ra_filters():
        ra_year_cb["values"] = get_filter_options("year")
        ra_site_cb["values"] = get_filter_options("excavation_site")
        ra_proj_cb["values"] = get_filter_options("project")
    refresh_ra_filters()

    tk.Button(ra_ff, text="Refresh Filters", bg="#5F5E5A", fg="white",
              font=("Arial",8), command=refresh_ra_filters).grid(row=0, column=8, padx=6)

    # ── Analysis buttons ABOVE the chart notebook (always visible) ────────────
    ra_btn_f = tk.Frame(tab_ra, bg="#EBF5FB", relief="groove", bd=1)
    ra_btn_f.pack(fill="x", padx=8, pady=(2,4))

    ra_btn_row1 = tk.Frame(ra_btn_f, bg="#EBF5FB")
    ra_btn_row1.pack(fill="x", padx=4, pady=(4,2))
    ra_btn_row2 = tk.Frame(ra_btn_f, bg="#EBF5FB")
    ra_btn_row2.pack(fill="x", padx=4, pady=(0,4))

    tk.Button(ra_btn_row1, text="▶  Run All Analyses", bg="#1A5276", fg="white",
              font=("Arial",9,"bold"), width=18,
              command=lambda: run_all_analyses()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="📅  Timeline", bg="#8E44AD", fg="white",
              font=("Arial",9), width=12,
              command=lambda: build_timeline_tab()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="🪨  Stratigraphic", bg="#117A65", fg="white",
              font=("Arial",9), width=14,
              command=lambda: build_strat_tab()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="📅  Temporal", bg="#B7950B", fg="white",
              font=("Arial",9), width=12,
              command=lambda: build_temporal_tab()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="🧱  Mat × Cond", bg="#922B21", fg="white",
              font=("Arial",9), width=12,
              command=lambda: build_matcond_tab()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="🏺  Typological", bg="#6C3483", fg="white",
              font=("Arial",9), width=12,
              command=lambda: build_typological_tab()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="🗺  Spatial/Grid", bg="#784212", fg="white",
              font=("Arial",9), width=12,
              command=lambda: build_spatial_tab()).pack(side="left", padx=3)
    tk.Button(ra_btn_row1, text="🎨  Munsell/Color", bg="#1F618D", fg="white",
              font=("Arial",9), width=13,
              command=lambda: build_munsell_tab()).pack(side="left", padx=3)

    tk.Label(ra_btn_row2, text="📌  Set filters above → click chart or Run All  |",
             bg="#EBF5FB", font=("Arial",8,"italic"), fg="#1A5276").pack(side="left", padx=4)
    tk.Button(ra_btn_row2, text="📝  Export All to Word", bg="#2E86C1", fg="white",
              font=("Arial",9,"bold"), width=20,
              command=lambda: export_research_word()).pack(side="left", padx=3)
    tk.Button(ra_btn_row2, text="📊  Export to PDF", bg="#27AE60", fg="white",
              font=("Arial",9), width=16,
              command=lambda: export_research_pdf()).pack(side="left", padx=3)

    # ── Chart canvas area (expands to fill remaining space) ───────────────────
    ra_nb = ttk.Notebook(tab_ra)
    ra_nb.pack(fill="both", expand=True, padx=8, pady=4)

    def _ra_query_base():
        """Build base artifact query with current RA filters, return (conn, cursor, params_clause, params)"""
        c = ["1=1"]
        p = []
        if ra_year_var.get() != "All":  c.append("year=?");             p.append(ra_year_var.get())
        if ra_site_var.get() != "All":  c.append("excavation_site=?");  p.append(ra_site_var.get())
        if ra_proj_var.get() != "All":  c.append("project=?");          p.append(ra_proj_var.get())
        if ra_mat_var.get()  != "All":  c.append("material=?");         p.append(ra_mat_var.get())
        return " AND ".join(c), p

    def _embed_fig(fig, master):
        """Embed a matplotlib figure into a tk frame, return canvas widget."""
        import matplotlib
        matplotlib.use('TkAgg')
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        canv = FigureCanvasTkAgg(fig, master=master)
        canv.draw()
        canv.get_tk_widget().pack(fill="both", expand=True)
        plt.close(fig)
        return canv

    DARK = "#1C2833"; MID="#212F3D"; WH="#ECF0F1"; GR="#AEB6BF"
    PAL = ['#2E86C1','#1E8449','#B7950B','#922B21','#6C3483',
           '#117A65','#784212','#1F618D','#4D5656','#2471A3',
           '#27AE60','#E67E22','#E74C3C','#8E44AD','#1ABC9C']
    plt.rcParams.update({
        'axes.facecolor': MID, 'figure.facecolor': DARK,
        'axes.labelcolor': GR, 'xtick.color': GR, 'ytick.color': GR,
        'text.color': WH, 'grid.color': '#2C3E50',
        'grid.linestyle': '--', 'grid.alpha': 0.4,
        'axes.spines.top': False, 'axes.spines.right': False,
    })

    ra_canvases = {}   # store canvas refs so we can refresh each tab

    # ── Analysis 1: Stratigraphic — Layer × Material ──────────────────────────
    def build_strat_tab():
        for w in ra_nb.tabs():
            if "Strat" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  🪨 Stratigraphic (Layer)  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT layer, material, COUNT(*) FROM artifacts
                           WHERE {clause} AND layer IS NOT NULL AND layer!=''
                           AND material IS NOT NULL AND material!=''
                           GROUP BY layer, material ORDER BY layer""", params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            tk.Label(frame, text="No layer data found for selected filters.",
                     bg=DARK, fg=GR, font=("Arial",10)).pack(expand=True)
            return

        from collections import defaultdict
        layer_mat = defaultdict(lambda: defaultdict(int))
        layers = sorted(set(r[0] for r in rows))
        materials = list(dict.fromkeys(r[1] for r in rows))[:10]
        for lyr, mat, cnt in rows:
            if mat in materials:
                layer_mat[lyr][mat] = cnt

        fig, ax = plt.subplots(figsize=(11, 5.5), dpi=100)
        x = range(len(layers))
        bar_w = 0.8 / max(len(materials), 1)
        for mi, mat in enumerate(materials):
            vals = [layer_mat[lyr].get(mat, 0) for lyr in layers]
            offsets = [xi + mi * bar_w - 0.4 for xi in x]
            bars = ax.bar(offsets, vals, width=bar_w*0.92,
                          color=PAL[mi % len(PAL)], label=mat,
                          edgecolor='white', linewidth=0.4, alpha=0.9)
            for bar, v in zip(bars, vals):
                if v > 0:
                    ax.text(bar.get_x()+bar.get_width()/2,
                            bar.get_height()+0.1, str(v),
                            ha='center', va='bottom', fontsize=7, color=WH)
        ax.set_xticks(list(x))
        ax.set_xticklabels(layers, rotation=30, ha='right', fontsize=9)
        ax.set_ylabel("Artifact Count", fontsize=9)
        ax.set_title("Stratigraphic Analysis — Artifact Distribution by Layer & Material",
                     fontsize=11, fontweight='bold', color=WH, pad=10)
        ax.legend(fontsize=8, loc='upper right', frameon=False, labelcolor=WH)
        ax.yaxis.grid(True); ax.set_axisbelow(True)
        fig.tight_layout()
        _embed_fig(fig, frame)
        ra_canvases["strat"] = frame

    # ── Analysis 2: Timeline — Archaeological periods & findings ───────────────
    def build_timeline_tab():
        for w in ra_nb.tabs():
            if "Timeline" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  📅 Timeline  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT material, period, COUNT(*) FROM artifacts
                           WHERE {clause} AND period IS NOT NULL AND period!=''
                           AND material IS NOT NULL AND material!=''
                           GROUP BY period, material ORDER BY period""", params)
        period_data = cursor.fetchall()
        
        # Fallback: Group by layer if period not available
        if not period_data:
            cursor.execute(f"""SELECT material, layer, COUNT(*) FROM artifacts
                               WHERE {clause} AND layer IS NOT NULL AND layer!=''
                               AND material IS NOT NULL AND material!=''
                               GROUP BY layer, material ORDER BY layer""", params)
            period_data = cursor.fetchall()
            is_layer = True
        else:
            is_layer = False
        conn.close()

        if not period_data:
            tk.Label(frame, text="No temporal/stratigraphy data for selected filters.",
                     bg=DARK, fg=GR, font=("Arial",10)).pack(expand=True)
            return

        # Organize data by period/layer
        from collections import defaultdict
        period_mat = defaultdict(lambda: defaultdict(int))
        periods = []
        for mat, period, cnt in period_data:
            if period not in periods:
                periods.append(period)
            period_mat[period][mat] = cnt

        import numpy as np
        fig, ax = plt.subplots(figsize=(13, 6), dpi=100)
        materials = sorted(set(mat for _, mat, _ in period_data))
        x = np.arange(len(periods))
        bar_w = 0.8 / len(materials)
        
        for mi, mat in enumerate(materials):
            vals = [period_mat[per].get(mat, 0) for per in periods]
            offsets = [xi + mi * bar_w - 0.4 for xi in x]
            bars = ax.bar(offsets, vals, width=bar_w*0.9,
                          label=mat, color=PAL[mi % len(PAL)],
                          edgecolor='white', linewidth=0.4, alpha=0.88)
            for bar, v in zip(bars, vals):
                if v > 0:
                    ax.text(bar.get_x()+bar.get_width()/2,
                            bar.get_height()+0.15, str(v),
                            ha='center', va='bottom', fontsize=8, color=WH, fontweight='bold')

        ax.set_xticks(list(x))
        ax.set_xticklabels(periods, rotation=30, ha='right', fontsize=10)
        ax.set_ylabel("Artifact Count", fontsize=10, color=WH)
        ax.set_xlabel("Archaeological Period/Layer", fontsize=10, color=WH)
        title = "Archaeological Timeline — Artifact Distribution by Period & Material"
        if is_layer:
            title = "Stratigraphic Timeline — Artifact Distribution by Layer & Material"
        ax.set_title(title, fontsize=11, fontweight='bold', color=WH, pad=12)
        ax.legend(fontsize=9, loc='upper right', frameon=False, labelcolor=WH, ncol=min(3, len(materials)))
        ax.yaxis.grid(True, alpha=0.4); ax.set_axisbelow(True)
        fig.tight_layout()
        _embed_fig(fig, frame)
        ra_canvases["timeline"] = frame

    # ── Analysis 3: Temporal — Annual count + cumulative ─────────────────────
    def build_temporal_tab():
        for w in ra_nb.tabs():
            if "Temporal" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  📅 Temporal Trend  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT year, COUNT(*) FROM artifacts
                           WHERE {clause} AND year IS NOT NULL AND year!=''
                           GROUP BY year ORDER BY CAST(year AS INTEGER)""", params)
        yr_data = cursor.fetchall()
        cursor.execute(f"""SELECT substr(found_date,6,2) as month, COUNT(*)
                           FROM artifacts WHERE {clause}
                           AND found_date IS NOT NULL AND found_date!=''
                           GROUP BY month ORDER BY month""", params)
        month_data = cursor.fetchall()
        conn.close()

        if not yr_data:
            tk.Label(frame, text="No year data for selected filters.",
                     bg=DARK, fg=GR, font=("Arial",10)).pack(expand=True)
            return

        fig, (ax_yr, ax_mo) = plt.subplots(1, 2, figsize=(12, 5.2), dpi=100)

        # Left: annual bar + cumulative line
        yrs  = [str(r[0]) for r in yr_data]
        yval = [r[1] for r in yr_data]
        cumul = []; running = 0
        for v in yval:
            running += v; cumul.append(running)
        x = range(len(yrs))
        ax2 = ax_yr.twinx()
        ax2.spines['right'].set_color('#E67E22')
        ax2.tick_params(axis='y', colors='#E67E22', labelsize=8)
        bars = ax_yr.bar(list(x), yval, color=PAL[0], alpha=0.85,
                         width=0.6, edgecolor='white', linewidth=0.5, label='Annual')
        ax2.plot(list(x), cumul, color='#E67E22', marker='o',
                 linewidth=2.2, markersize=6, label='Cumulative')
        for bar, v in zip(bars, yval):
            ax_yr.text(bar.get_x()+bar.get_width()/2,
                       bar.get_height()+max(yval)*0.02, str(v),
                       ha='center', va='bottom', fontsize=8, color=WH, fontweight='bold')
        ax_yr.set_xticks(list(x))
        ax_yr.set_xticklabels(yrs, rotation=30, ha='right', fontsize=9)
        ax_yr.set_ylabel("Annual Count", fontsize=9, color=GR)
        ax2.set_ylabel("Cumulative", fontsize=9, color='#E67E22')
        ax_yr.set_title("Annual vs Cumulative Growth", fontsize=10, fontweight='bold', color=WH)
        ax_yr.yaxis.grid(True, alpha=0.4); ax_yr.set_axisbelow(True)

        # Right: monthly seasonal pattern
        if month_data:
            month_names = {"01":"Jan","02":"Feb","03":"Mar","04":"Apr","05":"May",
                           "06":"Jun","07":"Jul","08":"Aug","09":"Sep",
                           "10":"Oct","11":"Nov","12":"Dec"}
            mo_lbls = [month_names.get(r[0], r[0]) for r in month_data]
            mo_vals = [r[1] for r in month_data]
            ax_mo.bar(mo_lbls, mo_vals, color=PAL[2], alpha=0.88,
                      edgecolor='white', linewidth=0.5)
            for i, v in enumerate(mo_vals):
                ax_mo.text(i, v + max(mo_vals)*0.02, str(v),
                           ha='center', va='bottom', fontsize=8.5,
                           color=WH, fontweight='bold')
            ax_mo.set_title("Seasonal Pattern (Month of Discovery)",
                            fontsize=10, fontweight='bold', color=WH)
            ax_mo.set_xlabel("Month Found", fontsize=9)
            ax_mo.yaxis.grid(True, alpha=0.4); ax_mo.set_axisbelow(True)
        else:
            ax_mo.text(0.5, 0.5, "No found_date data", ha='center', va='center',
                       transform=ax_mo.transAxes, color=GR, fontsize=10)

        fig.tight_layout()
        _embed_fig(fig, frame)

    # ── Analysis 3: Material × Condition cross-tab ────────────────────────────
    def build_matcond_tab():
        for w in ra_nb.tabs():
            if "Material" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  🧱 Material × Condition  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT material, condition, COUNT(*) FROM artifacts
                           WHERE {clause}
                           AND material IS NOT NULL AND material!=''
                           AND condition IS NOT NULL AND condition!=''
                           GROUP BY material, condition""", params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            tk.Label(frame, text="No material/condition data for selected filters.",
                     bg=DARK, fg=GR, font=("Arial",10)).pack(expand=True)
            return

        from collections import defaultdict
        mc = defaultdict(lambda: defaultdict(int))
        mats  = list(dict.fromkeys(r[0] for r in rows))[:12]
        conds = list(dict.fromkeys(r[1] for r in rows))
        for mat, cond, cnt in rows:
            if mat in mats: mc[mat][cond] = cnt

        fig, ax = plt.subplots(figsize=(12, 5.5), dpi=100)
        x = range(len(mats))
        bar_w = 0.85 / max(len(conds), 1)
        cond_colors = {'Good':'#1E8449','Intact':'#1E8449',
                       'Fair':'#B7950B','Restored':'#2E86C1',
                       'Damaged':'#E67E22','Corroded':'#922B21',
                       'Fragmented':'#6C3483'}
        for ci, cond in enumerate(conds):
            vals = [mc[m].get(cond, 0) for m in mats]
            offsets = [xi + ci*bar_w - 0.4 for xi in x]
            col = cond_colors.get(cond, PAL[ci % len(PAL)])
            ax.bar(offsets, vals, width=bar_w*0.90, color=col,
                   label=cond, edgecolor='white', linewidth=0.4, alpha=0.9)
        ax.set_xticks(list(x))
        ax.set_xticklabels(mats, rotation=30, ha='right', fontsize=9)
        ax.set_ylabel("Count", fontsize=9)
        ax.set_title("Material × Condition Cross-Analysis  (preservation by material type)",
                     fontsize=11, fontweight='bold', color=WH, pad=10)
        ax.legend(fontsize=8.5, loc='upper right', frameon=False, labelcolor=WH)
        ax.yaxis.grid(True); ax.set_axisbelow(True)
        fig.tight_layout()
        _embed_fig(fig, frame)

    # ── Analysis 4: Typological / Site comparison ─────────────────────────────
    def build_typological_tab():
        for w in ra_nb.tabs():
            if "Typological" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  🏺 Typological / Site  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT excavation_site, coin_type, COUNT(*) FROM artifacts
                           WHERE {clause}
                           AND excavation_site IS NOT NULL AND excavation_site!=''
                           AND coin_type IS NOT NULL AND coin_type!=''
                           GROUP BY excavation_site, coin_type""", params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            tk.Label(frame, text="No site/type data for selected filters.",
                     bg=DARK, fg=GR, font=("Arial",10)).pack(expand=True)
            return

        from collections import defaultdict
        st = defaultdict(lambda: defaultdict(int))
        sites = list(dict.fromkeys(r[0] for r in rows))[:8]
        types = list(dict.fromkeys(r[1] for r in rows))[:10]
        for site, typ, cnt in rows:
            if site in sites and typ in types:
                st[site][typ] = cnt

        fig, ax = plt.subplots(figsize=(12, 5.5), dpi=100)
        x = range(len(sites))
        bar_w = 0.85 / max(len(types), 1)
        for ti, typ in enumerate(types):
            vals = [st[s].get(typ, 0) for s in sites]
            offsets = [xi + ti*bar_w - 0.4 for xi in x]
            ax.bar(offsets, vals, width=bar_w*0.90,
                   color=PAL[ti % len(PAL)], label=typ[:20],
                   edgecolor='white', linewidth=0.4, alpha=0.9)
        ax.set_xticks(list(x))
        ax.set_xticklabels([s[:20] for s in sites], rotation=30, ha='right', fontsize=9)
        ax.set_ylabel("Count", fontsize=9)
        ax.set_title("Typological Distribution by Excavation Site  (artifact type × site)",
                     fontsize=11, fontweight='bold', color=WH, pad=10)
        ax.legend(fontsize=7.5, loc='upper right', frameon=False, labelcolor=WH,
                  ncol=2)
        ax.yaxis.grid(True); ax.set_axisbelow(True)
        fig.tight_layout()
        _embed_fig(fig, frame)

    # ── Analysis 5: Spatial / Grid Density ───────────────────────────────────
    def build_spatial_tab():
        for w in ra_nb.tabs():
            if "Spatial" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  🗺 Spatial / Grid  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT grid_ref, COUNT(*) as cnt, material
                           FROM artifacts WHERE {clause}
                           AND grid_ref IS NOT NULL AND grid_ref!=''
                           GROUP BY grid_ref ORDER BY cnt DESC LIMIT 25""", params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            tk.Label(frame, text="No grid reference data for selected filters.",
                     bg=DARK, fg=GR, font=("Arial",10)).pack(expand=True)
            return

        grids = [r[0][:14] for r in rows][::-1]
        counts = [r[1] for r in rows][::-1]

        fig, ax = plt.subplots(figsize=(11, 5.5), dpi=100)
        norm_vals = [c / max(counts) for c in counts]
        bar_cols = [plt.cm.YlOrRd(0.2 + 0.8 * v) for v in norm_vals]
        bars = ax.barh(grids, counts, color=bar_cols,
                       edgecolor='white', linewidth=0.5, height=0.7)
        for bar, val in zip(bars, counts):
            ax.text(val + max(counts)*0.01,
                    bar.get_y() + bar.get_height()/2,
                    f' {val}', va='center', fontsize=8.5,
                    color=WH, fontweight='bold')
        ax.set_title("Spatial Density — Artifact Count by Grid Reference  (top 25)",
                     fontsize=11, fontweight='bold', color=WH, pad=10)
        ax.set_xlabel("Number of Artifacts", fontsize=9)
        ax.tick_params(axis='y', labelsize=9)
        ax.xaxis.grid(True); ax.set_axisbelow(True)
        fig.tight_layout()
        _embed_fig(fig, frame)

    # ── Analysis 6: Munsell Color / Layer pattern ─────────────────────────────
    def build_munsell_tab():
        for w in ra_nb.tabs():
            if "Munsell" in ra_nb.tab(w, "text"):
                ra_nb.forget(w)
        frame = tk.Frame(ra_nb, bg=DARK)
        ra_nb.add(frame, text="  🎨 Munsell / Color  ")

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT munsell_color, layer, COUNT(*) FROM artifacts
                           WHERE {clause}
                           AND munsell_color IS NOT NULL AND munsell_color!=''
                           GROUP BY munsell_color, layer ORDER BY COUNT(*) DESC""", params)
        rows = cursor.fetchall()
        cursor.execute(f"""SELECT color, COUNT(*) FROM artifacts
                           WHERE {clause} AND color IS NOT NULL AND color!=''
                           GROUP BY color ORDER BY COUNT(*) DESC LIMIT 12""", params)
        color_rows = cursor.fetchall()
        conn.close()

        fig, (ax_m, ax_c) = plt.subplots(1, 2, figsize=(12, 5.2), dpi=100)

        if rows:
            from collections import defaultdict
            mc2 = defaultdict(int)
            for muns, lyr, cnt in rows:
                mc2[muns[:12]] += cnt
            top_m = sorted(mc2.items(), key=lambda x: -x[1])[:15]
            m_lbls = [t[0] for t in top_m][::-1]
            m_vals = [t[1] for t in top_m][::-1]
            ax_m.barh(m_lbls, m_vals, color=PAL[0], alpha=0.88,
                      edgecolor='white', linewidth=0.5)
            for i, v in enumerate(m_vals):
                ax_m.text(v + max(m_vals)*0.01, i, f' {v}',
                          va='center', fontsize=8.5, color=WH, fontweight='bold')
            ax_m.set_title("Munsell Color Codes (Top 15)",
                           fontsize=10, fontweight='bold', color=WH)
            ax_m.set_xlabel("Count", fontsize=9)
            ax_m.xaxis.grid(True); ax_m.set_axisbelow(True)
        else:
            ax_m.text(0.5, 0.5, "No Munsell data recorded yet.\nAdd Munsell codes in artifact form.",
                      ha='center', va='center', transform=ax_m.transAxes,
                      color=GR, fontsize=10, multialignment='center')

        if color_rows:
            c_lbls = [r[0][:16] for r in color_rows]
            c_vals = [r[1] for r in color_rows]
            wedges, _, autotexts = ax_c.pie(
                c_vals, labels=None, autopct='%1.1f%%', startangle=140,
                colors=PAL[:len(c_lbls)],
                wedgeprops={'linewidth':1.5,'edgecolor':DARK},
                pctdistance=0.75)
            for at in autotexts:
                at.set_fontsize(8); at.set_color(WH); at.set_weight('bold')
            ax_c.legend(wedges, [f"{l} ({v})" for l, v in zip(c_lbls, c_vals)],
                        loc='lower center', bbox_to_anchor=(0.5, -0.28),
                        ncol=2, fontsize=7.5, frameon=False, labelcolor=GR)
            ax_c.set_title("General Color Distribution",
                           fontsize=10, fontweight='bold', color=WH)
        else:
            ax_c.text(0.5, 0.5, "No color data", ha='center', va='center',
                      transform=ax_c.transAxes, color=GR)

        fig.tight_layout()
        _embed_fig(fig, frame)

    def run_all_analyses():
        build_timeline_tab()
        build_strat_tab()
        build_temporal_tab()
        build_matcond_tab()
        build_typological_tab()
        build_spatial_tab()
        build_munsell_tab()
        # Navigate to first tab after building
        tabs = ra_nb.tabs()
        if tabs:
            ra_nb.select(0)

    # Mouse wheel scroll through sub-tabs
    def _ra_tab_scroll(event):
        tabs = ra_nb.tabs()
        if not tabs: return
        cur = ra_nb.index(ra_nb.select())
        if event.delta > 0:
            ra_nb.select(max(0, cur - 1))
        else:
            ra_nb.select(min(len(tabs)-1, cur + 1))
    ra_nb.bind("<MouseWheel>", _ra_tab_scroll)

    # ── Word Export ───────────────────────────────────────────────────────────
    def export_research_pdf():
        """Export Research Analysis summary stats to PDF."""
        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"SELECT COUNT(*) FROM artifacts WHERE {clause}", params)
        total = cursor.fetchone()[0]
        if total == 0:
            messagebox.showwarning("No Data","No records for selected filters.")
            conn.close(); return
        cursor.execute(f"""SELECT material, COUNT(*) FROM artifacts WHERE {clause}
                           AND material IS NOT NULL AND material!=''
                           GROUP BY material ORDER BY COUNT(*) DESC LIMIT 15""", params)
        mat_rows = cursor.fetchall()
        cursor.execute(f"""SELECT layer, COUNT(*) FROM artifacts WHERE {clause}
                           AND layer IS NOT NULL AND layer!=''
                           GROUP BY layer ORDER BY layer""", params)
        lyr_rows = cursor.fetchall()
        cursor.execute(f"""SELECT year, COUNT(*) FROM artifacts WHERE {clause}
                           AND year IS NOT NULL AND year!=''
                           GROUP BY year ORDER BY CAST(year AS INTEGER)""", params)
        yr_rows = cursor.fetchall()
        conn.close()

        from reportlab.lib.units import cm
        from reportlab.platypus import HRFlowable, PageBreak
        filename = os.path.join(os.path.expanduser("~"), "Documents",
                                f"Research_Analysis_{date.today()}.pdf")
        doc = SimpleDocTemplate(filename, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=1.5*cm, bottomMargin=2*cm)
        W = A4[0] - 4*cm
        elements = []
        hdr_st = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=11,
                                alignment=1, textColor=colors.white)
        body_st = ParagraphStyle('B', fontName='Helvetica', fontSize=9,
                                 leading=13)
        tbl_hdr = ParagraphStyle('TH', fontName='Helvetica-Bold', fontSize=9,
                                  alignment=1, textColor=colors.white)
        tbl_c   = ParagraphStyle('TC', fontName='Helvetica', fontSize=9,
                                  alignment=1)

        hdr_blk = Table([[Paragraph("ARCHAEOLOGICAL RESEARCH ANALYSIS REPORT", hdr_st)],
                          [Paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
                                     f"By: {current_user['username']}  |  "
                                     f"Filters — Year: {ra_year_var.get()}, "
                                     f"Site: {ra_site_var.get()}, "
                                     f"Material: {ra_mat_var.get()}  |  "
                                     f"Total records: {total}",
                                     ParagraphStyle('S', fontName='Helvetica', fontSize=8,
                                                    alignment=1, textColor=colors.HexColor('#AED6F1')))]],
                         colWidths=[W])
        hdr_blk.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
            ('BACKGROUND',(0,1),(-1,1),colors.HexColor('#2471A3')),
            ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8)]))
        elements.append(hdr_blk); elements.append(Spacer(1,10))

        def sec(title):
            t = Table([[Paragraph(f"  {title}", tbl_hdr)]], colWidths=[W])
            t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#1A5276')),
                                   ('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6)]))
            return t

        def data_tbl(headers, rows, cws):
            d = [[Paragraph(h, tbl_hdr) for h in headers]]
            for i, r in enumerate(rows):
                d.append([Paragraph(str(v) if v else "-", tbl_c) for v in r])
            t = Table(d, colWidths=cws, repeatRows=1)
            t.setStyle(TableStyle([
                ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#2471A3')),
                ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#EBF5FB')]),
                ('GRID',(0,0),(-1,-1),0.4,colors.HexColor('#BDC3C7')),
                ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4)]))
            return t

        elements.append(sec("Material Distribution"))
        elements.append(Spacer(1,6))
        mat_data = [(r[0], r[1], f"{r[1]/total*100:.1f}%") for r in mat_rows]
        elements.append(data_tbl(["Material","Count","% of Total"],
                                  mat_data, [W*0.5,W*0.25,W*0.25]))
        elements.append(Spacer(1,10))

        elements.append(sec("Layer Distribution (Stratigraphic)"))
        elements.append(Spacer(1,6))
        lyr_data = [(r[0], r[1], f"{r[1]/total*100:.1f}%") for r in lyr_rows]
        elements.append(data_tbl(["Layer","Count","% of Total"],
                                  lyr_data, [W*0.5,W*0.25,W*0.25]))
        elements.append(Spacer(1,10))

        elements.append(sec("Annual Count (Temporal)"))
        elements.append(Spacer(1,6))
        running = 0
        yr_data = []
        for yr, cnt in yr_rows:
            running += cnt
            yr_data.append((yr, cnt, running, f"{cnt/total*100:.1f}%"))
        elements.append(data_tbl(["Year","Annual Count","Cumulative","% of Total"],
                                  yr_data, [W*0.25,W*0.25,W*0.25,W*0.25]))

        doc.build(elements)
        log_action("RESEARCH_PDF_EXPORT", filename)
        if messagebox.askyesno("✅ Done", f"PDF saved!\n{filename}\n\nOpen now?"):
            os.startfile(filename)

    def export_research_word():
        """Export all Research Analysis data tables to a structured Word document."""
        try:
            import docx
            from docx.shared import Pt, Cm, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.oxml.ns import qn
            from docx.oxml import OxmlElement
        except ImportError:
            messagebox.showerror("Missing Library",
                "Please install python-docx:\npip install python-docx")
            return

        clause, params = _ra_query_base()
        conn = get_connection()
        cursor = conn.cursor()

        doc = docx.Document()
        for section in doc.sections:
            section.page_width   = Cm(29.7)
            section.page_height  = Cm(21.0)
            section.orientation  = 1
            section.top_margin   = Cm(1.8)
            section.bottom_margin = Cm(1.8)
            section.left_margin  = Cm(2.0)
            section.right_margin = Cm(2.0)

        def set_bg(cell, hex_col):
            tc = cell._tc; tcPr = tc.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
            shd.set(qn('w:fill'), hex_col); tcPr.append(shd)

        def sec_title(text):
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(text); r.bold = True; r.font.size = Pt(13)
            r.font.color.rgb = RGBColor(0x1A, 0x52, 0x76)

        def add_table(headers, rows_data, widths_cm):
            tbl = doc.add_table(rows=1, cols=len(headers))
            tbl.style = 'Table Grid'
            hcells = tbl.rows[0].cells
            for cell, h in zip(hcells, headers):
                cell.text = str(h)
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].runs[0].font.size = Pt(8)
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_bg(cell, '1A5276')
                cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
            for i, row in enumerate(rows_data):
                cells = tbl.add_row().cells
                for j, v in enumerate(row):
                    cells[j].text = str(v) if v is not None else ""
                    cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in cells[j].paragraphs[0].runs:
                        run.font.size = Pt(8)
                if i % 2 == 0:
                    for c in cells: set_bg(c, 'EBF5FB')
            return tbl

        # Title page header
        t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = t.add_run("ARCHAEOLOGICAL RESEARCH ANALYSIS REPORT\n")
        r.bold = True; r.font.size = Pt(16); r.font.color.rgb = RGBColor(0x1A,0x52,0x76)
        doc.add_paragraph(
            f"Prepared by: {current_user['username']}  |  Date: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
            f"Filters — Year: {ra_year_var.get()}, Site: {ra_site_var.get()}, "
            f"Project: {ra_proj_var.get()}, Material: {ra_mat_var.get()}"
        ).alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph()

        # 1. Stratigraphic
        sec_title("1. Stratigraphic Analysis — Layer × Material Distribution")
        cursor.execute(f"""SELECT layer, material, COUNT(*) FROM artifacts
                           WHERE {clause} AND layer IS NOT NULL AND layer!=''
                           AND material IS NOT NULL AND material!=''
                           GROUP BY layer, material ORDER BY layer""", params)
        add_table(["Layer","Material","Count"], cursor.fetchall(), [4,4,2])
        doc.add_paragraph()

        # 2. Temporal
        sec_title("2. Temporal Trend — Annual Artifact Count")
        cursor.execute(f"""SELECT year, COUNT(*) FROM artifacts
                           WHERE {clause} AND year IS NOT NULL AND year!=''
                           GROUP BY year ORDER BY CAST(year AS INTEGER)""", params)
        yr_rows = cursor.fetchall()
        cumul = 0
        temporal_data = []
        for yr, cnt in yr_rows:
            cumul += cnt
            temporal_data.append((yr, cnt, cumul))
        add_table(["Year","Annual Count","Cumulative Total"], temporal_data, [3,4,4])
        doc.add_paragraph()

        # 3. Material × Condition
        sec_title("3. Material × Condition Cross-Analysis")
        cursor.execute(f"""SELECT material, condition, COUNT(*) FROM artifacts
                           WHERE {clause}
                           AND material IS NOT NULL AND material!=''
                           AND condition IS NOT NULL AND condition!=''
                           GROUP BY material, condition ORDER BY material, condition""", params)
        add_table(["Material","Condition","Count"], cursor.fetchall(), [4,4,2])
        doc.add_paragraph()

        # 4. Typological / Site
        sec_title("4. Typological Distribution by Site")
        cursor.execute(f"""SELECT excavation_site, coin_type, COUNT(*) FROM artifacts
                           WHERE {clause}
                           AND excavation_site IS NOT NULL AND excavation_site!=''
                           AND coin_type IS NOT NULL AND coin_type!=''
                           GROUP BY excavation_site, coin_type
                           ORDER BY excavation_site""", params)
        add_table(["Site","Artifact Type","Count"], cursor.fetchall(), [5,5,2])
        doc.add_paragraph()

        # 5. Spatial / Grid
        sec_title("5. Spatial Density — Artifacts by Grid Reference")
        cursor.execute(f"""SELECT grid_ref, COUNT(*) FROM artifacts
                           WHERE {clause} AND grid_ref IS NOT NULL AND grid_ref!=''
                           GROUP BY grid_ref ORDER BY COUNT(*) DESC""", params)
        add_table(["Grid Reference","Count"], cursor.fetchall(), [6,3])
        doc.add_paragraph()

        # 6. Munsell
        sec_title("6. Munsell Color Code Distribution")
        cursor.execute(f"""SELECT munsell_color, COUNT(*) FROM artifacts
                           WHERE {clause}
                           AND munsell_color IS NOT NULL AND munsell_color!=''
                           GROUP BY munsell_color ORDER BY COUNT(*) DESC""", params)
        add_table(["Munsell Code","Count"], cursor.fetchall(), [6,3])

        conn.close()

        filename = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document","*.docx")],
            initialfile=f"Research_Analysis_{date.today()}.docx")
        if filename:
            doc.save(filename)
            log_action("RESEARCH_WORD_EXPORT", filename)
            messagebox.showinfo("Saved!", f"Research Analysis Word document saved!\n{filename}")

    # ── Buttons ───────────────────────────────────────────────────────────────
    tk.Label(ra_nb, text="← Click a chart button above to load analysis",
             font=("Arial",11,"italic"), fg="#AEB6BF",
             bg="#1C2833").pack(expand=True)

    # ======== TAB - GPS MAP VIEW ========
    tab_gps_map = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_gps_map, text=" 🗺  GPS Map ")

    tk.Label(tab_gps_map, text="GPS Coordinates & Site Plan Overlay",
             font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)

    gps_filter = tk.LabelFrame(tab_gps_map, text="  🔍  Map Filters  ",
                               bg="#f0f0f0", font=("Arial", 9, "bold"), fg="#1A5276")
    gps_filter.pack(fill="x", padx=10, pady=6)

    gps_ff = tk.Frame(gps_filter, bg="#f0f0f0")
    gps_ff.pack(fill="x", padx=8, pady=6)

    tk.Label(gps_ff, text="Site:", bg="#f0f0f0", font=("Arial",8,"bold")).pack(side="left", padx=4)
    gps_site_var = tk.StringVar(value="All")
    gps_site_cb = ttk.Combobox(gps_ff, textvariable=gps_site_var, width=28,
                               values=["All"] + get_filter_options("excavation_site"))
    gps_site_cb.pack(side="left", padx=4)

    tk.Label(gps_ff, text="Project:", bg="#f0f0f0", font=("Arial",8,"bold")).pack(side="left", padx=4)
    gps_proj_var = tk.StringVar(value="All")
    gps_proj_cb = ttk.Combobox(gps_ff, textvariable=gps_proj_var, width=18,
                               values=["All"] + get_filter_options("project"))
    gps_proj_cb.pack(side="left", padx=4)

    tk.Label(gps_ff, text="Material:", bg="#f0f0f0", font=("Arial",8,"bold")).pack(side="left", padx=4)
    gps_mat_var = tk.StringVar(value="All")
    gps_mat_cb = ttk.Combobox(gps_ff, textvariable=gps_mat_var, width=14,
                              values=["All"] + load_materials())
    gps_mat_cb.pack(side="left", padx=4)

    tk.Button(gps_ff, text="Refresh Filters", bg="#5F5E5A", fg="white",
              font=("Arial",8)).pack(side="left", padx=6)

    # ── Map display area ──────────────────────────────────────────────────────
    gps_btn_f = tk.Frame(tab_gps_map, bg="#EBF5FB", relief="groove", bd=1)
    gps_btn_f.pack(fill="x", padx=8, pady=(2,4))

    tk.Button(gps_btn_f, text="🗺  Generate GPS Map", bg="#1A5276", fg="white",
              font=("Arial",9,"bold"), width=20,
              command=lambda: generate_gps_map(gps_site_var, gps_proj_var, gps_mat_var, tab_gps_map)).pack(side="left", padx=8, pady=4)
    
    tk.Button(gps_btn_f, text="📋  Upload Site Plan", bg="#117A65", fg="white",
              font=("Arial",9), width=18,
              command=lambda: upload_site_plan()).pack(side="left", padx=4, pady=4)

    def generate_gps_map(site_var, proj_var, mat_var, parent):
        """Generate GPS map with artifact locations"""
        site = site_var.get()
        project = proj_var.get()
        material = mat_var.get()

        clause = "1=1"
        params = []
        if site != "All":
            clause += " AND excavation_site=?"
            params.append(site)
        if project != "All":
            clause += " AND project=?"
            params.append(project)
        if material != "All":
            clause += " AND material=?"
            params.append(material)

        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT gps_lat, gps_lon, altitude_m, reg_number, material, name_en
                           FROM artifacts WHERE {clause}
                           AND gps_lat IS NOT NULL AND gps_lat != ''
                           AND gps_lon IS NOT NULL AND gps_lon != ''""", params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            messagebox.showwarning("No GPS Data", "No artifacts with GPS coordinates found for filters.")
            return

        # Create scatter plot map
        fig, ax = plt.subplots(figsize=(13, 8), dpi=100)
        
        lats = [float(r[0]) for r in rows if r[0]]
        lons = [float(r[1]) for r in rows if r[1]]
        alts = [float(r[2]) if r[2] else 0 for r in rows if r[2]]
        
        if not lats or not lons:
            messagebox.showerror("Error", "Invalid GPS coordinates in database.")
            return

        # Color by material
        material_colors = {}
        for r in rows:
            mat = r[4] or "Unknown"
            if mat not in material_colors:
                material_colors[mat] = PAL[len(material_colors) % len(PAL)]

        # Plot points
        for lat, lon, alt, reg_num, mat, name in rows:
            try:
                lat, lon = float(lat), float(lon)
                color = material_colors.get(mat, "#999999")
                ax.scatter(lon, lat, s=150, c=color, alpha=0.7, edgecolors='white', linewidth=1.5, zorder=3)
                ax.annotate(reg_num, (lon, lat), fontsize=7, ha='center', va='bottom',
                           bbox=dict(boxstyle='round,pad=0.3', facecolor='yellow', alpha=0.5))
            except (ValueError, TypeError):
                pass

        ax.set_xlabel("Longitude", fontsize=10)
        ax.set_ylabel("Latitude", fontsize=10)
        ax.set_title(f"Excavation Site Map — GPS Coordinates Distribution", fontsize=12, fontweight='bold')
        ax.grid(True, alpha=0.3, linestyle='--')
        ax.set_facecolor('#E8F4F8')

        # Legend for materials
        from matplotlib.patches import Patch
        legend_elements = [Patch(facecolor=color, edgecolor='white', label=mat)
                          for mat, color in sorted(material_colors.items())]
        ax.legend(handles=legend_elements, loc='upper left', fontsize=9, framealpha=0.9)

        fig.tight_layout()
        
        # Embed in tkinter
        if hasattr(parent, 'gps_canvas_widget'):
            parent.gps_canvas_widget.destroy()
        
        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=10, pady=10)
        parent.gps_canvas_widget = canvas.get_tk_widget()

    def upload_site_plan():
        """Allow upload of site plan with GPS overlay"""
        f = filedialog.askopenfilename(title="Select Site Plan",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.pdf"), ("All Files", "*.*")])
        if f:
            dst = os.path.join(DATA_FOLDER, f"site_plan_{date.today().isoformat()}{os.path.splitext(f)[1]}")
            shutil.copy2(f, dst)
            messagebox.showinfo("Success", f"Site plan uploaded:\n{os.path.basename(dst)}")

    # ======== TAB - SITE PLAN VIEW ========
    tab_site_plan = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_site_plan, text=" 📍  Site Plan ")

    tk.Label(tab_site_plan, text="Site Plan Overview",
             font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)

    site_plan_btn_f = tk.Frame(tab_site_plan, bg="#EBF5FB", relief="groove", bd=1)
    site_plan_btn_f.pack(fill="x", padx=8, pady=(2, 4))

    tk.Button(site_plan_btn_f, text="📤  Upload Site Plan", bg="#117A65", fg="white",
              font=("Arial", 9), width=20,
              command=upload_site_plan).pack(side="left", padx=8, pady=4)

    tk.Label(tab_site_plan, text="Upload and review site plans from this tab.",
             bg="#f0f0f0", fg="#2C3E50", font=("Arial", 10, "italic")).pack(padx=10, pady=12)

    # ======== TAB - SPATIAL PLOT ========
    tab_spatial = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_spatial, text=" 📐 Spatial Plot ")

    tk.Label(tab_spatial, text="Spatial Distribution — Plan View, Cross-Section & 3D",
             font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)

    sp_filter = tk.LabelFrame(tab_spatial, text="  🔍  Filters  ",
                              bg="#f0f0f0", font=("Arial", 9, "bold"), fg="#1A5276")
    sp_filter.pack(fill="x", padx=10, pady=6)

    sp_ff = tk.Frame(sp_filter, bg="#f0f0f0")
    sp_ff.pack(fill="x", padx=8, pady=6)

    tk.Label(sp_ff, text="Site:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=0, padx=4, sticky="w")
    sp_site_var = tk.StringVar(value="All")
    sp_site_cb = ttk.Combobox(sp_ff, textvariable=sp_site_var, width=28,
                              values=["All"] + get_filter_options("excavation_site"))
    sp_site_cb.grid(row=0, column=1, padx=4)

    tk.Label(sp_ff, text="Project:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=2, padx=4, sticky="w")
    sp_proj_var = tk.StringVar(value="All")
    sp_proj_cb = ttk.Combobox(sp_ff, textvariable=sp_proj_var, width=18,
                              values=["All"] + get_filter_options("project"))
    sp_proj_cb.grid(row=0, column=3, padx=4)

    tk.Label(sp_ff, text="Layer:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=4, padx=4, sticky="w")
    sp_layer_var = tk.StringVar(value="All")
    sp_layer_cb = ttk.Combobox(sp_ff, textvariable=sp_layer_var, width=10,
                               values=["All"] + get_filter_options("layer"))
    sp_layer_cb.grid(row=0, column=5, padx=4)

    tk.Label(sp_ff, text="Color by:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=6, padx=4, sticky="w")
    sp_colorby_var = tk.StringVar(value="Material")
    ttk.Combobox(sp_ff, textvariable=sp_colorby_var, width=13,
                values=["Material","Layer","Condition","Artifact Type"], state="readonly").grid(row=0, column=7, padx=4)

    tk.Label(sp_ff, text="View:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0, column=8, padx=4, sticky="w")
    sp_view_var = tk.StringVar(value="Plan View (X-Y)")
    ttk.Combobox(sp_ff, textvariable=sp_view_var, width=20,
                values=["Plan View (X-Y)", "Cross Section (X-Z)", "Cross Section (Y-Z)",
                        "3D Interactive View"],
                state="readonly").grid(row=0, column=9, padx=4)

    sp_labels_var = tk.BooleanVar(value=False)
    tk.Checkbutton(sp_ff, text="Show Reg No labels", variable=sp_labels_var,
                   bg="#f0f0f0", font=("Arial",9)).grid(row=0, column=10, padx=8)

    sp_grid_var = tk.BooleanVar(value=True)
    tk.Checkbutton(sp_ff, text="Show Grid Overlay", variable=sp_grid_var,
                   bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=0, padx=4, pady=(6,0), sticky="w")

    tk.Label(sp_ff, text="Grid Spacing (cm):", bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=1, padx=4, pady=(6,0), sticky="w")
    sp_gridspace_var = tk.StringVar(value="100")
    tk.Entry(sp_ff, textvariable=sp_gridspace_var, width=8).grid(row=1, column=2, padx=4, pady=(6,0), sticky="w")

    sp_heatmap_var = tk.BooleanVar(value=False)
    tk.Checkbutton(sp_ff, text="Density Heatmap (per grid square)", variable=sp_heatmap_var,
                   bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=3, columnspan=2, padx=4, pady=(6,0), sticky="w")
    tk.Label(sp_ff, text="Style:", bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=5, padx=(10,4), pady=(6,0), sticky="w")
    sp_heatmap_style_var = tk.StringVar(value="Grid Squares")
    ttk.Combobox(sp_ff, textvariable=sp_heatmap_style_var, width=15, state="readonly",
                values=["Grid Squares", "Smooth Gradient", "Contour Lines"]).grid(row=1, column=6, padx=4, pady=(6,0), sticky="w")

    sp_summary_var = tk.BooleanVar(value=True)
    tk.Checkbutton(sp_ff, text="Show Statistical Summary", variable=sp_summary_var,
                   bg="#f0f0f0", font=("Arial",9)).grid(row=1, column=5, columnspan=2, padx=4, pady=(6,0), sticky="w")

    def sp_refresh_filters():
        sp_site_cb["values"] = ["All"] + get_filter_options("excavation_site")
        sp_proj_cb["values"] = ["All"] + get_filter_options("project")
        sp_layer_cb["values"] = ["All"] + get_filter_options("layer")

    sp_btn_bar = tk.Frame(tab_spatial, bg="#f0f0f0")
    sp_btn_bar.pack(fill="x", padx=10, pady=(0,4))
    tk.Button(sp_btn_bar, text="▶  Draw Plot", bg="#1A5276", fg="white",
              font=("Arial",9,"bold"), width=14,
              command=lambda: sp_draw_plot()).pack(side="left", padx=4)
    tk.Button(sp_btn_bar, text="💾  Export Image/PDF", bg="#27AE60", fg="white",
              font=("Arial",9,"bold"), width=18,
              command=lambda: sp_export_image()).pack(side="left", padx=4)
    tk.Button(sp_btn_bar, text="🔄  Refresh Filters", bg="#5F5E5A", fg="white",
              font=("Arial",9), width=14,
              command=sp_refresh_filters).pack(side="left", padx=4)

    sp_body = tk.Frame(tab_spatial, bg="#f0f0f0")
    sp_body.pack(fill="both", expand=True, padx=10, pady=(0,6))

    sp_canvas_frame = tk.Frame(sp_body, bg="white")
    sp_canvas_frame.pack(side="left", fill="both", expand=True)

    sp_summary_frame = tk.LabelFrame(sp_body, text="  📊 Statistical Summary  ",
                                     bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276", width=280)
    sp_summary_frame.pack(side="right", fill="y", padx=(8,0))
    sp_summary_frame.pack_propagate(False)

    sp_summary_text = tk.Text(sp_summary_frame, wrap="word", font=("Consolas",9),
                              bg="#FDFEFE", relief="flat", padx=8, pady=8)
    sp_summary_text.pack(fill="both", expand=True)

    def sp_get_filtered_rows():
        clause = "1=1"
        params = []
        if sp_site_var.get() != "All":
            clause += " AND excavation_site=?"; params.append(sp_site_var.get())
        if sp_proj_var.get() != "All":
            clause += " AND project=?"; params.append(sp_proj_var.get())
        if sp_layer_var.get() != "All":
            clause += " AND layer=?"; params.append(sp_layer_var.get())

        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(f"""SELECT reg_number, length_x, width_y, height_z,
                           material, layer, condition, grid_ref, coin_type
                           FROM artifacts WHERE {clause}
                           AND length_x IS NOT NULL AND width_y IS NOT NULL
                           AND length_x != '' AND width_y != ''""", params)
        rows = cursor.fetchall()
        conn.close()
        return rows

    def sp_update_summary(rows):
        sp_summary_text.config(state="normal")
        sp_summary_text.delete("1.0", "end")
        if not rows:
            sp_summary_text.insert("end", "No data to summarize.")
            sp_summary_text.config(state="disabled")
            return

        from collections import defaultdict
        depths_by_mat = defaultdict(list)
        depths_by_layer = defaultdict(list)
        xs, ys, zs = [], [], []
        for r in rows:
            reg, x, y, z, mat, lyr, cond, grid, atype = r
            try:
                xf = float(x); yf = float(y)
                xs.append(xf); ys.append(yf)
            except (TypeError, ValueError):
                pass
            try:
                zf = float(z) if z not in (None, "") else None
            except (TypeError, ValueError):
                zf = None
            if zf is not None:
                zs.append(zf)
                depths_by_mat[mat or "Unknown"].append(zf)
                depths_by_layer[lyr or "Unknown"].append(zf)

        lines = []
        lines.append(f"Total artifacts: {len(rows)}")
        if xs and ys:
            lines.append(f"X range: {min(xs):.1f} – {max(xs):.1f} cm")
            lines.append(f"Y range: {min(ys):.1f} – {max(ys):.1f} cm")
        if zs:
            lines.append(f"Depth range: {min(zs):.1f} – {max(zs):.1f} cm")
            lines.append(f"Mean depth: {sum(zs)/len(zs):.1f} cm")
        lines.append("")
        lines.append("── Avg. depth by Material ──")
        for mat, dl in sorted(depths_by_mat.items(), key=lambda kv: -len(kv[1])):
            avg = sum(dl)/len(dl)
            lines.append(f"  {mat[:18]:18s} n={len(dl):<3d} avg={avg:6.1f}cm")
        lines.append("")
        lines.append("── Avg. depth by Layer ──")
        for lyr, dl in sorted(depths_by_layer.items(), key=lambda kv: str(kv[0])):
            avg = sum(dl)/len(dl)
            lines.append(f"  Layer {str(lyr)[:10]:10s} n={len(dl):<3d} avg={avg:6.1f}cm")

        sp_summary_text.insert("end", "\n".join(lines))
        sp_summary_text.config(state="disabled")

    def sp_draw_plot():
        for w in sp_canvas_frame.winfo_children():
            w.destroy()

        rows = sp_get_filtered_rows()

        if not rows:
            tk.Label(sp_canvas_frame,
                     text="No artifacts with X/Y coordinates found for these filters.\n"
                          "(X, Y, Z values are entered in the artifact's '3D Coordinates' section.)",
                     bg="white", fg="#999", font=("Arial",11), justify="center").pack(expand=True)
            sp_summary_text.config(state="normal")
            sp_summary_text.delete("1.0", "end")
            sp_summary_text.config(state="disabled")
            return

        import matplotlib.pyplot as plt

        colorby = sp_colorby_var.get()
        col_idx = {"Material": 4, "Layer": 5, "Condition": 6, "Artifact Type": 8}[colorby]
        categories = sorted(set((r[col_idx] or "Unknown") for r in rows))

        if colorby in ("Material", "Artifact Type"):
            # Use archaeological standard material colors where a keyword match
            # is found (works for both Material names and Artifact Type names,
            # since types like "Copper", "Iron object", "Glass material" etc.
            # contain material keywords); anything unmatched falls back to a
            # generated distinct color.
            unmatched = [c for c in categories if _get_material_color(c) is None]
            fallback_colors = _generate_distinct_colors(len(unmatched))
            fallback_map = dict(zip(unmatched, fallback_colors))
            cat_color = {}
            for c in categories:
                matched = _get_material_color(c)
                cat_color[c] = matched if matched else fallback_map[c]
        else:
            dyn_colors = _generate_distinct_colors(len(categories))
            cat_color = {c: dyn_colors[i] for i, c in enumerate(categories)}

        view = sp_view_var.get()
        plotted = 0

        if view == "3D Interactive View":
            from mpl_toolkits.mplot3d import Axes3D
            fig = plt.figure(figsize=(12, 8), dpi=100)
            ax = fig.add_subplot(111, projection='3d')

            for r in rows:
                reg, x, y, z, mat, lyr, cond, grid, atype = r
                cat = r[col_idx] or "Unknown"
                color = cat_color[cat]
                try:
                    px, py = float(x), float(y)
                    pz = float(z) if z not in (None, "") else 0.0
                except (TypeError, ValueError):
                    continue
                ax.scatter(px, py, pz, s=45, color=color, edgecolor='white', linewidth=0.5)
                if sp_labels_var.get():
                    ax.text(px, py, pz, reg, fontsize=6)
                plotted += 1

            ax.set_xlabel("X (cm)", fontsize=9)
            ax.set_ylabel("Y (cm)", fontsize=9)
            ax.set_zlabel("Depth Z (cm)", fontsize=9)
            ax.invert_zaxis()
            ax.set_title(f"3D Distribution  ({plotted} artifacts)", fontsize=12, fontweight='bold')

            from matplotlib.patches import Patch
            legend_elems = [Patch(facecolor=cat_color[c], label=c) for c in categories]
            ax.legend(handles=legend_elems, loc='upper left', bbox_to_anchor=(1.02, 1.0),
                      fontsize=6.5, title=colorby, title_fontsize=7.5, borderaxespad=0,
                      handletextpad=0.4, labelspacing=0.3)

            fig.subplots_adjust(right=0.78)
            fig.tight_layout(rect=[0, 0, 0.90, 1])
            canvas = FigureCanvasTkAgg(fig, master=sp_canvas_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True)
            toolbar = NavigationToolbar2Tk(canvas, sp_canvas_frame)
            toolbar.update()
            plt.close(fig)
            sp_canvas_frame.current_fig = fig

            if sp_summary_var.get():
                sp_update_summary(rows)
            else:
                sp_summary_text.config(state="normal")
                sp_summary_text.delete("1.0", "end")
                sp_summary_text.config(state="disabled")
            return

        fig, ax = plt.subplots(figsize=(14, 6.5), dpi=100)

        for r in rows:
            reg, x, y, z, mat, lyr, cond, grid, atype = r
            cat = r[col_idx] or "Unknown"
            color = cat_color[cat]
            try:
                if view.startswith("Plan"):
                    px, py = float(x), float(y)
                elif "X-Z" in view:
                    px, py = float(x), float(z) if z not in (None, "") else 0.0
                else:
                    px, py = float(y), float(z) if z not in (None, "") else 0.0
            except (TypeError, ValueError):
                continue
            ax.scatter(px, py, s=80, color=color, edgecolor='white',
                      linewidth=0.8, zorder=3)
            if sp_labels_var.get():
                ax.annotate(reg, (px, py), fontsize=6, ha='left', va='bottom',
                           xytext=(3,3), textcoords='offset points')
            plotted += 1

        ax.set_title(f"{view}  ({plotted} artifacts plotted)", fontsize=12, fontweight='bold')
        if view.startswith("Plan"):
            ax.set_xlabel("X (cm)"); ax.set_ylabel("Y (cm)")
        elif "X-Z" in view:
            ax.set_xlabel("X (cm)"); ax.set_ylabel("Depth Z (cm)")
            ax.invert_yaxis()
        else:
            ax.set_xlabel("Y (cm)"); ax.set_ylabel("Depth Z (cm)")
            ax.invert_yaxis()

        ax.grid(True, linestyle='--', alpha=0.4)
        ax.set_axisbelow(True)

        if sp_grid_var.get():
            try:
                spacing = float(sp_gridspace_var.get())
                if spacing > 0:
                    xmin, xmax = ax.get_xlim()
                    ymin, ymax = ax.get_ylim()
                    x0 = int(xmin // spacing) * spacing
                    x1 = (int(xmax // spacing) + 1) * spacing
                    y0 = int(ymin // spacing) * spacing
                    y1 = (int(ymax // spacing) + 1) * spacing
                    xg = x0
                    while xg <= x1:
                        ax.axvline(xg, color='#7F8C8D', linewidth=0.8, alpha=0.6, zorder=1)
                        xg += spacing
                    yg = y0
                    while yg <= y1:
                        ax.axhline(yg, color='#7F8C8D', linewidth=0.8, alpha=0.6, zorder=1)
                        yg += spacing
                    ax.set_xlim(xmin, xmax)
                    ax.set_ylim(ymin, ymax)
            except (ValueError, ZeroDivisionError):
                pass

        # ── Density Heatmap per grid square (optional) ────────────────────────
        if sp_heatmap_var.get():
            try:
                spacing = float(sp_gridspace_var.get())
                if spacing > 0 and plotted > 0:
                    pts_x = []
                    pts_y = []
                    for r in rows:
                        reg, x, y, z, mat, lyr, cond, grid, atype = r
                        try:
                            if view.startswith("Plan"):
                                px2, py2 = float(x), float(y)
                            elif "X-Z" in view:
                                px2, py2 = float(x), float(z) if z not in (None, "") else 0.0
                            else:
                                px2, py2 = float(y), float(z) if z not in (None, "") else 0.0
                            pts_x.append(px2); pts_y.append(py2)
                        except (TypeError, ValueError):
                            continue
                    if pts_x:
                        import numpy as np
                        xmin2, xmax2 = min(pts_x), max(pts_x)
                        ymin2, ymax2 = min(pts_y), max(pts_y)

                        if sp_heatmap_style_var.get() == "Smooth Gradient":
                            try:
                                from scipy.stats import gaussian_kde
                                pad_x = max((xmax2 - xmin2) * 0.15, spacing)
                                pad_y = max((ymax2 - ymin2) * 0.15, spacing)
                                xi = np.linspace(xmin2 - pad_x, xmax2 + pad_x, 200)
                                yi = np.linspace(ymin2 - pad_y, ymax2 + pad_y, 200)
                                Xi, Yi = np.meshgrid(xi, yi)
                                kde = gaussian_kde(np.vstack([pts_x, pts_y]))
                                Zi = kde(np.vstack([Xi.ravel(), Yi.ravel()])).reshape(Xi.shape)
                                mesh = ax.contourf(Xi, Yi, Zi, levels=30, cmap='YlOrRd',
                                                   alpha=0.55, zorder=0)
                                cbar = fig.colorbar(mesh, ax=ax, shrink=0.55, pad=0.01, fraction=0.025)
                                cbar.set_label('Density (kernel estimate)', fontsize=8)
                            except ImportError:
                                messagebox.showwarning("Missing Library",
                                    "Smooth Gradient heatmap needs scipy.\n"
                                    "Install with: pip install scipy\n\n"
                                    "Falling back to Grid Squares style.")
                                nx = max(1, int((xmax2 - xmin2) / spacing) + 1)
                                ny = max(1, int((ymax2 - ymin2) / spacing) + 1)
                                H, xedges, yedges = np.histogram2d(
                                    pts_x, pts_y, bins=[nx, ny],
                                    range=[[xmin2, xmin2 + nx*spacing], [ymin2, ymin2 + ny*spacing]])
                                mesh = ax.pcolormesh(xedges, yedges, H.T, cmap='YlOrRd',
                                                    alpha=0.35, zorder=0, shading='auto')
                                cbar = fig.colorbar(mesh, ax=ax, shrink=0.6, pad=0.01, fraction=0.035)
                                cbar.set_label('Artifacts per square', fontsize=8)
                        elif sp_heatmap_style_var.get() == "Contour Lines":
                            try:
                                from scipy.stats import gaussian_kde
                                pad_x = max((xmax2 - xmin2) * 0.15, spacing)
                                pad_y = max((ymax2 - ymin2) * 0.15, spacing)
                                xi = np.linspace(xmin2 - pad_x, xmax2 + pad_x, 220)
                                yi = np.linspace(ymin2 - pad_y, ymax2 + pad_y, 220)
                                Xi, Yi = np.meshgrid(xi, yi)
                                kde = gaussian_kde(np.vstack([pts_x, pts_y]))
                                Zi = kde(np.vstack([Xi.ravel(), Yi.ravel()])).reshape(Xi.shape)

                                fill = ax.contourf(Xi, Yi, Zi, levels=12, cmap='terrain',
                                                   alpha=0.45, zorder=0)
                                n_levels = 9
                                lines = ax.contour(Xi, Yi, Zi, levels=n_levels,
                                                    colors='#4A2C0A', linewidths=0.9,
                                                    alpha=0.85, zorder=1)
                                ax.clabel(lines, inline=True, fontsize=6.5, fmt='%.4f',
                                          colors='#2C1B00')

                                cbar = fig.colorbar(fill, ax=ax, shrink=0.55, pad=0.01, fraction=0.025)
                                cbar.set_label('Artifact Density (kernel estimate)', fontsize=8)
                            except ImportError:
                                messagebox.showwarning("Missing Library",
                                    "Contour Lines needs scipy.\n"
                                    "Install with: pip install scipy\n\n"
                                    "Falling back to Grid Squares style.")
                                nx = max(1, int((xmax2 - xmin2) / spacing) + 1)
                                ny = max(1, int((ymax2 - ymin2) / spacing) + 1)
                                H, xedges, yedges = np.histogram2d(
                                    pts_x, pts_y, bins=[nx, ny],
                                    range=[[xmin2, xmin2 + nx*spacing], [ymin2, ymin2 + ny*spacing]])
                                mesh = ax.pcolormesh(xedges, yedges, H.T, cmap='YlOrRd',
                                                    alpha=0.35, zorder=0, shading='auto')
                                cbar = fig.colorbar(mesh, ax=ax, shrink=0.6, pad=0.01, fraction=0.035)
                                cbar.set_label('Artifacts per square', fontsize=8)
                        else:
                            nx = max(1, int((xmax2 - xmin2) / spacing) + 1)
                            ny = max(1, int((ymax2 - ymin2) / spacing) + 1)
                            H, xedges, yedges = np.histogram2d(
                                pts_x, pts_y, bins=[nx, ny],
                                range=[[xmin2, xmin2 + nx*spacing], [ymin2, ymin2 + ny*spacing]])
                            mesh = ax.pcolormesh(xedges, yedges, H.T, cmap='YlOrRd',
                                                alpha=0.35, zorder=0, shading='auto')
                            cbar = fig.colorbar(mesh, ax=ax, shrink=0.55, pad=0.01, fraction=0.025)
                            cbar.set_label('Artifacts per square', fontsize=8)
            except (ValueError, ZeroDivisionError):
                pass
        from matplotlib.patches import Patch
        legend_elems = [Patch(facecolor=cat_color[c], label=c) for c in categories]
        ax.legend(handles=legend_elems, loc='upper left', bbox_to_anchor=(1.22, 1.0),
                  fontsize=6.5, title=colorby, title_fontsize=7.5, borderaxespad=0,
                  handletextpad=0.4, labelspacing=0.3)

        fig.subplots_adjust(right=0.78)
        fig.tight_layout(rect=[0, 0, 0.84, 1])

        canvas = FigureCanvasTkAgg(fig, master=sp_canvas_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        plt.close(fig)
        sp_canvas_frame.current_fig = fig

        if sp_summary_var.get():
            sp_update_summary(rows)
        else:
            sp_summary_text.config(state="normal")
            sp_summary_text.delete("1.0", "end")
            sp_summary_text.config(state="disabled")

    def sp_export_image():
        if not hasattr(sp_canvas_frame, 'current_fig'):
            messagebox.showwarning("No Plot", "Draw a plot first.")
            return
        filename = filedialog.asksaveasfilename(
            defaultextension=".png",
            filetypes=[("PNG Image","*.png"), ("PDF Document","*.pdf")],
            initialfile=f"Spatial_Plot_{date.today()}.png")
        if filename:
            sp_canvas_frame.current_fig.savefig(filename, dpi=200, bbox_inches='tight')
            log_action("SPATIAL_PLOT_EXPORT", filename)
            messagebox.showinfo("Saved!", f"Plot saved!\n{filename}")

    tab_photo = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_photo, text=" 📷 Photo Report ")

    tk.Label(tab_photo, text="Artifact Photo Report Generator",
             font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)

    # ── Filter bar ────────────────────────────────────────────────────────
    pr_filter = tk.LabelFrame(tab_photo, text="  🔍  Filters  ",
                              bg="#f0f0f0", font=("Arial", 9, "bold"), fg="#1A5276")
    pr_filter.pack(fill="x", padx=10, pady=6)

    fr1 = tk.Frame(pr_filter, bg="#f0f0f0")
    fr1.pack(fill="x", padx=8, pady=4)

    tk.Label(fr1, text="Year Code:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0,column=0,sticky="w",padx=4)
    pr_year_var = tk.StringVar(value="All")
    pr_year_cb  = ttk.Combobox(fr1, textvariable=pr_year_var, width=12, values=["All"])
    pr_year_cb.grid(row=0, column=1, padx=6)

    tk.Label(fr1, text="Project:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0,column=2,sticky="w",padx=4)
    pr_proj_var = tk.StringVar(value="All")
    pr_proj_cb  = ttk.Combobox(fr1, textvariable=pr_proj_var, width=16, values=["All"])
    pr_proj_cb.grid(row=0, column=3, padx=6)

    tk.Label(fr1, text="Excavation Site:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0,column=4,sticky="w",padx=4)
    pr_site_var = tk.StringVar(value="All")
    pr_site_cb  = ttk.Combobox(fr1, textvariable=pr_site_var, width=30, values=["All"])
    pr_site_cb.grid(row=0, column=5, padx=6)

    fr2 = tk.Frame(pr_filter, bg="#f0f0f0")
    fr2.pack(fill="x", padx=8, pady=4)

    tk.Label(fr2, text="Material:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0,column=0,sticky="w",padx=4)
    pr_mat_var = tk.StringVar(value="All")
    pr_mat_cb  = ttk.Combobox(fr2, textvariable=pr_mat_var, width=14,
                               values=["All"] + load_materials())
    pr_mat_cb.grid(row=0, column=1, padx=6)

    tk.Label(fr2, text="Keyword:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0,column=2,sticky="w",padx=4)
    pr_kw_var = tk.StringVar()
    pr_kw_e   = tk.Entry(fr2, textvariable=pr_kw_var, width=20)
    pr_kw_e.grid(row=0, column=3, padx=6)
    add_context_menu(pr_kw_e)

    tk.Label(fr2, text="Only with Photos:", bg="#f0f0f0", font=("Arial",9,"bold")).grid(row=0,column=4,sticky="w",padx=4)
    pr_only_photos = tk.BooleanVar(value=True)
    tk.Checkbutton(fr2, variable=pr_only_photos, bg="#f0f0f0",
                   selectcolor="#D5F5E3").grid(row=0, column=5, padx=2)

    # ── Layout selector ───────────────────────────────────────────────────
    pr_layout_frame = tk.LabelFrame(tab_photo, text="  📐  Photos per Page  ",
                                    bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276")
    pr_layout_frame.pack(fill="x", padx=10, pady=(0,4))

    pr_layout_var = tk.IntVar(value=6)
    lf_inner = tk.Frame(pr_layout_frame, bg="#f0f0f0")
    lf_inner.pack(padx=8, pady=6)

    for count, label, desc in [
        (1,  "1 per page",  "Large — Full detail view"),
        (2,  "2 per page",  "Half page each"),
        (4,  "4 per page",  "2×2 grid"),
        (6,  "6 per page",  "2×3 grid  (default)"),
    ]:
        tk.Radiobutton(lf_inner, text=f"  {label}  ({desc})",
                       variable=pr_layout_var, value=count,
                       bg="#f0f0f0", font=("Arial",9),
                       selectcolor="#D6EAF8",
                       activebackground="#f0f0f0").pack(side="left", padx=10)

    # ── Caption fields selector ─────────────────────────────────────────────
    pr_cap_frame = tk.LabelFrame(tab_photo, text="  🏷  Show on Photo Card  ",
                                  bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276")
    pr_cap_frame.pack(fill="x", padx=10, pady=(0,4))

    pr_cap_inner = tk.Frame(pr_cap_frame, bg="#f0f0f0")
    pr_cap_inner.pack(fill="x", padx=8, pady=4)

    PR_CAPTION_FIELDS = [
        ("Reg No",        "reg_number",      True),
        ("Year Code",     "year_code",       True),
        ("Artifact Name", "name_en",         True),
        ("Type",          "coin_type",       True),
        ("Material",      "material",        True),
        ("Project",       "project",         False),
        ("Exc. Site",     "excavation_site", True),
        ("Site Code",     "site_code",       False),
        ("Grid",          "grid_ref",        True),
        ("Layer",         "layer",           True),
        ("Found Date",    "found_date",      False),
        ("Condition",     "condition",       True),
        ("Weight",        "weight",          False),
        ("Researcher",    "researcher",      False),
    ]

    pr_cap_vars = {}
    for i, (lbl, fld, default) in enumerate(PR_CAPTION_FIELDS):
        var = tk.BooleanVar(value=default)
        pr_cap_vars[fld] = var
        tk.Checkbutton(pr_cap_inner, text=lbl, variable=var,
                       bg="#f0f0f0", font=("Arial",8), fg="#1A5276",
                       selectcolor="#D6EAF8",
                       activebackground="#f0f0f0").grid(
            row=i // 7, column=i % 7, sticky="w", padx=6, pady=1)

    # ── Page size ─────────────────────────────────────────────────────────
    pr_ps_frame = tk.Frame(tab_photo, bg="#f0f0f0")
    pr_ps_frame.pack(fill="x", padx=10, pady=(0,2))
    tk.Label(pr_ps_frame, text="Page Size:", bg="#f0f0f0",
             font=("Arial",9,"bold")).pack(side="left", padx=4)
    pr_pagesize_var = tk.StringVar(value="A4 Portrait")
    ttk.Combobox(pr_ps_frame, textvariable=pr_pagesize_var, width=18, state="readonly",
                 values=["A4 Portrait","A4 Landscape","A3 Portrait","A3 Landscape"]
                 ).pack(side="left", padx=4)
    tk.Label(pr_ps_frame, text="  Report Title (optional):",
             bg="#f0f0f0", font=("Arial",9,"bold")).pack(side="left", padx=4)
    pr_title_var = tk.StringVar(value="Artifact Photo Register")
    tk.Entry(pr_ps_frame, textvariable=pr_title_var, width=32).pack(side="left", padx=4)

    # ── Preview list ────────────────────────────────────────────────────────
    pr_tree_frame = tk.Frame(tab_photo)
    pr_tree_frame.pack(fill="both", expand=True, padx=10, pady=4)
    pr_tree_frame.grid_rowconfigure(0, weight=1)
    pr_tree_frame.grid_columnconfigure(0, weight=1)

    pr_cols = ("Reg No", "Artifact Name", "Material", "Exc. Site",
               "Year Code", "Grid", "Has Photo", "Photo Count", "ID")
    pr_vsb = ttk.Scrollbar(pr_tree_frame, orient="vertical")
    pr_hsb = ttk.Scrollbar(pr_tree_frame, orient="horizontal")
    pr_tree = ttk.Treeview(pr_tree_frame, columns=pr_cols, show="headings",
                            yscrollcommand=pr_vsb.set, xscrollcommand=pr_hsb.set, height=10)
    pr_vsb.configure(command=pr_tree.yview)
    pr_hsb.configure(command=pr_tree.xview)

    pr_col_w = {"Reg No":100,"Artifact Name":160,"Material":100,
                "Exc. Site":150,"Year Code":80,"Grid":90,
                "Has Photo":80,"Photo Count":90,"ID":0}
    for c in pr_cols:
        pr_tree.heading(c, text=c)
        pr_tree.column(c, width=pr_col_w.get(c,90), stretch=(c!="ID"))
    pr_tree.column("ID", width=0, stretch=False)
    pr_tree.grid(row=0, column=0, sticky="nsew")
    pr_vsb.grid(row=0, column=1, sticky="ns")
    pr_hsb.grid(row=1, column=0, sticky="ew")

    pr_tree.tag_configure("has_photo",  background="#D5F5E3")
    pr_tree.tag_configure("no_photo",   background="#FADBD8")
    pr_tree.tag_configure("multi_photo",background="#D6EAF8")

    pr_status = tk.Label(tab_photo, text="", bg="#EBF5FB",
                         font=("Arial",9), fg="#1A5276", anchor="w")
    pr_status.pack(fill="x", padx=10, pady=2)

    def refresh_pr_filters():
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT DISTINCT
                          CASE WHEN instr(year_code,'/')>0
                               THEN substr(year_code,1,instr(year_code,'/')-1)
                               ELSE year_code END as yr
                          FROM artifacts
                          WHERE year_code IS NOT NULL AND year_code != ''
                          ORDER BY yr""")
        years = [r[0] for r in cursor.fetchall() if r[0]]
        conn.close()
        pr_year_cb["values"] = ["All"] + years
        pr_proj_cb["values"] = get_filter_options("project")
        pr_site_cb["values"] = get_filter_options("excavation_site")

    refresh_pr_filters()

    def load_pr_tree():
        for r in pr_tree.get_children():
            pr_tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        query = """
            SELECT a.id, a.reg_number, a.name_en, a.material, a.excavation_site,
                   a.year_code, a.grid_ref, a.photo_path,
                   COUNT(m.id) as media_count
            FROM artifacts a
            LEFT JOIN artifact_media m ON m.artifact_id = a.id AND m.media_type='photo'
            WHERE 1=1
        """
        params = []
        if pr_year_var.get() != "All":
            query += " AND a.year_code LIKE ?"; params.append(pr_year_var.get() + "/%")
        if pr_proj_var.get() != "All":
            query += " AND a.project=?";   params.append(pr_proj_var.get())
        if pr_site_var.get() != "All":
            query += " AND a.excavation_site=?"; params.append(pr_site_var.get())
        if pr_mat_var.get() != "All":
            query += " AND a.material=?";  params.append(pr_mat_var.get())
        if pr_kw_var.get().strip():
            kw = f"%{pr_kw_var.get().strip()}%"
            query += " AND (a.reg_number LIKE ? OR a.name_en LIKE ?)"
            params += [kw, kw]
        query += " GROUP BY a.id ORDER BY a.year_code, " \
                 "CAST(CASE WHEN instr(a.reg_number,'/')>0 " \
                 "THEN substr(a.reg_number,instr(a.reg_number,'/')+1) " \
                 "ELSE a.reg_number END AS INTEGER) ASC, " \
                 "a.reg_number ASC"
        cursor.execute(query, params)
        rows = cursor.fetchall()
        conn.close()

        total = 0; with_photo = 0
        for row in rows:
            art_id, reg, name, mat, site, yc, grid, photo_path, media_count = row
            has_inline  = bool(photo_path and os.path.exists(str(photo_path)))
            total_photos = media_count + (1 if has_inline else 0)
            has_any = total_photos > 0

            if pr_only_photos.get() and not has_any:
                continue

            tag = ("multi_photo" if total_photos > 1
                   else "has_photo" if has_any else "no_photo")
            has_lbl = f"✓ {total_photos}" if has_any else "✗"
            pr_tree.insert("", "end",
                           values=(reg, name or "-", mat or "-", site or "-",
                                   yc or "-", grid or "-", has_lbl, total_photos, art_id),
                           tags=(tag,))
            total += 1
            if has_any: with_photo += 1

        pr_status.config(
            text=f"  Found: {total} artifacts  |  With photos: {with_photo}  |  "
                 f"Without: {total - with_photo}")

    # ── Buttons ───────────────────────────────────────────────────────────
    pr_btn_f = tk.Frame(tab_photo, bg="#f0f0f0")
    pr_btn_f.pack(pady=6)

    def get_pr_selected_caption_fields():
        return [(lbl, fld) for lbl, fld, _ in PR_CAPTION_FIELDS if pr_cap_vars[fld].get()]

    tk.Button(pr_btn_f, text="🔍  Load / Refresh",
              bg="#185FA5", fg="white", width=18, font=("Arial",9,"bold"),
              command=load_pr_tree).pack(side="left", padx=5)

    tk.Button(pr_btn_f, text="📄  Generate PDF",
              bg="#27AE60", fg="white", width=18, font=("Arial",9,"bold"),
              command=lambda: generate_photo_report_pdf(
                  pr_tree, pr_layout_var.get(),
                  get_pr_selected_caption_fields(),
                  pr_pagesize_var.get(),
                  pr_title_var.get()
              )).pack(side="left", padx=5)

    tk.Button(pr_btn_f, text="📝  Export to Word",
              bg="#2E86C1", fg="white", width=18, font=("Arial",9,"bold"),
              command=lambda: generate_photo_report_word(
                  pr_tree, pr_layout_var.get(),
                  get_pr_selected_caption_fields(),
                  pr_title_var.get()
              )).pack(side="left", padx=5)

    tk.Button(pr_btn_f, text="🔄  Refresh Filters",
              bg="#5F5E5A", fg="white", width=14,
              command=refresh_pr_filters).pack(side="left", padx=5)

    tk.Button(pr_btn_f, text="✖  Clear Filters",
              bg="#A32D2D", fg="white", width=12,
              command=lambda: [pr_year_var.set("All"), pr_proj_var.set("All"),
                               pr_site_var.set("All"), pr_mat_var.set("All"),
                               pr_kw_var.set(""), load_pr_tree()]).pack(side="left", padx=5)

    # Legend
    legend_f = tk.Frame(tab_photo, bg="#f0f0f0")
    legend_f.pack(pady=(0,4))
    for bg, txt in [("#D5F5E3","🟢 Has 1 photo"),
                    ("#D6EAF8","🔵 Has multiple photos"),
                    ("#FADBD8","🔴 No photo")]:
        tk.Label(legend_f, text=f"  {txt}  ", bg=bg,
                 font=("Arial",8), relief="solid", bd=1, padx=4).pack(side="left", padx=3)

    # ======== TAB - PUBLICATION / CITATION REGISTER ========
    tab_pub = tk.Frame(notebook, bg="#f0f0f0")
    notebook.add(tab_pub, text=" 📚 Publications ")

    tk.Label(tab_pub, text="Publication & Citation Register",
             font=("Arial",12,"bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)
    tk.Label(tab_pub,
             text="Research papers, annual/monthly reports, citations — link to artifacts & upload files",
             font=("Arial",8,"italic"), bg="#EBF5FB", fg="#1A5276").pack(fill="x")

    # ── Filter / Search bar ───────────────────────────────────────────────────
    pub_filter = tk.Frame(tab_pub, bg="#f0f0f0")
    pub_filter.pack(fill="x", padx=10, pady=4)
    tk.Label(pub_filter, text="Search:", bg="#f0f0f0").pack(side="left")
    pub_kw = tk.StringVar()
    pub_kw_e = tk.Entry(pub_filter, textvariable=pub_kw, width=24)
    pub_kw_e.pack(side="left", padx=4)
    add_context_menu(pub_kw_e)
    tk.Label(pub_filter, text="Type:", bg="#f0f0f0").pack(side="left", padx=(8,0))
    pub_type_var = tk.StringVar(value="All")
    ttk.Combobox(pub_filter, textvariable=pub_type_var, width=18, state="readonly",
                 values=["All","Research Paper","Journal Article","Conference Paper",
                         "Monthly Report","Annual Report","Thesis","Book Chapter","Other"]
                 ).pack(side="left", padx=4)
    tk.Label(pub_filter, text="Year:", bg="#f0f0f0").pack(side="left", padx=(6,0))
    pub_yr_var = tk.StringVar(value="All")
    pub_yr_cb = ttk.Combobox(pub_filter, textvariable=pub_yr_var, width=8, values=["All"])
    pub_yr_cb.pack(side="left", padx=4)

    # ── Treeview ──────────────────────────────────────────────────────────────
    pub_cols = ("ID","Type","Year","Title","Authors","Journal/Source",
                "DOI/ISBN","Artifacts Referenced","Pages","File")
    pub_frame = tk.Frame(tab_pub)
    pub_frame.pack(fill="both", expand=True, padx=10, pady=4)
    pub_frame.grid_rowconfigure(0, weight=1); pub_frame.grid_columnconfigure(0, weight=1)
    pub_vsb = ttk.Scrollbar(pub_frame, orient="vertical")
    pub_hsb = ttk.Scrollbar(pub_frame, orient="horizontal")
    pub_tree = ttk.Treeview(pub_frame, columns=pub_cols, show="headings",
                             yscrollcommand=pub_vsb.set, xscrollcommand=pub_hsb.set, height=13)
    pub_vsb.configure(command=pub_tree.yview)
    pub_hsb.configure(command=pub_tree.xview)
    pub_cw = {"ID":40,"Type":130,"Year":55,"Title":220,"Authors":160,
               "Journal/Source":150,"DOI/ISBN":120,"Artifacts Referenced":150,
               "Pages":70,"File":80}
    for c in pub_cols:
        pub_tree.heading(c, text=c); pub_tree.column(c, width=pub_cw.get(c,90), stretch=False)
    pub_tree.grid(row=0, column=0, sticky="nsew")
    pub_vsb.grid(row=0, column=1, sticky="ns"); pub_hsb.grid(row=1, column=0, sticky="ew")
    pub_tree.tag_configure("paper",  background="#EBF5FB")
    pub_tree.tag_configure("report", background="#D5F5E3")
    pub_tree.tag_configure("other",  background="#FFFFFF")

    def load_publications():
        for r in pub_tree.get_children(): pub_tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        query = """SELECT id, pub_type, pub_year, title, authors,
                   journal_source, doi_isbn, artifacts_referenced,
                   page_numbers, file_path
                   FROM publications WHERE 1=1"""
        params = []
        kw = pub_kw.get().strip()
        if kw:
            query += """ AND (title LIKE ? OR authors LIKE ? OR journal_source LIKE ?
                        OR doi_isbn LIKE ? OR artifacts_referenced LIKE ?)"""
            params += [f"%{kw}%"]*5
        if pub_type_var.get() != "All":
            query += " AND pub_type=?"; params.append(pub_type_var.get())
        if pub_yr_var.get() != "All":
            query += " AND pub_year=?"; params.append(pub_yr_var.get())
        query += " ORDER BY pub_year DESC, id DESC"
        cursor.execute(query, params)
        for row in cursor.fetchall():
            has_file = "✓" if row[9] and os.path.exists(str(row[9])) else "—"
            display = list(row[:9]) + [has_file]
            ptype = row[1] or ""
            tag = "paper" if "Paper" in ptype or "Article" in ptype or "Thesis" in ptype \
                  else "report" if "Report" in ptype else "other"
            pub_tree.insert("", "end", values=display, tags=(tag,))
        conn.close()
        # refresh year filter
        conn2 = get_connection()
        cur2 = conn2.cursor()
        cur2.execute("SELECT DISTINCT pub_year FROM publications WHERE pub_year IS NOT NULL ORDER BY pub_year DESC")
        pub_yr_cb["values"] = ["All"] + [r[0] for r in cur2.fetchall()]
        conn2.close()

    tk.Button(pub_filter, text="Search", bg="#1A5276", fg="white",
              command=load_publications).pack(side="left", padx=4)
    tk.Button(pub_filter, text="Clear", bg="#5F5E5A", fg="white",
              command=lambda: [pub_kw.set(""), pub_type_var.set("All"),
                               pub_yr_var.set("All"), load_publications()]).pack(side="left", padx=3)
    pub_kw_e.bind("<Return>", lambda e: load_publications())

    def open_add_publication():
        d = tk.Toplevel()
        d.title("Add Publication / Report")
        d.geometry("560x640")
        d.configure(bg="#f0f0f0")
        d.grab_set()
        tk.Label(d, text="Add Publication / Citation",
                 font=("Arial",11,"bold"), bg="#1A5276", fg="white").pack(fill="x", pady=6)

        canvas_p = tk.Canvas(d, bg="#f0f0f0", highlightthickness=0)
        sb_p = ttk.Scrollbar(d, orient="vertical", command=canvas_p.yview)
        inner_p = tk.Frame(canvas_p, bg="#f0f0f0")
        inner_p.bind("<Configure>", lambda e: canvas_p.configure(scrollregion=canvas_p.bbox("all")))
        canvas_p.create_window((0,0), window=inner_p, anchor="nw")
        canvas_p.configure(yscrollcommand=sb_p.set)
        sb_p.pack(side="right", fill="y"); canvas_p.pack(fill="both", expand=True)

        LBOLD = ("Arial",9,"bold"); fv = {}
        def frow(lbl, key, values=None, width=44):
            tk.Label(inner_p, text=lbl, bg="#f0f0f0", font=LBOLD, anchor="w"
                     ).pack(fill="x", padx=14, pady=(5,1))
            fv[key] = tk.StringVar()
            if values:
                ttk.Combobox(inner_p, textvariable=fv[key], values=values,
                             width=width).pack(fill="x", padx=14)
            else:
                e = tk.Entry(inner_p, textvariable=fv[key], width=width+4)
                e.pack(fill="x", padx=14); add_context_menu(e)

        frow("Publication Type:", "pub_type",
             values=["Research Paper","Journal Article","Conference Paper",
                     "Monthly Report","Annual Report","Thesis","Book Chapter","Other"])
        frow("Year:", "pub_year")
        frow("Title:", "title")
        frow("Authors (comma-separated):", "authors")
        frow("Journal / Source / Publisher:", "journal_source")
        frow("DOI / ISBN / Report No.:", "doi_isbn")
        frow("Artifacts Referenced (Reg Nos, comma-separated):", "artifacts_referenced")
        frow("Page Numbers:", "page_numbers")

        tk.Label(inner_p, text="Abstract / Notes:", bg="#f0f0f0",
                 font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
        abstract_t = tk.Text(inner_p, height=4, width=50, wrap="word")
        abstract_t.pack(fill="x", padx=14); add_context_menu(abstract_t)

        # File upload
        tk.Label(inner_p, text="Upload File (PDF/Word/etc):", bg="#f0f0f0",
                 font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
        file_frame = tk.Frame(inner_p, bg="#f0f0f0"); file_frame.pack(fill="x", padx=14)
        fv["file_path"] = tk.StringVar()
        file_lbl = tk.Label(file_frame, text="No file selected", bg="#e8e8e8",
                            width=36, anchor="w", relief="sunken")
        file_lbl.pack(side="left", padx=(0,6))
        def browse_file():
            fp = filedialog.askopenfilename(
                title="Select Publication File",
                filetypes=[("All Files","*.*"),("PDF","*.pdf"),
                            ("Word","*.docx"),("Excel","*.xlsx")])
            if fp:
                media_dir = os.path.join(DATA_FOLDER, "publications")
                os.makedirs(media_dir, exist_ok=True)
                dest = os.path.join(media_dir, os.path.basename(fp))
                import shutil as _shutil
                _shutil.copy2(fp, dest)
                fv["file_path"].set(dest)
                file_lbl.config(text=os.path.basename(fp))
        tk.Button(file_frame, text="Browse & Upload", bg="#1A5276", fg="white",
                  command=browse_file).pack(side="left")

        def save_pub():
            if not fv["title"].get().strip():
                messagebox.showwarning("Warning","Title is required."); return
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""INSERT INTO publications
                (pub_type, pub_year, title, authors, journal_source,
                 doi_isbn, artifacts_referenced, page_numbers, abstract,
                 file_path, added_by, added_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                (fv["pub_type"].get(), fv["pub_year"].get(),
                 fv["title"].get().strip(), fv["authors"].get(),
                 fv["journal_source"].get(), fv["doi_isbn"].get(),
                 fv["artifacts_referenced"].get(), fv["page_numbers"].get(),
                 abstract_t.get("1.0","end").strip(),
                 fv["file_path"].get(),
                 current_user["username"],
                 datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            conn.commit(); conn.close()
            log_action("PUBLICATION_ADD", fv["title"].get()[:60])
            load_publications(); d.destroy()
            messagebox.showinfo("Saved ✓","Publication record saved!")

        tk.Button(inner_p, text="💾  Save Publication", command=save_pub,
                  bg="#1A5276", fg="white", font=("Arial",10,"bold"),
                  width=26).pack(pady=12, padx=14)

    def open_file_selected():
        sel = pub_tree.selection()
        if not sel:
            messagebox.showwarning("Select","Select a record first."); return
        rec_id = pub_tree.item(sel[0])["values"][0]
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT file_path FROM publications WHERE id=?", (rec_id,))
        row = cursor.fetchone(); conn.close()
        if row and row[0] and os.path.exists(str(row[0])):
            if sys.platform == "win32":
                os.startfile(row[0])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", row[0]])
        else:
            messagebox.showinfo("No File","No file attached to this record.")

    def delete_publication():
        sel = pub_tree.selection()
        if not sel: messagebox.showwarning("Select","Select a record first."); return
        if current_user["role"] != "admin":
            messagebox.showerror("Permission","Only admin can delete publication records."); return
        rec_id = pub_tree.item(sel[0])["values"][0]
        if messagebox.askyesno("Confirm","Delete this publication record?"):
            conn = get_connection()
            conn.execute("DELETE FROM publications WHERE id=?", (rec_id,))
            conn.commit(); conn.close()
            load_publications()

    def export_pub_pdf():
        """Export publication list to PDF."""
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT pub_type, pub_year, title, authors, journal_source,
                          doi_isbn, artifacts_referenced, page_numbers
                          FROM publications ORDER BY pub_year DESC""")
        rows = cursor.fetchall(); conn.close()
        if not rows:
            messagebox.showwarning("No Data","No publications found."); return
        from reportlab.lib.units import cm
        filename = os.path.join(os.path.expanduser("~"), "Documents",
                                f"Publications_{date.today()}.pdf")
        doc = SimpleDocTemplate(filename, pagesize=landscape(A4),
                                leftMargin=1.5*cm, rightMargin=1.5*cm,
                                topMargin=1.5*cm, bottomMargin=1.5*cm)
        W = landscape(A4)[0] - 3*cm
        hdr_st = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=10,
                                alignment=1, textColor=colors.white)
        cell_st = ParagraphStyle('C', fontName='Helvetica', fontSize=8, leading=11)
        cell_c  = ParagraphStyle('CC', fontName='Helvetica', fontSize=8,
                                 leading=11, alignment=1)
        elements = []
        hdr = Table([[Paragraph("PUBLICATION & CITATION REGISTER", hdr_st)],
                     [Paragraph(f"Generated: {date.today()}  |  "
                                f"By: {current_user['username']}  |  "
                                f"Total: {len(rows)} records", cell_c)]],
                    colWidths=[W])
        hdr.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
            ('BACKGROUND',(0,1),(-1,1),colors.HexColor('#2471A3')),
            ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8)]))
        elements.append(hdr); elements.append(Spacer(1,8))
        hdrs = ["Type","Year","Title","Authors","Journal/Source","DOI/ISBN",
                "Artifacts Ref.","Pages"]
        cws = [2.5*cm,1.2*cm,6*cm,4.5*cm,4*cm,3*cm,3.5*cm,1.8*cm]
        data = [[Paragraph(h, hdr_st) for h in hdrs]]
        for row in rows:
            data.append([Paragraph(str(v) if v else "—", cell_st if i!=0 else cell_c)
                         for i,v in enumerate(row)])
        tbl = Table(data, colWidths=cws, repeatRows=1)
        tbl.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
            ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#EBF5FB')]),
            ('GRID',(0,0),(-1,-1),0.4,colors.HexColor('#BDC3C7')),
            ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
            ('VALIGN',(0,0),(-1,-1),'TOP')]))
        elements.append(tbl)
        doc.build(elements)
        log_action("PUB_PDF_EXPORT",f"{len(rows)} records")
        if messagebox.askyesno("✅ Done",f"Saved!\n{filename}\n\nOpen now?"):
            os.startfile(filename)

    pub_btn_f = tk.Frame(tab_pub, bg="#f0f0f0"); pub_btn_f.pack(pady=6)
    if current_user["role"] in ["admin","editor"]:
        tk.Button(pub_btn_f, text="➕  Add Publication / Report", bg="#1A5276", fg="white",
                  width=24, font=("Arial",9,"bold"),
                  command=open_add_publication).pack(side="left", padx=4)
    tk.Button(pub_btn_f, text="📂  Open File", bg="#117A65", fg="white",
              width=14, command=open_file_selected).pack(side="left", padx=4)
    tk.Button(pub_btn_f, text="📄  Export PDF", bg="#6C3483", fg="white",
              width=14, command=export_pub_pdf).pack(side="left", padx=4)
    tk.Button(pub_btn_f, text="🔄  Refresh", bg="#5F5E5A", fg="white",
              width=12, command=load_publications).pack(side="left", padx=4)
    if current_user["role"] == "admin":
        tk.Button(pub_btn_f, text="🗑  Delete", bg="#922B21", fg="white",
                  width=10, command=delete_publication).pack(side="left", padx=4)

    # Legend
    pub_leg = tk.Frame(tab_pub, bg="#f0f0f0"); pub_leg.pack(pady=(0,4))
    for bg, txt in [("#EBF5FB","🔵 Research Paper/Article/Thesis"),
                    ("#D5F5E3","🟢 Monthly/Annual Report"),
                    ("#FFFFFF","⬜ Other")]:
        tk.Label(pub_leg, text=f"  {txt}  ", bg=bg, font=("Arial",8),
                 relief="solid", bd=1, padx=4).pack(side="left", padx=3)
    load_publications()

    # ======== TAB - DATABASE MAINTENANCE (admin only) ========
    if current_user["role"] == "admin":
        tab_maint = tk.Frame(settings_notebook, bg="#f0f0f0")
        settings_notebook.add(tab_maint, text="  🔧 DB Maintenance  ")

        tk.Label(tab_maint, text="Database Maintenance & Quality Control",
                 font=("Arial",12,"bold"), bg="#2C3E50", fg="white").pack(fill="x", pady=0)
        tk.Label(tab_maint,
                 text="VACUUM, integrity check, duplicate detection, data quality reports",
                 font=("Arial",8,"italic"), bg="#EBF5FB", fg="#1A5276").pack(fill="x")

        maint_log = tk.Text(tab_maint, height=18, bg="#1C2833", fg="#ECF0F1",
                            font=("Courier",9), wrap="word", state="disabled")
        maint_log.pack(fill="both", expand=True, padx=10, pady=8)

        vsb_m = ttk.Scrollbar(maint_log, orient="vertical", command=maint_log.yview)
        maint_log.configure(yscrollcommand=vsb_m.set)

        def mlog(msg, color="#ECF0F1"):
            maint_log.config(state="normal")
            maint_log.insert("end", msg + "\n")
            maint_log.tag_add(f"c{id(msg)}", f"end-{len(msg)+1}c", "end-1c")
            maint_log.tag_config(f"c{id(msg)}", foreground=color)
            maint_log.see("end")
            maint_log.config(state="disabled")

        def mlog_clear():
            maint_log.config(state="normal")
            maint_log.delete("1.0","end")
            maint_log.config(state="disabled")

        def run_vacuum():
            mlog_clear()
            mlog("▶ Running VACUUM...", "#E67E22")
            try:
                size_before = os.path.getsize(DB_PATH) / 1024
                conn = get_connection()
                conn.execute("VACUUM")
                conn.close()
                size_after = os.path.getsize(DB_PATH) / 1024
                saved = size_before - size_after
                mlog(f"✅ VACUUM complete.", "#1E8449")
                mlog(f"   Before: {size_before:.1f} KB", "#AEB6BF")
                mlog(f"   After:  {size_after:.1f} KB", "#AEB6BF")
                mlog(f"   Saved:  {saved:.1f} KB ({saved/size_before*100:.1f}%)", "#27AE60")
                log_action("DB_VACUUM", f"Saved {saved:.1f} KB")
            except Exception as e:
                mlog(f"❌ Error: {e}", "#E74C3C")

        def run_integrity():
            mlog_clear()
            mlog("▶ Running PRAGMA integrity_check...", "#E67E22")
            try:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("PRAGMA integrity_check")
                results = cursor.fetchall()
                conn.close()
                if results[0][0] == "ok":
                    mlog("✅ Database integrity: OK — no errors found.", "#1E8449")
                else:
                    for r in results:
                        mlog(f"⚠ {r[0]}", "#E74C3C")
                log_action("DB_INTEGRITY", str(results[0][0]))
            except Exception as e:
                mlog(f"❌ Error: {e}", "#E74C3C")

        def find_duplicates():
            mlog_clear()
            mlog("▶ Checking for duplicate reg_numbers...", "#E67E22")
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""SELECT reg_number, COUNT(*) as cnt FROM artifacts
                              GROUP BY reg_number HAVING cnt > 1 ORDER BY cnt DESC""")
            dups = cursor.fetchall()
            if dups:
                mlog(f"⚠ Found {len(dups)} duplicate reg_numbers:", "#E67E22")
                for reg, cnt in dups:
                    mlog(f"   {reg} — {cnt} records", "#E74C3C")
            else:
                mlog("✅ No duplicate reg_numbers found.", "#1E8449")

            mlog("\n▶ Checking for duplicate artifact names (same name + site)...", "#E67E22")
            cursor.execute("""SELECT name_en, excavation_site, COUNT(*) as cnt
                              FROM artifacts WHERE name_en IS NOT NULL AND name_en!=''
                              GROUP BY name_en, excavation_site HAVING cnt > 1
                              ORDER BY cnt DESC LIMIT 20""")
            dups2 = cursor.fetchall()
            if dups2:
                mlog(f"⚠ Found {len(dups2)} name+site duplicates (top 20):", "#E67E22")
                for name, site, cnt in dups2:
                    mlog(f"   '{name}' at '{site}' — {cnt} records", "#B7950B")
            else:
                mlog("✅ No name+site duplicates found.", "#1E8449")
            conn.close()
        def find_duplicate_photos():
            mlog_clear()
            mlog("▶ Checking for duplicate photos (same artifact, similar filename)...", "#E67E22")
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""SELECT artifact_id, reg_number, file_path, id
                              FROM artifact_media WHERE media_type='photo'
                              ORDER BY artifact_id""")
            rows = cursor.fetchall()
            conn.close()

            from collections import defaultdict
            groups = defaultdict(list)
            for art_id, reg_no, fpath, media_id in rows:
                stub = os.path.splitext(os.path.basename(fpath or ""))[0]
                stub = re.sub(r'_\d+kb$', '', stub)  # strip auto-added size suffix
                stub = re.sub(r'_edit_\d+$', '', stub)
                groups[(art_id, stub)].append((media_id, fpath, reg_no))

            dup_count = 0
            for (art_id, stub), items in groups.items():
                if len(items) > 1:
                    dup_count += 1
                    reg_no = items[0][2]
                    mlog(f"⚠ {reg_no} has {len(items)} similar photos:", "#E67E22")
                    for media_id, fpath, _ in items:
                        mlog(f"     id={media_id}: {os.path.basename(fpath or '?')}", "#AEB6BF")

            if dup_count == 0:
                mlog("✅ No duplicate photos found.", "#1E8449")
            else:
                mlog(f"\n⚠ Found {dup_count} artifact(s) with possible duplicate photos.", "#E67E22")
                mlog("Go to each artifact's Media Manager to review and delete extras.", "#AEB6BF")
            log_action("DB_FIND_DUP_PHOTOS", f"{dup_count} groups found")
        def delete_duplicate_photos():
            if not messagebox.askyesno("Confirm Delete Duplicates",
                    "This will find all duplicate photos (same artifact, similar filename)\n"
                    "and permanently delete all but the FIRST copy of each.\n\n"
                    "This cannot be undone. Continue?"):
                return
            mlog_clear()
            mlog("▶ Deleting duplicate photos...", "#E67E22")
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""SELECT artifact_id, reg_number, file_path, id
                              FROM artifact_media WHERE media_type='photo'
                              ORDER BY artifact_id, id""")
            rows = cursor.fetchall()

            from collections import defaultdict
            groups = defaultdict(list)
            for art_id, reg_no, fpath, media_id in rows:
                stub = os.path.splitext(os.path.basename(fpath or ""))[0]
                stub = re.sub(r'_\d+kb$', '', stub)
                stub = re.sub(r'_edit_\d+$', '', stub)
                groups[(art_id, stub)].append((media_id, fpath, reg_no))

            deleted = 0
            for (art_id, stub), items in groups.items():
                if len(items) > 1:
                    # keep the first (lowest id), delete the rest
                    to_delete = items[1:]
                    for media_id, fpath, reg_no in to_delete:
                        cursor.execute("DELETE FROM artifact_media WHERE id=?", (media_id,))
                        deleted += 1
                        mlog(f"   Deleted id={media_id} ({reg_no}: {os.path.basename(fpath or '?')})", "#E74C3C")
                        # optionally remove the physical file too
                        try:
                            if fpath and os.path.exists(fpath):
                                os.remove(fpath)
                        except Exception:
                            pass

            conn.commit()
            conn.close()
            mlog(f"\n✅ Deleted {deleted} duplicate photo record(s).", "#1E8449")
            log_action("DB_DELETE_DUP_PHOTOS", f"Deleted {deleted} duplicate photos")

        def data_quality_report():
            mlog_clear()
            mlog("▶ Data Quality Report", "#2E86C1")
            mlog("=" * 50, "#4D5656")
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM artifacts")
            total = cursor.fetchone()[0]
            mlog(f"\n📊 Total artifacts: {total}", "#ECF0F1")

            checks = [
                ("name_en",        "Missing artifact name"),
                ("material",       "Missing material"),
                ("excavation_site","Missing excavation site"),
                ("found_date",     "Missing found date"),
                ("layer",          "Missing layer"),
                ("grid_ref",       "Missing grid reference"),
                ("researcher",     "Missing researcher"),
                ("condition",      "Missing condition"),
                ("gps_lat",        "Missing GPS"),
                ("photo_path",     "Missing photo path (inline)"),
                ("description",    "Missing description"),
                ("permit_number",  "Missing permit number"),
            ]
            mlog("\n⚠ Incomplete Records:", "#E67E22")
            for col, label in checks:
                cursor.execute(
                    f"SELECT COUNT(*) FROM artifacts WHERE {col} IS NULL OR {col}=''")
                cnt = cursor.fetchone()[0]
                pct = cnt/total*100 if total else 0
                color = "#E74C3C" if pct > 30 else "#E67E22" if pct > 10 else "#1E8449"
                mlog(f"   {label}: {cnt} ({pct:.1f}%)", color)

            # Photo coverage
            cursor.execute("""SELECT COUNT(*) FROM artifacts a
                              WHERE EXISTS (SELECT 1 FROM artifact_media m
                              WHERE m.artifact_id=a.id AND m.media_type='photo')""")
            with_media = cursor.fetchone()[0]
            mlog(f"\n📷 Artifacts with media photos: {with_media} ({with_media/total*100:.1f}%)",
                 "#1E8449" if with_media/total > 0.5 else "#E67E22")

            # Conservation coverage
            cursor.execute("""SELECT COUNT(DISTINCT artifact_id) FROM conservation_records""")
            with_cons = cursor.fetchone()[0]
            mlog(f"🧪 Artifacts with conservation records: {with_cons} ({with_cons/total*100:.1f}%)",
                 "#AEB6BF")

            # Sample coverage
            cursor.execute("""SELECT COUNT(DISTINCT artifact_id) FROM sample_records""")
            with_samp = cursor.fetchone()[0]
            mlog(f"🔬 Artifacts with analysis records: {with_samp} ({with_samp/total*100:.1f}%)",
                 "#AEB6BF")

            conn.close()
            mlog("\n✅ Quality report complete.", "#1E8449")
            log_action("DB_QUALITY_REPORT", f"Total: {total}")

        def reindex_db():
            mlog_clear()
            mlog("▶ Rebuilding indexes...", "#E67E22")
            try:
                conn = get_connection()
                for idx in ["idx_year_code","idx_excavation_site","idx_material",
                            "idx_project","idx_reg_number","idx_date_added"]:
                    conn.execute(f"DROP INDEX IF EXISTS {idx}")
                conn.execute("CREATE INDEX idx_year_code ON artifacts(year_code)")
                conn.execute("CREATE INDEX idx_excavation_site ON artifacts(excavation_site)")
                conn.execute("CREATE INDEX idx_material ON artifacts(material)")
                conn.execute("CREATE INDEX idx_project ON artifacts(project)")
                conn.execute("CREATE INDEX idx_reg_number ON artifacts(reg_number)")
                conn.execute("CREATE INDEX idx_date_added ON artifacts(date_added)")
                conn.commit(); conn.close()
                mlog("✅ All indexes rebuilt successfully.", "#1E8449")
                log_action("DB_REINDEX", "Indexes rebuilt")
            except Exception as e:
                mlog(f"❌ Error: {e}", "#E74C3C")

        def fix_data_formatting():
            mlog_clear()
            mlog("Fixing weight, quantity and layer formatting...", "#E67E22")
            conn = get_connection()
            cursor = conn.cursor()
            fixed = 0
            cursor.execute("SELECT id, weight FROM artifacts WHERE weight IS NOT NULL AND weight != ''")
            for art_id, w in cursor.fetchall():
                new_w = format_weight_value(w)
                if new_w != w:
                    cursor.execute("UPDATE artifacts SET weight=? WHERE id=?", (new_w, art_id))
                    fixed += 1
            for col in ("quantity", "layer"):
                cursor.execute("SELECT id, " + col + " FROM artifacts WHERE " + col + " IS NOT NULL AND " + col + " != ''")
                for art_id, v in cursor.fetchall():
                    new_v = format_number_padding(v)
                    if new_v != v:
                        cursor.execute("UPDATE artifacts SET " + col + "=? WHERE id=?", (new_v, art_id))
                        fixed += 1
            conn.commit()
            conn.close()
            mlog("Fixed " + str(fixed) + " field value(s) across weight, quantity and layer.", "#1E8449")
            log_action("DB_FIX_DATA_FORMATTING", "Fixed " + str(fixed) + " values")

        maint_btn_f = tk.Frame(tab_maint, bg="#f0f0f0")
        maint_btn_f.pack(fill="x", padx=10, pady=6)
        BTN_M = dict(fg="white", font=("Arial",9), width=20)
        tk.Button(maint_btn_f, text="VACUUM (Shrink DB)",
                  bg="#1A5276", command=run_vacuum, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="Integrity Check",
                  bg="#1E8449", command=run_integrity, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="Find Duplicates",
                  bg="#B7950B", command=find_duplicates, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="  Find Duplicate Photos",
                  bg="#D35400", command=find_duplicate_photos, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="🗑️  Delete Duplicate Photos",
                  bg="#A32D2D", command=delete_duplicate_photos, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="Data Quality Report",
                  bg="#6C3483", command=data_quality_report, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="Rebuild Indexes",
                  bg="#117A65", command=reindex_db, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="Fix Weight/Qty/Layer Format",
                  bg="#2E86C1", command=fix_data_formatting, **BTN_M).pack(side="left", padx=3)
        tk.Button(maint_btn_f, text="Clear Log",
                  bg="#5F5E5A", command=mlog_clear, width=10,
                  font=("Arial",9), fg="white").pack(side="right", padx=3)

        mlog("Database Maintenance Console ready.", "#2E86C1")
        mlog("Select an operation above to begin.", "#AEB6BF")    
    show_dashboard(notebook)
    # ── Keyboard Shortcuts ────────────────────────────────────────────────────
    def _kb_new(e=None):
        if current_user["role"] in ["admin","editor"]:
            notebook.select(1)   # switch to Artifacts tab (index 1 after Dashboard)
            root.after(100, lambda: open_add_window(
                next((w for w in root.winfo_children()
                      if hasattr(w,"winfo_children")), root)))
    def _kb_focus_search(e=None):
        notebook.select(1)

    def _kb_backup(e=None):
        do_auto_backup()

    def _kb_close_top(e=None):
        fw = root.focus_get()
        if fw:
            top = fw.winfo_toplevel()
            if top != root:
                top.destroy()

    root.bind_all("<Control-n>", lambda e: open_add_window_from_kb())
    root.bind_all("<Control-N>", lambda e: open_add_window_from_kb())
    root.bind_all("<Control-f>", lambda e: notebook.select(1))
    root.bind_all("<Control-F>", lambda e: notebook.select(1))
    root.bind_all("<Control-b>", lambda e: do_auto_backup())
    root.bind_all("<Control-B>", lambda e: do_auto_backup())
    root.bind_all("<Escape>",    _kb_close_top)
    root.bind_all("<F5>",        lambda e: show_dashboard(notebook))
    root.bind_all("<F1>",        lambda e: _show_keyboard_help())

    # Artifact tab navigation
    root.bind_all("<Control-Tab>", lambda e: notebook.select(
        (notebook.index(notebook.select()) + 1) % notebook.index("end")))

    # Scroll the tab strip with the mouse wheel — with 15 top-level tabs the
    # strip can be wider than even a maximized window, so wheel-scrolling
    # over the tab labels is the practical way to reach tabs off-screen.
    def _make_tab_wheel_scroller(nb):
        def _on_wheel(event):
            hit = nb.identify(event.x, event.y)
            if hit not in ("label", "text", "image", "padding"):
                return  # only hijack the scroll when it's over the tab strip itself
            try:
                n = nb.index("end")
                if n <= 1:
                    return
                current = nb.index(nb.select())
                delta = getattr(event, "delta", 0)
                if delta > 0 or getattr(event, "num", None) == 4:
                    nb.select((current - 1) % n)
                else:
                    nb.select((current + 1) % n)
            except Exception:
                pass
        nb.bind("<MouseWheel>", _on_wheel)      # Windows / macOS
        nb.bind("<Button-4>", _on_wheel)        # Linux scroll up
        nb.bind("<Button-5>", _on_wheel)        # Linux scroll down

    _make_tab_wheel_scroller(notebook)
    _make_tab_wheel_scroller(settings_notebook)

    def open_add_window_from_kb():
        if current_user["role"] in ["admin","editor"]:
            # get tree from artifacts tab
            for w in root.winfo_children():
                pass  # tree is in closure of show_main, use global ref
        # Simpler: just navigate to Artifacts tab and trigger + Add New via event
        notebook.select(1)

    def _show_keyboard_help():
        hw = tk.Toplevel(root)
        hw.title("Keyboard Shortcuts")
        hw.geometry("400x320")
        hw.configure(bg="#f0f0f0")
        hw.resizable(False, False)
        tk.Label(hw, text="⌨  Keyboard Shortcuts",
                 font=("Arial",12,"bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)
        shortcuts = [
            ("Ctrl + N",      "Go to Artifacts tab (Add New)"),
            ("Ctrl + F",      "Go to Artifacts tab (Search)"),
            ("Ctrl + B",      "Create Backup Now"),
            ("Ctrl + Tab",    "Next Tab"),
            ("Escape",        "Close current popup window"),
            ("F5",            "Refresh Dashboard"),
            ("F1",            "This help screen"),
            ("Ctrl+Click",    "Multi-select artifacts (Bulk Edit)"),
            ("Shift+Click",   "Range-select artifacts"),
            ("Double-click",  "View artifact details"),
            ("Enter (search)","Run search"),
            ("Enter (login)", "Login"),
        ]
        for keys, desc in shortcuts:
            row = tk.Frame(hw, bg="#f0f0f0")
            row.pack(fill="x", padx=16, pady=2)
            tk.Label(row, text=keys, font=("Courier",9,"bold"), bg="#EBF5FB",
                     fg="#1A5276", width=16, anchor="w", relief="solid", bd=1,
                     padx=4).pack(side="left")
            tk.Label(row, text=desc, font=("Arial",9), bg="#f0f0f0",
                     fg="#333", anchor="w").pack(side="left", padx=8)
        tk.Button(hw, text="Close", bg="#5F5E5A", fg="white",
                  command=hw.destroy).pack(pady=10)
        hw.bind("<Escape>", lambda e: hw.destroy())
        hw.bind("<F1>",     lambda e: hw.destroy())

    # ── Overdue Alerts (run 3 seconds after startup) ──────────────────────────
    def _check_overdue_alerts():
        alerts = []
        today = str(date.today())
        conn = get_connection()
        cursor = conn.cursor()

        # 1. Overdue loan returns
        cursor.execute("""SELECT reg_number, expected_return, destination
                          FROM transfers
                          WHERE status='Sent'
                          AND expected_return IS NOT NULL AND expected_return!=''
                          AND expected_return < ?
                          ORDER BY expected_return ASC""", (today,))
        loans = cursor.fetchall()
        if loans:
            alerts.append(f"📤  OVERDUE LOANS ({len(loans)}):")
            for reg, exp, dest in loans[:5]:
                alerts.append(f"   • {reg} → {dest}  (due: {exp})")
            if len(loans) > 5:
                alerts.append(f"   ... and {len(loans)-5} more")

        # 2. Conservation reviews due
        cursor.execute("""SELECT r.reg_number, c.next_review_date, c.treatment_type
                          FROM conservation_records c
                          JOIN artifacts r ON c.artifact_id = r.id
                          WHERE c.next_review_date IS NOT NULL
                          AND c.next_review_date != ''
                          AND c.next_review_date <= ?
                          ORDER BY c.next_review_date ASC""", (today,))
        reviews = cursor.fetchall()
        if reviews:
            alerts.append(f"\n🧪  CONSERVATION REVIEWS DUE ({len(reviews)}):")
            for reg, rev_date, ttype in reviews[:5]:
                alerts.append(f"   • {reg} — {ttype}  (due: {rev_date})")
            if len(reviews) > 5:
                alerts.append(f"   ... and {len(reviews)-5} more")

        # 3. Data quality warning (>20% missing critical fields)
        cursor.execute("SELECT COUNT(*) FROM artifacts")
        total = cursor.fetchone()[0]
        if total > 0:
            cursor.execute("""SELECT COUNT(*) FROM artifacts
                              WHERE found_date IS NULL OR found_date=''""")
            missing_dates = cursor.fetchone()[0]
            if missing_dates / total > 0.3:
                alerts.append(f"\n⚠  DATA QUALITY: {missing_dates} artifacts missing found_date ({missing_dates/total*100:.0f}%)")

        conn.close()

        if alerts:
            alert_win = tk.Toplevel(root)
            alert_win.title("⚠  System Alerts")
            alert_win.geometry("520x380")
            alert_win.configure(bg="#f0f0f0")
            alert_win.resizable(False, True)

            tk.Label(alert_win, text="⚠  System Alerts",
                     font=("Arial",12,"bold"), bg="#922B21", fg="white").pack(fill="x", pady=0)
            tk.Label(alert_win,
                     text=f"The following items require your attention — {today}",
                     bg="#FADBD8", fg="#7B241C", font=("Arial",9,"italic")).pack(fill="x")

            txt = tk.Text(alert_win, bg="#1C2833", fg="#ECF0F1",
                          font=("Courier",9), wrap="word", padx=10, pady=8)
            txt.pack(fill="both", expand=True, padx=8, pady=8)
            for line in alerts:
                if line.startswith("📤") or line.startswith("🧪") or line.startswith("⚠"):
                    txt.insert("end", line + "\n", "hdr")
                elif line.startswith("   •"):
                    txt.insert("end", line + "\n", "item")
                else:
                    txt.insert("end", line + "\n")
            txt.tag_config("hdr",  foreground="#E67E22", font=("Courier",9,"bold"))
            txt.tag_config("item", foreground="#AED6F1")
            txt.config(state="disabled")

            btn_f = tk.Frame(alert_win, bg="#f0f0f0")
            btn_f.pack(pady=6)
            tk.Button(btn_f, text="Go to Transfers", bg="#185FA5", fg="white",
                      command=lambda: [alert_win.destroy(),
                                       notebook.select([i for i,t in enumerate(notebook.tabs())
                                                        if "Transfer" in notebook.tab(t,"text")][0]
                                                        if any("Transfer" in notebook.tab(t,"text")
                                                               for t in notebook.tabs()) else 0)]
                      ).pack(side="left", padx=5)
            tk.Button(btn_f, text="Dismiss", bg="#5F5E5A", fg="white",
                      command=alert_win.destroy).pack(side="left", padx=5)
            alert_win.bind("<Escape>", lambda e: alert_win.destroy())
            log_action("OVERDUE_ALERT_SHOWN",
                       f"Loans:{len(loans) if loans else 0}, Reviews:{len(reviews) if reviews else 0}")

    def _add_module_tab_or_diagnostic(display_name, add_func, import_error, call_func):
        """Try to add an optional module tab. If it can't load (missing
        dependency, import error, or a runtime exception), add a small
        diagnostic tab explaining why instead of silently doing nothing —
        a silent skip here previously meant the tab just vanished with no
        visible clue, even to the person running the app."""
        if add_func is not None:
            try:
                call_func()
                return
            except Exception as e:
                reason = str(e)
        else:
            reason = import_error or "Unknown import error."

        diag = tk.Frame(notebook, bg="#FDF2E9")
        notebook.add(diag, text=f" ⚠ {display_name} ")
        tk.Label(diag, text=f"{display_name} could not be loaded", font=("Arial", 14, "bold"),
                 bg="#FDF2E9", fg="#943126").pack(pady=(30, 10))
        tk.Label(diag, text=reason, font=("Consolas", 10), bg="#FDF2E9", fg="#5F2A0F",
                 wraplength=700, justify="left").pack(pady=(0, 15))
        tk.Label(diag, text="If this mentions a missing module (e.g. 'No module named X'), "
                             "install it and restart the app, for example:\n"
                             "    pip install python-pptx numpy matplotlib reportlab",
                 font=("Consolas", 9), bg="#FDF2E9", fg="#5F2A0F", justify="left").pack(pady=(0, 10))

    # ======== TAB - SERIATION COMPOSER ========
    _add_module_tab_or_diagnostic(
        "Seriation Composer", add_seriation_composer_tab, _seriation_import_error,
        lambda: add_seriation_composer_tab(notebook, get_connection, log_action, current_user))

    # ======== TAB - PROGRESS PRESENTATION ========
    _add_module_tab_or_diagnostic(
        "Progress Presentation", add_progress_presentation_tab, _progress_pres_import_error,
        lambda: add_progress_presentation_tab(notebook, get_connection, log_action, current_user,
                                               DATA_FOLDER, APP_ROOT))

    root.after(3000, _check_overdue_alerts)   # run 3s after startup


def _open_media_from_tree(tree):
    """Open media manager from a selected tree row."""
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select a record first!")
        return
    item = tree.item(selected[0])
    artifact_id = item["values"][-1]
    artifact = get_artifact_by_id(artifact_id)
    if artifact:
        open_media_manager(artifact_id, artifact["reg_number"])


# ======== LOAD ARTIFACTS ========
def load_artifacts(tree):
    for row in tree.get_children():
        tree.delete(row)
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT year_code, year, reg_number, reg_date, project,
               excavation_site, site_code, grid_ref, name_en,
               coin_type, material, quantity, color, weight,
               artifact_length, artifact_width,
               length_x, width_y, height_z,
               radius, thickness, layer, researcher,
               data_entry, id
        FROM artifacts
        ORDER BY
            CAST(CASE WHEN instr(year_code, '/') > 0
                 THEN substr(year_code, 1, instr(year_code, '/')-1)
                 ELSE year_code END AS INTEGER) ASC,
            CAST(CASE WHEN instr(year_code, '/') > 0
                 THEN substr(year_code, instr(year_code, '/')+1)
                 ELSE '0' END AS INTEGER) ASC,
            CAST(CASE WHEN instr(reg_number, '/') > 0
                 THEN substr(reg_number, instr(reg_number, '/')+1)
                 ELSE '0' END AS INTEGER) ASC,
            reg_number ASC
    """)
    for i, row in enumerate(cursor.fetchall()):
        tree.insert("", "end", values=row, tags=("odd" if i % 2 else "even",))
    conn.close()


def search_artifacts(search_var, material_var, condition_var, year_code_var, tree, search_field_vars=None):
    keyword   = search_var.get().strip().lower()
    material  = material_var.get()
    condition = condition_var.get()
    year_code = year_code_var.get()

    for row in tree.get_children():
        tree.delete(row)
    conn = get_connection()
    cursor = conn.cursor()
    query = """
        SELECT year_code, year, reg_number, reg_date, project,
               excavation_site, site_code, grid_ref, name_en,
               coin_type, material, quantity, color, weight,
               artifact_length, artifact_width,
               length_x, width_y, height_z,
               radius, thickness, layer, researcher,
               data_entry, id
        FROM artifacts WHERE 1=1
    """
    params = []
    if keyword:
        if search_field_vars:
            active_fields = [col_id for col_id, var in search_field_vars.items() if var.get()]
        else:
            active_fields = ["name_en","reg_number","project","excavation_site",
                             "site_code","material","year_code","coin_type"]
        if not active_fields:
            active_fields = ["name_en","reg_number"]
        clauses = " OR ".join([f"lower({f}) LIKE ?" for f in active_fields])
        query  += f" AND ({clauses})"
        params += [f"%{keyword}%"] * len(active_fields)
    query += """
        ORDER BY
            CAST(CASE WHEN instr(year_code, '/') > 0
                 THEN substr(year_code, 1, instr(year_code, '/')-1)
                 ELSE year_code END AS INTEGER) ASC,
            CAST(CASE WHEN instr(year_code, '/') > 0
                 THEN substr(year_code, instr(year_code, '/')+1)
                 ELSE '0' END AS INTEGER) ASC,
            CAST(CASE WHEN instr(reg_number, '/') > 0
                 THEN substr(reg_number, instr(reg_number, '/')+1)
                 ELSE '0' END AS INTEGER) ASC,
            reg_number ASC"""
    cursor.execute(query, params)
    for i, row in enumerate(cursor.fetchall()):
        tree.insert("", "end", values=row, tags=("odd" if i % 2 else "even",))
    conn.close()


# ======== ADD ARTIFACT ========
def open_add_window(tree):
    _sync_dd_from_artifacts()   # pull existing values into dropdown tables

    win = tk.Toplevel()
    win.title("Add New Artifact")
    win.geometry("820x820")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text="Add New Artifact", font=("Arial", 12, "bold"),
             bg="#185FA5", fg="white").pack(fill="x", pady=5)

    canvas = tk.Canvas(win, bg="#f0f0f0", highlightthickness=0)
    scrollbar = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
    sf = tk.Frame(canvas, bg="#f0f0f0")
    sf.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=sf, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    # mousewheel scroll
    def _on_mw(event):
        canvas.yview_scroll(int(-1*(event.delta/120)), "units")
    canvas.bind_all("<MouseWheel>", _on_mw)

    entries = {}
    entries["photo"] = tk.StringVar()
    LBOLD = ("Arial", 9, "bold")
    PX = 15

    def lbl(text):
        tk.Label(sf, text=text, bg="#f0f0f0", anchor="w", font=LBOLD).pack(fill="x", padx=PX, pady=(6,1))

    def section_header(text):
        """Create a visual section separator with header"""
        sep = tk.Frame(sf, bg="#185FA5", height=2)
        sep.pack(fill="x", pady=(12,8), padx=0)
        header = tk.Label(sf, text=f"  ▶  {text}", bg="#E8F4F8", fg="#185FA5", 
                         anchor="w", font=("Arial", 9, "bold"))
        header.pack(fill="x", padx=PX, pady=(0,4))

    def entry_row(key, prefill=""):
        entries[key] = tk.StringVar(value=prefill)
        e = tk.Entry(sf, textvariable=entries[key], width=58)
        e.pack(fill="x", pady=2, padx=PX)
        add_context_menu(e)

    def combo_row(key, table, width=55):
        entries[key] = tk.StringVar()
        f = make_combo_with_add(sf, entries[key], table, width=width)
        f.pack(fill="x", padx=PX, pady=2)

    def date_row(key):
        entries[key] = tk.StringVar()
        df = tk.Frame(sf, bg="#f0f0f0")
        df.pack(fill="x", padx=PX, pady=2)
        de = tk.Entry(df, textvariable=entries[key], width=46)
        de.pack(side="left", fill="x", expand=True)
        add_context_menu(de)
        tk.Button(df, text="📅", command=lambda var=entries[key]: pick_date(var),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=5)

    # ── REGISTRATION & IDENTIFICATION ─────────────────────────────────────────
    section_header("Registration & Identification")
    lbl("Year:");          combo_row("year", "dd_years", 55)
    lbl("Year Code:");     entry_row("year_code")
    lbl("Register Number:"); entry_row("reg", f"{date.today().year}/")
    lbl("Register Date:"); date_row("reg_date")

    # ── EXCAVATION CONTEXT ────────────────────────────────────────────────────
    section_header("Excavation Context")
    lbl("Project:");       combo_row("project", "dd_projects")
    lbl("Excavation Site:"); combo_row("excavation_site", "dd_exc_sites")
    lbl("Site Code:");     combo_row("site_code", "dd_site_codes")
    lbl("Grid:");          entry_row("grid")
    lbl("Layer:");         entry_row("layer")
    lbl("Context:");       combo_row("context", "dd_contexts")
    lbl("Context Number:"); entry_row("context_number")
    lbl("Found Date:");    date_row("found_date")

    # ── ARTIFACT CLASSIFICATION ───────────────────────────────────────────────
    section_header("Artifact Classification")
    lbl("Artifact Name:"); entry_row("name_en")
    lbl("Type (Coin Type etc.):"); combo_row("coin_type", "dd_types")
    lbl("Sub Type:");      combo_row("sub_type", "dd_subtypes")
    lbl("Material:");      combo_row("material", "materials")
    lbl("Shape:");         entry_row("shape")

    # ── QUANTITY & MEASUREMENTS ──────────────────────────────────────────────
    section_header("Quantity & Measurements")
    lbl("Quantity:");      entry_row("quantity")
    lbl("Weight:");        entry_row("weight")
    lbl("Artifact Length (cm):"); entry_row("artifact_length")
    lbl("Artifact Width (cm):"); entry_row("artifact_width")
    lbl("Artifact Height (cm):"); entry_row("artifact_height")
    lbl("Thickness (cm):"); entry_row("thickness")

    # ── PHYSICAL DIMENSIONS (3D coordinates) ─────────────────────────────────
    section_header("3D Coordinates (excavation grid)")
    lbl("X (cm):");        entry_row("x")
    lbl("Y (cm):");        entry_row("y")
    lbl("Z (cm):");        entry_row("z")
    lbl("Radius (cm):");   entry_row("radius")
    lbl("Thickness (cm):"); entry_row("thickness")

    # ── APPEARANCE & CONDITION ────────────────────────────────────────────────
    section_header("Appearance & Condition")
    lbl("Color:");         combo_row("color", "dd_colors")
    lbl("Munsell Color Code:")
    munsell_frame = tk.Frame(sf, bg="#f0f0f0")
    munsell_frame.pack(fill="x", padx=PX, pady=2)
    entries["munsell_color"] = tk.StringVar()
    munsell_entry = tk.Entry(munsell_frame, textvariable=entries["munsell_color"],
                              width=30, font=("Arial",9))
    munsell_entry.pack(side="left")
    add_context_menu(munsell_entry)
    tk.Label(munsell_frame, text="  e.g. 10YR 7/4, 5YR 6/6",
             bg="#f0f0f0", fg="#888", font=("Arial",8,"italic")).pack(side="left")
    lbl("Condition:");     combo_row("condition", "dd_conditions")

    # ── STORAGE & LOCATION ────────────────────────────────────────────────────
    section_header("Storage & Location")
    lbl("Storage Location:")
    combo_row("storage", "dd_storages")
    lbl("Rack Number & Box Number:")
    rack_frame = tk.Frame(sf, bg="#f0f0f0")
    rack_frame.pack(fill="x", padx=PX, pady=2)
    entries["rack_number"] = tk.StringVar()
    rack_entry = tk.Entry(rack_frame, textvariable=entries["rack_number"], width=15)
    rack_entry.pack(side="left")
    add_context_menu(rack_entry)
    tk.Label(rack_frame, text="    Box:", bg="#f0f0f0",
             font=("Arial",9,"bold")).pack(side="left")
    entries["box_number"] = tk.StringVar()
    box_entry = tk.Entry(rack_frame, textvariable=entries["box_number"], width=15)
    box_entry.pack(side="left", padx=6)
    add_context_menu(box_entry)
    tk.Label(rack_frame, text="  e.g. R-03, B-12",
             bg="#f0f0f0", fg="#888", font=("Arial",8,"italic")).pack(side="left")

    # ── GPS & GEOGRAPHICAL ────────────────────────────────────────────────────
    section_header("GPS & Geographical Data")
    lbl("GPS Coordinates (Latitude / Longitude / Altitude):")
    gps_frame = tk.Frame(sf, bg="#f0f0f0")
    gps_frame.pack(fill="x", padx=PX, pady=2)
    entries["gps_lat"] = tk.StringVar()
    entries["gps_lon"] = tk.StringVar()
    entries["altitude_m"] = tk.StringVar()
    tk.Label(gps_frame, text="Lat:", bg="#f0f0f0", font=("Arial",8,"bold")).pack(side="left")
    tk.Entry(gps_frame, textvariable=entries["gps_lat"], width=14).pack(side="left", padx=3)
    tk.Label(gps_frame, text="Lon:", bg="#f0f0f0", font=("Arial",8,"bold")).pack(side="left", padx=(6,0))
    tk.Entry(gps_frame, textvariable=entries["gps_lon"], width=14).pack(side="left", padx=3)
    tk.Label(gps_frame, text="Alt (m):", bg="#f0f0f0", font=("Arial",8,"bold")).pack(side="left", padx=(6,0))
    tk.Entry(gps_frame, textvariable=entries["altitude_m"], width=8).pack(side="left", padx=3)
    tk.Label(gps_frame, text="e.g. 7.2906, 80.6337, 250",
             bg="#f0f0f0", fg="#888", font=("Arial",8,"italic")).pack(side="left", padx=6)

    # ── RESEARCH & DOCUMENTATION ──────────────────────────────────────────────
    section_header("Research & Documentation")
    lbl("Researcher:")    ; combo_row("researcher", "dd_researchers")
    lbl("Data Entry By:") ; combo_row("data_entry", "dd_data_entries")
    lbl("Plans/Sketch:")  ; entry_row("plans")

    # ── PERMITS & LEGAL STATUS ────────────────────────────────────────────────
    section_header("Permits & Legal Status")
    lbl("Excavation Permit No.:")
    permit_frame = tk.Frame(sf, bg="#f0f0f0")
    permit_frame.pack(fill="x", padx=PX, pady=2)
    entries["permit_number"] = tk.StringVar()
    pe = tk.Entry(permit_frame, textvariable=entries["permit_number"], width=30)
    pe.pack(side="left")
    add_context_menu(pe)
    tk.Label(permit_frame, text="  Legal Status:", bg="#f0f0f0",
             font=("Arial",9,"bold")).pack(side="left", padx=(10,2))
    entries["legal_status"] = tk.StringVar(value="Registered")
    ls_combo = ttk.Combobox(permit_frame, textvariable=entries["legal_status"],
                 values=["Registered","Under Review","Restricted","Classified"],
                 width=14, state="readonly")
    ls_combo.pack(side="left", padx=4)

    # ── DESCRIPTION & MEDIA ───────────────────────────────────────────────────
    section_header("Description & Media")
    lbl("Description:")
    desc_widget = tk.Text(sf, height=4, width=58, wrap="word")
    desc_widget.pack(pady=2, padx=PX)
    add_context_menu(desc_widget)

    # Photo with integrated Color Balance
    lbl("Artifact Photo:")
    photo_frame = tk.Frame(sf, bg="#f0f0f0")
    photo_frame.pack(fill="x", padx=PX, pady=2)
    photo_label = tk.Label(photo_frame, text="No photo selected", bg="#e8e8e8", width=38, height=2, anchor="w")
    photo_label.pack(side="left", padx=5)

    # Store photo editing state
    photo_editor_state = {
        "original_path": "",
        "edited_path": "",
        "original_image": None,
        "edited_image": None,
        "brightness": 1.0,
        "contrast": 1.0,
        "saturation": 1.0,
    }

    def select_photo():
        f = filedialog.askopenfilename(title="Select Photo",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.gif *.bmp")])
        if f:
            entries["photo"].set(f)
            photo_label.config(text=os.path.basename(f))
            photo_editor_state["original_path"] = f
            # Try to load image for editing
            try:
                from PIL import Image
                photo_editor_state["original_image"] = Image.open(f)
                photo_editor_state["edited_image"] = photo_editor_state["original_image"].copy()
                photo_editor_state["edited_path"] = f
                # Show color balance section
                color_balance_frame.pack(fill="x", padx=PX, pady=(8,0), before=site_plan_lbl)
            except:
                photo_editor_state["original_image"] = None
                messagebox.showwarning("Warning", "Could not load photo for editing.\nPhotograph will be saved as-is.")

    tk.Button(photo_frame, text="Select Photo", command=select_photo,
              bg="#854F0B", fg="white", width=14).pack(side="left")
    tk.Button(photo_frame, text="Clear",
              command=lambda: [
                  entries["photo"].set(""), 
                  photo_label.config(text="No photo selected"),
                  photo_editor_state.update({"original_image": None, "edited_image": None}),
                  color_balance_frame.pack_forget()
              ],
              bg="#A32D2D", fg="white", width=8).pack(side="left", padx=5)

    # ── Color Balance Editor (initially hidden) ─────────────────────────────
    color_balance_frame = tk.LabelFrame(sf, text="  🎨  Photo Color Balance  ", 
                                        bg="#EBF5FB", font=("Arial",9,"bold"), fg="#1A5276")
    
    # Brightness slider
    bright_f = tk.Frame(color_balance_frame, bg="#EBF5FB")
    bright_f.pack(fill="x", padx=8, pady=(6,2))
    tk.Label(bright_f, text="Brightness:", bg="#EBF5FB", font=("Arial",8,"bold"), width=14, anchor="w").pack(side="left")
    bright_var = tk.DoubleVar(value=1.0)
    bright_scale = tk.Scale(bright_f, from_=0.3, to=2.0, orient="horizontal", variable=bright_var,
                            bg="#D6EAF8", length=200, resolution=0.05)
    bright_scale.pack(side="left", fill="x", expand=True, padx=5)
    bright_val_label = tk.Label(bright_f, text="1.00", bg="#EBF5FB", font=("Arial",8), width=4)
    bright_val_label.pack(side="left")

    # Contrast slider
    contrast_f = tk.Frame(color_balance_frame, bg="#EBF5FB")
    contrast_f.pack(fill="x", padx=8, pady=2)
    tk.Label(contrast_f, text="Contrast:", bg="#EBF5FB", font=("Arial",8,"bold"), width=14, anchor="w").pack(side="left")
    contrast_var = tk.DoubleVar(value=1.0)
    contrast_scale = tk.Scale(contrast_f, from_=0.3, to=2.0, orient="horizontal", variable=contrast_var,
                              bg="#D6EAF8", length=200, resolution=0.05)
    contrast_scale.pack(side="left", fill="x", expand=True, padx=5)
    contrast_val_label = tk.Label(contrast_f, text="1.00", bg="#EBF5FB", font=("Arial",8), width=4)
    contrast_val_label.pack(side="left")

    # Saturation slider
    sat_f = tk.Frame(color_balance_frame, bg="#EBF5FB")
    sat_f.pack(fill="x", padx=8, pady=2)
    tk.Label(sat_f, text="Saturation:", bg="#EBF5FB", font=("Arial",8,"bold"), width=14, anchor="w").pack(side="left")
    sat_var = tk.DoubleVar(value=1.0)
    sat_scale = tk.Scale(sat_f, from_=0.0, to=2.0, orient="horizontal", variable=sat_var,
                         bg="#D6EAF8", length=200, resolution=0.05)
    sat_scale.pack(side="left", fill="x", expand=True, padx=5)
    sat_val_label = tk.Label(sat_f, text="1.00", bg="#EBF5FB", font=("Arial",8), width=4)
    sat_val_label.pack(side="left")

    def update_slider_labels(*args):
        bright_val_label.config(text=f"{bright_var.get():.2f}")
        contrast_val_label.config(text=f"{contrast_var.get():.2f}")
        sat_val_label.config(text=f"{sat_var.get():.2f}")

    bright_var.trace("w", update_slider_labels)
    contrast_var.trace("w", update_slider_labels)
    sat_var.trace("w", update_slider_labels)

    def apply_color_adjustments():
        if not photo_editor_state["original_image"]:
            messagebox.showwarning("No Photo", "Please load a photo first.")
            return
        
        try:
            from PIL import Image, ImageEnhance
            img = photo_editor_state["original_image"].copy()

            # Store adjustment values in state
            photo_editor_state["brightness"] = bright_var.get()
            photo_editor_state["contrast"] = contrast_var.get()
            photo_editor_state["saturation"] = sat_var.get()

            # Apply adjustments
            if bright_var.get() != 1.0:
                enhancer = ImageEnhance.Brightness(img)
                img = enhancer.enhance(bright_var.get())
            
            if contrast_var.get() != 1.0:
                enhancer = ImageEnhance.Contrast(img)
                img = enhancer.enhance(contrast_var.get())
            
            if sat_var.get() != 1.0:
                enhancer = ImageEnhance.Color(img)
                img = enhancer.enhance(sat_var.get())

            # Save edited photo to temporary location
            import tempfile
            tmp_dir = tempfile.gettempdir()
            edited_path = os.path.join(tmp_dir, f"artifact_photo_edited_{date.today().isoformat()}.jpg")
            img.save(edited_path, quality=95)
            photo_editor_state["edited_image"] = img
            photo_editor_state["edited_path"] = edited_path
            
            # Update the entries["photo"] to use the edited photo
            entries["photo"].set(edited_path)
            photo_notes_text = f"Color adjusted: Brightness {bright_var.get():.2f}, Contrast {contrast_var.get():.2f}, Saturation {sat_var.get():.2f}"
            photo_notes.delete("1.0", "end")
            photo_notes.insert("1.0", photo_notes_text)
            
            messagebox.showinfo("✓ Applied", "Color adjustments applied!\nPhoto will be saved with these changes.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to apply adjustments: {e}")

    def reset_photo_adjustments():
        bright_var.set(1.0)
        contrast_var.set(1.0)
        sat_var.set(1.0)
        photo_editor_state["edited_image"] = photo_editor_state["original_image"].copy() if photo_editor_state["original_image"] else None
        if entries["photo"].get():
            entries["photo"].set(photo_editor_state["original_path"])
        photo_notes.delete("1.0", "end")

    # Color balance buttons
    color_btn_f = tk.Frame(color_balance_frame, bg="#EBF5FB")
    color_btn_f.pack(fill="x", padx=8, pady=(4,8))
    tk.Button(color_btn_f, text="✓ Apply Changes", command=apply_color_adjustments,
              bg="#117A65", fg="white", font=("Arial",8,"bold"), width=16).pack(side="left", padx=3)
    tk.Button(color_btn_f, text="↺ Reset", command=reset_photo_adjustments,
              bg="#922B21", fg="white", font=("Arial",8), width=10).pack(side="left", padx=3)
    tk.Label(color_btn_f, text="← Adjust sliders then click Apply", 
             bg="#EBF5FB", fg="#1A5276", font=("Arial",7,"italic")).pack(side="left", padx=8)

    # ── Photo Editing Notes ───────────────────────────────────────────────────
    lbl("Photo Editing Notes (Color Balance, etc.):")
    entries["photo_editing_notes"] = tk.StringVar()
    photo_notes = tk.Text(sf, height=3, width=58, wrap="word")
    photo_notes.pack(pady=2, padx=PX)
    add_context_menu(photo_notes)

    # ── Site Plan Upload ──────────────────────────────────────────────────────
    site_plan_lbl_obj = None
    def create_site_plan_lbl():
        global site_plan_lbl_obj
        lbl("Site Plan (with GPS overlay):")
        site_plan_lbl_obj = sf.winfo_children()[-1]
    create_site_plan_lbl()
    site_plan_lbl = site_plan_lbl_obj
    
    site_plan_frame = tk.Frame(sf, bg="#f0f0f0")
    site_plan_frame.pack(fill="x", padx=PX, pady=2)
    entries["site_plan_path"] = tk.StringVar()
    entries["gps_site_plan"] = tk.StringVar()
    site_plan_label = tk.Label(site_plan_frame, text="No plan selected", bg="#e8e8e8", width=38, height=2, anchor="w")
    site_plan_label.pack(side="left", padx=5)

    def select_site_plan():
        f = filedialog.askopenfilename(title="Select Site Plan",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.pdf"), ("All Files", "*.*")])
        if f:
            entries["site_plan_path"].set(f)
            site_plan_label.config(text=os.path.basename(f))

    tk.Button(site_plan_frame, text="Select Plan", command=select_site_plan,
              bg="#854F0B", fg="white", width=14).pack(side="left")
    tk.Button(site_plan_frame, text="Clear",
              command=lambda: [entries["site_plan_path"].set(""), site_plan_label.config(text="No plan selected")],
              bg="#A32D2D", fg="white", width=8).pack(side="left", padx=5)

    def save():
        conn = get_connection()
        cursor = conn.cursor()
        try:
            reg_num = entries["reg"].get().strip()
            if not entries["year_code"].get().strip():
                entries["year_code"].set(get_next_year_code(entries["year"].get().strip() or str(date.today().year)))

            year_code_val = entries["year_code"].get().strip()
            if '/' not in year_code_val:
                year_code_val = get_next_year_code(year_code_val)
                entries["year_code"].set(year_code_val)
            else:
                parts = year_code_val.split('/')
                if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
                    year_code_val = f"{parts[0]}/{int(parts[1]):02d}"
                    entries["year_code"].set(year_code_val)
                else:
                    year_code_val = get_next_year_code(parts[0])
                    entries["year_code"].set(year_code_val)

            if not reg_num or reg_num == f"{date.today().year}/":
                cursor.execute("SELECT reg_number FROM artifacts WHERE reg_number LIKE ?", (f"{year_code_val}/%",))
                existing = cursor.fetchall()
                nums = [int(r[0].split('/')[-1]) for r in existing
                        if r[0] and '/' in r[0] and r[0].split('/')[-1].isdigit()]
                reg_num = f"{year_code_val}/{(max(nums)+1 if nums else 1):03d}"

            desc_text = desc_widget.get("1.0", "end").strip()
            photo_notes_text = photo_notes.get("1.0", "end").strip()
            cursor.execute("""
                INSERT INTO artifacts
                (reg_number, reg_date, year_code, year, project, excavation_site, site_code,
                 name_en, coin_type, sub_type, material, shape, quantity, color, weight,
                 artifact_length, artifact_width, length_x, width_y, height_z,
                 radius, thickness, condition, storage,
                 description, grid_ref, layer, context, context_number, found_date, researcher,
                 data_entry, plans, photo_path, added_by, date_added,
                 munsell_color, rack_number, box_number,
                 gps_lat, gps_lon, altitude_m, artifact_height,
                 permit_number, legal_status, site_plan_path, photo_editing_notes, gps_site_plan)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                reg_num, entries["reg_date"].get(), entries["year_code"].get(),
                entries["year"].get(), entries["project"].get(),
                entries["excavation_site"].get(), entries["site_code"].get(),
                entries["name_en"].get(), entries["coin_type"].get(),
                entries["sub_type"].get(), entries["material"].get(), entries["shape"].get(),
                format_number_padding(entries["quantity"].get()), entries["color"].get(), format_weight_value(entries["weight"].get()),
                entries["artifact_length"].get() or 0, entries["artifact_width"].get() or 0,
                entries["x"].get() or 0, entries["y"].get() or 0, entries["z"].get() or 0,
                entries["radius"].get() or 0, entries["thickness"].get() or 0,
                entries["condition"].get(), entries["storage"].get(),
                desc_text, entries["grid"].get(), format_number_padding(entries["layer"].get()),
                entries["context"].get(), entries["context_number"].get(), entries["found_date"].get(), entries["researcher"].get(),
                entries["data_entry"].get(), entries["plans"].get(),
                entries["photo"].get(), current_user["username"], str(date.today()),
                entries["munsell_color"].get(), entries["rack_number"].get(),
                entries["box_number"].get(),
                entries["gps_lat"].get() or None, entries["gps_lon"].get() or None,
                entries["altitude_m"].get() or None, entries["artifact_height"].get() or None,
                entries["permit_number"].get(), entries["legal_status"].get(),
                entries["site_plan_path"].get(), photo_notes_text,
                entries["gps_site_plan"].get()
            ))
            conn.commit()
            # save new dropdown values automatically
            for key, tbl in [("project","dd_projects"),("excavation_site","dd_exc_sites"),
                              ("site_code","dd_site_codes"),("coin_type","dd_types"),
                              ("sub_type","dd_subtypes"),("context","dd_contexts"),
                              ("color","dd_colors"),("condition","dd_conditions"),
                              ("storage","dd_storages"),("researcher","dd_researchers"),
                              ("data_entry","dd_data_entries"),("year","dd_years")]:
                _add_dd(tbl, entries[key].get())
            log_action("ADD_ARTIFACT", f"Added: {reg_num}")
            messagebox.showinfo("Success!", f"Artifact '{reg_num}' added!")
            load_artifacts(tree)
            win.destroy()
        except Exception as e:
            messagebox.showerror("Error", str(e))
        conn.close()

    # ── Bottom buttons ────────────────────────────────────────────────────
    btn_row = tk.Frame(sf, bg="#f0f0f0")
    btn_row.pack(pady=8, padx=PX, fill="x")

    tk.Button(btn_row, text="💾  Save Artifact", command=save,
              bg="#185FA5", fg="white", width=22,
              font=("Arial", 10, "bold")).pack(side="left", padx=4)

    def scroll_top():
        canvas.yview_moveto(0)
    def scroll_bottom():
        canvas.yview_moveto(1)

    tk.Button(btn_row, text="⬆ Top", command=scroll_top,
              bg="#5F5E5A", fg="white", width=8,
              font=("Arial",9)).pack(side="left", padx=2)
    tk.Button(btn_row, text="⬇ Bottom", command=scroll_bottom,
              bg="#5F5E5A", fg="white", width=8,
              font=("Arial",9)).pack(side="left", padx=2)


# ======== VIEW ARTIFACT ========
def view_artifact(tree):
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select a record!")
        return

    item = tree.item(selected[0])
    values = item["values"]
    artifact_id = values[-1]

    artifact = get_artifact_by_id(artifact_id)
    if not artifact:
        messagebox.showerror("Error", f"Record ID={artifact_id} not found in database.")
        return

    win = tk.Toplevel()
    win.title(f"Artifact Details - {artifact['reg_number']}")
    win.geometry("650x750")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text=f"Artifact Details: {artifact['reg_number']}",
             font=("Arial", 12, "bold"), bg="#185FA5", fg="white").pack(fill="x", pady=5)

    canvas = tk.Canvas(win, bg="#f0f0f0", highlightthickness=0)
    scrollbar = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
    frame = tk.Frame(canvas, bg="#f0f0f0")
    frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(side="left", fill="both", expand=True, padx=10, pady=5)
    scrollbar.pack(side="right", fill="y")

    display_fields = [
        ("ID", "id"), ("Reg Number", "reg_number"), ("Year Code", "year_code"),
        ("Year", "year"), ("Register Date", "reg_date"), ("Project", "project"),
        ("Excavation Site", "excavation_site"), ("Site Code", "site_code"),
        ("Context", "context"), ("Context Number", "context_number"),
        ("Grid Number", "grid_ref"), ("Artifact Name", "name_en"),
        ("Type (Coin Type etc.)", "coin_type"),
        ("Material", "material"), ("Shape", "shape"), ("Quantity", "quantity"), ("Color", "color"),
        ("Weight", "weight"),
        ("Artifact Length (cm)", "artifact_length"), ("Artifact Width (cm)", "artifact_width"),
        ("Length X (cm)", "length_x"), ("Width Y (cm)", "width_y"),
        ("Height Z (cm)", "height_z"), ("Radius (cm)", "radius"), ("Thickness (cm)", "thickness"),
        ("Condition", "condition"), ("Storage", "storage"),
        ("Layer", "layer"), ("Found Date", "found_date"),
        ("Researcher", "researcher"), ("Data Entry", "data_entry"),
        ("Plans/Sketch", "plans"), ("Munsell Color", "munsell_color"),
        ("Rack Number", "rack_number"), ("Box Number", "box_number"),
        ("Added By", "added_by"), ("Date Added", "date_added"),
    ]

    for i, (label, col) in enumerate(display_fields):
        val = artifact[col] if artifact[col] is not None else "-"
        bg_color = "#EAF3DE" if i % 2 == 0 else "#f0f0f0"
        row_frame = tk.Frame(frame, bg=bg_color)
        row_frame.pack(fill="x", pady=1)
        tk.Label(row_frame, text=label+":", font=("Arial", 9, "bold"),
                 bg=bg_color, width=18, anchor="w").pack(side="left", padx=5, pady=3)
        tk.Label(row_frame, text=str(val),
                 bg=bg_color, anchor="w").pack(side="left", padx=5, pady=3)

    if artifact["description"]:
        desc_frame = tk.LabelFrame(frame, text="Description", bg="#f0f0f0", font=("Arial", 9, "bold"))
        desc_frame.pack(fill="x", padx=5, pady=5)
        tk.Label(desc_frame, text=str(artifact["description"]),
                 bg="#f0f0f0", wraplength=500, justify="left").pack(padx=5, pady=5)

    photo_path = artifact["photo_path"]
    if photo_path and os.path.exists(str(photo_path)):
        try:
            photo_lf = tk.LabelFrame(frame, text="Artifact Photo", bg="#f0f0f0", font=("Arial", 9, "bold"))
            photo_lf.pack(fill="x", padx=5, pady=5)
            if Image is not None:
                pil_img = Image.open(photo_path)
                pil_img.thumbnail((300, 300))
                tk_img = ImageTk.PhotoImage(pil_img)
                img_label = tk.Label(photo_lf, image=tk_img, bg="#f0f0f0")
                img_label.image = tk_img
                img_label.pack(pady=5)
        except Exception as ex:
            print(f"Photo load error: {ex}")

    btn_frame = tk.Frame(win, bg="#f0f0f0")
    btn_frame = tk.Frame(win, bg="#f0f0f0")
    btn_frame.pack(fill="x", padx=10, pady=8)

    # Row 1 — action buttons
    btn_row1 = tk.Frame(btn_frame, bg="#f0f0f0")
    btn_row1.pack(fill="x", pady=(0,4))
    tk.Button(btn_row1, text="🖨 Print QR Label", bg="#1D9E75", fg="white",
              font=("Arial",9,"bold"),
              command=lambda: print_artifact_qr_by_id(artifact_id),
              width=16).pack(side="left", padx=4)
    tk.Button(btn_row1, text="📷 Photos & Sketches", bg="#6C3483", fg="white",
              font=("Arial",9,"bold"),
              command=lambda: open_media_manager(artifact_id, artifact['reg_number'], win),
              width=18).pack(side="left", padx=4)
    if open_ai_assistant_window is not None:
        tk.Button(btn_row1, text="🤖 AI Assistant", bg="#8E44AD", fg="white",
                  font=("Arial",9,"bold"),
                  command=lambda: open_ai_assistant_window(
                      artifact_id, artifact['reg_number'], win,
                      get_artifact_by_id_fn=get_artifact_by_id,
                      log_action_fn=log_action,
                      get_connection_fn=get_connection,
                      add_context_menu_fn=add_context_menu),
                  width=15).pack(side="left", padx=4)
    tk.Button(btn_row1, text="🧪 Conservation", bg="#117A65", fg="white",
              font=("Arial",9,"bold"),
              command=lambda: open_conservation_window(artifact_id, artifact['reg_number'], win),
              width=15).pack(side="left", padx=4)
    tk.Button(btn_row1, text="🔬 Analysis/Samples", bg="#1F618D", fg="white",
              font=("Arial",9,"bold"),
              command=lambda: open_sample_records(artifact_id, artifact['reg_number'], win),
              width=17).pack(side="left", padx=4)
    tk.Button(btn_row1, text="📍 Location Log", bg="#784212", fg="white",
              font=("Arial",9,"bold"),
              command=lambda: open_location_history(artifact_id, artifact['reg_number'], win),
              width=14).pack(side="left", padx=4)

    # Row 2 — edit / close
    btn_row2 = tk.Frame(btn_frame, bg="#f0f0f0")
    btn_row2.pack(fill="x")
    if current_user["role"] in ["admin", "editor"]:
        tk.Button(btn_row2, text="✏  Edit Artifact", bg="#EF9F27", fg="white",
                  font=("Arial",9,"bold"),
                  command=lambda: [win.destroy(), edit_artifact(artifact_id, tree, None)],
                  width=18).pack(side="left", padx=4)
    tk.Button(btn_row2, text="✖  Close", bg="#5F5E5A", fg="white",
              font=("Arial",9),
              command=win.destroy, width=12).pack(side="right", padx=4)


# ======== EDIT ARTIFACT ========
def edit_artifact(artifact_id, tree, parent_win):
    if current_user["role"] not in ["admin", "editor"]:
        messagebox.showerror("Permission Denied", "You do not have permission to edit artifacts.")
        return

    artifact = get_artifact_by_id(artifact_id)
    if not artifact:
        messagebox.showerror("Error", "Record not found.")
        return

    _sync_dd_from_artifacts()

    win = tk.Toplevel(parent_win)
    win.title(f"Edit: {artifact['reg_number']}")
    win.geometry("680x860")
    win.configure(bg="#f0f0f0")

    header_frame = tk.Frame(win, bg="#185FA5", height=55)
    header_frame.pack(side="top", fill="x")
    header_frame.pack_propagate(False)
    tk.Label(header_frame, text=f"Editing: {artifact['reg_number']}",
             font=("Arial", 11, "bold"), bg="#185FA5", fg="white").pack(side="left", padx=15)

    canvas = tk.Canvas(win, bg="#f0f0f0", highlightthickness=0)
    scrollbar = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
    frame = tk.Frame(canvas, bg="#f0f0f0")
    frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True, padx=5, pady=5)

    def _on_mw(event):
        canvas.yview_scroll(int(-1*(event.delta/120)), "units")
    canvas.bind_all("<MouseWheel>", _on_mw)

    LBOLD = ("Arial", 9, "bold")
    entries = {}

    # Fields: (db_col, label, dropdown_table_or_None)
    edit_fields = [
        ("year_code",      "Year Code",           None),
        ("year",           "Year",                "dd_years"),
        ("reg_number",     "Register Number",     None),
        ("reg_date",       "Register Date",       None),
        ("project",        "Project Name",        "dd_projects"),
        ("excavation_site","Excavation Site",     "dd_exc_sites"),
        ("site_code",      "Site Code",           "dd_site_codes"),
        ("context",        "Context",             "dd_contexts"),
        ("context_number", "Context Number",      None),
        ("grid_ref",       "Grid Number",         None),
        ("name_en",        "Artifact Name",       None),
        ("coin_type",      "Type (Coin Type etc.)","dd_types"),
        ("sub_type",       "Sub Type",            "dd_subtypes"),
        ("material",       "Material",            "materials"),
        ("shape",          "Shape",               None),
        ("quantity",       "Quantity",            None),
        ("color",          "Color",               "dd_colors"),
        ("munsell_color",  "Munsell Color Code",  None),
        ("weight",         "Weight",              None),
        ("artifact_length","Artifact Length (cm)",None),
        ("artifact_width", "Artifact Width (cm)", None),
        ("length_x",       "Length X (cm)",       None),
        ("width_y",        "Width Y (cm)",        None),
        ("height_z",       "Height Z (cm)",       None),
        ("radius",         "Radius (cm)",         None),
        ("thickness",      "Thickness (cm)",      None),
        ("condition",      "Condition",           "dd_conditions"),
        ("storage",        "Storage Location",    "dd_storages"),
        ("rack_number",    "Rack Number",         None),
        ("box_number",     "Box Number",          None),
        ("gps_lat",        "GPS Latitude",        None),
        ("gps_lon",        "GPS Longitude",       None),
        ("altitude_m",     "Altitude (m)",        None),
        ("artifact_height","Artifact Height (cm)",None),
        ("permit_number",  "Excavation Permit No.",None),
        ("legal_status",   "Legal Status",        None),
        ("layer",          "Layer",               None),
        ("found_date",     "Found Date",          None),
        ("researcher",     "Researcher",          "dd_researchers"),
        ("data_entry",     "Data Entry By",       "dd_data_entries"),
    ]

    for row_idx, (f_id, label, dd_table) in enumerate(edit_fields):
        cur_val = str(artifact[f_id]) if artifact[f_id] is not None else ""
        tk.Label(frame, text=label+":", font=LBOLD,
                 bg="#f0f0f0").grid(row=row_idx, column=0, sticky="w", pady=3, padx=8)

        if dd_table:
            var = tk.StringVar(value=cur_val)
            entries[f_id] = var
            cb_frame = make_combo_with_add(frame, var, dd_table, width=44)
            cb_frame.grid(row=row_idx, column=1, sticky="ew", padx=8, pady=3)
        else:
            e = tk.Entry(frame, width=50)
            e.insert(0, cur_val)
            e.grid(row=row_idx, column=1, sticky="ew", padx=8, pady=3)
            add_context_menu(e)
            entries[f_id] = e

    row_idx = len(edit_fields)

    # Photo
    tk.Label(frame, text="Photo Path:", font=LBOLD,
             bg="#f0f0f0").grid(row=row_idx, column=0, sticky="w", pady=3, padx=8)
    photo_var = tk.StringVar(value=artifact["photo_path"] or "")
    pf = tk.Frame(frame, bg="#f0f0f0")
    pf.grid(row=row_idx, column=1, sticky="ew", padx=8)
    pe = tk.Entry(pf, textvariable=photo_var, width=38)
    pe.pack(side="left")
    add_context_menu(pe)
    def browse_photo():
        fn = filedialog.askopenfilename(filetypes=[("Image Files","*.jpg *.png *.jpeg *.bmp")])
        if fn: photo_var.set(fn)
    tk.Button(pf, text="Browse", command=browse_photo,
              bg="#854F0B", fg="white", font=("Arial",8)).pack(side="left", padx=4)
    row_idx += 1

    # Plans
    tk.Label(frame, text="Plans/Sketch:", font=LBOLD,
             bg="#f0f0f0").grid(row=row_idx, column=0, sticky="w", pady=3, padx=8)
    plans_var = tk.StringVar(value=artifact["plans"] or "")
    plf = tk.Frame(frame, bg="#f0f0f0")
    plf.grid(row=row_idx, column=1, sticky="ew", padx=8)
    ple = tk.Entry(plf, textvariable=plans_var, width=38)
    ple.pack(side="left")
    add_context_menu(ple)
    def browse_plans():
        fn = filedialog.askopenfilename()
        if fn: plans_var.set(fn)
    tk.Button(plf, text="Browse", command=browse_plans,
              bg="#854F0B", fg="white", font=("Arial",8)).pack(side="left", padx=4)
    row_idx += 1

    # Description
    tk.Label(frame, text="Description:", font=LBOLD,
             bg="#f0f0f0").grid(row=row_idx, column=0, sticky="nw", pady=3, padx=8)
    desc_text = tk.Text(frame, height=5, width=44, wrap="word")
    desc_text.insert("1.0", str(artifact["description"]) if artifact["description"] else "")
    desc_text.grid(row=row_idx, column=1, padx=8, pady=3)
    add_context_menu(desc_text)
    row_idx += 1

    def save_changes():
        try:
            updates = {}
            for f_id, _, dd_table in edit_fields:
                v = entries[f_id]
                updates[f_id] = v.get().strip() if hasattr(v, 'get') else v.get()

            if "weight" in updates:
                updates["weight"] = format_weight_value(updates["weight"])
            updates["photo_path"]  = photo_var.get()
            updates["plans"]       = plans_var.get()
            updates["description"] = desc_text.get("1.0", "end").strip()

            conn = get_connection()
            cursor = conn.cursor()
            set_clause = ", ".join([f"{k} = ?" for k in updates])
            cursor.execute(f"UPDATE artifacts SET {set_clause} WHERE id = ?",
                           list(updates.values()) + [artifact_id])
            
            conn.commit()
            conn.close()
         
            # Auto-save new dropdown values
            for f_id, _, dd_table in edit_fields:
                if dd_table:
                    _add_dd(dd_table, updates[f_id])

            log_action("UPDATE_ARTIFACT", f"Updated: {updates.get('reg_number', artifact_id)}")
            messagebox.showinfo("Success!", "Artifact updated successfully!")
            load_artifacts(tree)
            win.destroy()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save: {e}")

    tk.Button(header_frame, text="💾 Save Changes", command=save_changes,
              bg="#27ae60", fg="white", font=("Arial", 10, "bold"),
              width=18, cursor="hand2").pack(side="right", padx=15, pady=10)


# ======== DELETE ARTIFACT ========
def delete_artifact(tree):
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select a record!")
        return
    item = tree.item(selected[0])
    artifact_id = item["values"][-1]
    reg_no = item["values"][2]

    if messagebox.askyesno("Confirm Delete", f"Delete artifact '{reg_no}'?\nThis cannot be undone!"):
        try:
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("DELETE FROM artifacts WHERE id = ?", (artifact_id,))
            conn.commit()
            conn.close()
            log_action("DELETE_ARTIFACT", f"Deleted: {reg_no} (ID={artifact_id})")
            load_artifacts(tree)
            messagebox.showinfo("Success!", "Record deleted!")
        except Exception as e:
            messagebox.showerror("Error", f"Could not delete: {e}")


# ======== QR CODE ========
def format_artifact_summary(artifact):
    return (
        f"Reg No: {artifact['reg_number']}\n"
        f"Year Code: {artifact['year_code']}\n"
        f"Register Date: {artifact['reg_date']}\n"
        f"Project: {artifact['project']}\n"
        f"Excavation Site: {artifact['excavation_site']}\n"
        f"Site Code: {artifact['site_code']}\n"
        f"Artifact Name: {artifact['name_en']}\n"
        f"Material: {artifact['material']} | Color: {artifact['color']}\n"
        f"Weight: {artifact['weight']}\n"
        f"Dimensions: {artifact['length_x']} x {artifact['width_y']} x {artifact['height_z']} cm\n"
        f"Radius: {artifact['radius']} cm | Thickness: {artifact['thickness']} cm\n"
        f"Grid: {artifact['grid_ref']} | Layer: {artifact['layer']}\n"
        f"Found Date: {artifact['found_date']}\n"
        f"Researcher: {artifact['researcher']}\n"
        f"Added By: {artifact['added_by']} | Date: {artifact['date_added']}\n"
    )


def print_artifact_qr(tree):
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select a record first!")
        return
    item = tree.item(selected[0])
    artifact_id = item["values"][-1]
    print_artifact_qr_by_id(artifact_id)


def print_artifact_qr_by_id(artifact_id):
    artifact = get_artifact_by_id(artifact_id)
    if not artifact:
        messagebox.showerror("Error", "Artifact not found.")
        return

    # ── Build the QR data string ──────────────────────────────────────────────
    qr_data = (
        f"REG:{artifact['reg_number']}\n"
        f"SITE:{artifact['excavation_site'] or ''}\n"
        f"MATERIAL:{artifact['material'] or ''}\n"
        f"LAYER:{artifact['layer'] or ''}\n"
        f"GRID:{artifact['grid_ref'] or ''}\n"
        f"DATE:{artifact['found_date'] or ''}\n"
        f"RESEARCHER:{artifact['researcher'] or ''}\n"
        f"GPS:{artifact['gps_lat'] or ''},{artifact['gps_lon'] or ''}"
    )

    # ── Generate QR as image (optional, if qrcode installed) ─────────────────
    qr_img_path = None
    try:
        import qrcode as _qrcode
        qr = _qrcode.QRCode(version=2,
                             error_correction=_qrcode.constants.ERROR_CORRECT_M,
                             box_size=8, border=3)
        qr.add_data(qr_data)
        qr.make(fit=True)
        from PIL import Image as PilImage
        qr_pil = qr.make_image(fill_color="black", back_color="white").convert("RGB")
        qr_img_path = os.path.join(tempfile.gettempdir(),
                                   f"qr_{artifact['reg_number'].replace('/', '_')}.png")
        qr_pil.save(qr_img_path)
    except Exception as qe:
        pass   # will show label without QR image

    # ── Build PDF label ───────────────────────────────────────────────────────
    try:
        from reportlab.lib.pagesizes import A5, A4
        from reportlab.lib.units import cm
        from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                        Paragraph, Image as RLImage, Spacer)
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib import colors

        label_path = os.path.join(tempfile.gettempdir(),
                                  f"label_{artifact['reg_number'].replace('/', '_')}.pdf")
        doc = SimpleDocTemplate(label_path, pagesize=A5,
                                leftMargin=1*cm, rightMargin=1*cm,
                                topMargin=0.8*cm, bottomMargin=0.8*cm)
        W = A5[0] - 2*cm

        hdr_st  = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=13,
                                  alignment=1, textColor=colors.white)
        reg_st  = ParagraphStyle('R', fontName='Helvetica-Bold', fontSize=16,
                                  alignment=1, textColor=colors.HexColor('#1A5276'))
        lbl_st  = ParagraphStyle('L', fontName='Helvetica-Bold', fontSize=9,
                                  textColor=colors.HexColor('#555'))
        val_st  = ParagraphStyle('V', fontName='Helvetica', fontSize=9,
                                  textColor=colors.HexColor('#1C2833'))
        note_st = ParagraphStyle('N', fontName='Helvetica-Oblique', fontSize=7,
                                  alignment=1, textColor=colors.HexColor('#888'))

        def _p(t, st): return Paragraph(str(t) if t else "—", st)

        elements = []

        # Header bar
        hdr_tbl = Table([[_p("DEPARTMENT OF ARCHAEOLOGY — ARTIFACT LABEL", hdr_st)]],
                        colWidths=[W])
        hdr_tbl.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#1A5276')),
            ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),
        ]))
        elements.append(hdr_tbl)
        elements.append(Spacer(1, 6))

        # Reg Number (large)
        elements.append(_p(artifact['reg_number'], reg_st))
        elements.append(Spacer(1, 4))

        # Main info + QR side by side
        info_rows = [
            ("Artifact Name", artifact['name_en']),
            ("Type",          artifact['coin_type']),
            ("Material",      artifact['material']),
            ("Site",          artifact['excavation_site']),
            ("Site Code",     artifact['site_code']),
            ("Layer",         artifact['layer']),
            ("Grid Ref",      artifact['grid_ref']),
            ("Found Date",    artifact['found_date']),
            ("Condition",     artifact['condition']),
            ("Storage",       artifact['storage']),
            ("Rack / Box",    f"{artifact['rack_number'] or '—'} / {artifact['box_number'] or '—'}"),
            ("Researcher",    artifact['researcher']),
            ("GPS",           f"{artifact['gps_lat'] or '—'}, {artifact['gps_lon'] or '—'}"),
            ("Permit No.",    artifact['permit_number']),
        ]

        info_data = [[_p(k+":", lbl_st), _p(v, val_st)] for k, v in info_rows]
        info_tbl  = Table(info_data, colWidths=[W*0.35, W*0.65])
        info_tbl.setStyle(TableStyle([
            ('ROWBACKGROUNDS',(0,0),(-1,-1),[colors.white, colors.HexColor('#EBF5FB')]),
            ('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3),
            ('LEFTPADDING',(0,0),(-1,-1),4),
        ]))

        if qr_img_path and os.path.exists(qr_img_path):
            qr_img = RLImage(qr_img_path, width=3.5*cm, height=3.5*cm)
            body_tbl = Table([[info_tbl, qr_img]],
                             colWidths=[W - 3.8*cm, 3.8*cm])
            body_tbl.setStyle(TableStyle([
                ('VALIGN',(0,0),(-1,-1),'TOP'),
                ('LEFTPADDING',(1,0),(1,0),6),
            ]))
            elements.append(body_tbl)
        else:
            elements.append(info_tbl)

        elements.append(Spacer(1, 6))

        if artifact['description']:
            desc_tbl = Table([[_p("Description: " + str(artifact['description'])[:200], val_st)]],
                             colWidths=[W])
            desc_tbl.setStyle(TableStyle([
                ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#FFFDE7')),
                ('BOX',(0,0),(-1,-1),0.5,colors.HexColor('#B7950B')),
                ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
                ('LEFTPADDING',(0,0),(-1,-1),6),
            ]))
            elements.append(desc_tbl)
            elements.append(Spacer(1, 4))

        elements.append(_p(
            f"Printed: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
            f"By: {current_user['username']}  |  "
            f"Archaeological Artifacts Management System", note_st))

        doc.build(elements)
        log_action("PRINT_QR_LABEL", f"Label for: {artifact['reg_number']}")

        if messagebox.askyesno("✅ Label Ready",
                f"Artifact label PDF created!\n\nOpen to print?"):
            if sys.platform == "win32":
                os.startfile(label_path)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", label_path])

    except Exception as e:
        messagebox.showerror("Error", f"Failed to create label:\n{e}")
        import traceback; print(traceback.format_exc())


# ======== REPORTS ========
def get_filter_options(column_name):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(f"SELECT DISTINCT {column_name} FROM artifacts WHERE {column_name} IS NOT NULL AND {column_name} != '' ORDER BY {column_name}")
    options = [row[0] for row in cursor.fetchall()]
    conn.close()
    return ["All"] + options


def print_report(filter_material="All", filter_condition="All", keyword="", selected_columns=None):
    filename = generate_pdf(filter_material, filter_condition, keyword,
                            open_after=False, selected_columns=selected_columns)
    if filename and os.path.exists(filename):
        if sys.platform == "win32":
            os.startfile(filename, "print")
        else:
            messagebox.showinfo("Print", f"Please open and print:\n{filename}")


def generate_quantity_summary_pdf(filter_material="All", filter_condition="All", keyword="",
                                  filter_type="All", filter_month="All", filter_art_name="",
                                  year_code="All", project="All", excavation_site="All",
                                  site_code="All"):
    """Create a quantity total grouped by artifact name, type, material and condition."""
    from collections import defaultdict
    from reportlab.lib.units import cm
    from xml.sax.saxutils import escape

    query = """
        SELECT name_en, coin_type, material, condition, quantity, date_added, found_date,
               reg_number, project, excavation_site, site_code
        FROM artifacts WHERE 1=1
    """
    params = []
    if keyword:
        query += """ AND (lower(name_en) LIKE ? OR lower(reg_number) LIKE ?
                    OR lower(project) LIKE ? OR lower(excavation_site) LIKE ?
                    OR lower(site_code) LIKE ? OR lower(material) LIKE ?)"""
        params.extend([f"%{keyword.lower()}%"] * 6)
    if filter_material != "All":
        query += " AND material=?"
        params.append(filter_material)
    if filter_condition != "All":
        query += " AND condition=?"
        params.append(filter_condition)
    if filter_type != "All":
        query += " AND coin_type=?"
        params.append(filter_type)
    if filter_month != "All":
        query += " AND (substr(date_added,6,2)=? OR substr(found_date,6,2)=?)"
        params.extend([filter_month, filter_month])
    if filter_art_name and filter_art_name.strip():
        query += " AND lower(name_en) LIKE ?"
        params.append(f"%{filter_art_name.strip().lower()}%")
    if year_code != "All":
        query += " AND year_code=?"
        params.append(year_code)
    if project != "All":
        query += " AND project=?"
        params.append(project)
    if excavation_site != "All":
        query += " AND excavation_site=?"
        params.append(excavation_site)
    if site_code != "All":
        query += " AND site_code=?"
        params.append(site_code)

    conn = get_connection()
    try:
        cursor = conn.cursor()
        cursor.execute(query, params)
        records = cursor.fetchall()
    finally:
        conn.close()

    if not records:
        messagebox.showwarning("No Data", "No records match the selected filters.")
        return None

    grouped = defaultdict(int)
    for (name, artifact_type, material, condition, quantity, *_record_details) in records:
        key = tuple(str(value).strip() if value is not None and str(value).strip()
                    else "Unspecified"
                    for value in (name, artifact_type, material, condition))
        try:
            units = max(1, int(str(quantity).strip())) if quantity else 1
        except (ValueError, TypeError):
            units = 1
        grouped[key] += units

    report_rows = sorted(grouped.items(), key=lambda item: tuple(v.casefold() for v in item[0]))
    total_quantity = sum(quantity for _, quantity in report_rows)
    filename = os.path.join(
        os.path.expanduser("~"), "Documents",
        f"Artifact_Quantity_Summary_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    os.makedirs(os.path.dirname(filename), exist_ok=True)

    page_size = landscape(A4)
    doc = SimpleDocTemplate(filename, pagesize=page_size,
                            leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)
    styles = getSampleStyleSheet()
    report_font = "Helvetica"
    sinhala_font_path = r"C:\Windows\Fonts\iskpota.ttf"
    if os.path.exists(sinhala_font_path):
        report_font = "QuantityReportSinhala"
        if report_font not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(report_font, sinhala_font_path))
    body_style = ParagraphStyle(
        "QuantityReportBody", parent=styles["Normal"], fontName=report_font)
    elements = [
        Paragraph("Artifact Quantity Summary Report", styles["Title"]),
        Paragraph(
            f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} | "
            f"Grouped categories: {len(report_rows)} | Total quantity: {total_quantity}",
            body_style),
        Spacer(1, 8),
        Paragraph(
            "Blank or non-numeric quantity values are counted as one.",
            ParagraphStyle("QuantityReportNote", parent=styles["Italic"], fontName=report_font)),
        Spacer(1, 8),
    ]

    active_filters = [
        ("Type", filter_type), ("Material", filter_material),
        ("Condition", filter_condition), ("Year Code", year_code),
        ("Project", project), ("Excavation Site", excavation_site),
        ("Site Code", site_code), ("Month", filter_month),
    ]
    active_filters = [(label, value) for label, value in active_filters if value != "All"]
    if filter_art_name and filter_art_name.strip():
        active_filters.append(("Artifact Name", filter_art_name.strip()))
    if keyword:
        active_filters.append(("Keyword", keyword))
    if active_filters:
        filter_text = " | ".join(f"{label}: {value}" for label, value in active_filters)
        elements.extend([Paragraph(escape(filter_text), body_style), Spacer(1, 8)])

    header_style = ParagraphStyle(
        "QuantityReportHeader", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=8, textColor=colors.white, alignment=1)
    cell_style = ParagraphStyle(
        "QuantityReportCell", parent=styles["Normal"], fontName=report_font,
        fontSize=8, leading=10)
    data = [[Paragraph(label, header_style) for label in
             ("Artifact Name", "Type", "Material", "Condition", "Quantity")]]
    for (name, artifact_type, material, condition), quantity in report_rows:
        data.append([
            Paragraph(escape(name), cell_style),
            Paragraph(escape(artifact_type), cell_style),
            Paragraph(escape(material), cell_style),
            Paragraph(escape(condition), cell_style),
            str(quantity),
        ])
    data.append(["", "", "", Paragraph("<b>Total Quantity</b>", cell_style),
                 str(total_quantity)])

    table = Table(data, colWidths=[6.0*cm, 4.6*cm, 4.6*cm, 4.6*cm, 3.2*cm],
                  repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#117864")),
        ("ROWBACKGROUNDS", (0,1), (-1,-2), [colors.white, colors.HexColor("#E8F6F3")]),
        ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#D5F5E3")),
        ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#AAB7B8")),
        ("ALIGN", (4,1), (4,-1), "CENTER"),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("TOPPADDING", (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
    ]))
    elements.append(table)
    doc.build(elements)

    log_action("QUANTITY_SUMMARY_REPORT",
               f"{len(records)} records, {total_quantity} total units")
    if messagebox.askyesno("Report Generated", f"Quantity summary saved to:\n{filename}\n\nOpen now?"):
        os.startfile(filename)
    return filename


def generate_type_summary_report(year_val="All", project="All", excavation_site="All"):
    """Summary of Remaining Artifacts by Type (Form 06 style) — PDF"""
    conn = get_connection()
    cursor = conn.cursor()
    query = """SELECT coin_type, name_en, SUM(CAST(CASE WHEN quantity IS NULL OR quantity=''
               THEN 1 ELSE CAST(quantity AS INTEGER) END AS INTEGER)) as total_qty,
               COUNT(*) as records
               FROM artifacts WHERE 1=1"""
    params = []
    if year_val != "All":
        query += " AND year=?"; params.append(year_val)
    if project != "All":
        query += " AND project=?"; params.append(project)
    if excavation_site != "All":
        query += " AND excavation_site=?"; params.append(excavation_site)
    query += " GROUP BY coin_type ORDER BY coin_type"
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records found.")
        return

    # Grand total is derived from the same (filtered) rows used for the
    # per-type breakdown above, so it always matches the applied
    # Year/Project/Excavation Site filters instead of the whole database.
    grand_total = sum(r[2] or 0 for r in rows)

    from reportlab.lib.units import cm
    from reportlab.platypus import HRFlowable
    filename = os.path.join(os.path.expanduser("~"), "Documents",
                            f"Summary_By_Type_{date.today()}.pdf")
    doc = SimpleDocTemplate(filename, pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    W = A4[0] - 4*cm
    elements = []

    # Register a Sinhala-capable font (same font used elsewhere in the app)
    # so the Sinhala caption below doesn't fall back to Helvetica, which has
    # no Sinhala glyphs and renders as black boxes.
    try:
        font_path = 'C:\\Windows\\Fonts\\iskpota.ttf'
        if os.path.exists(font_path):
            if 'SFR_Sinhala' not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont('SFR_Sinhala', font_path))
            sin_font = 'SFR_Sinhala'
        else:
            sin_font = 'Helvetica'
    except Exception:
        sin_font = 'Helvetica'

    hdr_st = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=11,
                             alignment=1, textColor=colors.white)
    title_st = ParagraphStyle('T', fontName='Helvetica-Bold', fontSize=14,
                              alignment=1, spaceAfter=4)
    sub_st = ParagraphStyle('S', fontName='Helvetica-Bold', fontSize=11,
                            alignment=1, spaceAfter=4)
    body_st = ParagraphStyle('B', fontName='Helvetica', fontSize=10,
                             alignment=1, spaceAfter=2)
    sinhala_st = ParagraphStyle('SIN', fontName=sin_font, fontSize=10,
                             alignment=1, spaceAfter=2)
    note_st = ParagraphStyle('N', fontName='Helvetica-Oblique', fontSize=9,
                             alignment=1, textColor=colors.HexColor('#555555'))

    # Header block
    hdr_tbl = Table([[Paragraph("DEPARTMENT OF ARCHAEOLOGY", hdr_st)],
                     [Paragraph("Summary of Remaining Artifacts (According to Form 06)", hdr_st)]], colWidths=[W])
    hdr_tbl.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
        ('BACKGROUND',(0,1),(-1,1),colors.HexColor('#2471A3')),
        ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),
    ]))
    elements.append(hdr_tbl)
    elements.append(Spacer(1, 10))

    # Meta info
    meta_lines = [
        f"Name of the Excavation:  {'(' + excavation_site + ')' if excavation_site != 'All' else '........................................'}",
        f"Licence Number:  ........................................",
        f"Year:  {year_val}   |   Project:  {project if project != 'All' else 'All'}   |   Report Date:  {date.today()}",
    ]
    for ml in meta_lines:
        elements.append(Paragraph(ml, body_st))
    elements.append(Spacer(1, 10))

    elements.append(Paragraph("(Type and Quantity — වර්ග අනුව ප්‍රමාණය)", sinhala_st))
    elements.append(Spacer(1, 6))

    # Type summary table
    cell_hdr = ParagraphStyle('CH', fontName='Helvetica-Bold', fontSize=10, alignment=1, textColor=colors.white)
    cell_l   = ParagraphStyle('CL', fontName='Helvetica', fontSize=10, alignment=0)
    cell_c   = ParagraphStyle('CC', fontName='Helvetica', fontSize=10, alignment=1)

    tbl_data = [[Paragraph("No.", cell_hdr),
                 Paragraph("Artifact Type", cell_hdr),
                 Paragraph("Records", cell_hdr),
                 Paragraph("Total Quantity", cell_hdr)]]

    for i, (typ, name, qty, rec) in enumerate(rows, 1):
        tbl_data.append([
            Paragraph(str(i), cell_c),
            Paragraph(typ if typ else "Unclassified", cell_l),
            Paragraph(str(rec), cell_c),
            Paragraph(str(qty or 0), cell_c),
        ])

    # Grand total row
    tbl_data.append([
        Paragraph("", cell_c),
        Paragraph("GRAND TOTAL", ParagraphStyle('GT', fontName='Helvetica-Bold', fontSize=10, alignment=0)),
        Paragraph(str(sum(r[3] for r in rows)), ParagraphStyle('GT2', fontName='Helvetica-Bold', fontSize=10, alignment=1)),
        Paragraph(str(grand_total), ParagraphStyle('GT3', fontName='Helvetica-Bold', fontSize=10, alignment=1)),
    ])

    summary_tbl = Table(tbl_data, colWidths=[W*0.08, W*0.50, W*0.20, W*0.22], repeatRows=1)
    summary_tbl.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0), colors.HexColor('#1A5276')),
        ('BACKGROUND',(0,-1),(-1,-1), colors.HexColor('#D6EAF8')),
        ('FONTNAME',(0,-1),(-1,-1),'Helvetica-Bold'),
        ('ROWBACKGROUNDS',(0,1),(-1,-2),[colors.white, colors.HexColor('#EBF5FB')]),
        ('GRID',(0,0),(-1,-1),0.5,colors.HexColor('#BDC3C7')),
        ('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
    ]))
    elements.append(summary_tbl)
    elements.append(Spacer(1, 16))
    elements.append(Paragraph(
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}", note_st))

    doc.build(elements)
    log_action("REPORT_TYPE_SUMMARY", f"{len(rows)} types")
    if messagebox.askyesno("Success!", f"Summary report saved!\n{filename}\n\nOpen now?"):
        os.startfile(filename)
    return filename


def generate_reburied_report(year_val="All", project="All", excavation_site="All"):
    """Register of Reburied Artifacts After Recording (Form 05) — PDF"""
    conn = get_connection()
    cursor = conn.cursor()

    # Check if reburied table exists, create if not
    cursor.execute("""CREATE TABLE IF NOT EXISTS reburied_artifacts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        reg_number TEXT,
        found_date TEXT,
        reburied_date TEXT,
        reason TEXT,
        mode TEXT,
        notes TEXT,
        recorded_by TEXT,
        recorded_at TEXT
    )""")
    conn.commit()

    query = """SELECT r.id, r.reg_number, r.found_date, r.reburied_date,
                      r.reason, r.mode, r.notes
               FROM reburied_artifacts r WHERE 1=1"""
    params = []
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    from reportlab.lib.units import cm
    filename = os.path.join(os.path.expanduser("~"), "Documents",
                            f"Reburied_Report_{date.today()}.pdf")
    doc = SimpleDocTemplate(filename, pagesize=A4,
                            leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=2*cm)
    W = A4[0] - 3*cm
    elements = []

    hdr_st  = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=10,
                              alignment=1, textColor=colors.white)
    cell_hdr= ParagraphStyle('CH', fontName='Helvetica-Bold', fontSize=9,
                              alignment=1, textColor=colors.white, leading=12)
    cell_c  = ParagraphStyle('CC', fontName='Helvetica', fontSize=9,
                              alignment=1, leading=12)
    cell_l  = ParagraphStyle('CL', fontName='Helvetica', fontSize=9,
                              alignment=0, leading=12)
    note_st = ParagraphStyle('N', fontName='Helvetica-Oblique', fontSize=8,
                              alignment=1, textColor=colors.HexColor('#555'))

    # Form header
    form_tbl = Table([
        [Paragraph("Form 05", ParagraphStyle('F', fontName='Helvetica-Bold', fontSize=10,
                   alignment=2, textColor=colors.HexColor('#555')))],
        [Paragraph("REGISTER OF REBURIED ARTIFACTS AFTER RECORDING", hdr_st)],
        [Paragraph("(වාර්තාගත කර ඉවනලන ලද පුරාවස්තු ලේඛනය)", hdr_st)],
    ], colWidths=[W])
    form_tbl.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(0,0),colors.white),
        ('BACKGROUND',(0,1),(-1,1),colors.HexColor('#1A5276')),
        ('BACKGROUND',(0,2),(-1,2),colors.HexColor('#2471A3')),
        ('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6),
    ]))
    elements.append(form_tbl)
    elements.append(Spacer(1, 8))

    meta_st = ParagraphStyle('M', fontName='Helvetica', fontSize=10, spaceAfter=4)
    elements.append(Paragraph(f"Name of the Excavation (කැනීමේ නම) : {'(' + excavation_site + ')' if excavation_site != 'All' else '........................................................................................................'}", meta_st))
    elements.append(Paragraph(f"Licence Number (බලපත්‍ර අංකය) : ........................................................................................................", meta_st))
    elements.append(Spacer(1, 8))

    # Data table
    cws = [W*0.07, W*0.16, W*0.14, W*0.14, W*0.24, W*0.25]
    tbl_data = [[
        Paragraph("No.\n(අනු\nඅංකය)", cell_hdr),
        Paragraph("Reg. No. of Artifact\n(පුරාවස්තු\nනිර්දේශ අංකය)", cell_hdr),
        Paragraph("Date Found\n(සොයාගත්\nදිනය)", cell_hdr),
        Paragraph("Date Reburied\n(ඉවනලන ලද\nදිනය)", cell_hdr),
        Paragraph("Reason of Rebury\n(ඉවත් කිරීමේ\nහේතුව)", cell_hdr),
        Paragraph("Mode of Rebury\n(ඉවත් කරන ලද\nපිළිවෙල)", cell_hdr),
    ]]

    if rows:
        for i, row in enumerate(rows, 1):
            tbl_data.append([
                Paragraph(str(i), cell_c),
                Paragraph(str(row[1] or ""), cell_c),
                Paragraph(str(row[2] or ""), cell_c),
                Paragraph(str(row[3] or ""), cell_c),
                Paragraph(str(row[4] or ""), cell_l),
                Paragraph(str(row[5] or ""), cell_l),
            ])
    else:
        # Empty rows for manual filling
        for i in range(1, 16):
            tbl_data.append([Paragraph(str(i), cell_c),
                             Paragraph("", cell_c), Paragraph("", cell_c),
                             Paragraph("", cell_c), Paragraph("", cell_l),
                             Paragraph("", cell_l)])

    data_tbl = Table(tbl_data, colWidths=cws, repeatRows=1)
    data_tbl.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1A5276')),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white, colors.HexColor('#EBF5FB')]),
        ('GRID',(0,0),(-1,-1),0.5,colors.HexColor('#BDC3C7')),
        ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
    ]))
    elements.append(data_tbl)
    elements.append(Spacer(1, 10))
    elements.append(Paragraph(
        f"06 ආකෘතිය (Form 06)  |  "
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}",
        note_st))

    doc.build(elements)
    log_action("REPORT_REBURIED", f"{len(rows)} records")
    if messagebox.askyesno("Success!", f"Reburied report saved!\n{filename}\n\nOpen now?"):
        os.startfile(filename)
    return filename


def generate_type_summary_word_report(year_val="All", project="All", excavation_site="All"):
    """Summary by Type — MS Word (.docx)"""
    try:
        import docx
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_ALIGN_VERTICAL
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        messagebox.showerror("Missing Library",
            "Please install python-docx:\npip install python-docx")
        return

    conn = get_connection()
    cursor = conn.cursor()
    query = """SELECT coin_type, SUM(CAST(CASE WHEN quantity IS NULL OR quantity=''
               THEN 1 ELSE CAST(quantity AS INTEGER) END AS INTEGER)) as total_qty,
               COUNT(*) as records
               FROM artifacts WHERE 1=1"""
    params = []
    if year_val != "All": query += " AND year=?"; params.append(year_val)
    if project != "All":  query += " AND project=?"; params.append(project)
    if excavation_site != "All": query += " AND excavation_site=?"; params.append(excavation_site)
    query += " GROUP BY coin_type ORDER BY coin_type"
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    doc = docx.Document()

    # Page margins
    for section in doc.sections:
        section.top_margin    = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    def set_cell_bg(cell, hex_color):
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd  = OxmlElement('w:shd')
        shd.set(qn('w:val'),   'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'),  hex_color)
        tcPr.append(shd)

    # Title
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = t.add_run("DEPARTMENT OF ARCHAEOLOGY\n")
    run.bold = True; run.font.size = Pt(14)
    run2 = t.add_run("Summary of Remaining Artifacts (According to Form 06)")
    run2.bold = True; run2.font.size = Pt(12)

    doc.add_paragraph(f"Name of the Excavation: {'(' + excavation_site + ')' if excavation_site != 'All' else '........................................'}")
    doc.add_paragraph(f"Licence Number: ........................................")
    doc.add_paragraph(f"Year: {year_val}  |  Project: {project}  |  Date: {date.today()}")
    doc.add_paragraph("(Type and Quantity — වර්ග අනුව ප්‍රමාණය)")
    doc.add_paragraph()

    # Table
    tbl = doc.add_table(rows=1, cols=4)
    tbl.style = 'Table Grid'
    hdr_cells = tbl.rows[0].cells
    for cell, text in zip(hdr_cells, ["No.", "Artifact Type", "Records", "Total Quantity"]):
        cell.text = text
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_bg(cell, '1A5276')
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    grand_qty = 0
    grand_rec = 0
    for i, (typ, qty, rec) in enumerate(rows, 1):
        cells = tbl.add_row().cells
        cells[0].text = str(i);          cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cells[1].text = typ or "Unclassified"
        cells[2].text = str(rec);        cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cells[3].text = str(qty or 0);   cells[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        if i % 2 == 0:
            for c in cells: set_cell_bg(c, 'EBF5FB')
        grand_qty += (qty or 0)
        grand_rec += rec

    # Grand total row
    gt_cells = tbl.add_row().cells
    gt_cells[0].text = ""
    gt_cells[1].text = "GRAND TOTAL"
    gt_cells[1].paragraphs[0].runs[0].bold = True
    gt_cells[2].text = str(grand_rec); gt_cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    gt_cells[3].text = str(grand_qty); gt_cells[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for c in gt_cells: set_cell_bg(c, 'D6EAF8')

    doc.add_paragraph()
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}")

    filename = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document","*.docx")],
        initialfile=f"Summary_By_Type_{date.today()}.docx")
    if filename:
        doc.save(filename)
        log_action("WORD_TYPE_SUMMARY", filename)
        messagebox.showinfo("Saved!", f"Word document saved!\n{filename}")


def generate_reburied_word_report(year_val="All", project="All", excavation_site="All"):
    """Reburied Artifacts Register — MS Word (.docx) — Form 05"""
    try:
        import docx
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        messagebox.showerror("Missing Library",
            "Please install python-docx:\npip install python-docx")
        return

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""CREATE TABLE IF NOT EXISTS reburied_artifacts (
        id INTEGER PRIMARY KEY AUTOINCREMENT, reg_number TEXT, found_date TEXT,
        reburied_date TEXT, reason TEXT, mode TEXT, notes TEXT,
        recorded_by TEXT, recorded_at TEXT)""")
    conn.commit()
    cursor.execute("SELECT id, reg_number, found_date, reburied_date, reason, mode FROM reburied_artifacts ORDER BY id")
    rows = cursor.fetchall()
    conn.close()

    doc = docx.Document()
    for section in doc.sections:
        section.top_margin = section.bottom_margin = Cm(2)
        section.left_margin = section.right_margin = Cm(2.5)

    def set_cell_bg(cell, hex_color):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto'); shd.set(qn('w:fill'),hex_color)
        tcPr.append(shd)

    # Right-align "Form 05"
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.add_run("Form 05").bold = True

    t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = t.add_run("REGISTER OF REBURIED ARTIFACTS AFTER RECORDING\n")
    r1.bold = True; r1.font.size = Pt(13)
    r2 = t.add_run("(වාර්තාගත කර ඉවනලන ලද පුරාවස්තු ලේඛනය)")
    r2.bold = True; r2.font.size = Pt(11)

    doc.add_paragraph(f"Name of the Excavation: {'(' + excavation_site + ')' if excavation_site != 'All' else '........................................................................................................'}")
    doc.add_paragraph("Licence Number: ........................................................................................................")
    doc.add_paragraph()

    headers = ["No.\n(අනු අංකය)",
               "Registered No. of the Artifact\n(පුරාවස්තු විදිගර්ශන අංකය)",
               "Date Found\n(සොයාගත් දිනය)",
               "Date Reburied\n(ඉවනලන ලද දිනය)",
               "Reason of Rebury\n(ඉවත් කිරීමේ හේතුව)",
               "Mode of Rebury\n(ඉවත් කරන ලද පිළිවෙල)"]
    tbl = doc.add_table(rows=1, cols=6); tbl.style = 'Table Grid'
    hcells = tbl.rows[0].cells
    for cell, h in zip(hcells, headers):
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_bg(cell, '1A5276')
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    fill_rows = rows if rows else [("",)*6] * 15
    for i, row in enumerate(fill_rows, 1):
        cells = tbl.add_row().cells
        cells[0].text = str(i); cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        for j in range(1, 6):
            cells[j].text = str(row[j] if rows and j < len(row) and row[j] else "")
        if i % 2 == 0:
            for c in cells: set_cell_bg(c, 'EBF5FB')

    doc.add_paragraph()
    p2 = doc.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.add_run("06 ආකෘතිය (Form 06)").italic = True
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}")

    filename = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document","*.docx")],
        initialfile=f"Reburied_Register_{date.today()}.docx")
    if filename:
        doc.save(filename)
        log_action("WORD_REBURIED", filename)
        messagebox.showinfo("Saved!", f"Word document saved!\n{filename}")


def generate_dept_word_report(year_val="All", project="All", excavation_site="All"):
    """Descriptive List of Remaining Artifacts — MS Word (.docx)"""
    try:
        import docx
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        messagebox.showerror("Missing Library",
            "Please install python-docx:\npip install python-docx")
        return

    conn = get_connection()
    cursor = conn.cursor()
    query = """SELECT reg_number, found_date, layer, grid_ref,
               length_x, width_y, height_z,
               name_en, coin_type, material, quantity,
               artifact_length, artifact_width, radius, thickness, weight,
               storage, description
               FROM artifacts WHERE 1=1"""
    params = []
    if year_val != "All": query += " AND year=?"; params.append(year_val)
    if project != "All":  query += " AND project=?"; params.append(project)
    if excavation_site != "All": query += " AND excavation_site=?"; params.append(excavation_site)
    query += " ORDER BY year_code ASC, CAST(CASE WHEN instr(reg_number,'/')>0 THEN substr(reg_number,instr(reg_number,'/')+1) ELSE reg_number END AS INTEGER) ASC"
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records found.")
        return

    doc = docx.Document()
    for section in doc.sections:
        from docx.shared import Inches
        section.orientation = 1  # landscape
        section.page_width  = Cm(29.7)
        section.page_height = Cm(21.0)
        section.top_margin = section.bottom_margin = Cm(1.5)
        section.left_margin = section.right_margin = Cm(1.2)

    def set_cell_bg(cell, hex_color):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto'); shd.set(qn('w:fill'),hex_color)
        tcPr.append(shd)

    def small_bold(cell):
        for para in cell.paragraphs:
            for run in para.runs:
                run.bold = True; run.font.size = Pt(7)

    t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("Descriptive List of Remaining Artifacts")
    r.bold = True; r.font.size = Pt(14)

    doc.add_paragraph(f"Name of the Excavation: {'(' + excavation_site + ')' if excavation_site != 'All' else '........................................................................................................'}")
    doc.add_paragraph("Licence Number: ........................................................................................................")
    doc.add_paragraph()

    headers_r1 = ["No.", "Reg. No.", "Date\nFound", "Lyr", "Grid",
                  "Position (cm)", "", "",
                  "Artifact Name", "Type", "Mat.", "Qty",
                  "Dimensions (cm)", "", "", "", "Wgt",
                  "Storage", "Remarks"]
    headers_r2 = ["","","","","","X","Y","Z","","","","","L","W","D","T","","",""]

    tbl = doc.add_table(rows=2, cols=len(headers_r1))
    tbl.style = 'Table Grid'

    for j, h in enumerate(headers_r1):
        c = tbl.rows[0].cells[j]; c.text = h
        set_cell_bg(c, '1A5276')
        for para in c.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.bold = True; run.font.size = Pt(7)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for j, h in enumerate(headers_r2):
        c = tbl.rows[1].cells[j]; c.text = h
        set_cell_bg(c, '2471A3')
        for para in c.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.bold = True; run.font.size = Pt(7)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    def _s(v): return str(v) if v else ""

    for i, row in enumerate(rows, 1):
        cells = tbl.add_row().cells
        vals = [str(i), _s(row[0]), _s(row[1]), _s(row[2]), _s(row[3]),
                _s(row[4]), _s(row[5]), _s(row[6]),
                _s(row[7]), _s(row[8]), _s(row[9]), _s(row[10]),
                _s(row[11]), _s(row[12]), _s(row[13]), _s(row[14]), _s(row[15]),
                _s(row[16]), _s(row[17])]
        for j, v in enumerate(vals):
            cells[j].text = v
            cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cells[j].paragraphs[0].runs:
                run.font.size = Pt(7)
        if i % 2 == 0:
            for c in cells: set_cell_bg(c, 'EBF5FB')

    doc.add_paragraph()
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}  |  Total: {len(rows)} records")

    filename = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document","*.docx")],
        initialfile=f"Descriptive_List_{date.today()}.docx")
    if filename:
        doc.save(filename)
        log_action("WORD_DESCRIPTIVE", filename)
        messagebox.showinfo("Saved!", f"Word document saved!\n{filename}")


def generate_pdf(filter_material="All", filter_condition="All", keyword="",
                 filter_type="All", filter_month="All", filter_art_name="",
                 open_after=True, page_size="A4 Landscape", selected_columns=None):
    """
    PDF report with selectable page size and column selector.
    selected_columns: list of column names to include (None = all)
    """
    from reportlab.lib.pagesizes import A3
    from reportlab.lib.units import cm

    _sz_map = {
        "A4 Landscape": landscape(A4), "A4 Portrait":  A4,
        "A3 Landscape": landscape(A3), "A3 Portrait":  A3,
    }
    page_sz = _sz_map.get(page_size, landscape(A4))

    conn = get_connection()
    cursor = conn.cursor()
    query = """
        SELECT reg_number, year_code, year, reg_date, project, excavation_site,
               site_code, name_en, coin_type, material, quantity, weight,
               length_x, width_y, height_z, grid_ref, layer,
               found_date, researcher, condition, date_added,
               storage, description
        FROM artifacts WHERE 1=1
    """
    params = []
    if keyword:
        query += """ AND (lower(name_en) LIKE ? OR lower(reg_number) LIKE ?
                    OR lower(project) LIKE ? OR lower(excavation_site) LIKE ?
                    OR lower(site_code) LIKE ? OR lower(material) LIKE ?)"""
        params += [f"%{keyword.lower()}%"] * 6
    if filter_material != "All": query += " AND material=?";   params.append(filter_material)
    if filter_condition != "All": query += " AND condition=?"; params.append(filter_condition)
    if filter_type != "All": query += " AND coin_type=?";      params.append(filter_type)
    if filter_month != "All":
        query += " AND (substr(date_added,6,2)=? OR substr(found_date,6,2)=?)"
        params += [filter_month, filter_month]
    if filter_art_name and filter_art_name.strip():
        query += " AND lower(name_en) LIKE ?"; params.append(f"%{filter_art_name.strip().lower()}%")
    query += """ ORDER BY year_code ASC,
                 CAST(CASE WHEN instr(reg_number,'/') > 0
                 THEN substr(reg_number, instr(reg_number,'/')+1)
                 ELSE reg_number END AS INTEGER) ASC"""
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records match the selected filters.")
        return None

    # ── All column definitions: (header, row_index, align) ──────────────────
    ALL_COL_DEFS = [
        ("Reg No",         0,  "c", 2.2*cm),
        ("Year Code",      1,  "c", 1.4*cm),
        ("Year",           2,  "c", 1.0*cm),
        ("Reg Date",       3,  "c", 1.8*cm),
        ("Project",        4,  "l", 2.8*cm),
        ("Excavation Site",5,  "l", 3.2*cm),
        ("Site Code",      6,  "c", 1.5*cm),
        ("Artifact Name",  7,  "l", 3.0*cm),
        ("Type",           8,  "l", 2.2*cm),
        ("Material",       9,  "c", 1.8*cm),
        ("Quantity",       10, "c", 0.9*cm),
        ("Weight",         11, "c", 1.3*cm),
        ("Length",         12, "c", 1.0*cm),
        ("Width",          13, "c", 1.0*cm),
        ("Height",         14, "c", 1.0*cm),
        ("Grid",           15, "c", 1.5*cm),
        ("Layer",          16, "c", 1.2*cm),
        ("Found Date",     17, "c", 1.8*cm),
        ("Researcher",     18, "l", 2.5*cm),
        ("Condition",      19, "c", 1.6*cm),
        ("Date Added",     20, "c", 1.8*cm),
        ("Storage",        21, "l", 2.2*cm),
        ("Description",    22, "l", 4.0*cm),
    ]

    # Filter to selected columns
    if selected_columns:
        active_cols = [c for c in ALL_COL_DEFS if c[0] in selected_columns]
    else:
        active_cols = ALL_COL_DEFS

    if not active_cols:
        messagebox.showwarning("No Columns", "Please select at least one column.")
        return None

    filename = os.path.join(os.path.expanduser("~"), "Documents",
                            f"Artifacts_Report_{date.today()}.pdf")

    doc = SimpleDocTemplate(
        filename, pagesize=page_sz,
        leftMargin=1.2*cm, rightMargin=1.2*cm,
        topMargin=1.2*cm, bottomMargin=1.5*cm
    )
    W = page_sz[0] - 2.4*cm

    elements = []

    # ── Header block ─────────────────────────────────────────────────────────
    title_st = ParagraphStyle('T', fontName='Helvetica-Bold', fontSize=14,
                              alignment=1, textColor=colors.white)
    sub_st   = ParagraphStyle('S', fontName='Helvetica', fontSize=9,
                              alignment=1, textColor=colors.HexColor('#D6EAF8'))
    hdr = Table([[Paragraph("Archaeological Artifacts Management System", title_st)],
                 [Paragraph(
                     f"Report Date: {date.today()}  |  Records: {len(rows)}  "
                     f"|  Prepared by: {current_user['username']}  "
                     f"|  Material: {filter_material}  Type: {filter_type}  "
                     f"Month: {filter_month}  |  Columns: {len(active_cols)}", sub_st)
                 ]], colWidths=[W])
    hdr.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#1A5276')),
        ('TOPPADDING', (0,0), (-1,-1), 8), ('BOTTOMPADDING', (0,0), (-1,-1), 8),
    ]))
    elements.append(hdr)
    elements.append(Spacer(1, 8))

    # ── Cell styles ──────────────────────────────────────────────────────────
    hdr_st = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=8.5,
                            alignment=1, textColor=colors.white, leading=11)
    cell_c = ParagraphStyle('C', fontName='Helvetica', fontSize=9, alignment=1, leading=12)
    cell_l = ParagraphStyle('L', fontName='Helvetica', fontSize=9, alignment=0, leading=12)

    def _p(text, st):
        return Paragraph(str(text) if text else "-", st)

    # Auto-scale column widths to fill page
    raw_total = sum(c[3] for c in active_cols)
    scale = W / raw_total if raw_total > 0 else 1.0
    col_widths = [c[3] * scale for c in active_cols]

    # Build table data
    header_row = [_p(c[0].replace(" ", "\n"), hdr_st) for c in active_cols]
    data = [header_row]
    for row in rows:
        cells = []
        for col_name, idx, align, _ in active_cols:
            val = row[idx] if idx < len(row) else ""
            st = cell_c if align == "c" else cell_l
            cells.append(_p(val, st))
        data.append(cells)

    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND",    (0,0), (-1,0),  colors.HexColor("#1A5276")),
        ("ROWBACKGROUNDS",(0,1), (-1,-1), [colors.white, colors.HexColor("#EBF5FB")]),
        ("GRID",          (0,0), (-1,-1), 0.4, colors.HexColor("#BDC3C7")),
        ("LINEBELOW",     (0,0), (-1,0),  1.2, colors.HexColor("#1A5276")),
        ("TOPPADDING",    (0,0), (-1,-1), 4),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ("LEFTPADDING",   (0,0), (-1,-1), 3),
        ("RIGHTPADDING",  (0,0), (-1,-1), 3),
        ("VALIGN",        (0,0), (-1,-1), "MIDDLE"),
    ]))
    elements.append(table)

    elements.append(Spacer(1, 6))
    foot_st = ParagraphStyle('F', fontName='Helvetica-Oblique', fontSize=7.5,
                             textColor=colors.HexColor('#7F8C8D'), alignment=1)
    elements.append(Paragraph(
        f"Archaeological Artifacts Management System  |  "
        f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  Total: {len(rows)} records",
        foot_st))

    doc.build(elements)
    log_action("GENERATE_PDF", f"PDF: {len(rows)} records | cols={len(active_cols)}")
    if open_after and messagebox.askyesno("Success!", f"PDF saved!\n{filename}\n\nOpen now?"):
        os.startfile(filename)
    return filename


def generate_analysis_pdf(year_code="All", project="All", excavation_site="All", site_code="All"):
    conn = get_connection()
    cursor = conn.cursor()
    query = """
        SELECT reg_number, year_code, reg_date, project, excavation_site, site_code,
               name_en, material, quantity, weight, grid_ref
        FROM artifacts WHERE 1=1
    """
    params = []
    if year_code != "All":
        query += " AND year_code = ?"
        params.append(year_code)
    if project != "All":
        query += " AND project = ?"
        params.append(project)
    if excavation_site != "All":
        query += " AND excavation_site = ?"
        params.append(excavation_site)
    if site_code != "All":
        query += " AND site_code = ?"
        params.append(site_code)
    query += " ORDER BY year_code, reg_date"
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records found for the selected filters.")
        return None

    filename = os.path.join(os.path.expanduser("~"), "Documents",
                            f"Artifacts_Analysis_{date.today()}.pdf")
    doc = SimpleDocTemplate(filename, pagesize=A4)
    elements = []
    styles = getSampleStyleSheet()
    elements.append(Paragraph("Archaeological Artifacts Analysis Report", styles["Title"]))
    filter_text = f"Report Date: {date.today()} | Records: {len(rows)}"
    if year_code != "All": filter_text += f" | Year: {year_code}"
    if project != "All": filter_text += f" | Project: {project}"
    if excavation_site != "All": filter_text += f" | Site: {excavation_site}"
    elements.append(Paragraph(filter_text, styles["Normal"]))
    elements.append(Spacer(1, 15))

    headers = ["Reg Number","Year","Reg Date","Project","Excavation Site",
               "Site Code","Artifact","Material","Quantity","Weight","Grid"]
    data = [headers] + [list(row) for row in rows]
    table = Table(data, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#185FA5")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), 8),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#EAF3DE")]),
        ("GRID", (0,0), (-1,-1), 0.5, colors.grey),
        ("TOPPADDING", (0,0), (-1,-1), 3),
        ("BOTTOMPADDING", (0,0), (-1,-1), 3),
    ]))
    elements.append(table)
    doc.build(elements)
    log_action("GENERATE_ANALYSIS", f"Analysis: {len(rows)} records")
    if messagebox.askyesno("Success!", f"Analysis report saved!\n{filename}\n\nOpen now?"):
        os.startfile(filename)
    return filename


def generate_dept_landscape_report(year_val="All", project="All", excavation_site="All"):
    try:
        font_path = 'C:\\Windows\\Fonts\\iskpota.ttf'
        if os.path.exists(font_path):
            pdfmetrics.registerFont(TTFont('Iskoola', font_path))
            font_name = 'Iskoola'
        else:
            font_name = 'Helvetica'

        conn = get_connection()
        cursor = conn.cursor()

        query = """
            SELECT
                reg_number, found_date, layer, grid_ref,
                length_x, width_y, height_z,
                name_en, coin_type, material, quantity,
                artifact_length, artifact_width, radius, thickness, weight,
                photo_path, plans, storage, description
            FROM artifacts WHERE 1=1
        """
        params = []
        if year_val != "All":
            query += " AND year = ?"
            params.append(year_val)
        if project != "All":
            query += " AND project = ?"
            params.append(project)
        if excavation_site != "All":
            query += " AND excavation_site = ?"
            params.append(excavation_site)

        query += """ ORDER BY year_code ASC,
                     CAST(CASE WHEN instr(reg_number, '/') > 0
                     THEN substr(reg_number, instr(reg_number, '/')+1)
                     ELSE reg_number END AS INTEGER) ASC"""

        cursor.execute(query, params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            messagebox.showwarning("No Data", "No records found.")
            return None

        filename = os.path.join(os.path.expanduser("~"), "Documents", f"Descriptive_Report_{date.today()}.pdf")

        doc = SimpleDocTemplate(filename, pagesize=landscape(A4),
                                leftMargin=10, rightMargin=10, topMargin=15, bottomMargin=15)
        elements = []

        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(name='TitleStyle', fontName='Helvetica-Bold', fontSize=15, alignment=1, spaceAfter=15)
        normal_style = ParagraphStyle(name='NormalStyle', fontName='Helvetica', fontSize=11, spaceAfter=5)
        wrap_style = ParagraphStyle(name='WrapStyle', fontName=font_name, fontSize=8.5, alignment=1, leading=10)
        left_wrap_style = ParagraphStyle(name='LeftWrap', fontName=font_name, fontSize=8.5, alignment=0, leading=10)

        elements.append(Paragraph("Descriptive List of Remaining Artifacts", title_style))
        elements.append(Paragraph("Name of the Excavation : ........................................................................................................", normal_style))
        elements.append(Paragraph("Licence Number : ........................................................................................................", normal_style))
        elements.append(Spacer(1, 10))

        headers_row1 = [
            "No.", "Reg. No.", "Date\nFound", "Lyr", "Grid",
            "Position (cm)", "", "",
            "Artifact Name", "Type", "Mat.", "Qty",
            "Dimensions (cm)", "", "", "", "",
            "Photo", "Plan", "Storage", "Remarks"
        ]
        headers_row2 = ["", "", "", "", "", "X", "Y", "Z", "", "", "", "", "L", "W", "D", "T", "Wgt", "", "", "", ""]

        data = [headers_row1, headers_row2]

        for idx, row in enumerate(rows, start=1):
            photo_status = "Yes" if row[16] and os.path.exists(str(row[16])) else "-"
            plan_status = "Yes" if row[17] else "-"

            grid_p = Paragraph((row[3] if row[3] else "-").replace('/', '/ '), wrap_style)
            name_p = Paragraph(row[7] if row[7] else "-", wrap_style)
            type_p = Paragraph(row[8] if row[8] else "-", wrap_style)
            mat_p = Paragraph(row[9] if row[9] else "-", wrap_style)
            storage_p = Paragraph(row[18] if row[18] else "-", wrap_style)
            remarks_p = Paragraph(row[19] if row[19] else "-", left_wrap_style)

            data.append([
                str(idx), row[0], row[1], row[2], grid_p,
                str(row[4]), str(row[5]), str(row[6]),
                name_p, type_p, mat_p, str(row[10]),
                str(row[11]), str(row[12]), str(row[13]), str(row[14]), str(row[15]),
                photo_status, plan_status, storage_p, remarks_p
            ])

        col_widths = [22, 50, 45, 20, 65, 25, 25, 25, 75, 35, 35, 20, 20, 20, 20, 20, 25, 25, 25, 55, 145]

        table = Table(data, repeatRows=2, colWidths=col_widths)
        table.setStyle(TableStyle([
            ('FONTNAME', (0,0), (-1,-1), font_name),
            ('FONTNAME', (0,0), (-1,1), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,-1), 8.5),
            ('SPAN', (5, 0), (7, 0)), ('SPAN', (12, 0), (16, 0)),
            ('SPAN', (0, 0), (0, 1)), ('SPAN', (1, 0), (1, 1)), ('SPAN', (2, 0), (2, 1)),
            ('SPAN', (3, 0), (3, 1)), ('SPAN', (4, 0), (4, 1)), ('SPAN', (8, 0), (8, 1)),
            ('SPAN', (9, 0), (9, 1)), ('SPAN', (10, 0), (10, 1)), ('SPAN', (11, 0), (11, 1)),
            ('SPAN', (17, 0), (17, 1)), ('SPAN', (18, 0), (18, 1)), ('SPAN', (19, 0), (19, 1)), ('SPAN', (20, 0), (20, 1)),
            ('BACKGROUND', (0,0), (-1,1), colors.HexColor("#185FA5")),
            ('TEXTCOLOR', (0,0), (-1,1), colors.white),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
            ('ROWBACKGROUNDS', (2,-1), (-1,-1), [colors.white, colors.HexColor("#f9f9f9")]),
        ]))

        elements.append(table)
        doc.build(elements)

        if messagebox.askyesno("Success", f"Descriptive Report saved to Documents!\nOpen now?"):
            os.startfile(filename)
    except Exception as e:
        messagebox.showerror("Error", f"Could not generate PDF:\n{str(e)}")


def generate_form04_report(year_val="All", project="All", excavation_site="All"):
    try:
        conn = get_connection()
        cursor = conn.cursor()

        query = """
            SELECT
                a.id, reg_number, name_en, found_date, grid_ref, length_x, width_y, height_z,
                quantity, description, photo_path, condition, year_code
            FROM artifacts a WHERE 1=1
        """
        params = []
        if year_val != "All":
            query += " AND year = ?"
            params.append(year_val)
        if project != "All":
            query += " AND project = ?"
            params.append(project)
        if excavation_site != "All":
            query += " AND excavation_site = ?"
            params.append(excavation_site)

        query += """ ORDER BY year_code ASC,
                     CAST(CASE WHEN instr(reg_number, '/') > 0
                     THEN substr(reg_number, instr(reg_number, '/')+1)
                     ELSE reg_number END AS INTEGER) ASC"""

        cursor.execute(query, params)
        rows = cursor.fetchall()

        # Fetch photo filenames per artifact from the artifact_media table
        # (multi-photo system) since artifacts.photo_path is legacy/often empty.
        artifact_ids = [row[0] for row in rows]
        photos_by_artifact = {}
        if artifact_ids:
            placeholders = ",".join("?" * len(artifact_ids))
            cursor.execute(f"""
                SELECT artifact_id, file_path FROM artifact_media
                WHERE media_type='photo' AND artifact_id IN ({placeholders})
                ORDER BY id ASC
            """, artifact_ids)
            for art_id, file_path in cursor.fetchall():
                photos_by_artifact.setdefault(art_id, []).append(file_path)

        conn.close()

        if not rows:
            messagebox.showwarning("No Data", "No records found.")
            return None

        filename = os.path.join(os.path.expanduser("~"), "Documents", f"Form04_Report_{date.today()}.pdf")

        from reportlab.lib.units import inch
        doc = SimpleDocTemplate(filename, pagesize=landscape(A4),
                                leftMargin=8, rightMargin=8, topMargin=1*inch, bottomMargin=1*inch)
        elements = []

        def _add_page_number(canvas, doc_):
            canvas.saveState()
            canvas.setFont('Helvetica', 9)
            canvas.drawCentredString(landscape(A4)[0] / 2.0, 30, f"Page {canvas.getPageNumber()}")
            canvas.restoreState()

        styles = getSampleStyleSheet()
        right_align = ParagraphStyle(name='RightAlign', fontName='Helvetica-Bold', fontSize=12, alignment=2, spaceAfter=10)
        title_style = ParagraphStyle(name='TitleStyle', fontName='Helvetica-Bold', fontSize=15, alignment=1, spaceAfter=5)
        sub_title_style = ParagraphStyle(name='SubTitle', fontName='Helvetica-Bold', fontSize=12, alignment=1, spaceAfter=15)
        normal_style = ParagraphStyle(name='NormalStyle', fontName='Helvetica', fontSize=11, spaceAfter=5)
        desc_style = ParagraphStyle(name='DescStyle', fontName='Helvetica', fontSize=10.5, leading=12.5)
        center_wrap_style = ParagraphStyle(name='CenterWrap', fontName='Helvetica', fontSize=12, alignment=1, leading=14)
        photo_style = ParagraphStyle(name='PhotoWrap', fontName='Helvetica', fontSize=9.5, alignment=1, leading=11)
        year_code_style = ParagraphStyle(name='YearCodeStyle', fontName='Helvetica', fontSize=11, alignment=1, leading=13)
        date_style = ParagraphStyle(name='DateStyle', fontName='Helvetica', fontSize=11, alignment=1, leading=13)
        grid_style = ParagraphStyle(name='GridStyle', fontName='Helvetica', fontSize=10.5, alignment=1, leading=12.5)

        elements.append(Paragraph("Form 04", right_align))
        elements.append(Paragraph("Site Artifact Register Prior to Analysis and Conservation", title_style))
        elements.append(Paragraph("- According to regulation 15(1)-C -", sub_title_style))
        site_name_display = excavation_site if excavation_site and excavation_site != "All" else "........................................................................................................"
        elements.append(Paragraph(f"Name of the Excavation : {site_name_display}", normal_style))
        elements.append(Paragraph("Licence Number : ........................................................................................................", normal_style))
        elements.append(Spacer(1, 10))

        headers_row1 = ["No.", "Year\nCode", "Artifact No.", "Artifact\nName", "Date\nFound", "Grid", "Position (cm)", "", "", "Qty", "Description of the\nArtifact", "Photo", "Remarks"]
        headers_row2 = ["", "", "", "", "", "", "X", "Y", "Z", "", "", "", ""]

        data = [headers_row1, headers_row2]

        # Helper: derive the artifact-identifying number from a photo filename.
        # Photos are saved as "<original-name>_<sizeKB>kb.jpg", and edited
        # copies get an extra "_edit_<timestamp>" suffix — both are stripped.
        def extract_photo_number(path):
            base = os.path.splitext(os.path.basename(str(path)))[0]
            base = re.sub(r'_edit_\d+$', '', base, flags=re.IGNORECASE)
            base = re.sub(r'_\d+kb$', '', base, flags=re.IGNORECASE)
            return base

        for idx, row in enumerate(rows, start=1):
            x = str(row[5]) if row[5] else "-"
            y = str(row[6]) if row[6] else "-"
            z = str(row[7]) if row[7] else "-"

            photo_paths = photos_by_artifact.get(row[0], [])
            if photo_paths:
                numbers = []
                for p in photo_paths:
                    n = extract_photo_number(p)
                    if n not in numbers:
                        numbers.append(n)
                photo_status = "<br/>".join(f"PH{n}" for n in numbers) if numbers else "Yes"
            elif row[10] and os.path.exists(str(row[10])):
                photo_status = f"PH{extract_photo_number(row[10])}"
            else:
                photo_status = "-"

            art_name_p = Paragraph(row[2] if row[2] else "-", center_wrap_style)
            grid_text = (row[4] if row[4] else "-").replace('/', '/ ')
            grid_p = Paragraph(grid_text, grid_style)
            desc_p = Paragraph(row[9] if row[9] else "-", desc_style)
            remarks_p = Paragraph(row[11] if row[11] else "-", center_wrap_style)
            photo_p = Paragraph(photo_status, photo_style)

            # Plain numeric/short-text cells are also wrapped in Paragraphs
            # (instead of raw strings) so a bigger font never bleeds outside
            # its column - it wraps to a second line instead of overflowing.
            no_p = Paragraph(str(idx), center_wrap_style)
            year_code_p = Paragraph(row[12] if row[12] else "-", year_code_style)
            artno_p = Paragraph(row[1] if row[1] else "-", center_wrap_style)
            date_p = Paragraph(row[3] if row[3] else "-", date_style)
            x_p = Paragraph(x, center_wrap_style)
            y_p = Paragraph(y, center_wrap_style)
            z_p = Paragraph(z, center_wrap_style)
            qty_p = Paragraph(str(row[8]) if row[8] else "-", center_wrap_style)

            data.append([
                no_p, year_code_p, artno_p, art_name_p, date_p,
                grid_p, x_p, y_p, z_p, qty_p, desc_p, photo_p, remarks_p
            ])

        # Column widths sized to fill the full A4-landscape printable width
        # (841.89pt page - 8pt left/right margins = 825.89pt usable).
        col_widths = [26, 65, 80, 85, 72, 90, 42, 42, 42, 30, 120, 62, 70]

        table = Table(data, repeatRows=2, colWidths=col_widths)
        table.setStyle(TableStyle([
            ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
            ('FONTNAME', (0,0), (-1,1), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,-1), 12),
            ('FONTSIZE', (0,0), (-1,1), 13),
            ('SPAN', (6, 0), (8, 0)),
            ('SPAN', (0, 0), (0, 1)), ('SPAN', (1, 0), (1, 1)), ('SPAN', (2, 0), (2, 1)),
            ('SPAN', (3, 0), (3, 1)), ('SPAN', (4, 0), (4, 1)), ('SPAN', (5, 0), (5, 1)),
            ('SPAN', (9, 0), (9, 1)), ('SPAN', (10, 0), (10, 1)), ('SPAN', (11, 0), (11, 1)), ('SPAN', (12, 0), (12, 1)),
            ('BACKGROUND', (0,0), (-1,1), colors.HexColor("#185FA5")),
            ('TEXTCOLOR', (0,0), (-1,1), colors.white),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('ALIGN', (10,2), (10,-1), 'LEFT'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('VALIGN', (10,2), (10,-1), 'TOP'),
            ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
            ('ROWBACKGROUNDS', (2,-1), (-1,-1), [colors.white, colors.HexColor("#f9f9f9")]),
            ('LEFTPADDING', (0,0), (-1,-1), 3),
            ('RIGHTPADDING', (0,0), (-1,-1), 3),
        ]))

        elements.append(table)
        doc.build(elements, onFirstPage=_add_page_number, onLaterPages=_add_page_number)

        if messagebox.askyesno("Success!", f"Form 04 Report Generated Successfully!\nOpen now?"):
            os.startfile(filename)
    except Exception as e:
        messagebox.showerror("Error", f"Could not generate PDF:\n{str(e)}")


def generate_form04_word_report(year_val="All", project="All", excavation_site="All"):
    """Form 04 — Site Artifact Register Prior to Analysis and Conservation
    (According to regulation 15(1)-C) — MS Word (.docx)"""
    try:
        import docx
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        messagebox.showerror("Missing Library",
            "Please install python-docx:\npip install python-docx")
        return

    conn = get_connection()
    cursor = conn.cursor()
    query = """
        SELECT
            a.id, reg_number, name_en, found_date, grid_ref, length_x, width_y, height_z,
            quantity, description, photo_path, condition, year_code
        FROM artifacts a WHERE 1=1
    """
    params = []
    if year_val != "All":
        query += " AND year = ?"; params.append(year_val)
    if project != "All":
        query += " AND project = ?"; params.append(project)
    if excavation_site != "All":
        query += " AND excavation_site = ?"; params.append(excavation_site)
    query += """ ORDER BY year_code ASC,
                 CAST(CASE WHEN instr(reg_number, '/') > 0
                 THEN substr(reg_number, instr(reg_number, '/')+1)
                 ELSE reg_number END AS INTEGER) ASC"""
    cursor.execute(query, params)
    rows = cursor.fetchall()

    artifact_ids = [row[0] for row in rows]
    photos_by_artifact = {}
    if artifact_ids:
        placeholders = ",".join("?" * len(artifact_ids))
        cursor.execute(f"""
            SELECT artifact_id, file_path FROM artifact_media
            WHERE media_type='photo' AND artifact_id IN ({placeholders})
            ORDER BY id ASC
        """, artifact_ids)
        for art_id, file_path in cursor.fetchall():
            photos_by_artifact.setdefault(art_id, []).append(file_path)
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records found.")
        return

    def extract_photo_number(path):
        base = os.path.splitext(os.path.basename(str(path)))[0]
        base = re.sub(r'_edit_\d+$', '', base, flags=re.IGNORECASE)
        base = re.sub(r'_\d+kb$', '', base, flags=re.IGNORECASE)
        return base

    doc = docx.Document()
    for section in doc.sections:
        section.orientation = 1  # landscape
        section.page_width = Cm(29.7)
        section.page_height = Cm(21.0)
        section.top_margin = section.bottom_margin = Cm(1.5)
        section.left_margin = section.right_margin = Cm(1.2)

    def set_cell_bg(cell, hex_color):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hex_color)
        tcPr.append(shd)

    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.add_run("Form 04").bold = True

    t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = t.add_run("Site Artifact Register Prior to Analysis and Conservation\n")
    r1.bold = True; r1.font.size = Pt(14)
    r2 = t.add_run("- According to regulation 15(1)-C -")
    r2.bold = True; r2.font.size = Pt(11)

    site_name_display = excavation_site if excavation_site and excavation_site != "All" else \
        "........................................................................................................"
    doc.add_paragraph(f"Name of the Excavation : {site_name_display}")
    doc.add_paragraph("Licence Number : ........................................................................................................")
    doc.add_paragraph()

    headers_r1 = ["No.", "Year\nCode", "Artifact No.", "Artifact\nName", "Date\nFound",
                  "Grid", "Position (cm)", "", "", "Qty", "Description of the\nArtifact", "Photo", "Remarks"]
    headers_r2 = ["", "", "", "", "", "", "X", "Y", "Z", "", "", "", ""]

    tbl = doc.add_table(rows=2, cols=len(headers_r1))
    tbl.style = 'Table Grid'

    for j, h in enumerate(headers_r1):
        c = tbl.rows[0].cells[j]; c.text = h
        set_cell_bg(c, '185FA5')
        for para in c.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.bold = True; run.font.size = Pt(7); run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for j, h in enumerate(headers_r2):
        c = tbl.rows[1].cells[j]; c.text = h
        set_cell_bg(c, '2471A3')
        for para in c.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.bold = True; run.font.size = Pt(7); run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    def _s(v): return str(v) if v not in (None, "") else "-"

    for idx, row in enumerate(rows, start=1):
        x = _s(row[5]); y = _s(row[6]); z = _s(row[7])
        photo_paths = photos_by_artifact.get(row[0], [])
        if photo_paths:
            numbers = []
            for pth in photo_paths:
                n = extract_photo_number(pth)
                if n not in numbers:
                    numbers.append(n)
            photo_status = ", ".join(f"PH{n}" for n in numbers) if numbers else "Yes"
        elif row[10] and os.path.exists(str(row[10])):
            photo_status = f"PH{extract_photo_number(row[10])}"
        else:
            photo_status = "-"

        vals = [str(idx), _s(row[12]), _s(row[1]), _s(row[2]), _s(row[3]),
                _s(row[4]), x, y, z, _s(row[8]), _s(row[9]), photo_status, _s(row[11])]
        cells = tbl.add_row().cells
        for j, v in enumerate(vals):
            cells[j].text = v
            cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cells[j].paragraphs[0].runs:
                run.font.size = Pt(7)
        if idx % 2 == 0:
            for c in cells:
                set_cell_bg(c, 'EBF5FB')

    doc.add_paragraph()
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
                       f"By: {current_user['username']}  |  Total: {len(rows)} records")

    filename = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document", "*.docx")],
        initialfile=f"Form04_Report_{date.today()}.docx")
    if filename:
        doc.save(filename)
        log_action("WORD_FORM04", filename)
        messagebox.showinfo("Saved!", f"Word document saved!\n{filename}")


def generate_dept_excel_report(report_type, year_val="All", project="All", excavation_site="All"):
    """Excel (.xlsx) export for the Dept Report tab, covering all 4 report types."""
    header_fill = PatternFill(start_color="185FA5", end_color="185FA5", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)

    def _write_sheet(ws, headers, data_rows):
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.fill = header_fill; cell.font = header_font
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
        for r, row in enumerate(data_rows, 2):
            for c, v in enumerate(row, 1):
                ws.cell(row=r, column=c, value=v)
        for col in ws.columns:
            max_len = max((len(str(cell.value)) for cell in col if cell.value), default=0)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

    conn = get_connection()
    cursor = conn.cursor()
    wb = openpyxl.Workbook()
    ws = wb.active

    if report_type == "Descriptive List of Remaining Artifacts":
        ws.title = "Descriptive List"
        query = """SELECT reg_number, found_date, layer, grid_ref,
                   length_x, width_y, height_z, name_en, coin_type, material, quantity,
                   artifact_length, artifact_width, radius, thickness, weight,
                   storage, description FROM artifacts WHERE 1=1"""
        params = []
        if year_val != "All": query += " AND year=?"; params.append(year_val)
        if project != "All": query += " AND project=?"; params.append(project)
        if excavation_site != "All": query += " AND excavation_site=?"; params.append(excavation_site)
        query += " ORDER BY year_code ASC"
        cursor.execute(query, params)
        rows = cursor.fetchall()
        headers = ["Reg No.", "Date Found", "Layer", "Grid Ref", "Length X", "Width Y", "Height Z",
                   "Artifact Name", "Type", "Material", "Qty", "Art. Length", "Art. Width",
                   "Radius", "Thickness", "Weight", "Storage", "Description"]
        _write_sheet(ws, headers, rows)
        out_name = f"Descriptive_List_{date.today()}.xlsx"

    elif report_type == "According to regulation 15(1)-C":
        ws.title = "Form 04"
        query = """SELECT reg_number, name_en, found_date, grid_ref, length_x, width_y, height_z,
                   quantity, description, condition, year_code FROM artifacts WHERE 1=1"""
        params = []
        if year_val != "All": query += " AND year=?"; params.append(year_val)
        if project != "All": query += " AND project=?"; params.append(project)
        if excavation_site != "All": query += " AND excavation_site=?"; params.append(excavation_site)
        query += " ORDER BY year_code ASC"
        cursor.execute(query, params)
        rows = cursor.fetchall()
        headers = ["Reg No.", "Artifact Name", "Date Found", "Grid", "X", "Y", "Z",
                   "Qty", "Description", "Condition", "Year Code"]
        _write_sheet(ws, headers, rows)
        out_name = f"Form04_Report_{date.today()}.xlsx"

    elif report_type == "Register of Reburied Artifacts After Recording":
        ws.title = "Reburied Register"
        cursor.execute("""CREATE TABLE IF NOT EXISTS reburied_artifacts (
            id INTEGER PRIMARY KEY AUTOINCREMENT, reg_number TEXT, found_date TEXT,
            reburied_date TEXT, reason TEXT, mode TEXT, notes TEXT,
            recorded_by TEXT, recorded_at TEXT)""")
        conn.commit()
        cursor.execute("SELECT reg_number, found_date, reburied_date, reason, mode FROM reburied_artifacts ORDER BY id")
        rows = cursor.fetchall()
        headers = ["Reg No.", "Date Found", "Date Reburied", "Reason", "Mode"]
        _write_sheet(ws, headers, rows)
        out_name = f"Reburied_Register_{date.today()}.xlsx"

    else:  # Summary of Remaining Artifacts
        ws.title = "Summary by Type"
        query = """SELECT coin_type, COUNT(*) as records,
                   SUM(CAST(CASE WHEN quantity IS NULL OR quantity=''
                   THEN 1 ELSE CAST(quantity AS INTEGER) END AS INTEGER)) as total_qty
                   FROM artifacts WHERE 1=1"""
        params = []
        if year_val != "All": query += " AND year=?"; params.append(year_val)
        if project != "All": query += " AND project=?"; params.append(project)
        if excavation_site != "All": query += " AND excavation_site=?"; params.append(excavation_site)
        query += " GROUP BY coin_type ORDER BY coin_type"
        cursor.execute(query, params)
        rows = cursor.fetchall()
        headers = ["Artifact Type", "Records", "Total Quantity"]
        _write_sheet(ws, headers, [(r[0] or "Unclassified", r[1], r[2] or 0) for r in rows])
        out_name = f"Summary_By_Type_{date.today()}.xlsx"

    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records found.")
        return

    filename = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")],
        initialfile=out_name)
    if filename:
        wb.save(filename)
        log_action("EXPORT_EXCEL_DEPT", f"{report_type}: {len(rows)} rows -> {filename}")
        messagebox.showinfo("Success!", f"Excel saved!\n{filename}")


def generate_summary_analytics_report(year_val="All", project="All", excavation_site="All",
                                      filter_material="All", filter_type="All", filter_month="All",
                                      include_monthly=True, include_type=True,
                                      include_material=True, include_site=True,
                                      include_crosstab=True):
    """
    International Standards Archaeological Summary & Statistical Analysis Report
    Compliant with: ICOM, UNESCO, ISO 21127 (CIDOC-CRM), INSPIRE Directive guidelines
    Sections: Executive Summary | Monthly Trend | Artifact Type | Material | Site Analysis
    """
    try:
        import matplotlib
        matplotlib.use('Agg')
        import matplotlib.pyplot as plt
        import matplotlib.patches as mpatches
        from matplotlib.gridspec import GridSpec
        from collections import Counter, defaultdict
        import math
        import tempfile
    except ImportError:
        messagebox.showerror("Library Missing", "Please install matplotlib:\npip install matplotlib")
        return None

    TMP = os.path.join(os.path.expanduser("~"), "Documents", "Archaeology_System_Reports")
    os.makedirs(TMP, exist_ok=True)
    temp_files = []

    # ── Colour palette (WCAG-AA accessible) ──────────────────────────────────
    PALETTE = ['#1A5276', '#1E8449', '#B7950B', '#922B21', '#6C3483',
               '#1A5276', '#117A65', '#784212', '#1F618D', '#4D5656',
               '#2471A3', '#27AE60', '#E67E22', '#E74C3C', '#8E44AD']

    BLUE_DARK  = '#1A5276'
    BLUE_MID   = '#2471A3'
    BLUE_LIGHT = '#D6EAF8'
    GREY_LIGHT = '#F2F3F4'
    GREY_MID   = '#BDC3C7'
    GREEN_DARK = '#1E6B3A'
    RED_DARK   = '#7B241C'

    try:
        # ── 1. DATA RETRIEVAL ─────────────────────────────────────────────────
        conn = get_connection()
        cursor = conn.cursor()

        query = """
            SELECT date_added, found_date, coin_type, material,
                   excavation_site, quantity, reg_number, project, year
            FROM artifacts WHERE 1=1
        """
        params = []
        if year_val != "All":
            query += " AND year = ?"
            params.append(year_val)
        if project != "All":
            query += " AND project = ?"
            params.append(project)
        if excavation_site != "All":
            query += " AND excavation_site = ?"
            params.append(excavation_site)
        if filter_material != "All":
            query += " AND material = ?"
            params.append(filter_material)
        if filter_type != "All":
            query += " AND coin_type = ?"
            params.append(filter_type)
        if filter_month != "All":
            query += " AND (substr(date_added,6,2)=? OR substr(found_date,6,2)=?)"
            params += [filter_month, filter_month]

        cursor.execute(query, params)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            messagebox.showwarning("No Data", "No records found for selected filters.")
            return None

        # ── 2. DATA PROCESSING ────────────────────────────────────────────────
        from collections import Counter, defaultdict

        monthly_reg   = defaultdict(int)   # Registration trend (date_added)
        monthly_found = defaultdict(int)   # Found date trend
        type_counts   = Counter()
        type_qty      = Counter()
        material_counts = Counter()
        material_qty  = Counter()
        site_counts   = Counter()
        site_qty      = Counter()
        year_counts   = Counter()

        total_records  = len(rows)
        total_quantity = 0

        for row in rows:
            date_added, found_date, a_type, mat, site, qty, reg_no, proj, yr = row

            c_type = (a_type.strip() if a_type and a_type.strip() else "Unclassified")
            c_mat  = (mat.strip()    if mat    and mat.strip()    else "Unknown")
            c_site = (site.strip()   if site   and site.strip()   else "Unknown")
            c_yr   = (str(yr).strip() if yr else "Unknown")

            try:
                q_val = max(1, int(str(qty).strip())) if qty else 1
            except (ValueError, TypeError):
                q_val = 1
            total_quantity += q_val

            # Monthly registration trend
            for d, bucket in [(date_added, monthly_reg), (found_date, monthly_found)]:
                if d and len(str(d)) >= 7:
                    m_str = str(d)[:7].replace('.', '-').replace('/', '-')
                    bucket[m_str] += 1

            type_counts[c_type]     += 1
            type_qty[c_type]        += q_val
            material_counts[c_mat]  += 1
            material_qty[c_mat]     += q_val
            site_counts[c_site]     += 1
            site_qty[c_site]        += q_val
            year_counts[c_yr]       += 1

        # Derived stats
        num_types     = len(type_counts)
        num_materials = len(material_counts)
        num_sites     = len(site_counts)
        dominant_type = type_counts.most_common(1)[0][0] if type_counts else "-"
        dominant_mat  = material_counts.most_common(1)[0][0] if material_counts else "-"
        dominant_site = site_counts.most_common(1)[0][0] if site_counts else "-"
        avg_per_site  = round(total_records / num_sites, 1) if num_sites else 0

        if not any([include_monthly, include_type, include_material, include_site, include_crosstab]):
            messagebox.showwarning("No Analytics Sections Selected",
                                   "Please choose at least one report section before generating the analytics report.")
            return None

        # ── 3. CHART GENERATION ───────────────────────────────────────────────
        plt.rcParams.update({
            'font.family': 'DejaVu Sans',
            'axes.spines.top': False,
            'axes.spines.right': False,
            'axes.grid': True,
            'grid.alpha': 0.3,
            'grid.linestyle': '--',
        })

        # ── Chart A: Monthly Registration Trend (Line + Bar combo) ───────────
        months_sorted = sorted(set(list(monthly_reg.keys()) + list(monthly_found.keys())))
        reg_vals   = [monthly_reg.get(m, 0)   for m in months_sorted]
        found_vals = [monthly_found.get(m, 0) for m in months_sorted]
        short_months = [m[5:] + "\n" + m[:4] for m in months_sorted]   # MM\nYYYY

        path_a = None
        if include_monthly:
            fig_a, ax_a = plt.subplots(figsize=(10, 3.8), dpi=150)
            x = range(len(months_sorted))
            bars = ax_a.bar(x, reg_vals, color=BLUE_MID, alpha=0.75, label='Registered', zorder=2, width=0.55)
            ax_a.plot(x, found_vals, color='#E74C3C', marker='o', linewidth=2,
                      markersize=5, label='Found Date', zorder=3)
            ax_a.set_xticks(list(x))
            ax_a.set_xticklabels(short_months, fontsize=7)
            ax_a.set_ylabel("Number of Artifacts", fontsize=9, color='#333')
            ax_a.set_title("Monthly Registration & Discovery Trend", fontsize=11, weight='bold', color=BLUE_DARK, pad=8)
            ax_a.legend(fontsize=8, loc='upper left')
            for bar, val in zip(bars, reg_vals):
                if val > 0:
                    ax_a.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.1,
                              str(val), ha='center', va='bottom', fontsize=7, color=BLUE_DARK)
            fig_a.tight_layout()
            path_a = os.path.join(TMP, "_chart_monthly.png")
            fig_a.savefig(path_a, dpi=150, bbox_inches='tight')
            plt.close(fig_a)
            temp_files.append(path_a)

        # ── Chart B: Artifact Type — Pie Chart ───────────────────────────────
        top_n = 8
        top_types = type_counts.most_common(top_n)
        t_labels = [t[0] for t in top_types]
        t_sizes  = [t[1] for t in top_types]
        if len(type_counts) > top_n:
            other_sum = sum(v for k, v in type_counts.items() if k not in dict(top_types))
            if other_sum:
                t_labels.append("Other")
                t_sizes.append(other_sum)

        path_b = None
        if include_type:
            fig_b, ax_b = plt.subplots(figsize=(7, 4.5), dpi=150)
            wedges, texts, autotexts = ax_b.pie(
                t_sizes, labels=None, autopct='%1.1f%%', startangle=140,
                colors=PALETTE[:len(t_labels)],
                pctdistance=0.78, wedgeprops={'linewidth': 1.5, 'edgecolor': 'white'}
            )
            for at in autotexts:
                at.set_fontsize(8)
                at.set_color('white')
                at.set_weight('bold')
            legend_labels = [f"{l} ({s})" for l, s in zip(t_labels, t_sizes)]
            ax_b.legend(wedges, legend_labels, loc='lower center', bbox_to_anchor=(0.5, -0.22),
                        ncol=2, fontsize=8, frameon=False)
            ax_b.set_title("Artifact Type Distribution", fontsize=11, weight='bold', color=BLUE_DARK, pad=10)
            fig_b.tight_layout()
            path_b = os.path.join(TMP, "_chart_typepie.png")
            fig_b.savefig(path_b, dpi=150, bbox_inches='tight')
            plt.close(fig_b)
            temp_files.append(path_b)

        # ── Chart C: Material — Horizontal Bar Chart ──────────────────────────
        mat_items = material_counts.most_common(10)
        m_labels  = [i[0] for i in mat_items][::-1]
        m_vals    = [i[1] for i in mat_items][::-1]
        m_colors  = [PALETTE[i % len(PALETTE)] for i in range(len(m_labels))]

        path_c = None
        if include_material:
            fig_c, ax_c = plt.subplots(figsize=(7, max(3.5, len(m_labels) * 0.45)), dpi=150)
            bars_c = ax_c.barh(m_labels, m_vals, color=m_colors[::-1], edgecolor='white', linewidth=0.8)
            ax_c.set_xlabel("Number of Artifacts", fontsize=9)
            ax_c.set_title("Material Composition Analysis", fontsize=11, weight='bold', color=BLUE_DARK, pad=8)
            for bar, val in zip(bars_c, m_vals):
                ax_c.text(val + 0.1, bar.get_y() + bar.get_height()/2,
                          f' {val}', va='center', fontsize=8, color='#333')
            fig_c.tight_layout()
            path_c = os.path.join(TMP, "_chart_material.png")
            fig_c.savefig(path_c, dpi=150, bbox_inches='tight')
            plt.close(fig_c)
            temp_files.append(path_c)

        # ── Chart D: Excavation Site — Stacked / grouped bar ─────────────────
        site_items = site_counts.most_common(8)
        s_labels = [i[0][:22] for i in site_items][::-1]
        s_vals   = [i[1]       for i in site_items][::-1]
        s_qty_v  = [site_qty.get(site_items[len(site_items)-1-i][0], 0) for i in range(len(s_labels))]

        path_d = None
        if include_site:
            fig_d, ax_d = plt.subplots(figsize=(7, max(3.5, len(s_labels) * 0.5)), dpi=150)
            y_pos = range(len(s_labels))
            ax_d.barh(list(y_pos), s_vals,  color=BLUE_MID,   alpha=0.85, label='Records',  edgecolor='white')
            ax_d.barh(list(y_pos), s_qty_v, color='#E67E22', alpha=0.6,  label='Quantity', edgecolor='white')
            ax_d.set_yticks(list(y_pos))
            ax_d.set_yticklabels(s_labels, fontsize=8)
            ax_d.set_xlabel("Count", fontsize=9)
            ax_d.set_title("Excavation Site Distribution", fontsize=11, weight='bold', color=BLUE_DARK, pad=8)
            ax_d.legend(fontsize=8, loc='lower right')
            for i, (r, q) in enumerate(zip(s_vals, s_qty_v)):
                ax_d.text(max(r, q) + 0.1, i, f' {r} rec / {q} qty', va='center', fontsize=7.5, color='#333')
            fig_d.tight_layout()
            path_d = os.path.join(TMP, "_chart_site.png")
            fig_d.savefig(path_d, dpi=150, bbox_inches='tight')
            plt.close(fig_d)
            temp_files.append(path_d)

        # ── 4. PDF CONSTRUCTION ───────────────────────────────────────────────
        filename = os.path.join(TMP, f"Statistical_Analysis_Report_{date.today()}_{datetime.now().strftime('%H%M%S')}.pdf")

        from reportlab.platypus import PageBreak
        from reportlab.lib.units import cm

        doc = SimpleDocTemplate(
            filename, pagesize=A4,
            leftMargin=1.8*cm, rightMargin=1.8*cm,
            topMargin=1.5*cm, bottomMargin=2*cm
        )

        # ── Styles ────────────────────────────────────────────────────────────
        def S(name, **kw):
            return ParagraphStyle(name=name, **kw)

        cover_title = S('CT', fontName='Helvetica-Bold', fontSize=20, alignment=1,
                        textColor=colors.white, spaceAfter=4, leading=24)
        cover_sub   = S('CS', fontName='Helvetica', fontSize=11, alignment=1,
                        textColor=colors.HexColor('#D6EAF8'), spaceAfter=3)
        cover_meta  = S('CM', fontName='Helvetica', fontSize=9, alignment=1,
                        textColor=colors.HexColor('#AED6F1'), spaceAfter=0)
        sec_head    = S('SH', fontName='Helvetica-Bold', fontSize=12, spaceBefore=14,
                        spaceAfter=6, textColor=colors.HexColor(BLUE_DARK),
                        borderPad=4, leading=16)
        body        = S('BD', fontName='Helvetica', fontSize=9, leading=13,
                        textColor=colors.HexColor('#2C3E50'))
        tbl_hdr     = S('TH', fontName='Helvetica-Bold', fontSize=9, alignment=1,
                        textColor=colors.white)
        tbl_cell    = S('TC', fontName='Helvetica', fontSize=9, leading=12,
                        textColor=colors.HexColor('#1C2833'))
        tbl_cell_c  = S('TCC', fontName='Helvetica', fontSize=9, leading=12,
                        alignment=1, textColor=colors.HexColor('#1C2833'))
        small_note  = S('SN', fontName='Helvetica-Oblique', fontSize=7.5,
                        textColor=colors.HexColor('#7F8C8D'), spaceAfter=4)

        W = doc.width

        section_counter = 0
        def add_section(title_text):
            nonlocal section_counter
            section_counter += 1
            elements.append(section_box(title_text, str(section_counter)))

        def section_box(title_text, section_num):
            """Blue header bar for each section"""
            data = [[Paragraph(f"  {section_num}.  {title_text}", tbl_hdr)]]
            t = Table(data, colWidths=[W])
            t.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,-1), colors.HexColor(BLUE_DARK)),
                ('TOPPADDING',    (0,0), (-1,-1), 7),
                ('BOTTOMPADDING', (0,0), (-1,-1), 7),
                ('LEFTPADDING',   (0,0), (-1,-1), 8),
            ]))
            return t

        def stat_table(headers, rows_data, col_widths, alt_color=BLUE_LIGHT):
            """Standard styled data table"""
            hdr_row = [Paragraph(h, tbl_hdr) for h in headers]
            tbl_rows = [hdr_row]
            for i, row in enumerate(rows_data):
                cells = []
                for j, cell in enumerate(row):
                    st = tbl_cell_c if j != 0 else tbl_cell
                    cells.append(Paragraph(str(cell), st))
                tbl_rows.append(cells)

            t = Table(tbl_rows, colWidths=col_widths, repeatRows=1)
            style = [
                ('BACKGROUND',    (0,0), (-1,0),  colors.HexColor(BLUE_MID)),
                ('ROWBACKGROUNDS',(0,1), (-1,-1), [colors.white, colors.HexColor(alt_color)]),
                ('GRID',          (0,0), (-1,-1), 0.4, colors.HexColor(GREY_MID)),
                ('TOPPADDING',    (0,0), (-1,-1), 5),
                ('BOTTOMPADDING', (0,0), (-1,-1), 5),
                ('LEFTPADDING',   (0,0), (-1,-1), 6),
                ('RIGHTPADDING',  (0,0), (-1,-1), 6),
                ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
            ]
            t.setStyle(TableStyle(style))
            return t

        def inline_bar(value, maximum, width=80, color=BLUE_MID):
            """Tiny SVG-style progress bar as table cell text"""
            pct = int((value / maximum) * width) if maximum > 0 else 0
            bar = "█" * (pct // 8) + "░" * ((width - pct) // 8)
            return bar[:10]   # keep it short for PDF

        elements = []

        # ── COVER BLOCK ───────────────────────────────────────────────────────
        cover_data = [[
            Paragraph("ARCHAEOLOGICAL ARTIFACTS", cover_title),
            ""
        ]]
        cover_bg = Table([[
            Paragraph("ARCHAEOLOGICAL ARTIFACTS", cover_title),
        ]], colWidths=[W])
        cover_bg.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor(BLUE_DARK)),
            ('TOPPADDING',    (0,0), (-1,-1), 22),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
            ('LEFTPADDING',   (0,0), (-1,-1), 10),
        ]))
        elements.append(cover_bg)

        cover_bg2 = Table([[
            Paragraph("Statistical Analysis &amp; Summary Report", cover_sub),
        ]], colWidths=[W])
        cover_bg2.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor(BLUE_MID)),
            ('TOPPADDING',    (0,0), (-1,-1), 6),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
        ]))
        elements.append(cover_bg2)

        cover_bg3_text = (
            f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
            f"Prepared by: {current_user['username']}  |  "
            f"Year: {year_val}  |  Project: {project}  |  Site: {excavation_site}  |  "
            f"Material: {filter_material}  |  Type: {filter_type}  |  Month: {filter_month}"
        )
        cover_bg3 = Table([[Paragraph(cover_bg3_text, cover_meta)]], colWidths=[W])
        cover_bg3.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor('#1F618D')),
            ('TOPPADDING',    (0,0), (-1,-1), 5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ]))
        elements.append(cover_bg3)
        elements.append(Spacer(1, 12))

        # ── STANDARD COMPLIANCE NOTE ──────────────────────────────────────────
        compliance = (
            "This report is prepared in accordance with internationally recognised archaeological "
            "documentation standards including <b>ICOM Code of Ethics for Museums</b>, "
            "<b>UNESCO 1970 Convention</b> guidelines, <b>ISO 21127:2023 (CIDOC-CRM)</b> data model, "
            "and <b>INSPIRE Directive</b> spatial data principles. "
            "Statistical methods follow descriptive analytics norms used in cultural heritage inventory management."
        )
        comp_tbl = Table([[Paragraph(compliance, small_note)]], colWidths=[W])
        comp_tbl.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor('#EBF5FB')),
            ('BOX',           (0,0), (-1,-1), 0.6, colors.HexColor(BLUE_MID)),
            ('TOPPADDING',    (0,0), (-1,-1), 6),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
            ('LEFTPADDING',   (0,0), (-1,-1), 8),
        ]))
        elements.append(comp_tbl)
        elements.append(Spacer(1, 10))

        # ── EXECUTIVE SUMMARY CARDS ───────────────────────────────────────────
        elements.append(section_box("EXECUTIVE SUMMARY", ""))
        elements.append(Spacer(1, 6))

        kpi_style = S('KPI', fontName='Helvetica-Bold', fontSize=18, alignment=1,
                      textColor=colors.HexColor(BLUE_DARK))
        kpi_lbl   = S('KPIL', fontName='Helvetica', fontSize=8, alignment=1,
                      textColor=colors.HexColor('#5D6D7E'))

        def kpi_cell(value, label, bg='#EBF5FB'):
            inner = Table([
                [Paragraph(str(value), kpi_style)],
                [Paragraph(label, kpi_lbl)],
            ], colWidths=[W/5 - 4])
            inner.setStyle(TableStyle([
                ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor(bg)),
                ('BOX',           (0,0), (-1,-1), 0.5, colors.HexColor(BLUE_MID)),
                ('TOPPADDING',    (0,0), (-1,-1), 10),
                ('BOTTOMPADDING', (0,0), (-1,-1), 10),
            ]))
            return inner

        kpi_row = Table([[
            kpi_cell(total_records,  "Total Records",      '#D6EAF8'),
            kpi_cell(total_quantity, "Total Qty",          '#D5F5E3'),
            kpi_cell(num_types,      "Artifact Types",     '#FDEBD0'),
            kpi_cell(num_materials,  "Materials",          '#F9EBEA'),
            kpi_cell(num_sites,      "Excavation Sites",   '#EAF0FB'),
        ]], colWidths=[W/5]*5)
        kpi_row.setStyle(TableStyle([
            ('LEFTPADDING',  (0,0), (-1,-1), 3),
            ('RIGHTPADDING', (0,0), (-1,-1), 3),
        ]))
        elements.append(kpi_row)
        elements.append(Spacer(1, 8))

        # Key findings paragraph
        findings = (
            f"The collection comprises <b>{total_records} registered artifacts</b> with a total inventory "
            f"quantity of <b>{total_quantity} units</b> across <b>{num_sites} excavation sites</b>. "
            f"The predominant artifact type is <b>{dominant_type}</b>, the most common material is "
            f"<b>{dominant_mat}</b>, and the most productive site is <b>{dominant_site}</b>. "
            f"Average artifact density per site: <b>{avg_per_site} records/site</b>. "
            f"Data spans <b>{len(monthly_reg)} registration months</b> with records dating across "
            f"<b>{len(year_counts)} excavation years</b>."
        )
        elements.append(Paragraph(findings, body))
        elements.append(Spacer(1, 10))
        elements.append(Spacer(1, 8))

        if include_monthly:
            add_section("MONTHLY REGISTRATION & DISCOVERY TREND")
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "The following chart illustrates the temporal distribution of artifact registrations "
                "(blue bars) against the recorded discovery dates (red line) on a monthly basis. "
                "Peaks indicate intensive fieldwork periods or bulk registration activities.",
                body))
            elements.append(Spacer(1, 6))

            if path_a:
                img_a = RLImage(path_a, width=W, height=W * 0.38)
                img_a.hAlign = 'CENTER'
                elements.append(img_a)
                elements.append(Spacer(1, 8))

            if monthly_reg:
                m_tbl_rows = []
                all_months = sorted(set(list(monthly_reg.keys()) + list(monthly_found.keys())))
                running = 0
                for m in all_months:
                    r = monthly_reg.get(m, 0)
                    f = monthly_found.get(m, 0)
                    running += r
                    pct = f"{(r / total_records * 100):.1f}%" if total_records else "0%"
                    m_tbl_rows.append([m, str(r), str(f), pct, str(running)])

                elements.append(stat_table(
                    ["Month", "Registered", "Found Date", "% of Total", "Cumulative"],
                    m_tbl_rows,
                    [W*0.22, W*0.18, W*0.18, W*0.18, W*0.24]
                ))
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Note: 'Registered' = date entered into system; 'Found Date' = recorded excavation date. "
                "Discrepancy between the two indicates post-excavation processing delays.",
                small_note))
            elements.append(Spacer(1, 8))

        if include_type:
            add_section("ARTIFACT TYPE ANALYSIS & PIE CHART VISUALISATION")
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Artifact typology follows international classification standards. "
                "The pie chart below presents the proportional distribution of all recorded artifact types, "
                "enabling rapid identification of dominant categories within the assemblage.",
                body))
            elements.append(Spacer(1, 6))

            if path_b:
                img_b = RLImage(path_b, width=W * 0.72, height=W * 0.52)
                img_b.hAlign = 'CENTER'
                elements.append(img_b)
                elements.append(Spacer(1, 8))

            type_rows = []
            max_tc = max(type_counts.values()) if type_counts else 1
            for rank, (typ, cnt) in enumerate(type_counts.most_common(), 1):
                qty_t = type_qty.get(typ, cnt)
                pct   = f"{cnt / total_records * 100:.2f}%"
                avg_q = f"{qty_t / cnt:.1f}" if cnt else "1.0"
                type_rows.append([str(rank), typ, str(cnt), str(qty_t), pct, avg_q])

            elements.append(stat_table(
                ["Rank", "Artifact Type", "Records", "Total Qty", "% of Total", "Avg Qty/Record"],
                type_rows,
                [W*0.07, W*0.33, W*0.13, W*0.13, W*0.17, W*0.17]
            ))
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                f"Shannon Diversity Index (type): "
                f"{round(-sum((c/total_records)*math.log(c/total_records) for c in type_counts.values() if c > 0), 3)}  |  "
                f"Simpson's Index: "
                f"{round(1 - sum((c*(c-1)) for c in type_counts.values()) / (total_records*(total_records-1)), 3) if total_records > 1 else 'N/A'}",
                small_note))
            elements.append(Spacer(1, 8))

        if include_material:
            add_section("MATERIAL COMPOSITION ANALYSIS")
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Material classification provides insights into the technological and cultural characteristics "
                "of the assemblage. Analysis is performed per ICOM object documentation guidelines.",
                body))
            elements.append(Spacer(1, 6))

            if path_c:
                img_c = RLImage(path_c, width=W * 0.82, height=min(W * 0.5, W * 0.06 * len(material_counts) + 0.1))
                img_c.hAlign = 'CENTER'
                elements.append(img_c)
                elements.append(Spacer(1, 8))

            mat_rows = []
            max_mc = max(material_counts.values()) if material_counts else 1
            for rank, (mat, cnt) in enumerate(material_counts.most_common(), 1):
                qty_m = material_qty.get(mat, cnt)
                pct   = f"{cnt / total_records * 100:.2f}%"
                cum_pct = f"{sum(v for k, v in material_counts.most_common()[:rank]) / total_records * 100:.1f}%"
                mat_rows.append([str(rank), mat, str(cnt), str(qty_m), pct, cum_pct])

            elements.append(stat_table(
                ["Rank", "Material Type", "Records", "Total Qty", "% of Total", "Cumulative %"],
                mat_rows,
                [W*0.07, W*0.30, W*0.13, W*0.13, W*0.17, W*0.20]
            ))
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Cumulative % indicates the proportion of the collection accounted for by materials ranked 1 through n. "
                "A steep early rise suggests high material homogeneity.",
                small_note))
            elements.append(Spacer(1, 8))

        if include_site:
            add_section("EXCAVATION SITE SPATIAL ANALYSIS")
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Site-level analysis quantifies the artifact yield per excavation context, "
                "supporting spatial interpretation of deposition patterns across the project area. "
                "Dual bars compare record count against total artifact quantity to reveal density variations.",
                body))
            elements.append(Spacer(1, 6))

            if path_d:
                img_d = RLImage(path_d, width=W * 0.82, height=min(W * 0.5, W * 0.065 * len(site_counts) + 0.1))
                img_d.hAlign = 'CENTER'
                elements.append(img_d)
                elements.append(Spacer(1, 8))

            site_rows = []
            for rank, (site, cnt) in enumerate(site_counts.most_common(), 1):
                qty_s    = site_qty.get(site, cnt)
                pct      = f"{cnt / total_records * 100:.2f}%"
                density  = f"{qty_s / cnt:.1f}" if cnt else "1.0"
                site_rows.append([str(rank), site[:35], str(cnt), str(qty_s), pct, density])

            elements.append(stat_table(
                ["Rank", "Excavation Site", "Records", "Total Qty", "% of Total", "Qty Density"],
                site_rows,
                [W*0.07, W*0.35, W*0.12, W*0.12, W*0.17, W*0.17]
            ))
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Qty Density = Total Quantity ÷ Record Count. Values >1 indicate multi-item finds "
                "or bulk registration entries. Values ≈1 indicate single-item recording practice.",
                small_note))
            elements.append(Spacer(1, 8))

        if include_crosstab:
            add_section("CROSS-TABULATION: SITE × MATERIAL TOP 5")
            elements.append(Spacer(1, 6))

            top5_sites = [s for s, _ in site_counts.most_common(5)]
            top5_mats  = [m for m, _ in material_counts.most_common(5)]

            # Build cross-tab
            conn2 = get_connection()
            cur2  = conn2.cursor()
            xtab  = defaultdict(lambda: defaultdict(int))
            cur2.execute("""SELECT excavation_site, material, COUNT(*) FROM artifacts
                            WHERE 1=1 GROUP BY excavation_site, material""")
            for xs, xm, xc in cur2.fetchall():
                xtab[xs][xm] = xc
            conn2.close()

            xt_headers = ["Site \\ Material"] + top5_mats + ["Other"]
            xt_rows    = []
            for s in top5_sites:
                row_d = [s[:25]]
                row_total = sum(xtab[s].values())
                accounted = 0
                for m in top5_mats:
                    v = xtab[s].get(m, 0)
                    row_d.append(str(v) if v else "-")
                    accounted += v
                row_d.append(str(row_total - accounted) if row_total - accounted > 0 else "-")
                xt_rows.append(row_d)

            cw_xt = [W*0.26] + [W*0.12]*5 + [W*0.10]
            elements.append(stat_table(xt_headers, xt_rows, cw_xt, alt_color='#EBF5FB'))
            elements.append(Spacer(1, 6))
            elements.append(Paragraph(
                "Cross-tabulation shows record count per site–material combination (top 5 of each). "
                "'Other' aggregates materials outside the top 5.",
                small_note))
            elements.append(Spacer(1, 8))

        # ── FOOTER NOTE ───────────────────────────────────────────────────────
        footer_txt = (
            f"<b>Report ID:</b> ARCH-STAT-{datetime.now().strftime('%Y%m%d%H%M')}  |  "
            f"<b>System:</b> Archaeological Artifacts Management System  |  "
            f"<b>Prepared by:</b> {current_user['username']}  |  "
            f"<b>Date:</b> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
            f"<b>Records analysed:</b> {total_records}  |  "
            "This document is generated for official departmental use."
        )
        footer_tbl = Table([[Paragraph(footer_txt, small_note)]], colWidths=[W])
        footer_tbl.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor('#EBF5FB')),
            ('BOX',           (0,0), (-1,-1), 0.5, colors.HexColor(BLUE_MID)),
            ('TOPPADDING',    (0,0), (-1,-1), 5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ('LEFTPADDING',   (0,0), (-1,-1), 8),
        ]))
        elements.append(footer_tbl)

        # ── BUILD PDF ─────────────────────────────────────────────────────────
        doc.build(elements)

        # Clean temp chart files
        for tf in temp_files:
            try:
                if os.path.exists(tf):
                    os.remove(tf)
            except:
                pass

        log_action("GENERATE_ANALYTICS", f"Statistical Report: {total_records} records")

        if messagebox.askyesno("✅ Report Generated!",
                               f"Statistical Analysis Report saved!\n\n{filename}\n\nOpen now?"):
            os.startfile(filename)
        return filename

    except Exception as e:
        for tf in temp_files:
            try:
                if os.path.exists(tf):
                    os.remove(tf)
            except:
                pass
        messagebox.showerror("System Error", f"Report generation failed:\n{str(e)}")
        import traceback
        print(traceback.format_exc())


def generate_final_report(year_val="All", project="All", excavation_site="All",
                          filter_material="All", filter_type="All", filter_month="All",
                          include_monthly=True, include_type=True,
                          include_material=True, include_site=True,
                          include_crosstab=True, max_pages=3, sections_order=None):
    """Combined Final Report with analytics, metrics, photos and summary."""
    try:
        import matplotlib
        matplotlib.use('Agg')
        import matplotlib.pyplot as plt
        from collections import Counter, defaultdict
    except ImportError:
        messagebox.showerror("Library Missing", "Please install matplotlib:\npip install matplotlib")
        return None

    TMP = os.path.join(os.path.expanduser("~"), "Documents", "Archaeology_System_Reports")
    os.makedirs(TMP, exist_ok=True)
    temp_files = []

    conn = get_connection()
    cursor = conn.cursor()
    query = """
        SELECT reg_number, year_code, year, reg_date, project, excavation_site,
               site_code, name_en, coin_type, material, quantity, weight,
               grid_ref, layer, found_date, researcher, removed_from_collection,
               photo_path, date_added
        FROM artifacts WHERE 1=1
    """
    params = []
    if year_val != "All":
        query += " AND year = ?"
        params.append(year_val)
    if project != "All":
        query += " AND project = ?"
        params.append(project)
    if excavation_site != "All":
        query += " AND excavation_site = ?"
        params.append(excavation_site)
    if filter_material != "All":
        query += " AND material = ?"
        params.append(filter_material)
    if filter_type != "All":
        query += " AND coin_type = ?"
        params.append(filter_type)
    if filter_month != "All":
        query += " AND (substr(date_added,6,2)=? OR substr(found_date,6,2)=?)"
        params += [filter_month, filter_month]

    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No records found for selected filters.")
        return None

    total_records = len(rows)
    total_quantity = 0
    removed_count = 0
    year_counts = Counter()
    type_counts = Counter()
    material_counts = Counter()
    site_counts = Counter()
    monthly_counts = Counter()
    photo_items = []

    for row in rows:
        (reg_number, year_code, year, reg_date, project_name, site_name, site_code,
         name_en, coin_type, material, quantity, weight, grid_ref, layer,
         found_date, researcher, removed_flag, photo_path, date_added) = row

        qty = 0
        try:
            qty = int(str(quantity).strip()) if quantity else 0
        except (ValueError, TypeError):
            qty = 0
        total_quantity += qty

        ykey = year_code if year_code and str(year_code).strip() else (year if year and str(year).strip() else "Unknown")
        year_counts[ykey] += 1
        type_counts[coin_type or "Unclassified"] += 1
        material_counts[material or "Unknown"] += 1
        site_counts[site_name or "Unknown"] += 1

        if removed_flag in (1, '1', True, 't', 'T'):
            removed_count += 1

        if date_added and len(str(date_added)) >= 7:
            monthly_counts[str(date_added)[:7]] += 1

        if photo_path and isinstance(photo_path, str) and os.path.exists(photo_path):
            photo_items.append((reg_number, name_en, photo_path))

    top_years = sorted(year_counts.items(), key=lambda x: x[0])
    top_materials = material_counts.most_common(6)
    top_sites = site_counts.most_common(6)

    def save_chart(fig, name):
        path = os.path.join(TMP, name)
        fig.savefig(path, dpi=150, bbox_inches='tight')
        plt.close(fig)
        temp_files.append(path)
        return path

    chart_paths = {}
    if include_monthly and top_years:
        fig_y, ax_y = plt.subplots(figsize=(9, 3.5), dpi=150)
        years = [str(y[0]) for y in top_years]
        counts = [y[1] for y in top_years]
        ax_y.bar(years, counts, color='#1A5276', alpha=0.85)
        ax_y.set_title('Yearly Registration Count', fontsize=11, weight='bold')
        ax_y.set_ylabel('Records')
        ax_y.set_xlabel('Year')
        ax_y.set_xticklabels(years, rotation=30, ha='right')
        fig_y.tight_layout()
        chart_paths['yearly'] = save_chart(fig_y, '_final_yearly.png')

    if include_type and top_materials:
        fig_m, ax_m = plt.subplots(figsize=(6, 4), dpi=150)
        labels = [m[0] for m in top_materials]
        sizes = [m[1] for m in top_materials]
        ax_m.pie(sizes, labels=labels, autopct='%1.0f%%', startangle=140, textprops={'fontsize': 8})
        ax_m.set_title('Type / Material Composition', fontsize=11, weight='bold')
        fig_m.tight_layout()
        chart_paths['material'] = save_chart(fig_m, '_final_material.png')

    if include_material and top_materials:
        fig_mat, ax_mat = plt.subplots(figsize=(7, 4), dpi=150)
        labels_mat = [m[0] for m in top_materials]
        sizes_mat = [m[1] for m in top_materials]
        ax_mat.pie(sizes_mat, labels=labels_mat, autopct='%1.0f%%', startangle=140, textprops={'fontsize': 8})
        ax_mat.set_title('Material Composition', fontsize=11, weight='bold')
        fig_mat.tight_layout()
        chart_paths['material_comp'] = save_chart(fig_mat, '_final_material_comp.png')

    if include_site and top_sites:
        fig_s, ax_s = plt.subplots(figsize=(9, 3.5), dpi=150)
        labels = [s[0][:18] for s in top_sites]
        vals = [s[1] for s in top_sites]
        ax_s.barh(labels[::-1], vals[::-1], color='#2471A3', alpha=0.8)
        ax_s.set_title('Top Excavation Sites', fontsize=11, weight='bold')
        ax_s.set_xlabel('Records')
        fig_s.tight_layout()
        chart_paths['sites'] = save_chart(fig_s, '_final_sites.png')

    filename = os.path.join(TMP, f"Final_Report_{date.today()}_{datetime.now().strftime('%H%M%S')}.pdf")
    from reportlab.platypus import PageBreak
    from reportlab.lib.units import cm

    doc = SimpleDocTemplate(filename, pagesize=A4,
                            leftMargin=1.8*cm, rightMargin=1.8*cm,
                            topMargin=1.6*cm, bottomMargin=1.6*cm)

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('Title', fontName='Helvetica-Bold', fontSize=18, alignment=1, spaceAfter=10)
    heading_style = ParagraphStyle('Heading', fontName='Helvetica-Bold', fontSize=12, spaceAfter=6, textColor=colors.HexColor('#1A5276'))
    body_style = ParagraphStyle('Body', fontName='Helvetica', fontSize=9.5, leading=12)
    note_style = ParagraphStyle('Note', fontName='Helvetica-Oblique', fontSize=8, textColor=colors.HexColor('#7F8C8D'))

    def add_page_number(canvas, doc):
        canvas.saveState()
        canvas.setFont('Helvetica', 8)
        canvas.drawRightString(A4[0] - 2*cm, 1*cm, f"Page {canvas.getPageNumber()}")
        canvas.restoreState()

    elements = []
    elements.append(Paragraph('FINAL ARCHAEOLOGICAL REPORT', title_style))
    subtitle = (
        f"Combined artifact registry, analytics summary and selected media for the chosen filters."
    )
    elements.append(Paragraph(subtitle, body_style))
    elements.append(Spacer(1, 10))

    meta_text = (
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Prepared by: {current_user['username']}"
        f" | Year filter: {year_val} | Project: {project} | Excavation Site: {excavation_site}"
        f" | Material: {filter_material} | Type: {filter_type} | Month: {filter_month}"
    )
    elements.append(Paragraph(meta_text, note_style))
    elements.append(Spacer(1, 12))

    # Build section fragments (do not append directly)
    sections_map = {}

    # Metrics fragment
    metrics = [
        ['Total Records', str(total_records)],
        ['Removed from Collection', str(removed_count)],
        ['Active Records', str(total_records - removed_count)],
        ['Total Quantity (approx.)', str(total_quantity)],
        ['Distinct Years', str(len(year_counts))],
        ['Distinct Materials', str(len(material_counts))],
        ['Distinct Sites', str(len(site_counts))],
    ]
    tbl = Table(metrics, colWidths=[6*cm, 8*cm])
    tbl.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#D6EAF8')),
        ('TEXTCOLOR', (0,0), (-1,-1), colors.HexColor('#1C2833')),
        ('GRID', (0,0), (-1,-1), 0.4, colors.HexColor('#BDC3C7')),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
    ]))
    sections_map['Metrics'] = [Paragraph('Key Metrics', heading_style), tbl, Spacer(1, 14)]

    # Charts fragments
    if 'yearly' in chart_paths:
        sections_map['Yearly'] = [Paragraph('Yearly Registration Count', heading_style), RLImage(chart_paths['yearly'], width=16*cm, height=5*cm), Spacer(1,8)]
    if 'material' in chart_paths:
        sections_map['Type'] = [Paragraph('Artifact Type Distribution', heading_style), RLImage(chart_paths['material'], width=8*cm, height=5*cm), Spacer(1,8)]
    if 'material_comp' in chart_paths:
        sections_map['Material'] = [Paragraph('Material Composition', heading_style), RLImage(chart_paths['material_comp'], width=8*cm, height=5*cm), Spacer(1,8)]
    if 'sites' in chart_paths:
        sections_map['Sites'] = [Paragraph('Top Excavation Sites', heading_style), RLImage(chart_paths['sites'], width=16*cm, height=5*cm), Spacer(1,12)]

    # Removed artifacts fragment
    if removed_count > 0:
        removed_rows = [['Reg Number', 'Artifact', 'Site', 'Year']]
        removed_list = [row for row in rows if row[15] in (1, '1', True, 't', 'T')][:10]
        for r in removed_list:
            removed_rows.append([r[0], r[7], r[5], r[1] or r[2] or 'Unknown'])
        removed_tbl = Table(removed_rows, colWidths=[3.5*cm, 6*cm, 4*cm, 2.5*cm], repeatRows=1)
        removed_tbl.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#922B21')),
            ('TEXTCOLOR', (0,0), (-1,0), colors.white),
            ('GRID', (0,0), (-1,-1), 0.4, colors.HexColor('#BDC3C7')),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING', (0,0), (-1,-1), 4),
        ]))
        sections_map['Removed'] = [Paragraph('Removed Artifacts Snapshot', heading_style), removed_tbl, Spacer(1,12)]

    # Photos fragment
    if photo_items:
        photo_rows = []
        photo_display_limit = min(len(photo_items), max_pages * 2)
        for reg, name, path in photo_items[:photo_display_limit]:
            try:
                img = RLImage(path, width=7.5*cm, height=5.2*cm)
                caption = Paragraph(f"{reg}: {name}", body_style)
                photo_rows.append([img, caption])
            except Exception:
                continue
        photo_frags = []
        if photo_rows:
            for row in photo_rows:
                photo_frags.append(Table([row], colWidths=[8*cm, 8*cm], style=[('VALIGN',(0,0),(-1,-1),'TOP')]))
                photo_frags.append(Spacer(1,8))
        if photo_frags:
            sections_map['Photos'] = [Paragraph('Selected Artifact Photos', heading_style)] + photo_frags + [Spacer(1,12)]

    # Summary fragment
    summary_rows = [['Reg No', 'Year', 'Project', 'Site', 'Type', 'Material', 'Qty', 'Removed']]
    summary_row_limit = min(len(rows), max_pages * 10)
    for row in rows[:summary_row_limit]:
        summary_rows.append([
            row[0] or '-', row[1] or row[2] or '-', row[4] or '-', row[5] or '-',
            row[8] or '-', row[9] or '-', str(row[10] or '-'),
            'Yes' if row[15] in (1, '1', True, 't', 'T') else 'No'
        ])
    tbl2 = Table(summary_rows, colWidths=[2.2*cm,1.4*cm,2.8*cm,2.8*cm,2.1*cm,2.1*cm,1.2*cm,1.1*cm], repeatRows=1)
    tbl2.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1A5276')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('GRID', (0,0), (-1,-1), 0.3, colors.HexColor('#BDC3C7')),
        ('LEFTPADDING', (0,0), (-1,-1), 4),
        ('RIGHTPADDING', (0,0), (-1,-1), 4),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
    ]))
    sections_map['Summary'] = [Paragraph(f'Artifact Registry Summary (Top {summary_row_limit})', heading_style), tbl2, Spacer(1,12), Paragraph(f'Note: this summary shows the first {summary_row_limit} filtered records to keep the final report within the selected page limit. Full dataset can be exported separately.', note_style)]

    # Determine order
    if sections_order is None:
        sections_order = [
            "Metrics", "Yearly", "Type", "Material",
            "Sites", "Removed", "Photos", "Summary"
        ]
    # Build final elements in chosen order
    for sec in sections_order:
        frag = sections_map.get(sec)
        if frag:
            for f in frag:
                elements.append(f)

    doc.build(elements, onFirstPage=add_page_number, onLaterPages=add_page_number)

    for tf in temp_files:
        try:
            if os.path.exists(tf):
                os.remove(tf)
        except:
            pass

    log_action('GENERATE_FINAL_REPORT', f'Final Report: {total_records} records | removed={removed_count} | max_pages={max_pages}')
    if messagebox.askyesno('✅ Final Report Generated!', f'Final Report saved!\n\n{filename}\n\nOpen now?'):
        os.startfile(filename)
    return filename


def generate_drawing_report(year_val="All", project="All", excavation_site="All", max_pages=3):
    """Generate a dedicated sketch/drawing report using artifact plans and sketch media."""
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib import colors
        from reportlab.lib.units import cm
    except ImportError:
        messagebox.showerror("Library Missing", "Please install reportlab:\n\npip install reportlab")
        return None

    TMP = os.path.join(os.path.expanduser("~"), "Documents", "Archaeology_System_Reports")
    os.makedirs(TMP, exist_ok=True)
    conn = get_connection()
    cursor = conn.cursor()

    query = """
        SELECT a.reg_number, a.name_en, a.project, a.excavation_site,
               a.year, a.plans, a.photo_path,
               GROUP_CONCAT(m.file_path) AS sketch_paths
        FROM artifacts a
        LEFT JOIN artifact_media m
          ON m.artifact_id = a.id AND m.media_type = 'sketch'
        WHERE 1=1
    """
    params = []
    if year_val != "All":
        query += " AND a.year = ?"
        params.append(year_val)
    if project != "All":
        query += " AND a.project = ?"
        params.append(project)
    if excavation_site != "All":
        query += " AND a.excavation_site = ?"
        params.append(excavation_site)
    query += " GROUP BY a.id ORDER BY a.year, a.project, a.reg_number"

    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No drawing/sketch records found for selected filters.")
        return None

    record_limit = max(1, max_pages * 2)
    selected_rows = rows[:record_limit]

    filename = os.path.join(TMP, f"Drawing_Report_{date.today()}_{datetime.now().strftime('%H%M%S')}.pdf")
    doc = SimpleDocTemplate(filename, pagesize=A4,
                            leftMargin=1.8*cm, rightMargin=1.8*cm,
                            topMargin=1.6*cm, bottomMargin=1.6*cm)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('Title', fontName='Helvetica-Bold', fontSize=16, alignment=1, spaceAfter=12)
    heading_style = ParagraphStyle('Heading', fontName='Helvetica-Bold', fontSize=11, spaceAfter=6, textColor=colors.HexColor('#1A5276'))
    body_style = ParagraphStyle('Body', fontName='Helvetica', fontSize=9, leading=12)
    caption_style = ParagraphStyle('Caption', fontName='Helvetica-Oblique', fontSize=8, textColor=colors.HexColor('#566573'))

    elements = []
    elements.append(Paragraph('SKETCH / DRAWING REPORT', title_style))
    elements.append(Paragraph(
        f"Selected filters: Year={year_val}, Project={project}, Excavation Site={excavation_site}.", body_style))
    elements.append(Spacer(1, 10))

    for reg_number, name_en, project_name, site_name, year_value, plans, photo_path, sketch_paths in selected_rows:
        elements.append(Paragraph(f"Artifact: {reg_number} — {name_en}", heading_style))
        details = [
            ["Project", project_name or "-"],
            ["Site", site_name or "-"],
            ["Year", year_value or "-"],
        ]
        details_tbl = Table(details, colWidths=[3*cm, 11*cm])
        details_tbl.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F7F9F9')),
            ('BOX', (0,0), (-1,-1), 0.25, colors.HexColor('#BDC3C7')),
            ('INNERGRID', (0,0), (-1,-1), 0.25, colors.HexColor('#D5D8DC')),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING', (0,0), (-1,-1), 4),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ]))
        elements.append(details_tbl)
        elements.append(Spacer(1, 6))

        paths = []
        if plans and os.path.exists(str(plans)):
            paths.append(("Plan/Sketch File", str(plans)))
        if sketch_paths:
            for sketch in str(sketch_paths).split(','):
                sketch = sketch.strip()
                if sketch and os.path.exists(sketch):
                    paths.append(("Sketch Media", sketch))

        if not paths:
            elements.append(Paragraph('No sketch/drawing files available for this artifact.', caption_style))
            elements.append(Spacer(1, 10))
            continue

        for label, path in paths[:max_pages]:
            elements.append(Paragraph(label, body_style))
            try:
                img = RLImage(path, width=16*cm, height=10*cm)
                elements.append(img)
            except Exception:
                elements.append(Paragraph(f'Unable to load file: {os.path.basename(path)}', caption_style))
            elements.append(Spacer(1, 8))

        elements.append(Spacer(1, 14))

    doc.build(elements)
    log_action('GENERATE_DRAWING_REPORT', f'Drawing Report: {len(selected_rows)} artifacts | max_pages={max_pages}')

    if messagebox.askyesno('✅ Drawing Report Generated!', f'Drawing Report saved!\n\n{filename}\n\nOpen now?'):
        os.startfile(filename)
    return filename

def generate_site_full_report_pdf(site, year, inc_summary, inc_material, inc_type,
                                   inc_list, inc_photos, sections_order, max_photos=30,
                                   include_gps=True, include_layers=True,
                                   include_team=True, include_condition=True):
    from reportlab.lib.units import cm
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from collections import Counter

    conn = get_connection()
    cursor = conn.cursor()
    where = "1=1"; params = []
    if site != "All":
        where += " AND excavation_site=?"; params.append(site)
    if year != "All":
        where += " AND year_code LIKE ?"; params.append(year + "/%")

    cursor.execute(f"""SELECT reg_number, name_en, project, excavation_site, material,
                       coin_type, quantity, weight, found_date,
                       gps_lat, gps_lon, layer, researcher, condition, grid_ref,
                       length_x, width_y, height_z
                       FROM artifacts WHERE {where}
                       ORDER BY reg_number""", params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No artifacts found for the selected Site/Year.")
        return None

    total_records = len(rows)
    projects = sorted(set(r[2] for r in rows if r[2]))
    site_name = site if site != "All" else (rows[0][3] or "All Sites")
    material_counts = Counter(r[4] or "Unknown" for r in rows)
    type_counts = Counter(r[5] or "Unclassified" for r in rows)
    dates = [r[8] for r in rows if r[8]]
    date_range = f"{min(dates)} — {max(dates)}" if dates else "N/A"

    gps_pts = [(r[0], r[1]) for r in rows if False]
    try:
        gps_cols = [r[9] for r in rows if len(r) > 9]
        gps_pts = [(r[9], r[10]) for r in rows if len(r) > 10 and r[9] is not None and r[10] is not None]
    except Exception:
        gps_pts = []
    if gps_pts:
        try:
            lats = [float(p[0]) for p in gps_pts]
            lons = [float(p[1]) for p in gps_pts]
            gps_range = f"Lat {min(lats):.5f} to {max(lats):.5f}  |  Lon {min(lons):.5f} to {max(lons):.5f}  ({len(gps_pts)} points)"
        except (ValueError, TypeError):
            gps_range = f"{len(gps_pts)} GPS points recorded"
    else:
        gps_range = "No GPS data recorded"

    layer_counts = Counter(r[11] if len(r) > 11 and r[11] is not None else "Unrecorded" for r in rows)
    layer_summary = ", ".join(f"{k} ({v})" for k, v in layer_counts.most_common(8))

    researchers = sorted({r[12] for r in rows if len(r) > 12 and r[12]})
    team_text = ", ".join(researchers) if researchers else "Not recorded"

    condition_counts = Counter(r[13] if len(r) > 13 and r[13] is not None else "Unrecorded" for r in rows)
    condition_summary = ", ".join(f"{k} ({v})" for k, v in condition_counts.most_common(8))

    TMP = os.path.join(os.path.expanduser("~"), "Documents", "Archaeology_System_Reports")
    os.makedirs(TMP, exist_ok=True)
    temp_files = []

    try:
        font_path = 'C:\\Windows\\Fonts\\iskpota.ttf'
        if os.path.exists(font_path):
            if 'SFR_Sinhala' not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont('SFR_Sinhala', font_path))
            sin_font = 'SFR_Sinhala'
        else:
            sin_font = 'Helvetica-Bold'
    except Exception:
        sin_font = 'Helvetica-Bold'

    mat_chart = typ_chart = None
    if inc_material and material_counts:
        fig, ax = plt.subplots(figsize=(6,4), dpi=150)
        items = material_counts.most_common(10)
        labels = [i[0] for i in items]; vals = [i[1] for i in items]
        ax.pie(vals, labels=labels, autopct='%1.0f%%', startangle=140, textprops={'fontsize':8})
        ax.set_title("Material Composition", fontsize=11, weight='bold')
        fig.tight_layout()
        mat_chart = os.path.join(TMP, "_sfr_material.png")
        fig.savefig(mat_chart, dpi=150, bbox_inches='tight'); plt.close(fig)
        temp_files.append(mat_chart)

    if inc_type and type_counts:
        fig, ax = plt.subplots(figsize=(8,3.5), dpi=150)
        items = type_counts.most_common(10)
        labels = [i[0][:18] for i in items]; vals = [i[1] for i in items]
        ax.bar(labels, vals, color="#1A5276", alpha=0.85)
        ax.set_title("Artifact Type Distribution", fontsize=11, weight='bold')
        ax.set_xticklabels(labels, rotation=30, ha='right', fontsize=8)
        fig.tight_layout()
        typ_chart = os.path.join(TMP, "_sfr_type.png")
        fig.savefig(typ_chart, dpi=150, bbox_inches='tight'); plt.close(fig)
        temp_files.append(typ_chart)

    photo_list = []
    if inc_photos:
        conn = get_connection(); cursor = conn.cursor()
        ph_where = "1=1"; ph_params = []
        if site != "All":
            ph_where += " AND a.excavation_site=?"; ph_params.append(site)
        if year != "All":
            ph_where += " AND a.year_code LIKE ?"; ph_params.append(year + "/%")
        if max_photos is None:
            cursor.execute(f"""SELECT a.reg_number, a.name_en, a.year_code, a.grid_ref, a.layer,
                              a.length_x, a.width_y, a.height_z, a.description, m.file_path
                              FROM artifacts a JOIN artifact_media m ON m.artifact_id=a.id
                              WHERE {ph_where} AND m.media_type='photo'
                              ORDER BY a.reg_number""", ph_params)
        else:
            cursor.execute(f"""SELECT a.reg_number, a.name_en, a.year_code, a.grid_ref, a.layer,
                              a.length_x, a.width_y, a.height_z, a.description, m.file_path
                              FROM artifacts a JOIN artifact_media m ON m.artifact_id=a.id
                              WHERE {ph_where} AND m.media_type='photo'
                              ORDER BY a.reg_number LIMIT ?""", ph_params + [max_photos])
        photo_list = [(r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9]) for r in cursor.fetchall() if r[9] and os.path.exists(r[9])]
        conn.close()

    filename = os.path.join(TMP, f"Site_Full_Report_{date.today()}_{datetime.now().strftime('%H%M%S')}.pdf")
    doc = SimpleDocTemplate(filename, pagesize=A4,
                            leftMargin=1.8*cm, rightMargin=1.8*cm,
                            topMargin=1.6*cm, bottomMargin=2*cm)
    W = doc.width
    title_ccf   = ParagraphStyle('CCF', fontName=sin_font, fontSize=13, alignment=1,
                                  textColor=colors.HexColor('#1A5276'), spaceAfter=2)
    title_proj  = ParagraphStyle('PRJ', fontName='Helvetica-Bold', fontSize=11, alignment=1,
                                  textColor=colors.HexColor('#2471A3'), spaceAfter=2)
    title_rep   = ParagraphStyle('REP', fontName='Helvetica', fontSize=10, alignment=1,
                                  textColor=colors.HexColor('#566573'), spaceAfter=10)
    heading     = ParagraphStyle('HD', fontName='Helvetica-Bold', fontSize=12, spaceBefore=10,
                                  spaceAfter=6, textColor=colors.HexColor('#1A5276'))
    caption     = ParagraphStyle('CAP', fontName='Helvetica', fontSize=8, leading=11)

    elements = []
    elements.append(Paragraph("Central Cultural Fund — Anuradhapura Project", title_proj))
    elements.append(Paragraph(f"{', '.join(projects) if projects else 'All Projects'}  —  {site_name}", title_proj))
    elements.append(Paragraph("Site Full Report", title_rep))
    elements.append(Paragraph(
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}  |  "
        f"Year filter: {year}", ParagraphStyle('meta', fontName='Helvetica-Oblique', fontSize=8,
        alignment=1, textColor=colors.HexColor('#7F8C8D'))))
    elements.append(Spacer(1, 10))

    sections_map = {}

    if inc_summary:
        summ = [
            ["Total Artifacts", str(total_records)],
            ["Distinct Materials", str(len(material_counts))],
            ["Distinct Types", str(len(type_counts))],
            ["Date Range (Found)", date_range],
            ["Projects", ", ".join(projects) if projects else "—"],
            ["GPS Coordinates (Site)", gps_range],
            ["Stratigraphy / Layers", layer_summary or "—"],
            ["Team / Excavators", team_text],
            ["Conservation Status", condition_summary or "—"],
        ]
        t = Table(summ, colWidths=[6*cm, 10*cm])
        t.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(0,-1), colors.HexColor('#D6EAF8')),
            ('GRID',(0,0),(-1,-1), 0.4, colors.HexColor('#BDC3C7')),
            ('TOPPADDING',(0,0),(-1,-1),5), ('BOTTOMPADDING',(0,0),(-1,-1),5),
        ]))
        sections_map["Summary"] = [Paragraph("Site Summary", heading), t, Spacer(1,10)]

    if inc_material and mat_chart:
        sections_map["Material"] = [Paragraph("Material Breakdown", heading),
                                     RLImage(mat_chart, width=10*cm, height=6.5*cm), Spacer(1,10)]

    if inc_type and typ_chart:
        sections_map["Type"] = [Paragraph("Type Breakdown", heading),
                                 RLImage(typ_chart, width=W, height=6*cm), Spacer(1,10)]

    if inc_list:
        list_rows = [["Reg No","Artifact","Material","Type","Qty","Weight","Grid","Layer","X","Y","Z"]]
        for r in rows[:300]:
            def get_col(idx, default="-"):
                if len(r) > idx and r[idx] is not None:
                    return str(r[idx])
                return default
            list_rows.append([get_col(0), get_col(1), get_col(4), get_col(5),
                              get_col(6), get_col(7),
                              get_col(14), get_col(11),
                              get_col(15), get_col(16), get_col(17)])
        t2 = Table(list_rows, colWidths=[1.8*cm,3.2*cm,2.2*cm,2.3*cm,1.2*cm,1.6*cm,1.6*cm,1.8*cm,1.3*cm,1.3*cm,1.3*cm], repeatRows=1)
        t2.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0), colors.HexColor('#1A5276')),
            ('TEXTCOLOR',(0,0),(-1,0), colors.white),
            ('ROWBACKGROUNDS',(0,1),(-1,-1), [colors.white, colors.HexColor('#EBF5FB')]),
            ('GRID',(0,0),(-1,-1), 0.3, colors.HexColor('#BDC3C7')),
            ('FONTSIZE',(0,0),(-1,-1), 8),
            ('TOPPADDING',(0,0),(-1,-1),3), ('BOTTOMPADDING',(0,0),(-1,-1),3),
        ]))
        section_list = [Paragraph("Full Artifact List", heading), t2]
        if len(rows) > 300:
            section_list.append(Paragraph(f"Showing first 300 of {len(rows)} records.",
                ParagraphStyle('n', fontName='Helvetica-Oblique', fontSize=7, textColor=colors.grey)))
        section_list.append(Spacer(1,10))
        sections_map["Artifact List"] = section_list

    if inc_photos and photo_list:
        photo_frags = [Paragraph(f"Photo Gallery (showing {len(photo_list)} of available photos)", heading)]
        for reg, name, year_code, grid, layer, lx, wy, hz, desc, path in photo_list:
            try:
                img = RLImage(path, width=6*cm, height=4.2*cm)
                details = []
                for label, value in [("Reg No", reg), ("Artifact", name or "—"), ("Year", year_code or "—"),
                                     ("Grid", grid or "—"), ("Layer", layer or "—"),
                                     ("Length", lx if lx not in (None, "") else "-"),
                                     ("Width", wy if wy not in (None, "") else "-"),
                                     ("Height", hz if hz not in (None, "") else "-")]:
                    if value not in (None, ""):
                        details.append(f"{label}: {value}")
                if desc:
                    details.append(f"Description: {desc}")
                cap_text = "<br/>".join(details) if details else f"{reg}"
                cap = Paragraph(cap_text, caption)
                row_tbl = Table([[cap, img]], colWidths=[8.2*cm, 6.8*cm])
                row_tbl.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP')]))
                photo_frags.append(row_tbl)
                photo_frags.append(Spacer(1,6))
            except Exception:
                continue
        sections_map["Photos"] = photo_frags

    for sec in sections_order:
        if sec in sections_map:
            elements.extend(sections_map[sec])

    def _footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont('Helvetica', 8)
        canvas.drawRightString(A4[0]-1.8*cm, 1*cm, f"Page {doc_.page}")
        try:
            canvas.setFont(sin_font, 7)
        except Exception:
            canvas.setFont('Helvetica', 7)
        canvas.drawString(1.8*cm, 1*cm, "Central Cultural Fund — Anuradhapura Project")
        canvas.restoreState()

    doc.build(elements, onFirstPage=_footer, onLaterPages=_footer)

    for tf in temp_files:
        try: os.remove(tf)
        except: pass

    log_action("SITE_FULL_REPORT_PDF", f"Site={site} Year={year} Records={total_records}")
    if messagebox.askyesno("✅ Report Generated!", f"Site Full Report saved!\n\n{filename}\n\nOpen now?"):
        os.startfile(filename)
    return filename


def generate_site_full_report_word(site, year, inc_summary, inc_material, inc_type,
                                    inc_list, inc_photos, sections_order, max_photos=30,
                                    include_gps=True, include_layers=True,
                                    include_team=True, include_condition=True):
    try:
        import docx
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        messagebox.showerror("Missing Library", "Please install python-docx:\npip install python-docx")
        return
    from collections import Counter

    conn = get_connection()
    cursor = conn.cursor()
    where = "1=1"; params = []
    if site != "All":
        where += " AND excavation_site=?"; params.append(site)
    if year != "All":
        where += " AND year_code LIKE ?"; params.append(year + "/%")
    cursor.execute(f"""SELECT reg_number, name_en, project, excavation_site, material,
                       coin_type, quantity, weight, found_date,
                       gps_lat, gps_lon, layer, researcher, condition, grid_ref,
                       length_x, width_y, height_z
                       FROM artifacts WHERE {where} ORDER BY reg_number""", params)
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        messagebox.showwarning("No Data", "No artifacts found for the selected Site/Year.")
        return None

    total_records = len(rows)
    projects = sorted(set(r[2] for r in rows if r[2]))
    site_name = site if site != "All" else (rows[0][3] or "All Sites")
    material_counts = Counter(r[4] or "Unknown" for r in rows)
    type_counts = Counter(r[5] or "Unclassified" for r in rows)
    dates = [r[8] for r in rows if r[8]]
    date_range = f"{min(dates)} — {max(dates)}" if dates else "N/A"

    gps_pts = [(r[9], r[10]) for r in rows if r[9] and r[10]]
    if gps_pts:
        try:
            lats = [float(p[0]) for p in gps_pts]; lons = [float(p[1]) for p in gps_pts]
            gps_range = f"Lat {min(lats):.5f} to {max(lats):.5f}  |  Lon {min(lons):.5f} to {max(lons):.5f}  ({len(gps_pts)} points)"
        except (ValueError, TypeError):
            gps_range = f"{len(gps_pts)} GPS points recorded"
    else:
        gps_range = "No GPS data recorded"

    layer_counts = Counter(r[11] or "Unrecorded" for r in rows)
    layer_summary = ", ".join(f"{k} ({v})" for k, v in layer_counts.most_common(8))

    researchers = sorted(set(r[12] for r in rows if r[12]))
    team_text = ", ".join(researchers) if researchers else "Not recorded"

    condition_counts = Counter(r[13] or "Unrecorded" for r in rows)
    condition_summary = ", ".join(f"{k} ({v})" for k, v in condition_counts.most_common(8))

    doc = docx.Document()
    for section in doc.sections:
        section.top_margin = section.bottom_margin = Cm(2)
        section.left_margin = section.right_margin = Cm(2.2)

    def set_cell_bg(cell, hex_color):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto'); shd.set(qn('w:fill'),hex_color)
        tcPr.append(shd)

    def add_page_number_field(paragraph):
        run = paragraph.add_run()
        fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'), 'begin')
        instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = "PAGE"
        fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'end')
        run._r.append(fld1); run._r.append(instr); run._r.append(fld2)

    t2 = doc.add_paragraph(); t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = t2.add_run("Central Cultural Fund — Anuradhapura Project")
    r2.bold = True; r2.font.size = Pt(15); r2.font.color.rgb = RGBColor(0x1A,0x52,0x76)

    t3 = doc.add_paragraph(); t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r3 = t3.add_run(f"{', '.join(projects) if projects else 'All Projects'}  —  {site_name}")
    r3.bold = True; r3.font.size = Pt(11)

    t4 = doc.add_paragraph(); t4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r4 = t4.add_run("Site Full Report")
    r4.font.size = Pt(10); r4.italic = True

    meta = doc.add_paragraph(); meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
                 f"By: {current_user['username']}  |  Year: {year}").font.size = Pt(8)
    doc.add_paragraph()

    def heading(text):
        p = doc.add_paragraph(); r = p.add_run(text)
        r.bold = True; r.font.size = Pt(13); r.font.color.rgb = RGBColor(0x1A,0x52,0x76)

    def render_summary():
        heading("Site Summary")
        tbl = doc.add_table(rows=0, cols=2); tbl.style = 'Table Grid'
        rows_to_add = [("Total Artifacts", str(total_records)),
                       ("Distinct Materials", str(len(material_counts))),
                       ("Distinct Types", str(len(type_counts))),
                       ("Excavation Date Range", date_range),
                       ("Projects", ", ".join(projects) if projects else "—")]
        if include_gps:
            rows_to_add.append(("GPS Coordinates (Site)", gps_range))
        if include_layers:
            rows_to_add.append(("Stratigraphy / Layers", layer_summary or "—"))
        if include_team:
            rows_to_add.append(("Team / Excavators", team_text))
        if include_condition:
            rows_to_add.append(("Conservation Status", condition_summary or "—"))
        for k, v in rows_to_add:
            row = tbl.add_row().cells
            row[0].text = k; row[0].paragraphs[0].runs[0].bold = True
            row[1].text = v
            set_cell_bg(row[0], 'D6EAF8')
        doc.add_paragraph()

    def render_material():
        heading("Material Breakdown")
        tbl = doc.add_table(rows=1, cols=3); tbl.style = 'Table Grid'
        hdr = tbl.rows[0].cells
        for c, h in zip(hdr, ["Material","Count","% of Total"]):
            c.text = h; c.paragraphs[0].runs[0].bold = True
            set_cell_bg(c, '1A5276')
            c.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
        for i, (mat, cnt) in enumerate(material_counts.most_common()):
            row = tbl.add_row().cells
            row[0].text = mat; row[1].text = str(cnt)
            row[2].text = f"{cnt/total_records*100:.1f}%"
            if i % 2 == 0:
                for c in row: set_cell_bg(c, 'EBF5FB')
        doc.add_paragraph()

    def render_type():
        heading("Type Breakdown")
        tbl = doc.add_table(rows=1, cols=3); tbl.style = 'Table Grid'
        hdr = tbl.rows[0].cells
        for c, h in zip(hdr, ["Type","Count","% of Total"]):
            c.text = h; c.paragraphs[0].runs[0].bold = True
            set_cell_bg(c, '1A5276')
            c.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
        for i, (typ, cnt) in enumerate(type_counts.most_common()):
            row = tbl.add_row().cells
            row[0].text = typ; row[1].text = str(cnt)
            row[2].text = f"{cnt/total_records*100:.1f}%"
            if i % 2 == 0:
                for c in row: set_cell_bg(c, 'EBF5FB')
        doc.add_paragraph()

    def render_list():
        heading(f"Full Artifact List — incl. Grid / Layer / X-Y-Z ({total_records} records)")
        tbl = doc.add_table(rows=1, cols=11); tbl.style = 'Table Grid'
        hdr = tbl.rows[0].cells
        for c, h in zip(hdr, ["Reg No","Artifact","Material","Type","Qty","Weight","Grid","Layer","X","Y","Z"]):
            c.text = h; c.paragraphs[0].runs[0].bold = True
            c.paragraphs[0].runs[0].font.size = Pt(7.0)
            set_cell_bg(c, '1A5276')
            c.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
        for i, r in enumerate(rows[:500]):
            row = tbl.add_row().cells
            vals = [r[0] or "-", r[1] or "-", r[4] or "-", r[5] or "-",
                    str(r[6]) if r[6] is not None else "-", str(r[7]) if r[7] is not None else "-",
                    r[14] or "-", r[11] or "-",
                    str(r[15]) if r[15] is not None else "-", str(r[16]) if r[16] is not None else "-", str(r[17]) if r[17] is not None else "-"]
            for j, v in enumerate(vals):
                row[j].text = v
                row[j].paragraphs[0].runs[0].font.size = Pt(7.0)
            if i % 2 == 0:
                for c in row: set_cell_bg(c, 'EBF5FB')
        if total_records > 500:
            p = doc.add_paragraph(); p.add_run(f"Showing first 500 of {total_records} records.").italic = True
        doc.add_paragraph()

    def render_photos():
        conn2 = get_connection(); cursor2 = conn2.cursor()
        ph_where = "1=1"; ph_params = []
        if site != "All":
            ph_where += " AND a.excavation_site=?"; ph_params.append(site)
        if year != "All":
            ph_where += " AND a.year_code LIKE ?"; ph_params.append(year + "/%")
        limit_sql = ""
        if max_photos is not None:
            limit_sql = " LIMIT ?"
            ph_params = ph_params + [max_photos]
        cursor2.execute(f"""SELECT a.reg_number, a.name_en, a.year_code, a.grid_ref,
                           a.layer, a.length_x, a.width_y, a.height_z, a.description,
                           m.file_path
                           FROM artifacts a JOIN artifact_media m ON m.artifact_id=a.id
                           WHERE {ph_where} AND m.media_type='photo'
                           ORDER BY a.reg_number{limit_sql}""", ph_params)
        photo_list = [r for r in cursor2.fetchall() if r[9] and os.path.exists(r[9])]
        conn2.close()
        heading(f"Photo Gallery ({len(photo_list)} photos)")
        for reg, name, year_code, grid, layer, lx, wy, hz, desc, path in photo_list:
            try:
                tbl = doc.add_table(rows=1, cols=2)
                tbl.autofit = True
                info_cell, photo_cell = tbl.rows[0].cells
                set_cell_bg(info_cell, 'EBF5FB')
                for lbl, val in [("Reg No", reg), ("Year Code", year_code),
                                  ("Grid", grid), ("Layer", layer),
                                  ("X / Y / Z", f"{lx or '-'} / {wy or '-'} / {hz or '-'}")]:
                    p = info_cell.add_paragraph()
                    rk = p.add_run(f"{lbl}: "); rk.bold = True; rk.font.size = Pt(8)
                    rv = p.add_run(str(val) if val else "-"); rv.font.size = Pt(8)
                run = photo_cell.paragraphs[0].add_run()
                run.add_picture(path, width=Cm(6))
                if desc:
                    dp = info_cell.add_paragraph()
                    dr = dp.add_run("Description: " + str(desc))
                    dr.italic = True; dr.font.size = Pt(8)
                doc.add_paragraph()
            except Exception:
                continue

    renderers = {"Summary": render_summary, "Material": render_material,
                 "Type": render_type, "Artifact List": render_list, "Photos": render_photos}
    inc_map = {"Summary": inc_summary, "Material": inc_material, "Type": inc_type,
               "Artifact List": inc_list, "Photos": inc_photos}
    for sec in sections_order:
        if inc_map.get(sec) and sec in renderers:
            renderers[sec]()

    section = doc.sections[0]
    footer = section.footer
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("Page ")
    add_page_number_field(fp)

    filename = filedialog.asksaveasfilename(
        defaultextension=".docx", filetypes=[("Word Document","*.docx")],
        initialfile=f"Site_Full_Report_{date.today()}.docx")
    if filename:
        doc.save(filename)
        log_action("SITE_FULL_REPORT_WORD", f"Site={site} Year={year} Records={total_records}")
        messagebox.showinfo("Saved!", f"Site Full Report (Word) saved!\n{filename}")

def fix_database_records():
    try:
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE artifacts
            SET coin_type = 'Stone Fragments',
                description = 'Unidentifiable crystal fragments of diverse dimensions'
            WHERE name_en LIKE 'Crystal fragment%'
        """)
        conn.commit()
        conn.close()
        messagebox.showinfo("Success!", "Database updated successfully! Please refresh to see changes.")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred:\n{str(e)}")


def export_excel(filter_material="All", filter_condition="All", keyword=""):
    conn = get_connection()
    cursor = conn.cursor()
    query = """
        SELECT id, reg_number, year_code, year, reg_date, project, excavation_site,
               site_code, name_en, material, quantity, color, weight,
               length_x, width_y, height_z, radius, thickness,
               condition, storage, description, grid_ref, layer,
               found_date, researcher, data_entry, plans, added_by, date_added
        FROM artifacts WHERE 1=1
    """
    params = []
    if keyword:
        query += """ AND (lower(name_en) LIKE ? OR lower(reg_number) LIKE ?
                    OR lower(project) LIKE ? OR lower(excavation_site) LIKE ?
                    OR lower(site_code) LIKE ? OR lower(material) LIKE ?)"""
        params += [f"%{keyword.lower()}%"] * 6
    if filter_material != "All":
        query += " AND material=?"
        params.append(filter_material)
    if filter_condition != "All":
        query += " AND condition=?"
        params.append(filter_condition)
    query += " ORDER BY id"
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Artifacts"
    header_fill = PatternFill(start_color="185FA5", end_color="185FA5", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    headers = ["ID","Reg Number","Year Code","Year","Reg Date","Project",
               "Excavation Site","Site Code","Artifact","Material","Quantity",
               "Color","Weight","Length X","Width Y","Height Z","Radius","Thickness",
               "Condition","Storage","Description","Grid Ref","Layer","Found Date",
               "Researcher","Data Entry","Plans","Added By","Date Added"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for row_idx, row in enumerate(rows, 2):
        for col_idx, value in enumerate(row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    for col in ws.columns:
        max_len = max((len(str(cell.value)) for cell in col if cell.value), default=0)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 35)

    filename = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")],
        initialfile=f"Artifacts_{date.today()}.xlsx"
    )
    if filename:
        wb.save(filename)
        log_action("EXPORT_EXCEL", f"Excel: {len(rows)} records")
        messagebox.showinfo("Success!", f"Excel saved!\n{filename}")


def _import_legacy_artifact_records(records):
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_path = os.path.join(
        BACKUP_FOLDER, f"archaeology_pre_legacy_import_{timestamp}.db"
    )
    conn = get_connection()
    try:
        backup_conn = sqlite3.connect(backup_path)
        try:
            conn.backup(backup_conn)
        finally:
            backup_conn.close()

        conn.execute("BEGIN IMMEDIATE")
        cursor = conn.cursor()
        cursor.execute(
            "INSERT OR IGNORE INTO dd_projects (name) VALUES (?)",
            ("Abhayagiriya",),
        )
        cursor.execute(
            "INSERT OR IGNORE INTO dd_storages (name) VALUES (?)",
            ("Special Artifacts Unit of the Abhayagiriya Project",),
        )
        added = skipped = 0
        for record in records:
            cursor.execute("""
                INSERT OR IGNORE INTO artifacts
                    (reg_number, year_code, project, name_en, coin_type,
                     material, munsell_color, weight, artifact_length,
                     artifact_width, artifact_height, radius, thickness,
                     description, grid_ref, excavation_site, layer, storage,
                     added_by, date_added)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                record["reg_number"], record["year_code"], record["project"],
                record["name_en"], record["coin_type"], record["material"],
                record["munsell_color"], record["weight"],
                record["artifact_length"], record["artifact_width"],
                record["artifact_height"], record["radius"], record["thickness"],
                record["description"], record["grid_ref"],
                record["excavation_site"], record["layer"], record["storage"],
                record["added_by"], record["date_added"],
            ))
            if cursor.rowcount:
                added += 1
            else:
                skipped += 1
        conn.commit()
        return added, skipped, backup_path
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def import_excel(tree):
    filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
    if not filename:
        return
    try:
        wb = openpyxl.load_workbook(filename, data_only=True)
    except Exception as e:
        messagebox.showerror("Import Error", f"Cannot open file:\n{e}")
        return

    ws = wb.active
    try:
        legacy_records = parse_legacy_archaeology_workbook(
            wb, imported_by=current_user["username"] or "legacy_excel_import"
        )
    except ValueError as e:
        messagebox.showerror("Import Error", str(e))
        return

    if legacy_records is not None:
        if not messagebox.askyesno(
            "Import Legacy Artifact Register",
            f"Found {len(legacy_records)} artifact records in the legacy workbook.\n\n"
            "Registered No. will be kept as-is; duplicate numbers will be skipped. "
            "Millimetre measurements will be converted to the app's centimetre "
            "fields, and the original measurements and other notes will be retained "
            "in Description. Year code will be 2010, project Abhayagiriya, and "
            "storage location Special Artifacts Unit of the Abhayagiriya Project.\n\n"
            "A database backup will be created before importing. Continue?",
        ):
            return
        try:
            added, skipped, backup_path = _import_legacy_artifact_records(
                legacy_records
            )
        except Exception as e:
            messagebox.showerror(
                "Import Error",
                f"The legacy workbook was not imported. The database transaction "
                f"was rolled back.\n\n{e}",
            )
            return
        log_action(
            "IMPORT_EXCEL",
            f"Legacy workbook | Added: {added} | Skipped: {skipped}",
        )
        load_artifacts(tree)
        messagebox.showinfo(
            "Import Complete",
            f"Added: {added}\nSkipped (duplicates): {skipped}\n\n"
            f"Database backup:\n{backup_path}",
        )
        return

    headers = [str(cell.value).strip().lower() if cell.value else "" for cell in ws[1]]

    alias_map = {
        # Registration info
        "reg number": "reg_number", "register number": "reg_number",
        "reg no": "reg_number", "regnum": "reg_number",
        "year code": "year_code", "yearcode": "year_code",
        "year": "year", "yr": "year",
        "reg date": "reg_date", "registration date": "reg_date",
        
        # Project info
        "project": "project",
        "excavation site": "excavation_site", "site": "excavation_site",
        "site code": "site_code",
        
        # Artifact basic info
        "artifact": "name_en", "artifact name": "name_en", "name": "name_en", 
        "artifact name (english)": "name_en",
        "type": "coin_type",  # General artifact type
        "sub type": "sub_type", "subtype": "sub_type",
        "shape": "shape",
        "context": "context",
        
        # Material & appearance
        "material": "material", 
        "color": "color", 
        "munsell color": "munsell_color", "munsell": "munsell_color",
        
        # Quantity & weight
        "quantity": "quantity", "qty": "quantity",
        "weight": "weight",
        
        # Dimensions
        "length x": "length_x", "length": "length_x", "x": "length_x",
        "width y": "width_y", "width": "width_y", "y": "width_y",
        "height z": "height_z", "height": "height_z", "z": "height_z",
        "radius": "radius", 
        "thickness": "thickness",
        "artifact length": "artifact_length",
        "artifact width": "artifact_width",
        "artifact height": "artifact_height",
        
        # Condition & storage
        "condition": "condition", 
        "storage": "storage",
        "rack number": "rack_number", "rack": "rack_number",
        "box number": "box_number", "box": "box_number",
        
        # Location
        "gps latitude": "gps_lat", "latitude": "gps_lat",
        "gps longitude": "gps_lon", "longitude": "gps_lon",
        "altitude": "altitude_m",
        "grid ref": "grid_ref", "grid": "grid_ref",
        
        # Stratigraphic info
        "layer": "layer", 
        "found date": "found_date", "founddate": "found_date",
        
        # Documentation
        "description": "description",
        "plans": "plans",
        "photo path": "photo_path", "photo": "photo_path",
        "site plan path": "site_plan_path", "site plan": "site_plan_path",
        
        # Legal & permissions
        "permit number": "permit_number", "permit": "permit_number",
        "legal status": "legal_status",
        
        # People & dates
        "researcher": "researcher", 
        "data entry": "data_entry", "dataentry": "data_entry",
        "added by": "added_by", 
        "date added": "date_added",
    }

    col_map = {}
    for idx, h in enumerate(headers):
        mapped = alias_map.get(h, h)
        if mapped not in col_map:
            col_map[mapped] = idx

    def get_text(name, row):
        idx = col_map.get(name)
        if idx is None or idx >= len(row):
            return ""
        val = row[idx]
        return str(val).strip() if val not in (None, "") else ""

    def get_date(name, row):
        """Extract and format date properly"""
        idx = col_map.get(name)
        if idx is None or idx >= len(row):
            return ""
        val = row[idx]
        if val is None or val == "":
            return ""
        # If it's already a datetime object from openpyxl
        if isinstance(val, datetime):
            return val.strftime("%Y-%m-%d")
        # If it's a string, try to parse and reformat
        val_str = str(val).strip()
        if not val_str:
            return ""
        # Try to parse common date formats
        for fmt in ["%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"]:
            try:
                parsed = datetime.strptime(val_str, fmt)
                return parsed.strftime("%Y-%m-%d")
            except:
                continue
        return val_str

    def get_num(name, row):
        idx = col_map.get(name)
        if idx is None or idx >= len(row):
            return 0
        try:
            v = row[idx]
            if v is None or v == "":
                return 0
            return float(v)
        except:
            return 0

    conn = get_connection()
    cursor = conn.cursor()
    success = skipped = errors = 0
    error_rows = []

    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        try:
            if not row or all(c in (None, "") for c in row):
                continue
            reg_number = get_text("reg_number", row)
            year_code = get_text("year_code", row) or get_text("year", row)
            if not year_code or '/' not in year_code:
                year_code = get_next_year_code(year_code or get_text("year", row) or str(date.today().year))

            if not reg_number:
                cursor.execute("SELECT reg_number FROM artifacts WHERE year_code=? ORDER BY id DESC", (year_code,))
                existing = cursor.fetchall()
                nums = [int(r[0].split('/')[-1]) for r in existing if r[0] and '/' in r[0] and r[0].split('/')[-1].isdigit()]
                next_num = max(nums) + 1 if nums else 1
                reg_number = f"{year_code}/{next_num:03d}"

            cursor.execute("""
                INSERT OR IGNORE INTO artifacts
                (reg_number, year_code, year, reg_date, project, excavation_site, site_code,
                 name_en, material, quantity, color, weight, length_x, width_y, height_z,
                 radius, thickness, condition, storage, description, grid_ref, layer,
                 found_date, researcher, data_entry, plans, added_by, date_added,
                 coin_type, sub_type, shape, context, munsell_color, artifact_length,
                 artifact_width, artifact_height, rack_number, box_number, gps_lat, gps_lon,
                 altitude_m, photo_path, site_plan_path, permit_number, legal_status)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,
                        ?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                reg_number, year_code,
                get_text("year", row), get_date("reg_date", row),
                get_text("project", row), get_text("excavation_site", row),
                get_text("site_code", row), get_text("name_en", row),
                get_text("material", row), get_text("quantity", row),
                get_text("color", row), get_text("weight", row),
                get_num("length_x", row), get_num("width_y", row), get_num("height_z", row),
                get_num("radius", row), get_num("thickness", row),
                get_text("condition", row), get_text("storage", row),
                get_text("description", row), get_text("grid_ref", row),
                get_text("layer", row), get_date("found_date", row),
                get_text("researcher", row), get_text("data_entry", row),
                get_text("plans", row),
                get_text("added_by", row) or "import",
                get_date("date_added", row) or str(date.today()),
                # New columns
                get_text("coin_type", row), get_text("sub_type", row),
                get_text("shape", row), get_text("context", row),
                get_text("munsell_color", row),
                get_num("artifact_length", row), get_num("artifact_width", row),
                get_num("artifact_height", row),
                get_text("rack_number", row), get_text("box_number", row),
                get_num("gps_lat", row), get_num("gps_lon", row),
                get_num("altitude_m", row),
                get_text("photo_path", row), get_text("site_plan_path", row),
                get_text("permit_number", row), get_text("legal_status", row)
            ))
            if cursor.rowcount > 0:
                success += 1
            else:
                skipped += 1
        except Exception as e:
            errors += 1
            error_rows.append((row_idx, str(e)))

    conn.commit()
    conn.close()
    log_action("IMPORT_EXCEL", f"Imported: {success}")
    load_artifacts(tree)
    error_info = f"\nFirst error (row {error_rows[0][0]}): {error_rows[0][1]}" if error_rows else ""
    messagebox.showinfo("Import Complete",
                        f"Added: {success}\nSkipped (duplicates): {skipped}\nErrors: {errors}{error_info}")


# ======== SPELL CHECKER ========
class ArtifactSpellChecker:
    """Check and suggest corrections for artifact-related terms"""
    
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path
        self.load_valid_terms()
    
    def load_valid_terms(self):
        """Load valid terms from database"""
        conn = get_connection()
        cursor = conn.cursor()
        
        self.materials = []
        self.artifact_types = []
        self.conditions = []
        
        cursor.execute('SELECT DISTINCT material FROM artifacts WHERE material IS NOT NULL AND material != ""')
        self.materials = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        cursor.execute('SELECT DISTINCT coin_type FROM artifacts WHERE coin_type IS NOT NULL AND coin_type != ""')
        self.artifact_types = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        cursor.execute('SELECT DISTINCT condition FROM artifacts WHERE condition IS NOT NULL AND condition != ""')
        self.conditions = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        conn.close()
    
    def similarity(self, s1, s2):
        """Calculate similarity between two strings (0-1)"""
        from difflib import SequenceMatcher
        return SequenceMatcher(None, s1.lower(), s2.lower()).ratio()
    
    def get_suggestions(self, word, field_type='material', threshold=0.6, max_suggestions=3):
        """Get spelling suggestions for a word"""
        if not word or len(word.strip()) == 0:
            return []
        
        word = word.strip()
        
        if field_type == 'material':
            dictionary = self.materials
        elif field_type == 'type':
            dictionary = self.artifact_types
        elif field_type == 'condition':
            dictionary = self.conditions
        else:
            dictionary = self.materials + self.artifact_types + self.conditions
        
        scores = []
        for term in dictionary:
            sim = self.similarity(word, term)
            if sim >= threshold:
                scores.append((term, sim))
        
        scores.sort(key=lambda x: x[1], reverse=True)
        return scores[:max_suggestions]

def check_spelling(parent_root=None):
    """Open spell checker dialog"""
    if parent_root is None:
        parent_root = tk.Tk.winfo_toplevel(tk.Frame())  # fallback
    
    dialog = tk.Toplevel(parent_root)
    dialog.title("Spell Checker")
    dialog.geometry("600x400")
    
    checker = ArtifactSpellChecker()
    
    tk.Label(dialog, text="Check Word Spelling", font=("Arial", 12, "bold")).pack(pady=10)
    
    frame_input = tk.Frame(dialog)
    frame_input.pack(pady=10, padx=20, fill="x")
    
    tk.Label(frame_input, text="Word:").pack(side="left")
    word_var = tk.StringVar()
    tk.Entry(frame_input, textvariable=word_var, width=30).pack(side="left", padx=5)
    
    tk.Label(frame_input, text="Type:").pack(side="left", padx=(20,5))
    type_var = tk.StringVar(value="material")
    type_combo = ttk.Combobox(frame_input, textvariable=type_var, 
                              values=["material", "type", "condition"], width=10, state="readonly")
    type_combo.pack(side="left")
    
    result_text = tk.Text(dialog, height=12, width=70)
    result_text.pack(pady=10, padx=20, fill="both", expand=True)
    scrollbar = tk.Scrollbar(dialog, command=result_text.yview)
    result_text.config(yscrollcommand=scrollbar.set)
    
    def check_word():
        word = word_var.get()
        field_type = type_var.get()
        result_text.delete("1.0", "end")
        
        suggestions = checker.get_suggestions(word, field_type, threshold=0.5)
        
        if not word:
            result_text.insert("end", "❌ Please enter a word to check")
        elif not suggestions:
            result_text.insert("end", f"⚠️  No suggestions found for '{word}'")
        else:
            result_text.insert("end", f"💡 Suggestions for '{word}':\n\n")
            for suggestion, score in suggestions:
                result_text.insert("end", f"  ✓ {suggestion}\n     Match: {score*100:.0f}%\n\n")
    
    tk.Button(frame_input, text="Check", command=check_word, bg="#3498db", fg="white").pack(side="left", padx=5)
    
    dialog.transient(parent_root)
    dialog.grab_set()
    dialog.focus()

# ======== ANNUAL REPORT ========
def generate_annual_report(parent_root=None):
    """Generate and display annual report"""
    if parent_root is None:
        parent_root = tk.Tk.winfo_toplevel(tk.Frame())  # fallback
    
    conn = get_connection()
    cursor = conn.cursor()
    
    # Get available years
    cursor.execute('SELECT DISTINCT year FROM artifacts WHERE year IS NOT NULL ORDER BY year DESC')
    years = [row[0] for row in cursor.fetchall()]
    
    # Get available artifact types
    cursor.execute('SELECT DISTINCT coin_type FROM artifacts WHERE coin_type IS NOT NULL AND coin_type != "" ORDER BY coin_type')
    types_list = [row[0] for row in cursor.fetchall()]
    conn.close()
    
    if not years:
        messagebox.showinfo("Annual Report", "No artifacts found in database")
        return
    
    # Create selection dialog
    dialog = tk.Toplevel(parent_root)
    dialog.title("Annual Report Generator")
    dialog.geometry("700x550")
    
    tk.Label(dialog, text="Generate Annual Report", font=("Arial", 12, "bold")).pack(pady=10)
    
    # Filter frame
    frame_filter = tk.Frame(dialog)
    frame_filter.pack(pady=10, padx=20, fill="x")
    
    tk.Label(frame_filter, text="Select Year:").pack(side="left", padx=5)
    year_var = tk.StringVar(value=str(years[0]))
    year_combo = ttk.Combobox(frame_filter, textvariable=year_var, values=[str(y) for y in years], 
                              width=10, state="readonly")
    year_combo.pack(side="left", padx=5)
    
    tk.Label(frame_filter, text="  |  Artifact Type (Optional):").pack(side="left", padx=5)
    type_var = tk.StringVar(value="")
    type_combo = ttk.Combobox(frame_filter, textvariable=type_var, 
                              values=["(All Types)"] + types_list, 
                              width=20, state="readonly")
    type_combo.pack(side="left", padx=5)
    type_combo.set("(All Types)")
    
    # Results display
    result_text = tk.Text(dialog, height=22, width=85)
    result_text.pack(pady=10, padx=20, fill="both", expand=True)
    
    def generate():
        year = int(year_var.get())
        artifact_type = type_var.get()
        
        # If "(All Types)" is selected, don't filter by type
        use_type_filter = artifact_type and artifact_type != "(All Types)"
        
        conn = get_connection()
        cursor = conn.cursor()
        
        result_text.delete("1.0", "end")
        
        # Build query with optional type filter
        if use_type_filter:
            where_clause = 'WHERE year = ? AND coin_type = ?'
            params = (year, artifact_type)
            query_params_base = (year, artifact_type)
        else:
            where_clause = 'WHERE year = ?'
            params = (year,)
            query_params_base = (year,)
        
        # Get statistics
        cursor.execute(f'SELECT COUNT(*) FROM artifacts {where_clause}', params)
        total = cursor.fetchone()[0]
        
        cursor.execute(f'SELECT material, COUNT(*) FROM artifacts {where_clause} AND material IS NOT NULL GROUP BY material ORDER BY COUNT(*) DESC LIMIT 5', params)
        materials = cursor.fetchall()
        
        cursor.execute(f'SELECT coin_type, COUNT(*) FROM artifacts {where_clause} AND coin_type IS NOT NULL GROUP BY coin_type ORDER BY COUNT(*) DESC LIMIT 10', params)
        types = cursor.fetchall()
        
        cursor.execute(f'SELECT condition, COUNT(*) FROM artifacts {where_clause} AND condition IS NOT NULL GROUP BY condition ORDER BY COUNT(*) DESC', params)
        conditions = cursor.fetchall()
        
        cursor.execute(f'SELECT excavation_site, COUNT(*) FROM artifacts {where_clause} AND excavation_site IS NOT NULL GROUP BY excavation_site ORDER BY COUNT(*) DESC LIMIT 5', params)
        sites = cursor.fetchall()
        
        conn.close()
        
        # Format report
        type_filter_text = f" - {artifact_type}" if use_type_filter else ""
        report = f"""
{'='*80}
ARCHAEOLOGICAL ARTIFACTS ANNUAL REPORT - {year}{type_filter_text}
{'='*80}

📊 SUMMARY
{'-'*80}
Total Artifacts Registered:  {total}

📦 TOP MATERIALS
{'-'*80}
"""
        for material, count in materials:
            pct = (count / total * 100) if total > 0 else 0
            report += f"  • {material:<45} {count:>4} ({pct:>5.1f}%)\n"
        
        report += f"""
🏛️  ARTIFACT TYPES
{'-'*80}
"""
        for atype, count in types:
            pct = (count / total * 100) if total > 0 else 0
            report += f"  • {atype:<45} {count:>4} ({pct:>5.1f}%)\n"
        
        report += f"""
🔍 CONDITION DISTRIBUTION
{'-'*80}
"""
        for condition, count in conditions:
            pct = (count / total * 100) if total > 0 else 0
            report += f"  • {condition:<45} {count:>4} ({pct:>5.1f}%)\n"
        
        report += f"""
📍 EXCAVATION SITES
{'-'*80}
"""
        for site, count in sites:
            report += f"  • {site:<60} {count:>4}\n"
        
        report += f"""
{'='*80}
Report Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
{'='*80}
"""
        
        result_text.insert("1.0", report)
    
    def generate_pdf():
        """Generate PDF report"""
        try:
            from annual_report_pdf import AnnualReportPDFGenerator
            year = int(year_var.get())
            artifact_type = type_var.get()
            use_type_filter = artifact_type and artifact_type != "(All Types)"
            
            gen = AnnualReportPDFGenerator()
            filename = gen.create_pdf_report(year, artifact_type if use_type_filter else None)
            messagebox.showinfo("PDF Report Generated", f"✅ Report saved:\n\n{filename}")
            generate()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to generate PDF:\n{str(e)}")
    
    button_frame = tk.Frame(dialog)
    button_frame.pack(pady=10)
    
    tk.Button(button_frame, text="Preview Text Report", command=generate, bg="#3498db", fg="white").pack(side="left", padx=5)
    tk.Button(button_frame, text="Generate PDF Report", command=generate_pdf, bg="#27ae60", fg="white").pack(side="left", padx=5)
    
    # Show initial report
    generate()
    
    dialog.transient(parent_root)
    dialog.grab_set()
    dialog.focus()


# ======== BACKUP ========
def do_auto_backup():
    try:
        os.makedirs(BACKUP_FOLDER, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = os.path.join(BACKUP_FOLDER, f"archaeology_backup_{timestamp}.db")
        source_conn = get_connection()
        dest_conn = sqlite3.connect(backup_file)
        with dest_conn:
            source_conn.backup(dest_conn)
        dest_conn.close()
        source_conn.close()
        messagebox.showinfo("Backup", f"Backup created!\n{backup_file}")
    except Exception as e:
        messagebox.showerror("Error", str(e))


def do_manual_backup():
    try:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = filedialog.asksaveasfilename(
            defaultextension=".db",
            filetypes=[("Database Backup", "*.db")],
            initialfile=f"archaeology_backup_{timestamp}.db"
        )
        if filename:
            source_conn = get_connection()
            dest_conn = sqlite3.connect(filename)
            with dest_conn:
                source_conn.backup(dest_conn)
            dest_conn.close()
            source_conn.close()
            messagebox.showinfo("Success!", f"Backup saved!\n{filename}")
    except Exception as e:
        messagebox.showerror("Error", str(e))


def do_restore():
    if not messagebox.askyesno("Confirm", "WARNING: Current data will be replaced!\nContinue?"):
        return
    filename = filedialog.askopenfilename(filetypes=[("Database Backup", "*.db")])
    if filename:
        try:
            do_auto_backup()
            shutil.copy2(filename, DB_PATH)
            messagebox.showinfo("Success!", "Restored! Please restart the application.")
        except Exception as e:
            messagebox.showerror("Error", str(e))


def load_backups(tree):
    for row in tree.get_children():
        tree.delete(row)
    if not os.path.exists(BACKUP_FOLDER):
        return
    files = []
    for f in os.listdir(BACKUP_FOLDER):
        if f.endswith(".db"):
            full_path = os.path.join(BACKUP_FOLDER, f)
            size = os.path.getsize(full_path)
            modified = datetime.fromtimestamp(os.path.getmtime(full_path))
            files.append((modified, f, size))
    files.sort(reverse=True)
    for modified, name, size in files:
        tree.insert("", "end", values=(
            modified.strftime("%Y-%m-%d %H:%M:%S"), name, f"{size/1024:.1f} KB"))


def restore_selected_backup(tree):
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select a backup!")
        return
    item = tree.item(selected[0])
    backup_name = item["values"][1]
    backup_path = os.path.join(BACKUP_FOLDER, backup_name)
    if messagebox.askyesno("Confirm", f"Restore from:\n{backup_name}\n\nCurrent data will be replaced!"):
        try:
            do_auto_backup()
            shutil.copy2(backup_path, DB_PATH)
            messagebox.showinfo("Success!", "Restored! Please restart.")
        except Exception as e:
            messagebox.showerror("Error", str(e))


def delete_selected_backup(tree):
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select a backup!")
        return
    item = tree.item(selected[0])
    backup_name = item["values"][1]
    backup_path = os.path.join(BACKUP_FOLDER, backup_name)
    if messagebox.askyesno("Confirm", f"Delete backup:\n{backup_name}?"):
        try:
            os.remove(backup_path)
            load_backups(tree)
            messagebox.showinfo("Success!", "Backup deleted!")
        except Exception as e:
            messagebox.showerror("Error", str(e))


# ── SECTION B START ──────────────────────────────────────────────────────────

def _collect_photo_artifacts(pr_tree):
    """
    Returns list of dicts, one per selected (or all) artifact row in pr_tree.
    Each dict has the artifact DB row + all photo paths.
    """
    items = pr_tree.selection() or pr_tree.get_children()
    results = []
    for item in items:
        vals = pr_tree.item(item)["values"]
        art_id = vals[-1]
        art = get_artifact_by_id(art_id)
        if not art:
            continue

        photos = []
        if art["photo_path"] and os.path.exists(str(art["photo_path"])):
            photos.append(str(art["photo_path"]))

        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT file_path FROM artifact_media
                          WHERE artifact_id=? AND media_type='photo'
                          ORDER BY id""", (art_id,))
        for (fp,) in cursor.fetchall():
            if fp and os.path.exists(fp) and fp not in photos:
                photos.append(fp)
        conn.close()

        results.append({"art": art, "photos": photos})
    return results


def generate_photo_report_pdf(pr_tree, per_page, caption_fields,
                               page_size_str="A4 Portrait", report_title="Artifact Photo Register"):
    """
    PDF photo report.
    per_page: 1 / 2 / 4 / 6
    caption_fields: [(label, db_col), ...]
    """
    try:
        from reportlab.lib.pagesizes import A3, A4
        from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                        Paragraph, Spacer, Image as RLImage,
                                        PageBreak)
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib import colors
        from reportlab.lib.units import cm

        _sz = {
            "A4 Portrait":  ("A4P",  A4),
            "A4 Landscape": ("A4L",  landscape(A4)),
            "A3 Portrait":  ("A3P",  A3),
            "A3 Landscape": ("A3L",  landscape(A3)),
        }
        _, psize = _sz.get(page_size_str, ("A4P", A4))

        records = _collect_photo_artifacts(pr_tree)
        if not records:
            messagebox.showwarning("No Data",
                "No artifacts with photos found.\n"
                "Tip: uncheck 'Only with Photos' to include all.")
            return

        filename = os.path.join(
            os.path.expanduser("~"), "Documents",
            f"Photo_Report_{date.today()}.pdf")

        LM = RM = 1.2*cm
        TM = BM = 1.4*cm
        doc = SimpleDocTemplate(filename, pagesize=psize,
                                leftMargin=LM, rightMargin=RM,
                                topMargin=TM, bottomMargin=BM)
        W = psize[0] - LM - RM

        hdr_st = ParagraphStyle('H', fontName='Helvetica-Bold', fontSize=14,
                                alignment=1, textColor=colors.white)
        sub_st = ParagraphStyle('S', fontName='Helvetica', fontSize=8,
                                alignment=1, textColor=colors.HexColor('#AED6F1'))
        cap_key = ParagraphStyle('CK', fontName='Helvetica-Bold', fontSize=6.5,
                                 textColor=colors.HexColor('#1A5276'), leading=8)
        cap_val = ParagraphStyle('CV', fontName='Helvetica', fontSize=6.5,
                                 textColor=colors.HexColor('#2C3E50'), leading=8)
        no_photo_st = ParagraphStyle('NP', fontName='Helvetica-Oblique', fontSize=9,
                                     alignment=1, textColor=colors.HexColor('#999'))
        page_no_st  = ParagraphStyle('PN', fontName='Helvetica', fontSize=7,
                                     alignment=2, textColor=colors.HexColor('#7F8C8D'))

        elements = []

        hdr_tbl = Table([
            [Paragraph(report_title, hdr_st)],
            [Paragraph(
                f"Generated: {date.today()}  |  "
                f"Records: {len(records)}  |  "
                f"By: {current_user['username']}  |  "
                f"Layout: {per_page} photo(s)/page",
                sub_st)],
        ], colWidths=[W])
        hdr_tbl.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1A5276')),
            ('BACKGROUND', (0,1), (-1,1), colors.HexColor('#2471A3')),
            ('TOPPADDING',    (0,0), (-1,-1), 8),
            ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ]))
        elements.append(hdr_tbl)
        elements.append(Spacer(1, 10))

        if per_page == 1:
            cols_n = 1
            card_H = 14 * cm  # Fixed: 14 cm for single layout
            photo_h_ratio = 0.70
        elif per_page == 2:
            cols_n = 1
            card_H = 9 * cm  # Fixed: 9 cm for 2-per-page
            photo_h_ratio = 0.60
        elif per_page == 4:
            cols_n = 2
            card_H = 6 * cm  # Fixed: 6 cm for 4-per-page
            photo_h_ratio = 0.55
        else:  # 6 or more
            cols_n = 2
            card_H = 4.5 * cm  # Fixed: 4.5 cm for 6-per-page
            photo_h_ratio = 0.48

        # Calculate card width based on columns
        card_W = (W - cols_n * 0.4*cm) / cols_n
        
        # Standard photo box sizes
        photo_max_W = card_W - 0.4*cm
        photo_max_H = card_H * photo_h_ratio - 0.3*cm  # Leave room for metadata

        def make_photo_cell(photo_paths, art_row):
            inner_rows = []

            if photo_paths:
                show_paths = photo_paths[:1]
                for ph in show_paths:
                    try:
                        from PIL import Image as PilImage
                        pil = PilImage.open(ph)
                        pw, ph_h = pil.size
                        ratio = min(photo_max_W / pw, photo_max_H / ph_h)
                        disp_W = pw * ratio
                        disp_H = ph_h * ratio
                        img = RLImage(ph, width=disp_W, height=disp_H)
                        img.hAlign = 'CENTER'
                        ic = Table([[img]], colWidths=[card_W])
                        ic.setStyle(TableStyle([
                            ('ALIGN', (0,0),(-1,-1),'CENTER'),
                            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
                        ]))
                        inner_rows.append([ic])
                    except Exception:
                        inner_rows.append([Paragraph("⚠ Cannot load image", no_photo_st)])
                if len(photo_paths) > 1:
                    more_st = ParagraphStyle('MS', fontName='Helvetica-Oblique', fontSize=7,
                                            alignment=1, textColor=colors.HexColor('#2E86C1'))
                    inner_rows.append([Paragraph(
                        f"+ {len(photo_paths)-1} more photo(s) in media manager", more_st)])
            else:
                ph_placeholder = Table(
                    [[Paragraph("📷\nNo Photo", no_photo_st)]],
                    colWidths=[card_W],
                    rowHeights=[photo_max_H * 0.8]
                )
                ph_placeholder.setStyle(TableStyle([
                    ('BACKGROUND', (0,0),(-1,-1), colors.HexColor('#F2F3F4')),
                    ('BOX',        (0,0),(-1,-1), 0.5, colors.HexColor('#BDC3C7')),
                    ('VALIGN',     (0,0),(-1,-1), 'MIDDLE'),
                    ('ALIGN',      (0,0),(-1,-1), 'CENTER'),
                ]))
                inner_rows.append([ph_placeholder])

            cap_rows = []
            for cap_lbl, cap_col in caption_fields:
                val = str(art_row[cap_col]) if art_row[cap_col] else "—"
                cap_row_tbl = Table(
                    [[Paragraph(cap_lbl + ":", cap_key),
                      Paragraph(val, cap_val)]],
                    colWidths=[card_W * 0.35, card_W * 0.65]
                )
                cap_row_tbl.setStyle(TableStyle([
                    ('TOPPADDING',    (0,0),(-1,-1), 0),
                    ('BOTTOMPADDING', (0,0),(-1,-1), 0),
                    ('LEFTPADDING',   (0,0),(-1,-1), 2),
                ]))
                cap_rows.append(cap_row_tbl)

            if cap_rows:
                cap_wrapper = Table([[r] for r in cap_rows], colWidths=[card_W])
                cap_wrapper.setStyle(TableStyle([
                    ('BACKGROUND', (0,0),(-1,-1), colors.HexColor('#EBF5FB')),
                    ('BOX',        (0,0),(-1,-1), 0.4, colors.HexColor('#2E86C1')),
                    ('TOPPADDING', (0,0),(-1,-1), 1),
                    ('BOTTOMPADDING',(0,0),(-1,-1), 1),
                ]))
                inner_rows.append([cap_wrapper])

            # ── Description block under photo ─────────────────────────────────
            desc_val = str(art_row["description"]) if art_row["description"] else ""
            if desc_val and len(desc_val.strip()) > 0:
                desc_st = ParagraphStyle('DS', fontName='Helvetica-Oblique',
                                         fontSize=6, textColor=colors.HexColor('#444'),
                                         leading=7, leftIndent=2, rightIndent=2)
                # Limit description to ~100 chars for compact layout
                desc_short = (desc_val[:100] + "...") if len(desc_val) > 100 else desc_val
                desc_tbl = Table([[Paragraph(desc_short, desc_st)]],
                                 colWidths=[card_W - 0.2*cm])
                desc_tbl.setStyle(TableStyle([
                    ('BACKGROUND',(0,0),(-1,-1), colors.HexColor('#FFFDE7')),
                    ('BOX',       (0,0),(-1,-1), 0.3, colors.HexColor('#B7950B')),
                    ('TOPPADDING',(0,0),(-1,-1), 2),
                    ('BOTTOMPADDING',(0,0),(-1,-1), 2),
                    ('LEFTPADDING',(0,0),(-1,-1), 2),
                ]))
                inner_rows.append([desc_tbl])

            card = Table(inner_rows, colWidths=[card_W])
            card.setStyle(TableStyle([
                ('BOX',           (0,0),(-1,-1), 0.8, colors.HexColor('#1A5276')),
                ('TOPPADDING',    (0,0),(-1,-1), 2),
                ('BOTTOMPADDING', (0,0),(-1,-1), 2),
                ('LEFTPADDING',   (0,0),(-1,-1), 2),
                ('RIGHTPADDING',  (0,0),(-1,-1), 2),
            ]))
            # Return card directly
            return card

        cards = []
        for rec in records:
            art = rec["art"]
            photos = rec["photos"]
            cards.append((art, photos))

        page_cells = []
        for i, (art, photos) in enumerate(cards):
            page_cells.append((art, photos))
            if len(page_cells) == per_page or i == len(cards) - 1:
                grid_data = []
                row_data  = []
                for j, (a, ph) in enumerate(page_cells):
                    cell = make_photo_cell(ph, a)
                    row_data.append(cell)
                    if len(row_data) == cols_n:
                        grid_data.append(row_data)
                        row_data = []
                if row_data:
                    while len(row_data) < cols_n:
                        row_data.append("")
                    grid_data.append(row_data)

                col_widths_grid = [card_W + 0.2*cm] * cols_n
                page_tbl = Table(grid_data, colWidths=col_widths_grid)
                page_tbl.setStyle(TableStyle([
                    ('VALIGN',        (0,0),(-1,-1), 'TOP'),
                    ('TOPPADDING',    (0,0),(-1,-1), 2),
                    ('BOTTOMPADDING', (0,0),(-1,-1), 2),
                    ('LEFTPADDING',   (0,0),(-1,-1), 2),
                    ('RIGHTPADDING',  (0,0),(-1,-1), 2),
                ]))
                # Append page table directly - let ReportLab handle page breaks
                elements.append(page_tbl)
                if i < len(cards) - 1:
                    elements.append(PageBreak())  # Use explicit page break between groups
                page_cells = []

        elements.append(Spacer(1, 6))
        elements.append(Paragraph(
            f"Archaeological Artifacts Management System  |  "
            f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
            f"Total: {len(cards)} records",
            page_no_st))

        doc.build(elements)
        log_action("PHOTO_REPORT_PDF",
                   f"{len(cards)} artifacts | {per_page}/page | {page_size_str}")
        if messagebox.askyesno("✅ Done!",
                               f"Photo report saved!\n{filename}\n\nOpen now?"):
            os.startfile(filename)

    except Exception as e:
        import traceback
        messagebox.showerror("Error", f"PDF generation failed:\n{e}")
        print(traceback.format_exc())


def generate_photo_report_word(pr_tree, per_page, caption_fields,
                                report_title="Artifact Photo Register"):
    """
    Word (.docx) photo report.
    per_page: 1 / 2 / 4 / 6
    """
    try:
        import docx
        from docx.shared import Pt, Cm, RGBColor, Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        messagebox.showerror("Missing Library",
            "Please install python-docx:\npip install python-docx")
        return

    try:
        from PIL import Image as PilImage
        HAS_PIL = True
    except ImportError:
        HAS_PIL = False

    records = _collect_photo_artifacts(pr_tree)
    if not records:
        messagebox.showwarning("No Data",
            "No artifacts with photos found.\n"
            "Tip: uncheck 'Only with Photos' to include all.")
        return

    doc = docx.Document()
    for section in doc.sections:
        section.page_width   = Cm(21.0)
        section.page_height  = Cm(29.7)
        section.top_margin   = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin  = Cm(1.5)
        section.right_margin = Cm(1.5)

    def set_cell_bg(cell, hex_color):
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd  = OxmlElement('w:shd')
        shd.set(qn('w:val'),   'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'),  hex_color)
        tcPr.append(shd)

    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run(report_title)
    r.bold = True; r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0x1A, 0x52, 0x76)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run(
        f"Generated: {date.today()}  |  "
        f"Records: {len(records)}  |  "
        f"By: {current_user['username']}  |  "
        f"Layout: {per_page} per page"
    ).font.size = Pt(9)
    doc.add_paragraph()

    if per_page in (1, 2):
        cols_n = 1
    else:
        cols_n = 2

    avail_cm = 21.0 - 3.0
    cell_cm  = avail_cm / cols_n - 0.4

    if per_page == 1:
        photo_max_cm = (cell_cm - 0.6, 14.0)
    elif per_page == 2:
        photo_max_cm = (cell_cm - 0.6, 9.0)
    elif per_page == 4:
        photo_max_cm = (cell_cm - 0.6, 6.5)
    else:
        photo_max_cm = (cell_cm - 0.6, 5.0)

    def insert_photo(cell, photo_path):
        if not photo_path or not os.path.exists(photo_path):
            p = cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run("[ No Photo ]").italic = True
            return

        try:
            if HAS_PIL:
                img = PilImage.open(photo_path)
                iw, ih = img.size
                max_w_px = photo_max_cm[0] * 37.8
                max_h_px = photo_max_cm[1] * 37.8
                ratio = min(max_w_px / iw, max_h_px / ih)
                final_cm_w = (iw * ratio) / 37.8
                final_cm_h = (ih * ratio) / 37.8
            else:
                final_cm_w = photo_max_cm[0]
                final_cm_h = photo_max_cm[1]

            p = cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run()
            run.add_picture(photo_path,
                            width=Cm(min(final_cm_w, photo_max_cm[0])),
                            height=Cm(min(final_cm_h, photo_max_cm[1])))
        except Exception as ex:
            p = cell.add_paragraph()
            p.add_run(f"⚠ Photo error: {os.path.basename(photo_path)}").italic = True

    def add_caption_to_cell(cell, art_row):
        for cap_lbl, cap_col in caption_fields:
            val = str(art_row[cap_col]) if art_row[cap_col] else "—"
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after  = Pt(0)
            r_k = p.add_run(f"{cap_lbl}: ")
            r_k.bold = True
            r_k.font.size = Pt(7.5)
            r_v = p.add_run(val)
            r_v.font.size = Pt(7.5)
        # Description block
        desc_val = str(art_row["description"]) if art_row["description"] else ""
        if desc_val:
            p_d = cell.add_paragraph()
            p_d.paragraph_format.space_before = Pt(2)
            p_d.paragraph_format.space_after  = Pt(0)
            rd = p_d.add_run("Description: " + desc_val[:300])
            rd.italic = True
            rd.font.size = Pt(7)
            rd.font.color.rgb = RGBColor(0x55, 0x44, 0x00)

    cards = [(rec["art"], rec["photos"]) for rec in records]

    row_buffer = []
    for i, (art, photos) in enumerate(cards):
        row_buffer.append((art, photos))

        if len(row_buffer) == cols_n or i == len(cards) - 1:
            while len(row_buffer) < cols_n:
                row_buffer.append(None)

            tbl = doc.add_table(rows=1, cols=cols_n)
            tbl.style = 'Table Grid'
            cells = tbl.rows[0].cells

            for ci, item in enumerate(row_buffer):
                cell = cells[ci]
                cell.width = Cm(cell_cm)
                set_cell_bg(cell, 'EBF5FB')

                if item is None:
                    set_cell_bg(cell, 'FFFFFF')
                    continue

                a, ph = item
                primary_ph = ph[0] if ph else None
                insert_photo(cell, primary_ph)

                if len(ph) > 1:
                    p = cell.add_paragraph()
                    r = p.add_run(f"  + {len(ph)-1} more photo(s)")
                    r.italic = True; r.font.size = Pt(7)
                    r.font.color.rgb = RGBColor(0x2E, 0x86, 0xC1)

                add_caption_to_cell(cell, a)

            page_full = (len(row_buffer) == cols_n and
                         (i + 1) % per_page == 0 and
                         i < len(cards) - 1)
            row_buffer = []

            if page_full:
                doc.add_page_break()
            else:
                doc.add_paragraph()

    doc.add_paragraph()
    fp = doc.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp.add_run(
        f"Archaeological Artifacts Management System  |  "
        f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
        f"Total: {len(cards)} records"
    ).font.size = Pt(7)

    filename = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document", "*.docx")],
        initialfile=f"Photo_Report_{date.today()}.docx")
    if filename:
        doc.save(filename)
        log_action("PHOTO_REPORT_WORD",
                   f"{len(cards)} artifacts | {per_page}/page")
        messagebox.showinfo("Saved!", f"Word document saved!\n{filename}")

# ── SECTION B END ────────────────────────────────────────────────────────────



def open_bulk_edit(tree):
    """Bulk-edit selected artifacts — update common fields across multiple records."""
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Warning", "Select artifacts first (Ctrl+Click for multiple).")
        return
    ids = [tree.item(s)["values"][-1] for s in selected]
    reg_nos = [tree.item(s)["values"][2] for s in selected]

    if not confirm_with_password(None, "Confirm Bulk Edit",
            f"You are about to bulk-edit {len(ids)} artifact(s):\n"
            + ", ".join(str(r) for r in reg_nos[:8])
            + ("..." if len(reg_nos) > 8 else "")
            + "\n\nOnly filled fields will be updated. Empty fields are left unchanged."):
        return

    win = tk.Toplevel()
    win.title(f"Bulk Edit — {len(ids)} artifacts")
    win.geometry("520x480")
    win.configure(bg="#f0f0f0")
    win.grab_set()

    tk.Label(win, text=f"Bulk Edit — {len(ids)} Artifacts Selected",
             font=("Arial",11,"bold"), bg="#1F618D", fg="white").pack(fill="x", pady=6)
    tk.Label(win, text="Only fields you fill in will be changed. Leave blank to keep existing value.",
             bg="#EBF5FB", fg="#1A5276", font=("Arial",8,"italic")).pack(fill="x")

    cf = tk.Frame(win, bg="#f0f0f0")
    cf.pack(fill="both", expand=True, padx=16, pady=10)
    LBOLD = ("Arial",9,"bold")
    fields = {}

    def lrow(label, key, values=None, width=38):
        tk.Label(cf, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(5,1))
        fields[key] = tk.StringVar()
        if values:
            ttk.Combobox(cf, textvariable=fields[key], values=values, width=width).pack(fill="x")
        else:
            e = tk.Entry(cf, textvariable=fields[key], width=width+4)
            e.pack(fill="x"); add_context_menu(e)

    lrow("Project:", "project", values=_load_dd("dd_projects"))
    lrow("Excavation Site:", "excavation_site", values=_load_dd("dd_exc_sites"))
    lrow("Site Code:", "site_code", values=_load_dd("dd_site_codes"))
    lrow("Year:", "year", values=_load_dd("dd_years"))
    lrow("Year Code:", "year_code")
    lrow("Material:", "material", values=[""] + load_materials())
    lrow("Condition:", "condition",
         values=["","Good","Fair","Damaged","Corroded","Fragmented","Intact","Restored"])
    lrow("Storage Location:", "storage", values=_load_dd("dd_storages"))
    lrow("Researcher:", "researcher", values=_load_dd("dd_researchers"))
    lrow("Legal Status:", "legal_status",
         values=["","Registered","Under Review","Restricted","Classified"])

    def apply_bulk():
        updates = {k: v.get().strip() for k, v in fields.items() if v.get().strip()}
        if not updates:
            messagebox.showwarning("Nothing to update", "Fill at least one field.")
            return
        conn = get_connection()
        cursor = conn.cursor()
        set_clause = ", ".join([f"{k}=?" for k in updates])
        for art_id in ids:
            cursor.execute(f"UPDATE artifacts SET {set_clause} WHERE id=?",
                           list(updates.values()) + [art_id])
        conn.commit(); conn.close()
        log_action("BULK_EDIT", f"{len(ids)} artifacts — fields: {list(updates.keys())}")
        messagebox.showinfo("Done ✓", f"Updated {len(ids)} artifacts.\nFields: {', '.join(updates.keys())}")
        win.destroy()

    tk.Button(cf, text="💾  Apply Bulk Edit", command=apply_bulk,
              bg="#1F618D", fg="white", font=("Arial",10,"bold"), width=24).pack(pady=10)


def open_sample_records(artifact_id, reg_number, parent_win=None):
    """Analytical / Sample Records window for one artifact."""
    win = tk.Toplevel(parent_win)
    win.title(f"Analysis & Sample Records — {reg_number}")
    win.geometry("920x580")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text=f"🔬  Analysis & Sample Records — {reg_number}",
             font=("Arial",11,"bold"), bg="#1F618D", fg="white").pack(fill="x", pady=0)
    tk.Label(win,
             text="C14 Dating | XRF | Petrographic | DNA | Thermoluminescence | Residue | Other",
             bg="#EBF5FB", fg="#1A5276", font=("Arial",8,"italic")).pack(fill="x")

    cols = ("ID","Date","Analysis Type","Lab Name","Analyst","Destructive",
            "Sample Wt(g)","Sample Location","Result Summary","Result Date","Notes")
    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=8, pady=6)
    frame.grid_rowconfigure(0, weight=1); frame.grid_columnconfigure(0, weight=1)
    vsb = ttk.Scrollbar(frame, orient="vertical")
    hsb = ttk.Scrollbar(frame, orient="horizontal")
    tree = ttk.Treeview(frame, columns=cols, show="headings",
                        yscrollcommand=vsb.set, xscrollcommand=hsb.set, height=12)
    vsb.configure(command=tree.yview); hsb.configure(command=tree.xview)
    cw = {"ID":40,"Date":90,"Analysis Type":150,"Lab Name":140,"Analyst":110,
          "Destructive":80,"Sample Wt(g)":90,"Sample Location":110,
          "Result Summary":200,"Result Date":90,"Notes":160}
    for c in cols:
        tree.heading(c, text=c); tree.column(c, width=cw.get(c,90), stretch=False)
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns"); hsb.grid(row=1, column=0, sticky="ew")
    tree.tag_configure("dest", background="#FADBD8")
    tree.tag_configure("non",  background="#D5F5E3")

    def load_samples():
        for r in tree.get_children(): tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT id, sample_date, analysis_type, lab_name, analyst,
                          is_destructive, sample_weight_g, sample_location,
                          result_summary, result_date, notes
                          FROM sample_records WHERE artifact_id=? ORDER BY id DESC""",
                       (artifact_id,))
        for row in cursor.fetchall():
            tag = "dest" if row[5] else "non"
            tree.insert("", "end", values=row, tags=(tag,))
        conn.close()

    def add_sample():
        d = tk.Toplevel(win)
        d.title("Add Analysis / Sample Record")
        d.geometry("520x620")
        d.configure(bg="#f0f0f0")
        d.grab_set()
        tk.Label(d, text="New Analytical / Sample Record",
                 font=("Arial",11,"bold"), bg="#1F618D", fg="white").pack(fill="x", pady=6)

        canvas = tk.Canvas(d, bg="#f0f0f0", highlightthickness=0)
        sb = ttk.Scrollbar(d, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg="#f0f0f0")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True)

        LBOLD = ("Arial",9,"bold"); fields2 = {}
        def frow(label, key, values=None, width=44):
            tk.Label(inner, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
            fields2[key] = tk.StringVar()
            if values:
                ttk.Combobox(inner, textvariable=fields2[key], values=values, width=width).pack(fill="x", padx=14)
            else:
                e = tk.Entry(inner, textvariable=fields2[key], width=width+4)
                e.pack(fill="x", padx=14); add_context_menu(e)
        def date_frow(label, key, default=""):
            tk.Label(inner, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
            fields2[key] = tk.StringVar(value=default)
            df = tk.Frame(inner, bg="#f0f0f0"); df.pack(fill="x", padx=14)
            tk.Entry(df, textvariable=fields2[key], width=18).pack(side="left")
            tk.Button(df, text="📅", command=lambda: pick_date(fields2[key]),
                      bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        frow("Analysis Type:", "analysis_type",
             values=["C14 Radiocarbon Dating","XRF (X-Ray Fluorescence)",
                     "Petrographic Analysis","DNA / aDNA Analysis",
                     "Thermoluminescence (TL) Dating","Optically Stimulated Luminescence (OSL)",
                     "Residue Analysis","Isotope Analysis",
                     "Scanning Electron Microscopy (SEM)","Neutron Activation Analysis (NAA)",
                     "Metallurgical Analysis","Palynology","Zooarchaeology","Other"])
        date_frow("Sample / Analysis Date:", "sample_date", str(date.today()))
        frow("Laboratory Name:", "lab_name")
        frow("Analyst / Scientist:", "analyst")
        frow("Sample Location on Artifact:", "sample_location")

        tk.Label(inner, text="Destructive Sampling?", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
        fields2["is_destructive"] = tk.BooleanVar(value=False)
        dest_frame = tk.Frame(inner, bg="#f0f0f0"); dest_frame.pack(fill="x", padx=14)
        tk.Radiobutton(dest_frame, text="Non-Destructive", variable=fields2["is_destructive"],
                       value=False, bg="#f0f0f0", fg="#1E8449", font=("Arial",9,"bold")).pack(side="left", padx=4)
        tk.Radiobutton(dest_frame, text="Destructive ⚠", variable=fields2["is_destructive"],
                       value=True, bg="#f0f0f0", fg="#E74C3C", font=("Arial",9,"bold")).pack(side="left", padx=4)
        frow("Sample Weight (g):", "sample_weight_g")

        tk.Label(inner, text="Sample Description:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
        samp_desc = tk.Text(inner, height=2, width=50, wrap="word")
        samp_desc.pack(fill="x", padx=14); add_context_menu(samp_desc)

        tk.Label(inner, text="Result Summary:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
        result_text = tk.Text(inner, height=3, width=50, wrap="word")
        result_text.pack(fill="x", padx=14); add_context_menu(result_text)

        date_frow("Result Date:", "result_date")
        frow("Result PDF Path (optional):", "result_pdf_path")

        tk.Label(inner, text="Notes:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", padx=14, pady=(5,1))
        notes_t = tk.Text(inner, height=2, width=50, wrap="word")
        notes_t.pack(fill="x", padx=14); add_context_menu(notes_t)

        def save_sample():
            if not fields2["analysis_type"].get():
                messagebox.showwarning("Warning","Select analysis type.")
                return
            if fields2["is_destructive"].get():
                if not messagebox.askyesno("Destructive Sampling ⚠",
                        "This is marked as DESTRUCTIVE sampling.\n"
                        "The sample will be permanently removed from the artifact.\n\n"
                        "Proceed?"):
                    return
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""INSERT INTO sample_records
                (artifact_id, reg_number, analysis_type, sample_date, lab_name, analyst,
                 sample_description, result_summary, result_date, result_pdf_path,
                 is_destructive, sample_weight_g, sample_location, notes,
                 created_by, created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (artifact_id, reg_number,
                 fields2["analysis_type"].get(), fields2["sample_date"].get(),
                 fields2["lab_name"].get(), fields2["analyst"].get(),
                 samp_desc.get("1.0","end").strip(),
                 result_text.get("1.0","end").strip(),
                 fields2["result_date"].get(),
                 fields2["result_pdf_path"].get(),
                 1 if fields2["is_destructive"].get() else 0,
                 fields2["sample_weight_g"].get() or None,
                 fields2["sample_location"].get(),
                 notes_t.get("1.0","end").strip(),
                 current_user["username"],
                 datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            conn.commit(); conn.close()
            log_action("SAMPLE_ADD",
                       f"{reg_number} — {fields2['analysis_type'].get()} "
                       f"({'DESTRUCTIVE' if fields2['is_destructive'].get() else 'non-destructive'})")
            load_samples(); d.destroy()
            messagebox.showinfo("Saved ✓","Analysis record saved!")

        tk.Button(inner, text="💾  Save Analysis Record", command=save_sample,
                  bg="#1F618D", fg="white", font=("Arial",10,"bold"), width=26).pack(pady=10, padx=14)

    def export_samples_word():
        try:
            import docx
            from docx.shared import Pt, Cm, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH
        except ImportError:
            messagebox.showerror("Missing Library","Please install python-docx")
            return
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT sample_date, analysis_type, lab_name, analyst,
                          is_destructive, sample_weight_g, sample_location,
                          sample_description, result_summary, result_date, notes
                          FROM sample_records WHERE artifact_id=? ORDER BY sample_date""",
                       (artifact_id,))
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            messagebox.showwarning("No Data","No analysis records found.")
            return
        doc = docx.Document()
        for section in doc.sections:
            section.top_margin = section.bottom_margin = Cm(2)
            section.left_margin = section.right_margin = Cm(2.5)
        t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = t.add_run(f"Analysis & Sample Records — {reg_number}")
        r.bold = True; r.font.size = Pt(14)
        doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}")
        doc.add_paragraph()
        headers = ["Date","Analysis Type","Lab","Analyst","Destructive",
                   "Wt(g)","Location","Description","Result","Result Date","Notes"]
        tbl = doc.add_table(rows=1, cols=len(headers)); tbl.style = 'Table Grid'
        for cell, h in zip(tbl.rows[0].cells, headers):
            cell.text = h
            cell.paragraphs[0].runs[0].bold = True
            cell.paragraphs[0].runs[0].font.size = Pt(7.5)
        for row in rows:
            cells = tbl.add_row().cells
            row_data = list(row[:5]) + list(row[5:])
            row_data[4] = "YES ⚠" if row[4] else "No"
            for j, v in enumerate(row_data):
                cells[j].text = str(v) if v is not None else ""
                for run in cells[j].paragraphs[0].runs:
                    run.font.size = Pt(7.5)
        filename = filedialog.asksaveasfilename(
            defaultextension=".docx", filetypes=[("Word Document","*.docx")],
            initialfile=f"Analysis_{reg_number.replace('/','_')}_{date.today()}.docx")
        if filename:
            doc.save(filename)
            messagebox.showinfo("Saved!",f"Analysis report saved!\n{filename}")

    def delete_sample():
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Select","Select a record first.")
            return
        rec_id = tree.item(sel[0])["values"][0]
        if messagebox.askyesno("Confirm","Delete this analysis record?"):
            conn = get_connection()
            conn.execute("DELETE FROM sample_records WHERE id=?", (rec_id,))
            conn.commit(); conn.close()
            load_samples()

    btn_f = tk.Frame(win, bg="#f0f0f0"); btn_f.pack(pady=6)
    tk.Button(btn_f, text="➕  Add Record", bg="#1F618D", fg="white",
              width=18, font=("Arial",9,"bold"), command=add_sample).pack(side="left", padx=4)
    tk.Button(btn_f, text="📝  Export to Word", bg="#2E86C1", fg="white",
              width=18, font=("Arial",9), command=export_samples_word).pack(side="left", padx=4)
    tk.Button(btn_f, text="🗑  Delete", bg="#922B21", fg="white",
              width=12, command=delete_sample).pack(side="left", padx=4)
    tk.Button(btn_f, text="🔄  Refresh", bg="#5F5E5A", fg="white",
              width=12, command=load_samples).pack(side="left", padx=4)
    tk.Button(btn_f, text="✖  Close", bg="#5F5E5A", fg="white",
              width=10, command=win.destroy).pack(side="right", padx=4)

    tk.Label(win,
             text="🟢 Green = Non-destructive   🔴 Red = Destructive sampling",
             bg="#f0f0f0", font=("Arial",8,"italic"), fg="#555").pack(pady=(0,4))
    load_samples()


def open_conservation_window(artifact_id, reg_number, parent_win=None):
    """Conservation treatment records for one artifact."""
    win = tk.Toplevel(parent_win)
    win.title(f"Conservation Records — {reg_number}")
    win.geometry("860x620")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text=f"🧪  Conservation Records — {reg_number}",
             font=("Arial",11,"bold"), bg="#117A65", fg="white").pack(fill="x", pady=0)

    # ── Record list ───────────────────────────────────────────────────────────
    cols = ("ID","Date","Treatment Type","Materials Used","Conservator",
            "Condition Before","Condition After","Humidity%","Temp°C","Next Review","Notes")
    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=8, pady=6)
    frame.grid_rowconfigure(0, weight=1); frame.grid_columnconfigure(0, weight=1)
    vsb = ttk.Scrollbar(frame, orient="vertical")
    hsb = ttk.Scrollbar(frame, orient="horizontal")
    tree = ttk.Treeview(frame, columns=cols, show="headings",
                        yscrollcommand=vsb.set, xscrollcommand=hsb.set, height=12)
    vsb.configure(command=tree.yview); hsb.configure(command=tree.xview)
    col_w = {"ID":40,"Date":90,"Treatment Type":140,"Materials Used":150,"Conservator":110,
             "Condition Before":110,"Condition After":110,"Humidity%":75,"Temp°C":70,
             "Next Review":90,"Notes":200}
    for c in cols:
        tree.heading(c, text=c); tree.column(c, width=col_w.get(c,90), stretch=False)
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns"); hsb.grid(row=1, column=0, sticky="ew")
    tree.tag_configure("odd",  background="#EBF5FB")
    tree.tag_configure("even", background="#FFFFFF")

    def load_records():
        for r in tree.get_children(): tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT id, treatment_date, treatment_type, materials_used,
                          conservator, condition_before, condition_after,
                          humidity_pct, temperature_c, next_review_date, notes
                          FROM conservation_records WHERE artifact_id=? ORDER BY id DESC""",
                       (artifact_id,))
        for i, row in enumerate(cursor.fetchall()):
            tree.insert("", "end", values=row, tags=("odd" if i%2 else "even",))
        conn.close()

    def add_record():
        d = tk.Toplevel(win)
        d.title("Add Conservation Record")
        d.geometry("520x580")
        d.configure(bg="#f0f0f0")
        d.grab_set()
        tk.Label(d, text="New Conservation Treatment Record",
                 font=("Arial",11,"bold"), bg="#117A65", fg="white").pack(fill="x", pady=6)
        cf = tk.Frame(d, bg="#f0f0f0")
        cf.pack(fill="both", expand=True, padx=16, pady=8)
        LBOLD = ("Arial",9,"bold")

        fields = {}
        def row_entry(label, key, width=40):
            tk.Label(cf, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(5,1))
            fields[key] = tk.StringVar()
            e = tk.Entry(cf, textvariable=fields[key], width=width)
            e.pack(fill="x"); add_context_menu(e)
        def row_combo(label, key, values, width=38):
            tk.Label(cf, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(5,1))
            fields[key] = tk.StringVar()
            ttk.Combobox(cf, textvariable=fields[key], values=values, width=width).pack(fill="x")

        row_combo("Treatment Type:", "treatment_type",
                  ["Cleaning","Stabilisation","Consolidation","Desalination",
                   "Re-assembly","Storage Repackaging","Environmental Control","Other"])
        row_entry("Materials Used:", "materials_used")
        row_entry("Conservator Name:", "conservator")

        tk.Label(cf, text="Treatment Date:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(5,1))
        fields["treatment_date"] = tk.StringVar(value=str(date.today()))
        df = tk.Frame(cf, bg="#f0f0f0"); df.pack(fill="x")
        tk.Entry(df, textvariable=fields["treatment_date"], width=18).pack(side="left")
        tk.Button(df, text="📅", command=lambda: pick_date(fields["treatment_date"]),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        row_combo("Condition Before:", "condition_before",
                  ["Good","Fair","Damaged","Corroded","Fragmented","Deteriorating"])
        row_combo("Condition After:", "condition_after",
                  ["Good","Fair","Stable","Improved","Partially Restored","Unchanged"])

        env_f = tk.Frame(cf, bg="#f0f0f0"); env_f.pack(fill="x", pady=(5,1))
        tk.Label(env_f, text="Humidity %:", bg="#f0f0f0", font=LBOLD).pack(side="left")
        fields["humidity_pct"] = tk.StringVar()
        tk.Entry(env_f, textvariable=fields["humidity_pct"], width=8).pack(side="left", padx=4)
        tk.Label(env_f, text="  Temp °C:", bg="#f0f0f0", font=LBOLD).pack(side="left")
        fields["temperature_c"] = tk.StringVar()
        tk.Entry(env_f, textvariable=fields["temperature_c"], width=8).pack(side="left", padx=4)

        tk.Label(cf, text="Next Review Date:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(5,1))
        fields["next_review_date"] = tk.StringVar()
        nrf = tk.Frame(cf, bg="#f0f0f0"); nrf.pack(fill="x")
        tk.Entry(nrf, textvariable=fields["next_review_date"], width=18).pack(side="left")
        tk.Button(nrf, text="📅", command=lambda: pick_date(fields["next_review_date"]),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        tk.Label(cf, text="Notes:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(5,1))
        notes_t = tk.Text(cf, height=3, width=50, wrap="word")
        notes_t.pack(fill="x"); add_context_menu(notes_t)

        def save_rec():
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""INSERT INTO conservation_records
                (artifact_id, reg_number, treatment_type, materials_used, conservator,
                 treatment_date, condition_before, condition_after, humidity_pct,
                 temperature_c, notes, next_review_date, created_by, created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (artifact_id, reg_number,
                 fields["treatment_type"].get(), fields["materials_used"].get(),
                 fields["conservator"].get(), fields["treatment_date"].get(),
                 fields["condition_before"].get(), fields["condition_after"].get(),
                 fields["humidity_pct"].get() or None, fields["temperature_c"].get() or None,
                 notes_t.get("1.0","end").strip(), fields["next_review_date"].get(),
                 current_user["username"], datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            conn.commit(); conn.close()
            log_action("CONSERVATION_ADD", f"{reg_number} — {fields['treatment_type'].get()}")
            load_records(); d.destroy()
            messagebox.showinfo("Saved ✓", "Conservation record saved!")

        tk.Button(cf, text="💾  Save Record", command=save_rec,
                  bg="#117A65", fg="white", font=("Arial",10,"bold"), width=22).pack(pady=10)

    def delete_record():
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Select", "Select a record first.")
            return
        rec_id = tree.item(sel[0])["values"][0]
        if messagebox.askyesno("Confirm", "Delete this conservation record?"):
            conn = get_connection()
            conn.execute("DELETE FROM conservation_records WHERE id=?", (rec_id,))
            conn.commit(); conn.close()
            load_records()

    def export_conservation_word():
        """Export conservation history to Word document."""
        try:
            import docx
            from docx.shared import Pt, Cm, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.oxml.ns import qn; from docx.oxml import OxmlElement
        except ImportError:
            messagebox.showerror("Missing Library","Please install python-docx")
            return
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT treatment_date, treatment_type, materials_used, conservator,
                          condition_before, condition_after, humidity_pct, temperature_c,
                          next_review_date, notes FROM conservation_records
                          WHERE artifact_id=? ORDER BY treatment_date""", (artifact_id,))
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            messagebox.showwarning("No Data","No conservation records found.")
            return
        doc = docx.Document()
        for section in doc.sections:
            section.top_margin = section.bottom_margin = Cm(2)
            section.left_margin = section.right_margin = Cm(2.5)
        t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = t.add_run(f"Conservation History — {reg_number}")
        r.bold = True; r.font.size = Pt(14)
        doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  By: {current_user['username']}")
        doc.add_paragraph()
        headers = ["Date","Treatment","Materials","Conservator","Before","After","Humidity%","Temp°C","Next Review","Notes"]
        tbl = doc.add_table(rows=1, cols=len(headers)); tbl.style = 'Table Grid'
        for cell, h in zip(tbl.rows[0].cells, headers):
            cell.text = h
            cell.paragraphs[0].runs[0].bold = True
            cell.paragraphs[0].runs[0].font.size = Pt(8)
        for row in rows:
            cells = tbl.add_row().cells
            for j, v in enumerate(row):
                cells[j].text = str(v) if v is not None else ""
                for run in cells[j].paragraphs[0].runs: run.font.size = Pt(8)
        filename = filedialog.asksaveasfilename(
            defaultextension=".docx", filetypes=[("Word Document","*.docx")],
            initialfile=f"Conservation_{reg_number.replace('/','_')}_{date.today()}.docx")
        if filename:
            doc.save(filename)
            messagebox.showinfo("Saved!",f"Conservation report saved!\n{filename}")

    btn_f = tk.Frame(win, bg="#f0f0f0")
    btn_f.pack(pady=6)
    tk.Button(btn_f, text="➕  Add Record", bg="#117A65", fg="white",
              width=18, font=("Arial",9,"bold"), command=add_record).pack(side="left", padx=4)
    tk.Button(btn_f, text="📝  Export to Word", bg="#2E86C1", fg="white",
              width=18, font=("Arial",9), command=export_conservation_word).pack(side="left", padx=4)
    tk.Button(btn_f, text="🗑  Delete", bg="#922B21", fg="white",
              width=12, command=delete_record).pack(side="left", padx=4)
    tk.Button(btn_f, text="🔄  Refresh", bg="#5F5E5A", fg="white",
              width=12, command=load_records).pack(side="left", padx=4)
    tk.Button(btn_f, text="✖  Close", bg="#5F5E5A", fg="white",
              width=10, command=win.destroy).pack(side="right", padx=4)
    load_records()


def open_location_history(artifact_id, reg_number, parent_win=None):
    """Show movement history and allow recording a new location change."""
    win = tk.Toplevel(parent_win)
    win.title(f"Location Movement History — {reg_number}")
    win.geometry("860x500")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text=f"📍  Location Movement Log — {reg_number}",
             font=("Arial",11,"bold"), bg="#784212", fg="white").pack(fill="x", pady=0)

    cols = ("ID","Moved Date","From Location","To Location",
            "From Rack","To Rack","From Box","To Box",
            "Moved By","Reason","Authorized By")
    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=8, pady=6)
    frame.grid_rowconfigure(0, weight=1); frame.grid_columnconfigure(0, weight=1)
    vsb = ttk.Scrollbar(frame, orient="vertical")
    hsb = ttk.Scrollbar(frame, orient="horizontal")
    tree = ttk.Treeview(frame, columns=cols, show="headings",
                        yscrollcommand=vsb.set, xscrollcommand=hsb.set, height=10)
    vsb.configure(command=tree.yview); hsb.configure(command=tree.xview)
    cw = {"ID":40,"Moved Date":90,"From Location":120,"To Location":120,
          "From Rack":80,"To Rack":80,"From Box":75,"To Box":75,
          "Moved By":100,"Reason":160,"Authorized By":110}
    for c in cols:
        tree.heading(c, text=c); tree.column(c, width=cw.get(c,90), stretch=False)
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns"); hsb.grid(row=1, column=0, sticky="ew")
    tree.tag_configure("odd", background="#FEF9E7"); tree.tag_configure("even", background="#FFFFFF")

    def load_moves():
        for r in tree.get_children(): tree.delete(r)
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("""SELECT id, moved_date, from_location, to_location,
                          from_rack, to_rack, from_box, to_box,
                          moved_by, reason, authorized_by
                          FROM location_movements WHERE artifact_id=? ORDER BY id DESC""",
                       (artifact_id,))
        for i, row in enumerate(cursor.fetchall()):
            tree.insert("", "end", values=row, tags=("odd" if i%2 else "even",))
        conn.close()

    def record_move():
        art = get_artifact_by_id(artifact_id)
        d = tk.Toplevel(win)
        d.title("Record Location Change")
        d.geometry("460x440")
        d.configure(bg="#f0f0f0")
        d.grab_set()
        tk.Label(d, text="Record Artifact Movement",
                 font=("Arial",11,"bold"), bg="#784212", fg="white").pack(fill="x", pady=6)
        cf = tk.Frame(d, bg="#f0f0f0"); cf.pack(fill="both", expand=True, padx=16, pady=8)
        LBOLD = ("Arial",9,"bold")
        fields = {}

        # Show current location
        cur_loc = f"{art['storage'] or '—'}  (Rack: {art['rack_number'] or '—'}, Box: {art['box_number'] or '—'})"
        tk.Label(cf, text=f"Current: {cur_loc}", bg="#EBF5FB", fg="#1A5276",
                 font=("Arial",9,"italic"), wraplength=400, justify="left").pack(fill="x", pady=(0,8), padx=2)

        def lrow(label, key, values=None, width=36):
            tk.Label(cf, text=label, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(4,1))
            fields[key] = tk.StringVar()
            if values:
                ttk.Combobox(cf, textvariable=fields[key], values=values, width=width).pack(fill="x")
            else:
                e = tk.Entry(cf, textvariable=fields[key], width=width+4)
                e.pack(fill="x"); add_context_menu(e)

        lrow("New Storage Location:", "to_location",
             values=_load_dd("dd_storages"))
        rack_frame = tk.Frame(cf, bg="#f0f0f0"); rack_frame.pack(fill="x", pady=(4,1))
        tk.Label(rack_frame, text="New Rack:", bg="#f0f0f0", font=LBOLD).pack(side="left")
        fields["to_rack"] = tk.StringVar()
        tk.Entry(rack_frame, textvariable=fields["to_rack"], width=10).pack(side="left", padx=4)
        tk.Label(rack_frame, text="  New Box:", bg="#f0f0f0", font=LBOLD).pack(side="left")
        fields["to_box"] = tk.StringVar()
        tk.Entry(rack_frame, textvariable=fields["to_box"], width=10).pack(side="left", padx=4)

        lrow("Reason for Move:", "reason",
             values=["Routine Reorganisation","Conservation Work","Loan/Transfer",
                     "Overflow","Inspection","Other"])
        lrow("Authorized By:", "authorized_by")

        fields["moved_date"] = tk.StringVar(value=str(date.today()))
        tk.Label(cf, text="Move Date:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(4,1))
        mdf = tk.Frame(cf, bg="#f0f0f0"); mdf.pack(fill="x")
        tk.Entry(mdf, textvariable=fields["moved_date"], width=18).pack(side="left")
        tk.Button(mdf, text="📅", command=lambda: pick_date(fields["moved_date"]),
                  bg="#854F0B", fg="white", width=4).pack(side="left", padx=4)

        def save_move():
            new_loc = fields["to_location"].get().strip()
            if not new_loc:
                messagebox.showwarning("Warning","Please enter new storage location.")
                return
            conn = get_connection()
            cursor = conn.cursor()
            cursor.execute("""INSERT INTO location_movements
                (artifact_id, reg_number, from_location, to_location,
                 from_rack, to_rack, from_box, to_box,
                 moved_by, moved_date, reason, authorized_by, created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (artifact_id, reg_number,
                 art['storage'] or "", new_loc,
                 art['rack_number'] or "", fields["to_rack"].get(),
                 art['box_number'] or "", fields["to_box"].get(),
                 current_user["username"], fields["moved_date"].get(),
                 fields["reason"].get(), fields["authorized_by"].get(),
                 datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            # Update artifact current location
            cursor.execute("""UPDATE artifacts SET storage=?, rack_number=?, box_number=?
                              WHERE id=?""",
                           (new_loc, fields["to_rack"].get(), fields["to_box"].get(), artifact_id))
            conn.commit(); conn.close()
            log_action("LOCATION_MOVE", f"{reg_number}: {art['storage']} → {new_loc}")
            load_moves(); d.destroy()
            messagebox.showinfo("Saved ✓","Location updated and movement recorded!")

        tk.Button(cf, text="📍  Record Movement", command=save_move,
                  bg="#784212", fg="white", font=("Arial",10,"bold"), width=22).pack(pady=10)

    btn_f = tk.Frame(win, bg="#f0f0f0"); btn_f.pack(pady=6)
    tk.Button(btn_f, text="📍  Record New Movement", bg="#784212", fg="white",
              width=22, font=("Arial",9,"bold"), command=record_move).pack(side="left", padx=4)
    tk.Button(btn_f, text="🔄  Refresh", bg="#5F5E5A", fg="white",
              width=12, command=load_moves).pack(side="left", padx=4)
    tk.Button(btn_f, text="✖  Close", bg="#5F5E5A", fg="white",
              width=10, command=win.destroy).pack(side="right", padx=4)
    load_moves()



# ══════════════════════════════════════════════════════════════════════════════
# CIDOC-CRM ISO 21127:2023 Export (JSON + XML)
# Maps internal DB columns → standard CIDOC-CRM property codes
# ══════════════════════════════════════════════════════════════════════════════

CIDOC_FIELD_MAP = {
    # Artifact identity
    "reg_number":       ("P1_is_identified_by",   "E42_Identifier"),
    "name_en":          ("P102_has_title",         "E35_Title"),
    "coin_type":        ("P41_classified",         "E55_Type"),
    "description":      ("P3_has_note",            "E62_String"),

    # Material & physical
    "material":         ("P45_consists_of",        "E57_Material"),
    "color":            ("P56_bears_feature",      "E26_Physical_Feature"),
    "munsell_color":    ("P56_bears_feature",      "E26_Physical_Feature.munsell"),
    "weight":           ("P43_has_dimension",      "E54_Dimension.weight"),
    "length_x":         ("P43_has_dimension",      "E54_Dimension.length"),
    "width_y":          ("P43_has_dimension",      "E54_Dimension.width"),
    "height_z":         ("P43_has_dimension",      "E54_Dimension.height"),
    "artifact_length":  ("P43_has_dimension",      "E54_Dimension.artifact_length"),
    "artifact_width":   ("P43_has_dimension",      "E54_Dimension.artifact_width"),
    "artifact_height":  ("P43_has_dimension",      "E54_Dimension.artifact_height"),
    "radius":           ("P43_has_dimension",      "E54_Dimension.radius"),
    "thickness":        ("P43_has_dimension",      "E54_Dimension.thickness"),
    "shape":            ("P32_used_general_technique", "E55_Type.shape"),

    # Condition & storage
    "condition":        ("P44_has_condition",      "E3_Condition_State"),
    "storage":          ("P55_has_current_location","E53_Place.storage"),
    "rack_number":      ("P55_has_current_location","E53_Place.rack"),
    "box_number":       ("P55_has_current_location","E53_Place.box"),

    # Provenance / excavation
    "excavation_site":  ("P7_took_place_at",       "E53_Place"),
    "site_code":        ("P87_is_identified_by",   "E42_Identifier.site_code"),
    "project":          ("P9_consists_of",         "E7_Activity.project"),
    "year_code":        ("P4_has_time-span",       "E52_Time-Span.year_code"),
    "year":             ("P4_has_time-span",       "E52_Time-Span.year"),
    "layer":            ("P53_has_former_or_current_location","E53_Place.layer"),
    "grid_ref":         ("P161_has_spatial_projection","E94_Space_Primitive.grid"),
    "found_date":       ("P4_has_time-span",       "E52_Time-Span.found_date"),
    "reg_date":         ("P4_has_time-span",       "E52_Time-Span.registration_date"),
    "permit_number":    ("P1_is_identified_by",    "E42_Identifier.permit"),
    "legal_status":     ("P104_is_subject_to",     "E30_Right.legal_status"),

    # GPS
    "gps_lat":          ("P168_place_is_defined_by","E94_Space_Primitive.latitude"),
    "gps_lon":          ("P168_place_is_defined_by","E94_Space_Primitive.longitude"),
    "altitude_m":       ("P168_place_is_defined_by","E94_Space_Primitive.altitude_m"),

    # People
    "researcher":       ("P14_carried_out_by",     "E21_Person.researcher"),
    "data_entry":       ("P94_has_created",        "E21_Person.data_entry"),
    "added_by":         ("P94_has_created",        "E21_Person.added_by"),
    "date_added":       ("P4_has_time-span",       "E52_Time-Span.date_added"),
    "quantity":         ("P57_has_number_of_parts","E60_Number"),
}


def artifact_to_cidoc_json(artifact_row):
    """
    Convert a single artifact (sqlite3.Row) to a CIDOC-CRM compliant JSON dict.
    Internal DB column names are preserved alongside the CRM mapping.
    """
    import json
    crm = {
        "@context": {
            "crm": "http://www.cidoc-crm.org/cidoc-crm/",
            "xsd":  "http://www.w3.org/2001/XMLSchema#",
            "system": "urn:lk:archaeology:artifacts:system#"
        },
        "@type":  "crm:E22_Human-Made_Object",
        "@id":    f"urn:lk:archaeology:artifact:{artifact_row['reg_number']}",
        "system:source_database": "Archaeological Artifacts Management System",
        "system:export_standard": "CIDOC-CRM ISO 21127:2023",
        "system:export_date":     datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        "crm:properties": {}
    }
    props = crm["crm:properties"]
    for db_col, (crm_prop, crm_type) in CIDOC_FIELD_MAP.items():
        try:
            val = artifact_row[db_col]
        except (IndexError, KeyError):
            continue
        if val is None or str(val).strip() == "" or str(val).strip() == "0":
            continue
        if crm_prop not in props:
            props[crm_prop] = []
        props[crm_prop].append({
            "@type":           crm_type,
            "@value":          str(val),
            "system:db_column": db_col
        })
    return crm


def artifact_to_cidoc_xml(artifact_row):
    """
    Convert a single artifact to CIDOC-CRM compliant XML string.
    """
    reg = str(artifact_row['reg_number']).replace("&","&amp;").replace("<","&lt;")
    lines = ['<?xml version="1.0" encoding="UTF-8"?>',
             '<crm:E22_Human-Made_Object',
             '  xmlns:crm="http://www.cidoc-crm.org/cidoc-crm/"',
             '  xmlns:xsd="http://www.w3.org/2001/XMLSchema#"',
             f'  xml:id="urn:lk:archaeology:artifact:{reg}">',
             f'  <!-- CIDOC-CRM ISO 21127:2023 | Export: '
             f'{datetime.now().strftime("%Y-%m-%dT%H:%M:%S")} -->']
    for db_col, (crm_prop, crm_type) in CIDOC_FIELD_MAP.items():
        try:
            val = artifact_row[db_col]
        except (IndexError, KeyError):
            continue
        if val is None or str(val).strip() == "" or str(val).strip() == "0":
            continue
        safe_val = str(val).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        lines.append(f'  <crm:{crm_prop} db_column="{db_col}">')
        lines.append(f'    <crm:{crm_type}>{safe_val}</crm:{crm_type}>')
        lines.append(f'  </crm:{crm_prop}>')
    lines.append('</crm:E22_Human-Made_Object>')
    return "\n".join(lines)


def export_cidoc_crm(parent_win=None):
    """
    GUI dialog to export artifacts to CIDOC-CRM JSON or XML.
    Allows filtering by site/year/project before export.
    """
    import json as _json

    dlg = tk.Toplevel(parent_win)
    dlg.title("CIDOC-CRM Export (ISO 21127:2023)")
    dlg.geometry("520x420")
    dlg.configure(bg="#f0f0f0")
    dlg.grab_set()

    tk.Label(dlg, text="📤  CIDOC-CRM Export — ISO 21127:2023",
             font=("Arial",11,"bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)
    tk.Label(dlg,
             text="Export artifact data mapped to international CIDOC-CRM properties.\n"
                  "Internal DB column names are preserved alongside CRM codes.",
             bg="#EBF5FB", fg="#1A5276", font=("Arial",8,"italic"),
             justify="left", wraplength=500).pack(fill="x", padx=10, pady=6)

    cf = tk.Frame(dlg, bg="#f0f0f0"); cf.pack(padx=14, pady=4, fill="x")
    LBOLD = ("Arial",9,"bold"); fv2 = {}

    def frow2(lbl, key, values, width=30):
        tk.Label(cf, text=lbl, bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
        fv2[key] = tk.StringVar(value="All")
        ttk.Combobox(cf, textvariable=fv2[key], values=values,
                     width=width).pack(fill="x")

    frow2("Filter — Year:", "year", ["All"]+[r[0] for r in
          get_connection().execute("SELECT DISTINCT year FROM artifacts WHERE year IS NOT NULL AND year!='' ORDER BY year").fetchall()])
    frow2("Filter — Site:", "site", ["All"]+[r[0] for r in
          get_connection().execute("SELECT DISTINCT excavation_site FROM artifacts WHERE excavation_site IS NOT NULL AND excavation_site!='' ORDER BY excavation_site").fetchall()])

    tk.Label(cf, text="Export Format:", bg="#f0f0f0", font=LBOLD, anchor="w").pack(fill="x", pady=(6,1))
    fmt_var = tk.StringVar(value="JSON")
    fmt_f = tk.Frame(cf, bg="#f0f0f0"); fmt_f.pack(fill="x")
    tk.Radiobutton(fmt_f, text="JSON  (CIDOC-CRM + system mapping)",
                   variable=fmt_var, value="JSON",
                   bg="#f0f0f0", font=("Arial",9,"bold"), fg="#1A5276",
                   selectcolor="#D6EAF8").pack(side="left", padx=4)
    tk.Radiobutton(fmt_f, text="XML",
                   variable=fmt_var, value="XML",
                   bg="#f0f0f0", font=("Arial",9,"bold"), fg="#117A65",
                   selectcolor="#D5F5E3").pack(side="left", padx=4)

    status_lbl = tk.Label(cf, text="", bg="#f0f0f0", font=("Arial",8,"italic"), fg="#555")
    status_lbl.pack(anchor="w", pady=(6,0))

    def do_export():
        conn = get_connection()
        conn.row_factory = sqlite3.Row
        cursor = conn.cursor()
        q = "SELECT * FROM artifacts WHERE 1=1"
        p = []
        if fv2["year"].get() != "All":
            q += " AND year=?"; p.append(fv2["year"].get())
        if fv2["site"].get() != "All":
            q += " AND excavation_site=?"; p.append(fv2["site"].get())
        cursor.execute(q, p)
        rows = cursor.fetchall()
        conn.close()

        if not rows:
            messagebox.showwarning("No Data","No records for selected filters."); return

        status_lbl.config(text=f"Preparing {len(rows)} records…")
        dlg.update()

        fmt = fmt_var.get()
        ext = ".json" if fmt == "JSON" else ".xml"
        filename = filedialog.asksaveasfilename(
            defaultextension=ext,
            filetypes=[(f"{fmt} Files", f"*{ext}"), ("All Files","*.*")],
            initialfile=f"artifacts_cidoc_{date.today()}{ext}")
        if not filename:
            status_lbl.config(text="Export cancelled."); return

        try:
            if fmt == "JSON":
                import json as _json2
                export_data = {
                    "cidoc_crm_version": "7.1.3",
                    "iso_standard":      "ISO 21127:2023",
                    "export_system":     "Archaeological Artifacts Management System",
                    "export_date":       datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
                    "exported_by":       current_user["username"],
                    "total_records":     len(rows),
                    "filters": {
                        "year": fv2["year"].get(),
                        "excavation_site": fv2["site"].get()
                    },
                    "field_mapping": {
                        db_col: {"crm_property": crm_prop, "crm_type": crm_type}
                        for db_col, (crm_prop, crm_type) in CIDOC_FIELD_MAP.items()
                    },
                    "artifacts": [artifact_to_cidoc_json(r) for r in rows]
                }
                with open(filename, "w", encoding="utf-8") as f:
                    _json2.dump(export_data, f, ensure_ascii=False, indent=2)
            else:
                lines = ['<?xml version="1.0" encoding="UTF-8"?>',
                         '<crm:CRM_Dataset',
                         '  xmlns:crm="http://www.cidoc-crm.org/cidoc-crm/"',
                         '  cidoc_crm_version="7.1.3"',
                         '  iso_standard="ISO 21127:2023"',
                         f'  export_date="{datetime.now().strftime("%Y-%m-%dT%H:%M:%S")}"',
                         f'  exported_by="{current_user["username"]}"',
                         f'  total_records="{len(rows)}">']
                for row in rows:
                    lines.append(artifact_to_cidoc_xml(row))
                lines.append('</crm:CRM_Dataset>')
                with open(filename, "w", encoding="utf-8") as f:
                    f.write("\n".join(lines))

            log_action("CIDOC_EXPORT",
                       f"{fmt} | {len(rows)} records | {os.path.basename(filename)}")
            status_lbl.config(text=f"✅ Exported {len(rows)} records.")
            messagebox.showinfo("✅ Export Complete",
                f"CIDOC-CRM {fmt} export saved!\n{filename}\n\n"
                f"Records: {len(rows)}\n"
                f"Standard: ISO 21127:2023\n\n"
                f"Mapped fields: {len(CIDOC_FIELD_MAP)}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))
            status_lbl.config(text=f"❌ Error: {e}")

    btn_f = tk.Frame(dlg, bg="#f0f0f0"); btn_f.pack(pady=12)
    tk.Button(btn_f, text="📤  Export", bg="#1A5276", fg="white",
              font=("Arial",10,"bold"), width=16, command=do_export).pack(side="left", padx=6)
    tk.Button(btn_f, text="✖  Close", bg="#5F5E5A", fg="white",
              width=10, command=dlg.destroy).pack(side="left", padx=6)
    dlg.bind("<Escape>", lambda e: dlg.destroy())


init_database()
show_login()