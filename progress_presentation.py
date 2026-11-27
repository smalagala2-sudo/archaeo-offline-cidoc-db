"""
Progress Presentation Generator.

Builds a periodic (monthly / custom range / yearly / all-time) progress
report for the Archaeological Artifacts Management System, as a
PowerPoint (.pptx) and/or PDF, including summary statistics, charts
(materials, types, sites, monthly trend) and a photo gallery drawn from
the artifact_media table.

Dependency-injected (get_connection / log_action / current_user / paths)
so it has no direct coupling to app.py internals — avoids circular imports.

Usage from app.py:

    try:
        from progress_presentation import add_progress_presentation_tab
    except Exception:
        add_progress_presentation_tab = None
    ...
    if add_progress_presentation_tab is not None:
        add_progress_presentation_tab(notebook, get_connection, log_action,
                                       current_user, DATA_FOLDER, APP_ROOT)
"""

import os
import sys
import random
import tempfile
import calendar
import subprocess
from datetime import datetime, date

import tkinter as tk
from tkinter import ttk, messagebox

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors as rl_colors
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph,
                                 Spacer, Image as RLImage, PageBreak)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch

try:
    from PIL import Image as PilImage
    HAS_PIL = True
except Exception:
    HAS_PIL = False


NAVY = "#1A5276"
GREEN = "#27AE60"
RED = "#C0392B"
GOLD = "#B7950B"
GREY_BG = "#ECF0F1"

MONTH_NAMES = [calendar.month_name[i] for i in range(1, 13)]


# ------------------------------------------------------------------ data --
def get_available_years(get_connection):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""SELECT DISTINCT substr(date_added,1,4) FROM artifacts
                   WHERE date_added IS NOT NULL AND TRIM(date_added) != ''""")
    years = sorted({r[0] for r in cur.fetchall() if r[0] and r[0].isdigit()}, reverse=True)
    conn.close()
    if not years:
        years = [str(datetime.now().year)]
    return years


def build_period_filter(mode, year=None, month_idx=None, from_date=None, to_date=None):
    """Returns (label, where_sql, params) for filtering artifacts.date_added."""
    if mode == "month":
        month_num = f"{month_idx:02d}"
        label = f"{MONTH_NAMES[month_idx-1]} {year}"
        return label, "date_added LIKE ?", [f"{year}-{month_num}%"]
    elif mode == "year":
        label = f"Year {year}"
        return label, "date_added LIKE ?", [f"{year}%"]
    elif mode == "range":
        label = f"{from_date} to {to_date}"
        return label, "date_added BETWEEN ? AND ?", [from_date, to_date]
    else:  # all
        return "All Time", "1=1", []


def _top_counts(cur, where_sql, params, column, top_n=8):
    cur.execute(f"""SELECT {column}, COUNT(*) FROM artifacts
                    WHERE {where_sql} AND {column} IS NOT NULL AND TRIM({column}) != ''
                    GROUP BY {column} ORDER BY COUNT(*) DESC LIMIT ?""", params + [top_n])
    return cur.fetchall()


def gather_period_stats(get_connection, where_sql, params):
    conn = get_connection()
    cur = conn.cursor()

    cur.execute(f"SELECT COUNT(*) FROM artifacts WHERE {where_sql}", params)
    total = cur.fetchone()[0]

    by_material = _top_counts(cur, where_sql, params, "material")
    by_type = _top_counts(cur, where_sql, params, "coin_type")
    by_site = _top_counts(cur, where_sql, params, "excavation_site")
    by_project = _top_counts(cur, where_sql, params, "project")

    cur.execute(f"""SELECT substr(date_added,1,7) as ym, COUNT(*) FROM artifacts
                    WHERE {where_sql} AND date_added IS NOT NULL AND TRIM(date_added) != ''
                    GROUP BY ym ORDER BY ym ASC""", params)
    monthly_trend = cur.fetchall()

    cur.execute(f"""SELECT COUNT(DISTINCT excavation_site) FROM artifacts
                    WHERE {where_sql} AND excavation_site IS NOT NULL AND TRIM(excavation_site) != ''""",
                params)
    n_sites = cur.fetchone()[0]

    conn.close()
    return {
        "total": total,
        "by_material": by_material,
        "by_type": by_type,
        "by_site": by_site,
        "by_project": by_project,
        "monthly_trend": monthly_trend,
        "n_sites": n_sites,
    }


def _resolve_photo_path(file_path, data_folder):
    """Resolve a stored media path, which may be an absolute path from a
    different machine/OS (e.g. Windows 'D:\\...' paths). Falls back to
    <data_folder>/media/<filename> using an OS-independent basename split,
    since os.path.basename() won't split on backslashes on Linux/Mac."""
    if not file_path:
        return None
    if os.path.exists(file_path):
        return file_path
    filename = file_path.replace("\\", "/").rsplit("/", 1)[-1]
    candidate = os.path.join(data_folder, "media", filename)
    if os.path.exists(candidate):
        return candidate
    return None


def gather_sample_photos(get_connection, where_sql, params, data_folder, limit=6):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute(f"""SELECT am.file_path, am.caption, a.reg_number, a.name_en
                    FROM artifact_media am
                    JOIN artifacts a ON a.id = am.artifact_id
                    WHERE {where_sql}""", params)
    rows = cur.fetchall()
    conn.close()

    random.shuffle(rows)
    photos = []
    for file_path, caption, reg, name in rows:
        resolved = _resolve_photo_path(file_path, data_folder)
        if resolved:
            photos.append({"path": resolved, "caption": caption or name or reg or ""})
        if len(photos) >= limit:
            break

    if not photos:
        # fall back to any photos at all, regardless of the period,
        # so the presentation is never empty of imagery
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""SELECT am.file_path, am.caption, a.reg_number, a.name_en
                       FROM artifact_media am JOIN artifacts a ON a.id = am.artifact_id
                       ORDER BY am.id DESC LIMIT 40""")
        rows = cur.fetchall()
        conn.close()
        random.shuffle(rows)
        for file_path, caption, reg, name in rows:
            resolved = _resolve_photo_path(file_path, data_folder)
            if resolved:
                photos.append({"path": resolved, "caption": caption or name or reg or ""})
            if len(photos) >= limit:
                break
    return photos


# ---------------------------------------------------------------- charts --
def _save_fig(fig, tmp_dir):
    path = os.path.join(tmp_dir, f"chart_{random.randint(100000,999999)}.png")
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return path


def make_bar_chart(pairs, title, color, tmp_dir, ylabel="Count"):
    if not pairs:
        return None
    labels = [str(k)[:18] for k, v in pairs]
    values = [v for k, v in pairs]
    fig, ax = plt.subplots(figsize=(7, 3.8))
    ax.bar(labels, values, color=color)
    ax.set_title(title, fontsize=12, fontweight="bold")
    ax.set_ylabel(ylabel)
    ax.tick_params(axis="x", rotation=32, labelsize=8)
    for lbl in ax.get_xticklabels():
        lbl.set_ha("right")
    fig.tight_layout()
    return _save_fig(fig, tmp_dir)


def make_trend_chart(monthly_trend, tmp_dir, title="Monthly Progress Trend"):
    if not monthly_trend or len(monthly_trend) < 2:
        return None
    months = [m for m, c in monthly_trend]
    counts = [c for m, c in monthly_trend]
    fig, ax = plt.subplots(figsize=(8.5, 3.8))
    ax.plot(range(len(months)), counts, marker="o", color=NAVY, linewidth=2)
    ax.fill_between(range(len(months)), counts, alpha=0.15, color=NAVY)
    ax.set_xticks(range(len(months)))
    ax.set_xticklabels(months, rotation=35, ha="right", fontsize=8)
    ax.set_title(title, fontsize=12, fontweight="bold")
    ax.set_ylabel("Artifacts Registered")
    fig.tight_layout()
    return _save_fig(fig, tmp_dir)


# ----------------------------------------------------------------- PPTX --
def build_pptx(period_label, stats, photos, chart_paths, output_path,
                prepared_by="Sameera Malagala, Archaeology Officer",
                org_name="Central Cultural Fund — Archaeological Artifacts Management System"):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def add_title_bar(slide, text, bg=NAVY):
        rect = slide.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(1.1))
        rect.fill.solid()
        rect.fill.fore_color.rgb = RGBColor.from_string(bg.lstrip("#"))
        rect.line.fill.background()
        tf = rect.text_frame
        tf.text = text
        p = tf.paragraphs[0]
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = RGBColor.from_string("FFFFFF")
        p.alignment = PP_ALIGN.LEFT
        tf.margin_left = Inches(0.4)
        return rect

    # ---- Title slide ----
    slide = prs.slides.add_slide(blank)
    bg = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor.from_string(NAVY.lstrip("#"))
    bg.line.fill.background()

    box = slide.shapes.add_textbox(Inches(1), Inches(2.3), Inches(11.3), Inches(1.5))
    tf = box.text_frame
    tf.text = "Progress Report"
    tf.paragraphs[0].font.size = Pt(48)
    tf.paragraphs[0].font.bold = True
    tf.paragraphs[0].font.color.rgb = RGBColor.from_string("FFFFFF")

    box2 = slide.shapes.add_textbox(Inches(1), Inches(3.6), Inches(11.3), Inches(0.8))
    tf2 = box2.text_frame
    tf2.text = period_label
    tf2.paragraphs[0].font.size = Pt(26)
    tf2.paragraphs[0].font.color.rgb = RGBColor.from_string("D6EAF8")

    box3 = slide.shapes.add_textbox(Inches(1), Inches(6.3), Inches(11.3), Inches(1.0))
    tf3 = box3.text_frame
    tf3.text = org_name
    tf3.paragraphs[0].font.size = Pt(14)
    tf3.paragraphs[0].font.color.rgb = RGBColor.from_string("AED6F1")
    p2 = tf3.add_paragraph()
    p2.text = f"Prepared by: {prepared_by}   |   Generated: {datetime.now().strftime('%Y-%m-%d')}"
    p2.font.size = Pt(12)
    p2.font.color.rgb = RGBColor.from_string("AED6F1")

    # ---- Summary slide ----
    slide = prs.slides.add_slide(blank)
    add_title_bar(slide, "Summary")
    stats_lines = [
        f"Total artifacts registered: {stats['total']}",
        f"Excavation sites active in this period: {stats['n_sites']}",
        f"Materials recorded: {len(stats['by_material'])}",
        f"Artifact types recorded: {len(stats['by_type'])}",
        f"Projects active in this period: {len(stats['by_project'])}",
    ]
    box = slide.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11.5), Inches(4.5))
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(stats_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"•  {line}"
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor.from_string("1C2833")
        p.space_after = Pt(14)

    if stats["by_site"]:
        p = tf.add_paragraph()
        p.text = "\nTop excavation sites:"
        p.font.size = Pt(18)
        p.font.bold = True
        for site, cnt in stats["by_site"][:5]:
            p2 = tf.add_paragraph()
            p2.text = f"   {site} — {cnt} artifacts"
            p2.font.size = Pt(16)

    # ---- chart slides ----
    chart_titles = {
        "material": "Artifacts by Material",
        "type": "Artifacts by Type",
        "site": "Artifacts by Excavation Site",
        "trend": "Monthly Progress Trend",
    }
    for key, path in chart_paths.items():
        if not path:
            continue
        slide = prs.slides.add_slide(blank)
        add_title_bar(slide, chart_titles.get(key, key.title()))
        slide.shapes.add_picture(path, Inches(0.9), Inches(1.4), width=Inches(11.5))

    # ---- photo gallery ----
    if photos:
        slide = prs.slides.add_slide(blank)
        add_title_bar(slide, "Field Photographs")
        cols, rows_ = 3, 2
        cell_w = Inches(3.9)
        cell_h = Inches(2.7)
        start_x, start_y = Inches(0.5), Inches(1.4)
        for i, ph in enumerate(photos[: cols * rows_]):
            col = i % cols
            row = i // cols
            x = start_x + col * (cell_w + Inches(0.15))
            y = start_y + row * (cell_h + Inches(0.35))
            try:
                if HAS_PIL:
                    img = PilImage.open(ph["path"])
                    iw, ih = img.size
                    ratio = min(cell_w / Emu(iw * 9525), cell_h / Emu(ih * 9525))
                slide.shapes.add_picture(ph["path"], x, y, width=cell_w, height=Inches(2.3))
                cap = slide.shapes.add_textbox(x, y + Inches(2.3), cell_w, Inches(0.4))
                cap.text_frame.text = str(ph["caption"])[:60]
                cap.text_frame.paragraphs[0].font.size = Pt(10)
            except Exception:
                continue

    prs.save(output_path)
    return output_path


# ------------------------------------------------------------------ PDF --
def build_pdf(period_label, stats, photos, chart_paths, output_path,
              prepared_by="Sameera Malagala, Archaeology Officer",
              org_name="Central Cultural Fund — Archaeological Artifacts Management System"):
    doc = SimpleDocTemplate(output_path, pagesize=landscape(A4),
                             topMargin=0.5 * inch, bottomMargin=0.5 * inch)
    story = []
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle("PPTitle", parent=styles["Heading1"], fontSize=24,
                                  textColor=rl_colors.HexColor("#1a1a1a"), spaceAfter=6, alignment=1)
    sub_style = ParagraphStyle("PPSub", parent=styles["Normal"], fontSize=12,
                                textColor=rl_colors.HexColor("#5F6A6A"), alignment=1, spaceAfter=14)
    heading_style = ParagraphStyle("PPHeading", parent=styles["Heading2"], fontSize=14,
                                    textColor=rl_colors.HexColor("#2c3e50"), spaceAfter=10, spaceBefore=10)

    story.append(Paragraph(f"Progress Report — {period_label}", title_style))
    story.append(Paragraph(f"{org_name}<br/>Prepared by: {prepared_by} &nbsp;|&nbsp; "
                            f"Generated: {datetime.now().strftime('%Y-%m-%d')}", sub_style))

    story.append(Paragraph("Summary", heading_style))
    summary_data = [
        ["Total Artifacts Registered", str(stats["total"])],
        ["Active Excavation Sites", str(stats["n_sites"])],
        ["Materials Recorded", str(len(stats["by_material"]))],
        ["Artifact Types Recorded", str(len(stats["by_type"]))],
    ]
    t = Table(summary_data, colWidths=[3.5 * inch, 2 * inch])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#ecf0f1")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("GRID", (0, 0), (-1, -1), 1, rl_colors.grey),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t)
    story.append(Spacer(1, 0.2 * inch))

    def add_top_table(title, pairs, color_hex):
        if not pairs:
            return
        story.append(Paragraph(title, heading_style))
        data = [["Name", "Count"]] + [[str(k)[:40], str(v)] for k, v in pairs]
        tab = Table(data, colWidths=[4.5 * inch, 1.5 * inch])
        tab.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(color_hex)),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.whitesmoke),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("GRID", (0, 0), (-1, -1), 1, rl_colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [rl_colors.white, rl_colors.HexColor("#ecf0f1")]),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story.append(tab)
        story.append(Spacer(1, 0.15 * inch))

    add_top_table("Top Materials", stats["by_material"], "#3498db")
    add_top_table("Top Artifact Types", stats["by_type"], "#27ae60")
    add_top_table("Top Excavation Sites", stats["by_site"], "#B7950B")

    for key, path in chart_paths.items():
        if not path:
            continue
        story.append(PageBreak())
        story.append(Paragraph(key.title(), heading_style))
        story.append(RLImage(path, width=9.5 * inch, height=4.3 * inch))

    if photos:
        story.append(PageBreak())
        story.append(Paragraph("Field Photographs", heading_style))
        cells = []
        row = []
        for i, ph in enumerate(photos[:6]):
            try:
                img = RLImage(ph["path"], width=3.0 * inch, height=2.2 * inch)
                row.append(img)
            except Exception:
                row.append(Paragraph("[photo error]", styles["Normal"]))
            if len(row) == 3:
                cells.append(row)
                row = []
        if row:
            while len(row) < 3:
                row.append(Paragraph("", styles["Normal"]))
            cells.append(row)
        if cells:
            photo_table = Table(cells, colWidths=[3.2 * inch] * 3)
            photo_table.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
            story.append(photo_table)

    doc.build(story)
    return output_path


# ---------------------------------------------------------------- UI --
class ProgressPresentationFrame(tk.Frame):
    def __init__(self, master, get_connection, log_action, current_user,
                 data_folder, app_root, **kw):
        super().__init__(master, bg="#f0f0f0", **kw)
        self.get_connection = get_connection
        self.log_action = log_action
        self.current_user = current_user
        self.data_folder = data_folder
        self.app_root = app_root
        self.output_dir = os.path.join(app_root, "reports", "progress")
        os.makedirs(self.output_dir, exist_ok=True)

        self.years = get_available_years(get_connection)
        cur_year = str(datetime.now().year)
        if cur_year not in self.years:
            self.years.insert(0, cur_year)

        self.mode_var = tk.StringVar(value="month")
        self.year_var = tk.StringVar(value=self.years[0])
        self.month_var = tk.StringVar(value=MONTH_NAMES[datetime.now().month - 1])
        self.range_year_var = tk.StringVar(value=self.years[0])
        self.from_var = tk.StringVar(value=f"{self.years[0]}-01-01")
        self.to_var = tk.StringVar(value=date.today().isoformat())
        self.photo_count_var = tk.IntVar(value=6)
        self.make_pptx_var = tk.BooleanVar(value=True)
        self.make_pdf_var = tk.BooleanVar(value=True)

        self._build_ui()

    def _build_ui(self):
        tk.Label(self, text="Progress Presentation Generator",
                 font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x")
        tk.Label(self, text="Generate a monthly / multi-month / yearly / all-time progress "
                             "report with statistics, charts and field photographs.",
                 font=("Arial", 8, "italic"), bg="#EBF5FB", fg="#1A5276").pack(fill="x")

        body = tk.Frame(self, bg="#f0f0f0")
        body.pack(fill="both", expand=True, padx=10, pady=8)

        period_f = tk.LabelFrame(body, text="  📅 Time Period  ", bg="#f0f0f0",
                                  font=("Arial", 9, "bold"), fg="#1A5276")
        period_f.pack(fill="x", pady=(0, 8))

        modes = [("month", "Monthly"), ("range", "Custom Range (multi-month)"),
                 ("year", "Yearly"), ("all", "All Time")]
        mode_bar = tk.Frame(period_f, bg="#f0f0f0")
        mode_bar.pack(fill="x", padx=6, pady=4)
        for val, txt in modes:
            tk.Radiobutton(mode_bar, text=txt, variable=self.mode_var, value=val,
                           bg="#f0f0f0", command=self._on_mode_change).pack(side="left", padx=6)

        self.month_ctrl = tk.Frame(period_f, bg="#f0f0f0")
        tk.Label(self.month_ctrl, text="Month:", bg="#f0f0f0").pack(side="left", padx=(6, 2))
        ttk.Combobox(self.month_ctrl, textvariable=self.month_var, values=MONTH_NAMES,
                     state="readonly", width=12).pack(side="left", padx=2)
        tk.Label(self.month_ctrl, text="Year:", bg="#f0f0f0").pack(side="left", padx=(10, 2))
        ttk.Combobox(self.month_ctrl, textvariable=self.year_var, values=self.years,
                     state="readonly", width=8).pack(side="left", padx=2)

        self.range_ctrl = tk.Frame(period_f, bg="#f0f0f0")
        tk.Label(self.range_ctrl, text="From (YYYY-MM-DD):", bg="#f0f0f0").pack(side="left", padx=(6, 2))
        tk.Entry(self.range_ctrl, textvariable=self.from_var, width=12).pack(side="left", padx=2)
        tk.Label(self.range_ctrl, text="To:", bg="#f0f0f0").pack(side="left", padx=(10, 2))
        tk.Entry(self.range_ctrl, textvariable=self.to_var, width=12).pack(side="left", padx=2)

        self.year_ctrl = tk.Frame(period_f, bg="#f0f0f0")
        tk.Label(self.year_ctrl, text="Year:", bg="#f0f0f0").pack(side="left", padx=(6, 2))
        ttk.Combobox(self.year_ctrl, textvariable=self.range_year_var, values=self.years,
                     state="readonly", width=8).pack(side="left", padx=2)

        opts_f = tk.LabelFrame(body, text="  ⚙ Output Options  ", bg="#f0f0f0",
                                font=("Arial", 9, "bold"), fg="#1A5276")
        opts_f.pack(fill="x", pady=(0, 8))
        tk.Checkbutton(opts_f, text="PowerPoint (.pptx)", variable=self.make_pptx_var,
                       bg="#f0f0f0").pack(side="left", padx=8, pady=4)
        tk.Checkbutton(opts_f, text="PDF report", variable=self.make_pdf_var,
                       bg="#f0f0f0").pack(side="left", padx=8, pady=4)
        tk.Label(opts_f, text="Photos to include:", bg="#f0f0f0").pack(side="left", padx=(20, 2))
        tk.Spinbox(opts_f, from_=0, to=12, textvariable=self.photo_count_var, width=5).pack(side="left")

        tk.Button(body, text="▶  Generate Progress Presentation", bg="#27AE60", fg="white",
                  font=("Arial", 10, "bold"), command=self.generate).pack(pady=6)

        self.log_text = tk.Text(body, height=12, bg="#1C2833", fg="#ECF0F1",
                                font=("Courier", 9), wrap="word", state="disabled")
        self.log_text.pack(fill="both", expand=True, pady=(4, 0))

        self._on_mode_change()

    def _on_mode_change(self):
        for w in (self.month_ctrl, self.range_ctrl, self.year_ctrl):
            w.pack_forget()
        mode = self.mode_var.get()
        if mode == "month":
            self.month_ctrl.pack(fill="x", pady=(0, 4))
        elif mode == "range":
            self.range_ctrl.pack(fill="x", pady=(0, 4))
        elif mode == "year":
            self.year_ctrl.pack(fill="x", pady=(0, 4))

    def _log(self, msg):
        self.log_text.config(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.config(state="disabled")
        self.update_idletasks()

    def generate(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

        mode = self.mode_var.get()
        try:
            if mode == "month":
                month_idx = MONTH_NAMES.index(self.month_var.get()) + 1
                label, where_sql, params = build_period_filter(
                    "month", year=self.year_var.get(), month_idx=month_idx)
            elif mode == "range":
                label, where_sql, params = build_period_filter(
                    "range", from_date=self.from_var.get().strip(), to_date=self.to_var.get().strip())
            elif mode == "year":
                label, where_sql, params = build_period_filter("year", year=self.range_year_var.get())
            else:
                label, where_sql, params = build_period_filter("all")
        except Exception as e:
            messagebox.showerror("Progress Presentation", f"Invalid period: {e}")
            return

        if not self.make_pptx_var.get() and not self.make_pdf_var.get():
            messagebox.showwarning("Progress Presentation", "Select at least one output format.")
            return

        self._log(f"▶ Period: {label}")
        self._log("▶ Gathering statistics...")
        try:
            stats = gather_period_stats(self.get_connection, where_sql, params)
        except Exception as e:
            self._log(f"❌ Error gathering statistics: {e}")
            messagebox.showerror("Progress Presentation", str(e))
            return

        if stats["total"] == 0:
            self._log("⚠ No artifacts found for this period.")
            if not messagebox.askyesno("No Data",
                                        "No artifacts were registered in this period.\n"
                                        "Generate the presentation anyway (charts/photos "
                                        "will fall back to overall data)?"):
                return

        self._log(f"   Total artifacts: {stats['total']}")
        self._log("▶ Building charts...")
        tmp_dir = tempfile.mkdtemp(prefix="progress_charts_")
        chart_paths = {
            "material": make_bar_chart(stats["by_material"], "Artifacts by Material", "#3498db", tmp_dir),
            "type": make_bar_chart(stats["by_type"], "Artifacts by Type", "#27ae60", tmp_dir),
            "site": make_bar_chart(stats["by_site"], "Artifacts by Excavation Site", "#B7950B", tmp_dir),
            "trend": make_trend_chart(stats["monthly_trend"], tmp_dir),
        }
        for k, v in chart_paths.items():
            self._log(f"   {'✅' if v else '—'} {k} chart")

        n_photos = self.photo_count_var.get()
        photos = []
        if n_photos > 0:
            self._log("▶ Selecting photographs...")
            photos = gather_sample_photos(self.get_connection, where_sql, params,
                                           self.data_folder, limit=n_photos)
            self._log(f"   {len(photos)} photo(s) selected")

        safe_label = "".join(c if c.isalnum() or c in "-_ " else "_" for c in label).strip().replace(" ", "_")
        prepared_by = f"{self.current_user.get('username','')} — Archaeology Officer, CCF"
        outputs = []

        if self.make_pptx_var.get():
            self._log("▶ Building PowerPoint...")
            try:
                pptx_path = os.path.join(self.output_dir, f"Progress_{safe_label}.pptx")
                build_pptx(label, stats, photos, chart_paths, pptx_path, prepared_by=prepared_by)
                outputs.append(pptx_path)
                self._log(f"   ✅ {pptx_path}")
            except Exception as e:
                self._log(f"   ❌ PowerPoint error: {e}")

        if self.make_pdf_var.get():
            self._log("▶ Building PDF...")
            try:
                pdf_path = os.path.join(self.output_dir, f"Progress_{safe_label}.pdf")
                build_pdf(label, stats, photos, chart_paths, pdf_path, prepared_by=prepared_by)
                outputs.append(pdf_path)
                self._log(f"   ✅ {pdf_path}")
            except Exception as e:
                self._log(f"   ❌ PDF error: {e}")

        self.log_action("PROGRESS_PRESENTATION_GENERATED", f"{label}: {', '.join(outputs)}")

        if outputs:
            self._log("\n✅ Done.")
            if messagebox.askyesno("Progress Presentation",
                                    f"Generated {len(outputs)} file(s) in:\n{self.output_dir}\n\n"
                                    "Open the folder now?"):
                self._open_folder(self.output_dir)
        else:
            self._log("\n❌ No files were generated — see errors above.")

    def _open_folder(self, path):
        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception:
            pass


def add_progress_presentation_tab(notebook, get_connection, log_action, current_user,
                                   data_folder, app_root):
    frame = ProgressPresentationFrame(notebook, get_connection, log_action, current_user,
                                       data_folder, app_root)
    notebook.add(frame, text=" 📊 Progress Presentation ")
    return frame
