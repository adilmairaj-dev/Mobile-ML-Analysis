"""
Build Mobile_Sales_Data_Analysis.pptx (14 slides)
Mirrors the clean academic layout of Fast_Food_Nutrition_Data_Analysis.pptx:
- Slide 1: Title Slide
- Slide 2: Describe the Dataset
- Slide 3: Visualising the Components & Methodology
- Slides 4-13: Questions 1-10 (Elaboration + Python Code + Output Table + Visualization PNG)
- Slide 14: Key Takeaways & Conclusion
"""

from pathlib import Path
import sys

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
VIZ_DIR = PROJECT_ROOT / "visualization"
OUT_PPTX = SCRIPT_DIR / "Mobile_Sales_Data_Analysis.pptx"

sys.path.insert(0, str(PROJECT_ROOT / "analysis"))
from analysis import (  # noqa: E402
    DATASET_PATH,
    answer_q1,
    answer_q2,
    answer_q3,
    answer_q4,
    answer_q5,
    answer_q6,
    answer_q7,
    answer_q8,
    answer_q9,
    answer_q10,
    clean_dataset,
    load_dataset,
)

# ---------------------------------------------------------------------------
# Theme Colors & Fonts
# ---------------------------------------------------------------------------
BG_CREAM = RGBColor(0xF7, 0xF7, 0xF2)
SAGE_GREEN = RGBColor(0x6F, 0x9D, 0x7E)
SAGE_DARK = RGBColor(0x4E, 0x7E, 0x5D)
SAGE_TINT = RGBColor(0xE6, 0xED, 0xE6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ROW_ALT = RGBColor(0xEF, 0xF3, 0xEE)
DARK_SLATE = RGBColor(0x1B, 0x21, 0x26)
TEXT_DARK = RGBColor(0x24, 0x29, 0x2F)
TEXT_MUTED = RGBColor(0x5A, 0x62, 0x5C)
RED_HEADER = RGBColor(0xB5, 0x1A, 0x1A)
CODE_TEXT = RGBColor(0xE6, 0xED, 0xF3)
BORDER_LIGHT = RGBColor(0xD8, 0xDF, 0xD8)

FONT_MAIN = "Calibri"
FONT_CODE = "Consolas"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


# ---------------------------------------------------------------------------
# XML Helpers for crisp card shadows and table styling
# ---------------------------------------------------------------------------
def add_drop_shadow(shape, blur_pt: float = 6.0, dist_pt: float = 2.0, alpha_pct: int = 16) -> None:
    spPr = shape._element.spPr
    effectLst = spPr.find(qn("a:effectLst"))
    if effectLst is not None:
        spPr.remove(effectLst)
    blur = int(blur_pt * 12700)
    dist = int(dist_pt * 12700)
    alpha = int(alpha_pct * 1000)
    xml = (
        f'<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'  <a:outerShdw blurRad="{blur}" dist="{dist}" dir="5400000" algn="tl" rotWithShape="0">'
        f'    <a:srgbClr val="000000"><a:alpha val="{alpha}"/></a:srgbClr>'
        f'  </a:outerShdw>'
        f'</a:effectLst>'
    )
    spPr.append(parse_xml(xml))


def set_cell_borders(cell, color_hex: str = "E2E7E2", width_emu: int = 6350) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        existing = tcPr.find(qn(tag))
        if existing is not None:
            tcPr.remove(existing)
        ln = parse_xml(
            f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="{width_emu}">'
            f'  <a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
            f'</{tag}>'
        )
        tcPr.append(ln)


def set_cell_margins(cell, top=0.03, bottom=0.03, left=0.07, right=0.07) -> None:
    cell.margin_top = Inches(top)
    cell.margin_bottom = Inches(bottom)
    cell.margin_left = Inches(left)
    cell.margin_right = Inches(right)


def set_slide_bg(slide, color: RGBColor = BG_CREAM) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_decor_donut(slide) -> None:
    donut = slide.shapes.add_shape(
        MSO_SHAPE.DONUT,
        Inches(11.65), Inches(-0.95), Inches(2.65), Inches(2.65)
    )
    donut.fill.solid()
    donut.fill.fore_color.rgb = SAGE_GREEN
    donut.line.fill.background()
    donut.adjustments[0] = 0.27
    add_drop_shadow(donut, blur_pt=7.0, dist_pt=2.5, alpha_pct=18)


def add_bottom_strip(slide) -> None:
    strip = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(7.36), SLIDE_W, Inches(0.14)
    )
    strip.fill.solid()
    strip.fill.fore_color.rgb = SAGE_GREEN
    strip.line.fill.background()


def add_footer(slide, page_num: int, total_pages: int = 14) -> None:
    tb_l = slide.shapes.add_textbox(Inches(0.55), Inches(7.08), Inches(9.5), Inches(0.28))
    tf_l = tb_l.text_frame
    tf_l.word_wrap = True
    p_l = tf_l.paragraphs[0]
    r_l = p_l.add_run()
    r_l.text = "Mobile Sales Data Analysis  |  Mobile_Dataset.xlsx  |  github.com/adilmairaj-dev/Mobile-ML-Analysis"
    r_l.font.name = FONT_MAIN
    r_l.font.size = Pt(9.5)
    r_l.font.color.rgb = TEXT_MUTED

    tb_r = slide.shapes.add_textbox(Inches(11.8), Inches(7.08), Inches(0.98), Inches(0.28))
    tf_r = tb_r.text_frame
    p_r = tf_r.paragraphs[0]
    p_r.alignment = PP_ALIGN.RIGHT
    r_r = p_r.add_run()
    r_r.text = f"{page_num} / {total_pages}"
    r_r.font.name = FONT_MAIN
    r_r.font.size = Pt(10)
    r_r.font.bold = True
    r_r.font.color.rgb = TEXT_DARK


def add_rounded_card(slide, x, y, w, h, fill_color=WHITE, shadow=True, radius=0.04):
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    card.adjustments[0] = radius
    card.fill.solid()
    card.fill.fore_color.rgb = fill_color
    card.line.color.rgb = BORDER_LIGHT
    card.line.width = Pt(0.5)
    if shadow:
        add_drop_shadow(card)
    return card


def add_textbox(slide, x, y, w, h, text="", font_size=12, bold=False, italic=False,
                color=TEXT_DARK, font_name=FONT_MAIN, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.name = font_name
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    return tb


def add_bullets(slide, x, y, w, h, bullets, font_size=10.5, space_after=4, color=TEXT_DARK):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    for i, item in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        r = p.add_run()
        r.text = f"•  {item}"
        r.font.name = FONT_MAIN
        r.font.size = Pt(font_size)
        r.font.color.rgb = color
    return tb


def add_code_block(slide, x, y, w, h, code_text: str, font_size: float = 9.0):
    box = add_rounded_card(slide, x, y, w, h, fill_color=DARK_SLATE, shadow=True, radius=0.05)
    box.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(x + 0.16), Inches(y + 0.10), Inches(w - 0.32), Inches(h - 0.18))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)

    p0 = tf.paragraphs[0]
    p0.space_after = Pt(3)
    r0 = p0.add_run()
    r0.text = "PYTHON CODE"
    r0.font.name = FONT_MAIN
    r0.font.size = Pt(8.5)
    r0.font.bold = True
    r0.font.color.rgb = SAGE_GREEN

    for line in code_text.strip("\n").split("\n"):
        p = tf.add_paragraph()
        p.space_after = Pt(0.5)
        r = p.add_run()
        r.text = line
        r.font.name = FONT_CODE
        r.font.size = Pt(font_size)
        r.font.color.rgb = CODE_TEXT


def add_styled_table(slide, x, y, w, row_h, headers, rows, col_widths, alignments=None, font_size=8.8):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    total_h = row_h * n_rows
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(total_h))
    table = table_shape.table

    for ci, cw in enumerate(col_widths):
        table.columns[ci].width = Inches(cw)

    # Header row
    table.rows[0].height = Inches(row_h)
    for ci, h_text in enumerate(headers):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = DARK_SLATE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, top=0.025, bottom=0.025, left=0.06, right=0.06)
        set_cell_borders(cell, color_hex="333B42", width_emu=6350)
        p = cell.text_frame.paragraphs[0]
        p.alignment = alignments[ci] if alignments else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = str(h_text)
        r.font.name = FONT_MAIN
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE

    # Data rows
    for ri, row_vals in enumerate(rows, start=1):
        table.rows[ri].height = Inches(row_h)
        bg = WHITE if ri % 2 == 1 else ROW_ALT
        for ci, val in enumerate(row_vals):
            cell = table.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, top=0.02, bottom=0.02, left=0.06, right=0.06)
            set_cell_borders(cell, color_hex="DCE3DC", width_emu=6350)
            p = cell.text_frame.paragraphs[0]
            p.alignment = alignments[ci] if alignments else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT_MAIN
            r.font.size = Pt(font_size)
            r.font.bold = (ci == 0)
            r.font.color.rgb = TEXT_DARK


def add_chart_card(slide, png_path: Path, x=6.55, y=1.45, w=6.23, h=5.42):
    add_rounded_card(slide, x, y, w, h, fill_color=WHITE, shadow=True, radius=0.035)
    pad = 0.14
    max_w = w - 2 * pad
    max_h = h - 2 * pad
    with Image.open(png_path) as im:
        iw, ih = im.size
    aspect = iw / ih
    if max_w / max_h > aspect:
        img_h = max_h
        img_w = img_h * aspect
    else:
        img_w = max_w
        img_h = img_w / aspect
    ix = x + (w - img_w) / 2
    iy = y + (h - img_h) / 2
    slide.shapes.add_picture(str(png_path), Inches(ix), Inches(iy), Inches(img_w), Inches(img_h))


def trunc(text: str, max_len: int = 24) -> str:
    text = str(text)
    return text if len(text) <= max_len else text[: max_len - 1] + "…"


# ---------------------------------------------------------------------------
# Slide Builders
# ---------------------------------------------------------------------------
def build_slide_1(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_decor_donut(slide)
    add_bottom_strip(slide)

    add_textbox(
        slide, 0.8, 1.98, 11.73, 0.42,
        "ADIL MAIRAJ, BCA 5TH SEMESTER, (BCA57205) Machine Learning",
        font_size=14, bold=True, color=RED_HEADER, align=PP_ALIGN.CENTER
    )

    add_textbox(
        slide, 0.95, 2.55, 8.0, 0.85,
        "Mobile Sales",
        font_size=44, bold=True, color=TEXT_DARK, align=PP_ALIGN.LEFT
    )
    add_textbox(
        slide, 1.5, 3.30, 10.3, 0.85,
        "Data Analysis",
        font_size=44, bold=True, color=TEXT_DARK, align=PP_ALIGN.CENTER
    )

    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.66), Inches(4.36), Inches(2.0), Inches(0.055))
    divider.fill.solid()
    divider.fill.fore_color.rgb = SAGE_GREEN
    divider.line.fill.background()

    add_textbox(
        slide, 1.0, 4.66, 11.33, 0.4,
        "10 Questions Answered with Python (Pandas, NumPy), Matplotlib & Seaborn",
        font_size=14, color=TEXT_MUTED, align=PP_ALIGN.CENTER
    )

    add_textbox(
        slide, 0.8, 5.42, 11.73, 0.45,
        "Teacher: Dr. Taraknath Paul   |   github.com/adilmairaj-dev/Mobile-ML-Analysis",
        font_size=15, bold=True, color=TEXT_DARK, align=PP_ALIGN.CENTER
    )


def build_slide_2(prs: Presentation, raw_df, df) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_decor_donut(slide)
    add_footer(slide, 2)

    add_textbox(slide, 0.65, 0.58, 9.5, 0.6, "Describe the Dataset", font_size=30, bold=True)

    kpis = [
        (f"{len(raw_df):,}", "Mobile Listings"),
        (f"{df['Brands'].nunique()}", "Brands"),
        (f"{raw_df.shape[1]}", "Columns"),
        (f"{int(raw_df.duplicated().sum())}", "Exact Duplicates"),
    ]
    card_w = 2.86
    gap = 0.25
    start_x = 0.65
    for idx, (val, lbl) in enumerate(kpis):
        cx = start_x + idx * (card_w + gap)
        add_rounded_card(slide, cx, 1.48, card_w, 1.40, fill_color=SAGE_TINT, shadow=True, radius=0.07)
        add_textbox(slide, cx, 1.72, card_w, 0.62, val, font_size=32, bold=True, align=PP_ALIGN.CENTER)
        add_textbox(slide, cx, 2.34, card_w, 0.35, lbl, font_size=11.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    # Left card: Columns
    add_rounded_card(slide, 0.65, 3.22, 5.88, 3.45, fill_color=WHITE, shadow=True, radius=0.04)
    add_textbox(slide, 0.92, 3.48, 5.3, 0.38, "Dataset Columns (11 Fields)", font_size=15, bold=True)
    add_bullets(slide, 0.92, 4.02, 5.35, 2.4, [
        "Identifiers: Brands (17), Models (922 unique), Colors, Mobile",
        "Hardware Specs: Memory (RAM in GB), Storage (capacity in GB)",
        "Pricing: Selling Price, Original Price, Discount (INR)",
        "Ratings: Rating (2.3 – 5.0), R (sheet formula CEILING(Rating, 1))",
        "Source Path: ORIGINAL-DATASET/Mobile_Dataset.xlsx (Sales sheet)",
    ], font_size=10.8, space_after=9)

    # Right card: Cleaning
    add_rounded_card(slide, 6.79, 3.22, 5.88, 3.45, fill_color=WHITE, shadow=True, radius=0.04)
    add_textbox(slide, 7.06, 3.48, 5.3, 0.38, "Data Cleaning & Quality Findings", font_size=15, bold=True)
    add_bullets(slide, 7.06, 4.02, 5.35, 2.4, [
        "Missing values: 1 blank Memory string (' '), coerced to NaN",
        "108 exact duplicate rows identified in raw dataset",
        "184 non-standard spec rows (MB-scale RAM or 89 GB Storage); 2,930 clean",
        "14 flagship rows with Storage = 1 (₹1.18L–₹1.80L) mapped to 1024 GB (1 TB)",
        "1 negative discount row (Selling > Original) excluded in Q9 & Q10",
    ], font_size=10.8, space_after=9)


def build_slide_3(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_decor_donut(slide)
    add_footer(slide, 3)

    add_textbox(slide, 0.65, 0.58, 9.5, 0.6, "Visualising the Components", font_size=30, bold=True)

    cards = [
        ("1. DATA & QUESTIONS", "ORIGINAL-DATASET/\nMobile_Dataset.xlsx", [
            "3,114 listings across 17 brands",
            "11 attributes (specs, price, rating)",
            "Quality audit (1 TB fix, nulls, dupes)",
            "PDF assignment: 10 questions",
        ]),
        ("2. PYTHON ANALYSIS", "analysis/\nanalysis.py", [
            "Pandas & NumPy aggregations",
            "Pure-stdlib .xlsx fallback reader",
            "All 10 questions answered",
            "Composite scores for Q8, Q9, Q10",
        ]),
        ("3. VISUALIZATION", "visualization/\ngenerate.py", [
            "Seaborn & Matplotlib styling",
            "10 clean PNG charts (Q1–Q10)",
            "Bar, scatter, boxplot & heatmap",
            "Direct labels & zero clipping",
        ]),
    ]
    cw = 3.82
    gap = 0.28
    sx = 0.65
    for idx, (tag, heading, bullets) in enumerate(cards):
        cx = sx + idx * (cw + gap)
        add_rounded_card(slide, cx, 1.58, cw, 3.30, fill_color=WHITE, shadow=True, radius=0.04)
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx + 0.02), Inches(1.58), Inches(cw - 0.04), Inches(0.08))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = SAGE_GREEN
        top_bar.line.fill.background()

        add_textbox(slide, cx + 0.26, 1.82, cw - 0.52, 0.28, tag, font_size=9.5, bold=True, color=SAGE_DARK)
        add_textbox(slide, cx + 0.26, 2.14, cw - 0.52, 0.72, heading, font_size=15, bold=True, font_name=FONT_CODE)
        add_bullets(slide, cx + 0.26, 3.05, cw - 0.52, 1.65, bullets, font_size=10.5, space_after=7)

    # Bottom methodology box
    add_rounded_card(slide, 0.65, 5.18, 12.02, 1.56, fill_color=SAGE_TINT, shadow=True, radius=0.04)
    add_textbox(slide, 0.92, 5.36, 11.4, 0.34, "Composite Scoring Methodology (Advanced Questions)", font_size=14, bold=True)
    add_bullets(slide, 0.92, 5.76, 11.4, 0.90, [
        "Q8 Balance Score (0–100):  50% × norm(Avg Rating) + 50% × (1 − norm(Avg Selling Price)) across RAM×Storage configs with n ≥ 10.",
        "Q9 Value Score (0–100):  30%×Rating + 25%×(1−Price) + 15%×Storage + 15%×Memory + 15%×Discount% (min-max normalized).",
        "Q10 Good Product:  Defined at median Rating ≥ 4.3 (58.9% split); cross-checked against workbook column R == 5 (Rating > 4.0).",
    ], font_size=10.0, space_after=4)


def build_question_slide(
    prs: Presentation,
    page_num: int,
    q_title: str,
    elaboration: list[str],
    code_snippet: str,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float],
    alignments: list,
    png_name: str,
    footnote: str = "",
    code_h: float = 1.28,
    code_font: float = 8.6,
    table_row_h: float = 0.255,
    table_font: float = 8.4,
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_decor_donut(slide)
    add_footer(slide, page_num)

    # Header
    add_textbox(slide, 0.55, 0.36, 6.0, 0.26, f"QUESTION {page_num - 3} OF 10", font_size=10, bold=True, color=SAGE_DARK)
    add_textbox(slide, 0.55, 0.63, 10.9, 0.62, q_title, font_size=23.5, bold=True, color=TEXT_DARK)

    # Left column
    lx = 0.55
    lw = 5.78
    add_textbox(slide, lx, 1.32, lw, 0.24, "ELABORATION", font_size=9, bold=True, color=TEXT_MUTED)
    add_bullets(slide, lx, 1.56, lw, 0.85, elaboration, font_size=9.8, space_after=3)

    code_y = 2.40
    add_code_block(slide, lx, code_y, lw, code_h, code_snippet, font_size=code_font)

    out_label_y = code_y + code_h + 0.12
    add_textbox(slide, lx, out_label_y, lw, 0.22, "OUTPUT", font_size=9, bold=True, color=TEXT_MUTED)

    tbl_y = out_label_y + 0.24
    add_styled_table(slide, lx, tbl_y, lw, table_row_h, headers, rows, col_widths, alignments=alignments, font_size=table_font)

    if footnote:
        fn_y = tbl_y + table_row_h * (len(rows) + 1) + 0.06
        add_textbox(slide, lx, fn_y, lw, 0.25, footnote, font_size=8.2, italic=True, color=TEXT_MUTED)

    # Right column chart
    add_chart_card(slide, VIZ_DIR / png_name, x=6.55, y=1.40, w=6.23, h=5.45)


def build_slide_14(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_decor_donut(slide)
    add_bottom_strip(slide)

    add_textbox(slide, 0.65, 0.58, 9.5, 0.6, "Key Takeaways & Conclusion", font_size=30, bold=True)

    cards = [
        ("LARGEST BRAND CATALOG", "SAMSUNG",
         "719 total listings and 210 distinct models — ahead of Apple (387 / 25) and realme (327 / 62)."),
        ("BEST VALUE & SPEC BALANCE", "ASUS ROG & 3GB / 128GB",
         "ASUS ROG (8/128GB) leads Value Score (65.88/100); 3GB/128GB tops Price-Rating Balance (80.03)."),
        ("HIGHEST PRICE & DISCOUNT", "Apple & Motorola",
         "iPhone 13 Pro Max 1TB tops price (₹1,79,900); Motorola Razr tops rupee discount (₹75,000 / 50% off)."),
        ("GOOD PRODUCT & STORAGE DRIVERS", "Storage & Hardware Specs",
         "Storage strongly drives price (r = 0.75); for Good Product (Rating ≥ 4.3), Storage (ρ = 0.44) & Memory lead."),
    ]
    cw = 5.88
    ch = 1.68
    coords = [(0.65, 1.75), (6.79, 1.75), (0.65, 3.68), (6.79, 3.68)]
    for (cx, cy), (tag, title, desc) in zip(coords, cards):
        add_rounded_card(slide, cx, cy, cw, ch, fill_color=WHITE, shadow=True, radius=0.05)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy + 0.04), Inches(0.08), Inches(ch - 0.08))
        bar.fill.solid()
        bar.fill.fore_color.rgb = SAGE_GREEN
        bar.line.fill.background()

        add_textbox(slide, cx + 0.28, cy + 0.22, cw - 0.45, 0.26, tag, font_size=9.5, bold=True, color=SAGE_DARK)
        add_textbox(slide, cx + 0.28, cy + 0.50, cw - 0.45, 0.46, title, font_size=21, bold=True, color=TEXT_DARK)
        add_textbox(slide, cx + 0.28, cy + 1.05, cw - 0.45, 0.48, desc, font_size=10.5, color=TEXT_MUTED)

    # Bottom banner
    add_rounded_card(slide, 0.65, 5.72, 12.02, 1.08, fill_color=SAGE_TINT, shadow=True, radius=0.06)
    add_textbox(
        slide, 0.85, 5.90, 11.6, 0.34,
        "Thank You!  •  All Python code, analysis, and visualisations are published at:",
        font_size=12, bold=True, color=TEXT_DARK, align=PP_ALIGN.CENTER
    )
    add_textbox(
        slide, 0.85, 6.26, 11.6, 0.36,
        "https://github.com/adilmairaj-dev/Mobile-ML-Analysis",
        font_size=13, bold=True, color=TEXT_DARK, align=PP_ALIGN.CENTER
    )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    raw_df = load_dataset(DATASET_PATH, sheet_name="Sales")
    df = clean_dataset(raw_df)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # Slides 1-3
    build_slide_1(prs)
    build_slide_2(prs, raw_df, df)
    build_slide_3(prs)

    # Slide 4 — Q1
    q1 = answer_q1(df)["summary"].head(9).reset_index()
    q1_rows = [[str(i + 1), r["Brands"], f"{int(r['Total_Listings']):,}", f"{int(r['Distinct_Models']):,}",
                f"{r['Total_Listings'] / len(df) * 100:.1f}%"] for i, r in q1.iterrows()]
    build_question_slide(
        prs, 4,
        "Which mobile brand has the highest number of mobile models?",
        [
            "SAMSUNG leads decisively with 719 total listings (23.1%) and 210 distinct models.",
            "Apple (387 listings / 25 distinct) and realme (327 / 62) follow in volume.",
            "IQOO has the fewest entries with 5 listings across 1 distinct model.",
        ],
        'total_listings = df["Brands"].value_counts()\n'
        'distinct_models = df.groupby("Brands")["Models"].nunique()\n'
        'q1 = pd.DataFrame({"Total": total_listings, "Distinct": distinct_models})',
        ["#", "Brand", "Listings", "Distinct", "% Share"],
        q1_rows,
        [0.42, 1.88, 1.15, 1.15, 1.18],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q01_brand_model_counts.png",
        footnote="*Top 9 of 17 brands shown above; all 17 brands appear in the chart.",
        code_h=1.10, table_row_h=0.255,
    )

    # Slide 5 — Q2
    q2 = answer_q2(df)
    q2_rows = []
    for idx, r in q2.iterrows():
        stor = "1 TB" if r["Storage"] == 1024 else f"{int(r['Storage'])}GB"
        q2_rows.append([str(idx), r["Brands"], trunc(r["Models"], 21), stor, f"₹{int(r['Selling Price']):,}", f"{r['Rating']:.1f}"])
    build_question_slide(
        prs, 5,
        "Which are the top 10 mobile models by selling price?",
        [
            "Apple iPhone 13 Pro Max (1 TB) tops the dataset at ₹1,79,900 (4.7★).",
            "Apple (7 models) and SAMSUNG foldables (3 models) make up the entire top 10.",
            "Deduplicated by Brand + Model to show each model's highest-priced variant.",
        ],
        'top10 = (\n'
        '    df.sort_values(["Selling Price", "Rating"], ascending=[False, False])\n'
        '      .drop_duplicates(subset=["Brands", "Models"])\n'
        '      .head(10)[["Brands", "Models", "Storage", "Selling Price", "Rating"]]\n'
        ')',
        ["#", "Brand", "Model", "Storage", "Price", "Rating"],
        q2_rows,
        [0.36, 0.96, 1.98, 0.78, 1.04, 0.66],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q02_top10_expensive_models.png",
        code_h=1.22, table_row_h=0.245, table_font=8.1,
    )

    # Slide 6 — Q3
    q3 = answer_q3(df).head(9).reset_index()
    q3_rows = [[str(i + 1), r["Brands"], f"{int(r['Count'])}", f"₹{r['Avg_Selling_Price']:,.0f}",
                f"₹{r['Median_Selling_Price']:,.0f}", f"₹{r['Max_Price']:,.0f}"] for i, r in q3.iterrows()]
    build_question_slide(
        prs, 6,
        "What is the average selling price of mobiles for each brand?",
        [
            "Apple (₹81,986) and Google Pixel (₹61,392) lead the premium tier.",
            "SAMSUNG averages ₹24,296 across 719 models (dataset mean: ₹26,437).",
            "GIONEE has the lowest average price at ₹7,135, followed by Nokia (₹9,429).",
        ],
        'q3 = df.groupby("Brands").agg(\n'
        '    Count=("Selling Price", "count"),\n'
        '    Avg=("Selling Price", "mean"), Median=("Selling Price", "median")\n'
        ').sort_values("Avg", ascending=False)',
        ["#", "Brand", "Count", "Avg Price", "Median", "Max Price"],
        q3_rows,
        [0.38, 1.44, 0.72, 1.12, 1.02, 1.10],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q03_avg_selling_price_by_brand.png",
        footnote="*Top 9 of 17 brands by avg price shown; all 17 brands plotted in the chart.",
        code_h=1.12, table_row_h=0.255,
    )

    # Slide 7 — Q4
    q4 = answer_q4(df).head(9).reset_index()
    q4_rows = [[str(i + 1), r["Brands"], f"₹{r['Avg_Discount']:,.0f}", f"{r['Avg_Discount_Pct']:.2f}%",
                f"₹{r['Max_Discount']:,.0f}", f"{r['Pct_Models_Discounted']:.1f}%"] for i, r in q4.iterrows()]
    build_question_slide(
        prs, 7,
        "Which mobile brand offers the highest average discount?",
        [
            "By rupee amount, Motorola leads with ₹4,323.90 average discount per mobile.",
            "By percentage, POCO offers the highest average discount at 14.35% (86.5% discounted).",
            "HTC offers zero discounts (₹0 / 0.0%) across all 55 listed models.",
        ],
        'q4 = df.groupby("Brands").agg(\n'
        '    Avg_Disc=("Discount", "mean"),\n'
        '    Avg_Disc_Pct=("Discount_Pct", "mean"),\n'
        '    Pct_Discounted=("Discount", lambda s: (s > 0).mean() * 100)\n'
        ').sort_values("Avg_Disc", ascending=False)',
        ["#", "Brand", "Avg Disc", "Avg %", "Max Disc", "% On Sale"],
        q4_rows,
        [0.38, 1.34, 1.05, 0.90, 1.11, 1.00],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q04_avg_discount_by_brand.png",
        footnote="*Top 9 of 17 brands sorted by Avg Discount (INR); chart compares both INR and %.",
        code_h=1.22, table_row_h=0.25,
    )

    # Slide 8 — Q5
    q5_data = answer_q5(df)
    q5 = q5_data["summary"].head(9).reset_index()
    q5_rows = [[str(i + 1), r["Brands"], f"{int(r['Count'])}", f"{r['Avg_Rating']:.3f}",
                f"₹{r['Avg_Selling_Price']:,.0f}"] for i, r in q5.iterrows()]
    build_question_slide(
        prs, 8,
        "Highest average customer rating brands vs. selling price?",
        [
            "Apple (4.519★, ₹81,986) and Google Pixel (4.507★, ₹61,392) top customer ratings.",
            "Value brands POCO (4.385★, ₹16,871) & realme (4.381★, ₹16,397) punch above price.",
            "Brand-level correlation between avg rating and avg price is positive (r = 0.625).",
        ],
        'q5 = df.groupby("Brands").agg(\n'
        '    Count=("Rating", "count"),\n'
        '    Avg_Rating=("Rating", "mean"), Avg_Price=("Selling Price", "mean")\n'
        ').sort_values("Avg_Rating", ascending=False)\n'
        'r = q5["Avg_Rating"].corr(q5["Avg_Price"])  # r = 0.625',
        ["#", "Brand", "Models", "Avg Rating", "Avg Selling Price"],
        q5_rows,
        [0.42, 1.66, 0.96, 1.24, 1.50],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q05_brand_rating_vs_price.png",
        footnote="*Top 9 of 17 brands by Avg Rating; all 17 brands plotted in the bubble chart.",
        code_h=1.20, table_row_h=0.25,
    )

    # Slide 9 — Q6
    q6_data = answer_q6(df)
    q6 = q6_data["summary"].reset_index()
    q6_rows = []
    for i, r in q6.iterrows():
        stor = "1 TB" if r["Storage"] == 1024 else f"{int(r['Storage'])} GB"
        q6_rows.append([stor, f"{int(r['Count'])}", f"₹{r['Avg_Selling_Price']:,.0f}",
                        f"₹{r['Median_Selling_Price']:,.0f}", f"{r['Avg_Rating']:.3f}"])
    build_question_slide(
        prs, 9,
        "How does mobile storage capacity affect average selling price?",
        [
            "Strong monotonic upward trend: Pearson r = 0.752 and Spearman ρ = 0.712.",
            "Average price climbs from ₹2,037 (2 GB) to ₹30,404 (128 GB) to ₹1,71,906 (1 TB).",
            "14 flagship 'Storage = 1' rows (₹1.18L–₹1.80L) normalized to 1024 GB (1 TB).",
        ],
        'std_df = df[df["Storage"].isin(STANDARD_STORAGE_GB)]\n'
        'q6 = std_df.groupby("Storage").agg(\n'
        '    Count=("Selling Price", "count"), Avg_Price=("Selling Price", "mean"),\n'
        '    Median_Price=("Selling Price", "median"), Avg_Rating=("Rating", "mean")\n'
        ')',
        ["Storage", "Count", "Avg Price", "Median Price", "Avg Rating"],
        q6_rows,
        [0.95, 0.85, 1.38, 1.38, 1.22],
        [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q06_storage_vs_avg_price.png",
        footnote="*Excluded 52 non-standard storage rows (e.g., 89 GB, 48 GB) for clean tier comparison.",
        code_h=1.18, table_row_h=0.238, table_font=8.2,
    )

    # Slide 10 — Q7
    q7 = answer_q7(df)
    q7_rows = []
    for idx, r in q7.iterrows():
        q7_rows.append([str(idx), r["Brands"], trunc(r["Models"], 19), f"₹{int(r['Original Price']):,}",
                        f"₹{int(r['Selling Price']):,}", f"₹{int(r['Discount']):,}", f"{r['Discount_Pct']:.1f}%"])
    build_question_slide(
        prs, 10,
        "Which mobile models provide the highest discount & % off?",
        [
            "Motorola Razr offers the largest rupee discount at ₹75,000 off (50.0% of ₹1,49,999).",
            "ASUS ROG offers the steepest percentage cut in the top 10: 68.5% off (₹57,500 saved).",
            "LG Wing (62.5% off) & LG G8X (60.0% off) also deliver massive flagship markdowns.",
        ],
        'top10_disc = (\n'
        '    df[df["Discount"] > 0]\n'
        '      .sort_values(["Discount", "Discount_Pct"], ascending=[False, False])\n'
        '      .drop_duplicates(subset=["Brands", "Models"]).head(10)\n'
        ')',
        ["#", "Brand", "Model", "Original", "Selling", "Discount", "% Off"],
        q7_rows,
        [0.34, 0.88, 1.56, 0.82, 0.78, 0.78, 0.62],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q07_top10_highest_discount_models.png",
        code_h=1.18, table_row_h=0.245, table_font=8.0,
    )

    # Slide 11 — Q8
    q8 = answer_q8(df, min_count=10).head(10)
    q8_rows = [[str(idx), r["Config"], f"{int(r['Count'])}", f"₹{r['Avg_Selling_Price']:,.0f}",
                f"{r['Avg_Rating']:.3f}", f"{r['Balance_Score']:.2f}"] for idx, r in q8.iterrows()]
    build_question_slide(
        prs, 11,
        "Best Memory & Storage combination for price vs. rating?",
        [
            "3GB / 128GB ranks #1 (Balance Score 80.03) with 4.556★ rating & ₹45,768 avg price.",
            "High-volume mid-range sweet spots: 4GB / 128GB (72.97, n=142) & 4GB / 64GB (72.62, n=566).",
            "Balance Score weights normalized Rating (50%) & inverse normalized Price (50%).",
        ],
        'combo = std_df.groupby(["Memory", "Storage"]).agg(\n'
        '    Count=("Selling Price", "count"), Avg_Price=("Selling Price", "mean"),\n'
        '    Avg_Rating=("Rating", "mean")\n'
        ').query("Count >= 10")\n'
        'combo["Balance"] = (0.5*minmax(Avg_Rating) + 0.5*(1-minmax(Avg_Price)))*100',
        ["#", "RAM / Storage", "Count", "Avg Price", "Avg Rating", "Balance"],
        q8_rows,
        [0.38, 1.32, 0.72, 1.24, 1.06, 1.06],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q08_memory_storage_balance.png",
        code_h=1.22, table_row_h=0.242, table_font=8.1,
    )

    # Slide 12 — Q9
    q9 = answer_q9(df)
    q9_rows = []
    for idx, r in q9.iterrows():
        spec = f"{r['Memory']:g}/{int(r['Storage'])}GB"
        q9_rows.append([str(idx), r["Brands"], trunc(r["Models"], 17), spec, f"₹{int(r['Selling Price']):,}",
                        f"{r['Discount_Pct']:.0f}%", f"{r['Rating']:.1f}", f"{r['Value_Score']:.2f}"])
    build_question_slide(
        prs, 12,
        "Top 10 best value-for-money mobile models (Value Score)?",
        [
            "ASUS ROG (8/128GB) ranks #1 (65.88/100) via 68.5% discount, 4.3★ & ₹26,499 price.",
            "vivo V20 2021 (12/256GB, ₹15,490) & OPPO F11 Pro (6/128GB, ₹14,990) follow closely.",
            "Weighted score: 30% Rating + 25% Affordability + 15% Storage + 15% RAM + 15% Disc%.",
        ],
        'dedup["Value_Score"] = 100 * (\n'
        '    0.30*n_rating + 0.25*(1 - n_price)\n'
        '    + 0.15*n_storage + 0.15*n_memory + 0.15*n_discount_pct\n'
        ')\n'
        'top10_val = dedup.sort_values("Value_Score", ascending=False).head(10)',
        ["#", "Brand", "Model", "Spec", "Price", "Disc", "Rat", "Score"],
        q9_rows,
        [0.32, 0.78, 1.38, 0.80, 0.80, 0.56, 0.48, 0.66],
        [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q09_top10_value_for_money.png",
        code_h=1.22, table_row_h=0.242, table_font=7.9,
    )

    # Slide 13 — Q10
    q10 = answer_q10(df)
    ct = q10["corr_table"]
    q10_rows = []
    for _, r in ct.iterrows():
        q10_rows.append([
            r["Feature"], f"{r['Pearson_r']:+.3f}", f"{r['Spearman_rho']:+.3f}",
            f"{r['Pearson_r_vs_R5']:+.3f}", f"{r['Mean_Good']:,.2f}", f"{r['Mean_Not_Good']:,.2f}"
        ])
    build_question_slide(
        prs, 13,
        'What factors determine a "Good Product" classification?',
        [
            "Defined Good Product = 1 if Rating ≥ 4.3 (median split: 1,724 / 2,929 = 58.9%).",
            "Excluding Rating itself, Storage (ρ = +0.444), Price (ρ = +0.411), & Memory (r = +0.246) lead.",
            "Discount (r = +0.111) & Discount % (r = +0.101) show the weakest relationship.",
        ],
        'clean["Good_Product"] = (clean["Rating"] >= 4.3).astype(int)\n'
        'for f in ["Rating", "Memory", "Original Price", "Selling Price", "Storage", "Discount", "Discount_Pct"]:\n'
        '    pearson = clean[f].corr(clean["Good_Product"])\n'
        '    spearman = clean[f].corr(clean["Good_Product"], method="spearman")',
        ["Feature", "Pearson r", "Spearman ρ", "r vs R=5", "Mean Good", "Mean Not"],
        q10_rows,
        [1.18, 0.88, 0.94, 0.84, 0.97, 0.97],
        [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        "q10_good_product_factors.png",
        footnote="*Also cross-checked against workbook formula column R == 5 (Rating > 4.0).",
        code_h=1.18, code_font=8.1, table_row_h=0.26, table_font=8.2,
    )

    # Slide 14
    build_slide_14(prs)

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"Saved presentation: {OUT_PPTX} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
