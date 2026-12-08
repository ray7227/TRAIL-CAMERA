"""Builds the AiM Trail Camera Linelist workbook.

Branded, organised workbook: Dashboard, Linelist, analysis sheets and inputs.
Every number is a live formula on the Linelist, so edits flow through everywhere.
"""
import base64
import io
import math
import re
from collections import Counter
from datetime import date, datetime

import openpyxl
from openpyxl.chart import BarChart, BubbleChart, LineChart, Reference, Series
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.writer.theme import theme_xml

from linelist_core import DAY_START, DEFAULT_ECCC, DEFAULT_SEASONS, NIGHT_START, SPECIES

TITLE = "HRFN Wildlife Movement & Ecosystem Classification Study Trail Camera Linelist"
COMPANY = "AiM Land Services Ltd."

# ---------------------------------------------------------------------------
# Layout constants (linelist_core reads workbooks back using these)
# ---------------------------------------------------------------------------
LL_GROUP, LL_HEAD, LL_FIRST = 5, 6, 7
SET_DAY, SET_NIGHT = "C7", "C8"
CAM_HEAD, CAM_ROWS = 11, (12, 41)          # Setup cameras: B..H
SEASON_HEAD, SEASON_ROWS = 11, (12, 31)    # Setup seasons: J..L
SP_HEAD, SP_FIRST, SP_COL = 11, 12, 14     # Setup species: N..Q (name, scientific, colour, diversity)
PAT_SHEET, MON_HEAD = "Patterns", 7        # Patterns monthly header row, months in column B

# ---------------------------------------------------------------------------
# AiM brand palette (sampled from the logo)
# ---------------------------------------------------------------------------
INK = "1A1A1A"
BLUE, BLUE_DK, BLUE_LT, BLUE_XLT = "1B6F92", "124C64", "D6E8F0", "EEF5F8"
GREEN, GREEN_LT = "7A9139", "E9EFDC"
GOLD, GOLD_LT = "B4A432", "F4F1D8"
ORANGE, ORANGE_LT = "B5712A", "F6E6D6"
GREY, GREY_MID, GREY_TXT, LINE = "F3F3F3", "BFBFBF", "6E6E6E", "DADADA"

FONT = "Arial"


def F(size=10, bold=False, color=INK, italic=False, underline=None):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic, underline=underline)


def fill(c):
    return PatternFill("solid", fgColor=c)


HAIR = Side(style="thin", color=LINE)
B_ROW = Border(bottom=HAIR)
B_TOTAL = Border(top=Side(style="medium", color=INK), bottom=Side(style="thin", color=INK))
B_HEAD = Border(bottom=Side(style="medium", color=BLUE_DK))
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center", indent=1)
WRAP_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP_L = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

ZERO_DASH = '#,##0;-#,##0;"–"'
PCT = '0.0%;-0.0%;"–"'
RAI_FMT = '0.00;-0.00;"–"'

LL_HEADERS = ["Image Number ", "Camera Number", "Location (Easting, Northing)", "Date", "Time Start",
              "Time End", "Total Time", "Species ", "Common Name", "Temperature (⁰C)",
              "Direction of Travel", "# of Individuals", "Sex (M/F/U)", "# of Juveniles", "Comments",
              "AI Note", "Photo", "Season", "Day/Night", "Hour"]
LL_WIDTHS = [32, 10, 24, 27, 13, 13, 10, 24, 21, 13, 11, 12, 10, 11, 24, 34, 16, 18, 10, 7]
LL_GROUPS = [(1, 7, "VISIT", BLUE_DK), (8, 9, "SPECIES", GREEN), (10, 15, "OBSERVATIONS", GOLD),
             (16, 17, "AI", "595959"), (18, 20, "AUTO", "8C8C8C")]

# Two highlight colours only
YELLOW_TODO = "FFE699"     # you need to fill this in
ORANGE_CHECK = "F8CBAD"    # check this one
INPUT_BG, INPUT_FG = "FFF9E3", "1F5FBF"


# ---------------------------------------------------------------------------
# Shared building blocks
# ---------------------------------------------------------------------------


def brand_theme():
    t = theme_xml
    for name, col in (("accent1", BLUE), ("accent2", ORANGE), ("accent3", GREEN), ("accent4", GOLD),
                      ("accent5", BLUE_DK), ("accent6", "7F7F7F"), ("dk2", BLUE_DK), ("lt2", GREY)):
        t = re.sub(rf"(<a:{name}>\s*<a:srgbClr val=\")\w+", rf"\g<1>{col}", t)
    t = t.replace('typeface="Cambria"', f'typeface="{FONT}"').replace('typeface="Calibri"', f'typeface="{FONT}"')
    return t.encode("utf-8")


def logo_image(height_px=52):
    try:
        from logo_data import LOGO_PNG_B64, LOGO_SIZE
    except Exception:
        return None
    img = XLImage(io.BytesIO(base64.b64decode("".join(LOGO_PNG_B64))))
    img.height = height_px
    img.width = round(LOGO_SIZE[0] * height_px / LOGO_SIZE[1])
    return img


def banner(ws, title_text, subtitle, first_col, last_col, title_col=None):
    """Logo, title, subtitle and a brand-coloured rule across rows 1-4."""
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 44
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 16
    ws.row_dimensions[4].height = 5
    img = logo_image(48)
    if img:
        ws.add_image(img, f"{L(first_col)}1")
    tc = title_col or first_col
    c = ws.cell(2, tc, title_text)
    c.font = F(17, True, INK)
    c.alignment = Alignment(vertical="bottom")
    c = ws.cell(3, tc, subtitle)
    c.font = F(9, False, GREY_TXT, italic=True)
    # rule: blue across, ending with the logo's four colours
    cols = list(range(first_col, last_col + 1))
    tail = [GREEN, GOLD, ORANGE] if len(cols) > 6 else []
    for i, col in enumerate(cols):
        k = len(cols) - len(tail)
        ws.cell(4, col).fill = fill(tail[i - k] if i >= k else BLUE)
    ws.cell(1, last_col, COMPANY).font = F(8, False, GREY_TXT)
    ws.cell(1, last_col).alignment = Alignment(horizontal="right", vertical="top")


def section(ws, row, c1, c2, text, color=BLUE):
    for c in range(c1, c2 + 1):
        ws.cell(row, c).fill = fill(color)
    cell = ws.cell(row, c1, text)
    cell.font = F(10, True, "FFFFFF")
    cell.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def header(ws, row, col, text, width=None, color=BLUE, wrap=True):
    c = ws.cell(row, col, text)
    c.font = F(9, True, "FFFFFF")
    c.fill = fill(color)
    c.alignment = WRAP_C if wrap else LEFT
    c.border = Border(bottom=Side(style="medium", color=INK if color == BLUE else color))
    if width:
        ws.column_dimensions[L(col)].width = width
    return c


def put(ws, row, col, value, fmt=None, bold=False, align=CENTER, color=INK, bg=None, border=B_ROW, size=10,
        italic=False, inp=False):
    c = ws.cell(row, col, value)
    c.font = F(size, bold, INPUT_FG if inp else color, italic=italic)
    if inp:
        c.fill = fill(INPUT_BG)
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt
    if border is not None:
        c.border = border
    if align is not None:
        c.alignment = align
    return c


def total_row(ws, row, c1, c2):
    for c in range(c1, c2 + 1):
        cell = ws.cell(row, c)
        cell.border = B_TOTAL
        cell.fill = fill(GREY)
        cell.font = F(10, True)
        if cell.alignment.horizontal is None:
            cell.alignment = CENTER
    ws.row_dimensions[row].height = 20


def note(ws, row, col, text):
    c = ws.cell(row, col, text)
    c.font = F(8, False, GREY_TXT, italic=True)
    return c


def print_setup(ws, landscape=True, title_rows=None, fit_height=0):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top, ws.page_margins.bottom = 0.5, 0.6
    ws.oddFooter.left.text = f"{COMPANY}"
    ws.oddFooter.left.size = 8
    ws.oddFooter.center.text = "&A"
    ws.oddFooter.center.size = 8
    ws.oddFooter.right.text = "Page &P of &N"
    ws.oddFooter.right.size = 8
    if title_rows:
        ws.print_title_rows = title_rows


def style_chart(ch, title_text, x_title=None, y_title=None, w=22, h=10, legend=True):
    if title_text:
        ch.title = title_text
    ch.width, ch.height = w, h
    ch.roundedCorners = False
    ch.visible_cells_only = False  # helper data may sit in hidden columns
    if legend and ch.legend is not None:
        ch.legend.position = "r"
        ch.legend.overlay = False
    else:
        ch.legend = None
    if x_title:
        ch.x_axis.title = x_title
    if y_title:
        ch.y_axis.title = y_title
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.majorGridlines.spPr = None
    return ch


def colour_series(ch, colours):
    for s, col in zip(ch.series, colours):
        s.graphicalProperties.solidFill = col
        s.graphicalProperties.line.solidFill = col


def heat(ws, ref, color):
    ws.conditional_formatting.add(ref, ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                      end_type="max", end_color=color))


def bars(ws, ref, color):
    ws.conditional_formatting.add(ref, DataBarRule(start_type="num", start_value=0, end_type="max",
                                                   color=color, showValue=True))


def link(cell, sheet):
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=str(cell.value))
    cell.font = F(10, True, BLUE, underline="single")


def _dark(hexcol):
    try:
        r, g, b = int(hexcol[0:2], 16), int(hexcol[2:4], 16), int(hexcol[4:6], 16)
        return (0.299 * r + 0.587 * g + 0.114 * b) < 140
    except Exception:
        return False


def _month_list(rows, cameras):
    ds = [r["date"] for r in rows if r.get("date")]
    for c in cameras.values():
        for k in ("start", "end"):
            if c.get(k):
                ds.append(c[k])
    if not ds:
        return []
    a, b = min(ds), max(ds)
    out, y, m = [], a.year, a.month
    while (y, m) <= (b.year, b.month):
        out.append(date(y, m, 1))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


# ---------------------------------------------------------------------------
# Main builder
# ---------------------------------------------------------------------------


def ai_note(row):
    chk = row.get("ai_check")
    if chk == "CHECK":
        return "Check: " + (row.get("ai_labels") or "AI unsure")
    if chk == "Verified":
        return "Verified in AddaxAI"
    if chk == "Not found by AI":
        return "Missed by AI (kept)"
    return None


def build_workbook(rows, setup, out_path, title_text=TITLE):
    setup = setup or {}
    wb = openpyxl.Workbook()
    wb.loaded_theme = brand_theme()
    wb._named_styles["Normal"].font = F(10)

    # ---- species: seen ones first (most detections), then the rest of the master list
    species = dict(SPECIES)
    species.update(setup.get("species", {}))
    det_counts = Counter(r["common"] for r in rows if r.get("common"))
    for name in det_counts:
        if name not in species:
            species[name] = ("N/A", "A0A0A0", "N" if name.lower().startswith("unknown") else "Y")
    present = [n for n, _ in det_counts.most_common()]
    sp_order = present + sorted(n for n in species if n not in det_counts)
    n_pr = len(present)
    colours = {n: species[n][1] for n in sp_order}

    cameras = setup.get("cameras") or {}
    cam_list = sorted(cameras)
    seasons = setup.get("seasons") or DEFAULT_SEASONS
    eccc = dict(DEFAULT_ECCC)
    eccc.update(setup.get("eccc", {}))
    months = _month_list(rows, cameras)

    n = max(len(rows), 1)
    last = LL_FIRST + n - 1
    R = max(last + 2000, 5000)

    def LL(col):
        return f"Linelist!${col}${LL_FIRST}:${col}${R}"

    sp_end = SP_FIRST + len(sp_order) + 40
    SP_NAMES = f"Setup!$N${SP_FIRST}:$N${sp_end}"
    SP_SCI = f"Setup!$O${SP_FIRST}:$O${sp_end}"
    SP_DIV = f"Setup!$Q${SP_FIRST}:$Q${sp_end}"
    CAM_NUM = f"Setup!$B${CAM_ROWS[0]}:$B${CAM_ROWS[1]}"
    TN_TOTAL = f"Setup!$G${CAM_ROWS[1] + 1}"
    S_START = f"Setup!$K${SEASON_ROWS[0]}:$K${SEASON_ROWS[1]}"
    S_NAME = f"Setup!$J${SEASON_ROWS[0]}:$J${SEASON_ROWS[1]}"
    DAY = f"Setup!${SET_DAY[0]}${SET_DAY[1:]}"
    NIGHT = f"Setup!${SET_NIGHT[0]}${SET_NIGHT[1:]}"

    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_ll = wb.create_sheet("Linelist")
    ws_sum = wb.create_sheet("Summary")
    ws_pat = wb.create_sheet(PAT_SHEET)
    ws_app = wb.create_sheet("Appendix")
    ws_set = wb.create_sheet("Setup")
    for ws, col in ((ws_dash, INK), (ws_ll, BLUE), (ws_sum, GREEN), (ws_pat, GREEN), (ws_app, GOLD), (ws_set, ORANGE)):
        ws.sheet_properties.tabColor = col

    # =====================================================================
    # SETUP  (all inputs in one place)
    # =====================================================================
    ws = ws_set
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["I"].width = 3
    ws.column_dimensions["M"].width = 3
    banner(ws, "Setup", "All inputs live here. Edit the blue values on cream cells; the rest of the workbook updates.", 2, 17)
    section(ws, 6, 2, 4, "DAY / NIGHT", ORANGE)
    put(ws, 7, 2, "Day starts", align=LEFT)
    put(ws, 7, 3, setup.get("day_start", DAY_START), fmt="h:mm AM/PM", inp=True)
    put(ws, 8, 2, "Night starts", align=LEFT)
    put(ws, 8, 3, setup.get("night_start", NIGHT_START), fmt="h:mm AM/PM", inp=True)

    section(ws, 10, 2, 8, "CAMERAS", ORANGE)
    for i, (h, w) in enumerate([("Camera #", 10), ("Easting", 11), ("Northing", 11), ("Deployed", 12),
                                ("Retrieved", 12), ("Trap Nights", 10), ("Notes", 40)], 2):
        header(ws, CAM_HEAD, i, h, w)
    ws.row_dimensions[CAM_HEAD].height = 28
    for k, r in enumerate(range(CAM_ROWS[0], CAM_ROWS[1] + 1)):
        cam = cam_list[k] if k < len(cam_list) else None
        info = cameras.get(cam, {}) if cam is not None else {}
        put(ws, r, 2, cam, inp=True)
        put(ws, r, 3, info.get("easting"), fmt="#,##0", inp=True)
        put(ws, r, 4, info.get("northing"), fmt="#,##0", inp=True)
        put(ws, r, 5, info.get("start"), fmt="yyyy-mm-dd", inp=True)
        put(ws, r, 6, info.get("end"), fmt="yyyy-mm-dd", inp=True)
        put(ws, r, 7, f'=IF(OR(E{r}="",F{r}=""),"",F{r}-E{r})', fmt="#,##0")
        put(ws, r, 8, info.get("note"), inp=True, align=WRAP_L, size=9)
    tr = CAM_ROWS[1] + 1
    put(ws, tr, 2, "Total", align=LEFT)
    put(ws, tr, 7, f"=SUM(G{CAM_ROWS[0]}:G{CAM_ROWS[1]})", fmt="#,##0")
    total_row(ws, tr, 2, 8)
    note(ws, tr + 1, 2, "UTM Zone 11N (NAD83). Trap nights = Retrieved minus Deployed.")

    section(ws, 10, 10, 12, "SEASONS (in date order)", ORANGE)
    for i, (h, w) in enumerate([("Season", 20), ("Start", 12), ("End", 12)], 10):
        header(ws, SEASON_HEAD, i, h, w)
    for k, r in enumerate(range(SEASON_ROWS[0], SEASON_ROWS[1] + 1)):
        s = seasons[k] if k < len(seasons) else (None, None)
        put(ws, r, 10, s[0], inp=True, align=LEFT)
        put(ws, r, 11, s[1], fmt="yyyy-mm-dd", inp=True)
        put(ws, r, 12, f'=IF(K{r}="","",IF(K{r + 1}="","ongoing",K{r + 1}-1))', fmt="yyyy-mm-dd")

    section(ws, 10, SP_COL, SP_COL + 3, "SPECIES LIST", ORANGE)
    for i, (h, w) in enumerate([("Common Name", 28), ("Scientific Name", 26), ("Colour", 10), ("In Diversity", 10)], SP_COL):
        header(ws, SP_HEAD, i, h, w)
    for k, name in enumerate(sp_order):
        r = SP_FIRST + k
        sci, col, div = species[name]
        put(ws, r, SP_COL, name, inp=True, align=LEFT)
        put(ws, r, SP_COL + 1, sci, inp=True, align=LEFT, italic=(sci != "N/A"))
        c = put(ws, r, SP_COL + 2, col, size=8)
        c.fill = fill(col)
        c.font = F(8, False, "FFFFFF" if _dark(col) else INK)
        put(ws, r, SP_COL + 3, div, inp=True)
    dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"Q{SP_FIRST}:Q{sp_end}")
    note(ws, SP_FIRST + len(sp_order) + 1, SP_COL, "Add new species at the bottom. Colour is a hex code. N = left out of diversity.")
    ws.freeze_panes = "A5"
    print_setup(ws, fit_height=1)

    # =====================================================================
    # LINELIST
    # =====================================================================
    ws = ws_ll
    banner(ws, "Trail Camera Linelist", f"Table 1. {title_text}", 1, 17, title_col=3)
    for c1, c2, text, col in LL_GROUPS:
        ws.merge_cells(start_row=LL_GROUP, start_column=c1, end_row=LL_GROUP, end_column=c2)
        c = ws.cell(LL_GROUP, c1, text)
        c.font = F(8, True, "FFFFFF")
        c.alignment = CENTER
        for cc in range(c1, c2 + 1):
            ws.cell(LL_GROUP, cc).fill = fill(col)
    ws.row_dimensions[LL_GROUP].height = 16
    for i, (h, w) in enumerate(zip(LL_HEADERS, LL_WIDTHS), 1):
        header(ws, LL_HEAD, i, h, w, color=BLUE if i <= 15 else "595959")
    ws.row_dimensions[LL_HEAD].height = 36

    for k, r in enumerate(range(LL_FIRST, last + 1)):
        row = rows[k] if k < len(rows) else {}
        vals = {
            1: row.get("images"), 2: row.get("camera"),
            3: f'=IF(B{r}="","",IFERROR(TEXT(INDEX(Setup!$C${CAM_ROWS[0]}:$C${CAM_ROWS[1]},MATCH(B{r},{CAM_NUM},0)),"#,##0")'
               f'&" E, "&TEXT(INDEX(Setup!$D${CAM_ROWS[0]}:$D${CAM_ROWS[1]},MATCH(B{r},{CAM_NUM},0)),"#,##0")&" N","Add camera to Setup"))',
            4: row.get("date"), 5: row.get("start"), 6: row.get("end"),
            7: f'=IF(OR(E{r}="",F{r}=""),"",F{r}-E{r})',
            8: f'=IF(I{r}="","",IFERROR(INDEX({SP_SCI},MATCH(I{r},{SP_NAMES},0)),"Add to Species list"))',
            9: row.get("common"), 10: row.get("temp"), 11: row.get("direction"), 12: row.get("count"),
            13: row.get("sex"), 14: row.get("juveniles"), 15: row.get("comment"),
            16: ai_note(row), 17: None,
            18: f'=IF(D{r}="","",IF(COUNTIFS({S_START},"<="&D{r})=0,"",INDEX({S_NAME},COUNTIFS({S_START},"<="&D{r}))))',
            19: f'=IF(E{r}="","",IF(AND(E{r}>={DAY},E{r}<{NIGHT}),"Day","Night"))',
            20: f'=IF(E{r}="","",HOUR(E{r}))',
        }
        for col, v in vals.items():
            c = ws.cell(r, col, v)
            auto = col in (3, 7, 8, 18, 19, 20)
            c.font = F(10, False, "595959" if auto else INK, italic=(col == 8))
            c.alignment = LEFT if col in (1, 3, 8, 9, 15, 16, 17, 18) else CENTER
        ws.cell(r, 4).number_format = "dddd, mmmm dd, yyyy"
        ws.cell(r, 5).number_format = "h:mm:ss AM/PM"
        ws.cell(r, 6).number_format = "h:mm:ss AM/PM"
        ws.cell(r, 7).number_format = "h:mm:ss"
        ws.cell(r, 16).font = F(9, False, "595959")
        p = row.get("first_photo")
        if p:
            c = ws.cell(r, 17, str(p).replace("\\", "/").split("/")[-1])
            c.hyperlink = "file:///" + str(p).replace("\\", "/")
            c.font = F(9, False, BLUE, underline="single")

    tab = Table(displayName="Linelist", ref=f"A{LL_HEAD}:T{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tab)
    ws.column_dimensions.group("R", "T", hidden=True, outline_level=1)
    ws.sheet_properties.outlinePr.summaryRight = False
    ws.freeze_panes = f"B{LL_FIRST}"
    ws.sheet_view.zoomScale = 90

    is_check = f'LEFT($P{LL_FIRST},5)="Check"'
    ws.conditional_formatting.add(f"K{LL_FIRST}:K{R}", FormulaRule(formula=[f'AND($A{LL_FIRST}<>"",$K{LL_FIRST}="")'],
                                                                     fill=fill(YELLOW_TODO)))
    ws.conditional_formatting.add(f"I{LL_FIRST}:I{R}", FormulaRule(formula=[is_check], fill=fill(ORANGE_CHECK)))
    ws.conditional_formatting.add(f"P{LL_FIRST}:P{R}", FormulaRule(formula=[is_check], fill=fill(ORANGE_CHECK),
                                                                     font=Font(color="7F3F00", bold=True)))
    ws.conditional_formatting.add(f"C{LL_FIRST}:C{R}", FormulaRule(formula=[f'$C{LL_FIRST}="Add camera to Setup"'],
                                                                     font=Font(color="C00000", bold=True)))
    ws.conditional_formatting.add(f"H{LL_FIRST}:H{R}", FormulaRule(formula=[f'$H{LL_FIRST}="Add to Species list"'],
                                                                     font=Font(color="C00000", bold=True)))
    dv_sp = DataValidation(type="list", formula1=f"={SP_NAMES}", allow_blank=True, showErrorMessage=True,
                           errorStyle="warning", error="Not in the Species list. Add it on the Setup sheet.")
    dv_dir = DataValidation(type="list", formula1='"N,NE,E,SE,S,SW,W,NW,Unknown"', allow_blank=True,
                            showErrorMessage=True, errorStyle="warning")
    dv_sex = DataValidation(type="list", formula1='"M,F,U"', allow_blank=True, showErrorMessage=True,
                            errorStyle="warning", error="Use M, F or U. For groups (e.g. F/U) click Yes to keep.")
    for d, ref in ((dv_sp, f"I{LL_FIRST}:I{R}"), (dv_dir, f"K{LL_FIRST}:K{R}"), (dv_sex, f"M{LL_FIRST}:M{R}")):
        ws.add_data_validation(d)
        d.add(ref)
    print_setup(ws, title_rows=f"{LL_GROUP}:{LL_HEAD}")
    ws.print_area = f"A1:O{last}"

    # =====================================================================
    # SUMMARY
    # =====================================================================
    ws = ws_sum
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 1.8
    banner(ws, "Summary", "1 detection = 1 visit = 1 linelist row. RAI = detections per 100 trap nights.", 2, 14, title_col=3)
    section(ws, 6, 2, 10, "SPECIES SEEN", BLUE)
    H = 7
    header(ws, H, 2, "")
    for c, h, w in [(3, "Species", 26), (4, "Detections", 11), (5, "Individuals", 14), (6, "Share of Individuals", 11),
                    (7, "Detections per 100 Trap Nights (RAI)", 14), (8, "% at Night", 10), (9, "First Seen", 13),
                    (10, "Last Seen", 13), (11, "p·ln(p)", 8), (12, "In Diversity", 8)]:
        header(ws, H, c, h, w)
    ws.row_dimensions[H].height = 44
    s0, s1 = H + 1, H + max(n_pr, 1)
    tot = s1 + 1
    DIVTOT = f'SUMIFS($E${s0}:$E${s1},$L${s0}:$L${s1},"Y")'
    TOT_IND = f'SUM({LL("L")})'
    for k in range(max(n_pr, 1)):
        r = s0 + k
        name = present[k] if k < n_pr else None
        put(ws, r, 2, None, bg=colours[name] if name else None)
        put(ws, r, 3, name, align=LEFT, bold=True)
        put(ws, r, 4, f'=COUNTIFS({LL("I")},$C{r})', fmt=ZERO_DASH)
        put(ws, r, 5, f'=SUMIFS({LL("L")},{LL("I")},$C{r})', fmt=ZERO_DASH)
        put(ws, r, 6, f'=IF({TOT_IND}=0,0,E{r}/{TOT_IND})', fmt=PCT)
        put(ws, r, 7, f'=IF({TN_TOTAL}=0,0,D{r}/{TN_TOTAL}*100)', fmt=RAI_FMT, bold=True, color=BLUE_DK)
        put(ws, r, 8, f'=IF(E{r}=0,0,SUMIFS({LL("L")},{LL("I")},$C{r},{LL("S")},"Night")/E{r})', fmt=PCT)
        put(ws, r, 9, f'=IF(D{r}=0,"",_xlfn.MINIFS({LL("D")},{LL("I")},$C{r}))', fmt="mmm d, yyyy")
        put(ws, r, 10, f'=IF(D{r}=0,"",_xlfn.MAXIFS({LL("D")},{LL("I")},$C{r}))', fmt="mmm d, yyyy")
        put(ws, r, 11, f'=IF(AND(L{r}="Y",E{r}>0),(E{r}/{DIVTOT})*LN(E{r}/{DIVTOT}),0)', fmt="0.000", color=GREY_TXT)
        put(ws, r, 12, f'=IFERROR(INDEX({SP_DIV},MATCH($C{r},{SP_NAMES},0)),"Y")', color=GREY_TXT)
    put(ws, tot, 3, "All species", align=LEFT)
    put(ws, tot, 4, f'=COUNTIFS({LL("I")},"<>")', fmt=ZERO_DASH)
    put(ws, tot, 5, f"={TOT_IND}", fmt=ZERO_DASH)
    put(ws, tot, 6, f"=IF({TOT_IND}=0,0,1)", fmt=PCT)
    put(ws, tot, 7, f"=IF({TN_TOTAL}=0,0,D{tot}/{TN_TOTAL}*100)", fmt=RAI_FMT)
    put(ws, tot, 8, f'=IF(E{tot}=0,0,SUMIFS({LL("L")},{LL("S")},"Night")/E{tot})', fmt=PCT)
    put(ws, tot, 9, f'=IF(D{tot}=0,"",MIN({LL("D")}))', fmt="mmm d, yyyy")
    put(ws, tot, 10, f'=IF(D{tot}=0,"",MAX({LL("D")}))', fmt="mmm d, yyyy")
    total_row(ws, tot, 2, 12)
    ws.column_dimensions.group("K", "L", hidden=True, outline_level=1)
    bars(ws, f"E{s0}:E{s1}", BLUE)

    # totals panel
    pc = 14
    ws.column_dimensions["M"].width = 3
    ws.column_dimensions["N"].width = 32
    ws.column_dimensions["O"].width = 12
    section(ws, 6, pc, pc + 1, "SURVEY TOTALS", BLUE)
    panel = [
        ("Cameras", f"=COUNT({CAM_NUM})", "0"),
        ("Trap nights", f"={TN_TOTAL}", "#,##0"),
        ("Detections", f"=D{tot}", "#,##0"),
        ("Individuals", f"=E{tot}", "#,##0"),
        ("Detections per 100 trap nights", f"=G{tot}", "0.00"),
        ("Species seen", f'=COUNTIFS(L{s0}:L{s1},"Y",E{s0}:E{s1},">0")', "0"),
        ("Shannon diversity (H')", f"=-SUM(K{s0}:K{s1})", "0.000"),
        ("Evenness (H' / ln S)", None, "0.000"),
        ("Simpson diversity (1 − Σp²)", f'=IF({DIVTOT}=0,"",1-SUMPRODUCT(($L${s0}:$L${s1}="Y")*($E${s0}:$E${s1}/{DIVTOT})^2))', "0.000"),
    ]
    todo = [
        ("To check", f'=COUNTIF({LL("P")},"Check*")'),
        ("Need direction", f'=COUNTIFS({LL("A")},"<>",{LL("K")},"")'),
        ("Need temperature", f'=COUNTIFS({LL("A")},"<>",{LL("J")},"")'),
        ("Missed by AI (kept)", f'=COUNTIF({LL("P")},"Missed by AI*")'),
    ]
    PANEL = {}
    for k, (lab, fml, fmt) in enumerate(panel):
        r = H + k
        PANEL[lab] = f"Summary!$O${r}"
    PANEL_ROWS = {lab: H + k for k, (lab, _, _) in enumerate(panel)}
    for k, (lab, fml, fmt) in enumerate(panel):
        r = H + k
        if lab.startswith("Evenness"):
            rs, rh = PANEL_ROWS["Species seen"], PANEL_ROWS["Shannon diversity (H')"]
            fml = f'=IF(O{rs}>1,O{rh}/LN(O{rs}),"")'
        put(ws, r, pc, lab, align=LEFT)
        put(ws, r, pc + 1, fml, fmt=fmt, bold=True, color=BLUE_DK)
    t0 = H + len(panel) + 1
    section(ws, t0, pc, pc + 1, "TO DO", ORANGE)
    for k, (lab, fml) in enumerate(todo):
        r = t0 + 1 + k
        put(ws, r, pc, lab, align=LEFT)
        put(ws, r, pc + 1, fml, fmt="0", bold=True)
        PANEL[lab] = f"Summary!$O${r}"
    ws.conditional_formatting.add(f"O{t0 + 1}:O{t0 + 3}", FormulaRule(formula=[f"O{t0 + 1}>0"], fill=fill(ORANGE_CHECK)))
    note(ws, t0 + 6, pc, "Diversity uses individuals of species marked Y (unknowns left out).")

    # by camera
    ncam = max(len(cam_list), 1)
    c0 = tot + 3
    section(ws, c0, 2, 4 + ncam, "DETECTIONS BY CAMERA", GREEN)
    header(ws, c0 + 1, 2, "", color=GREEN)
    header(ws, c0 + 1, 3, "Species", color=GREEN)
    for j, cam in enumerate(cam_list):
        header(ws, c0 + 1, 4 + j, f"Cam {cam}", color=GREEN)
    header(ws, c0 + 1, 4 + ncam, "All", color=GREEN)
    ws.row_dimensions[c0 + 1].height = 22
    b0 = c0 + 2
    for k in range(max(n_pr, 1)):
        r = b0 + k
        put(ws, r, 2, None, bg=colours[present[k]] if k < n_pr else None)
        put(ws, r, 3, f"=C{s0 + k}", align=LEFT, bold=True)
        for j, cam in enumerate(cam_list):
            put(ws, r, 4 + j, f'=COUNTIFS({LL("I")},$C{r},{LL("B")},{cam})', fmt=ZERO_DASH)
        put(ws, r, 4 + ncam, f"=SUM(D{r}:{L(3 + ncam)}{r})", fmt=ZERO_DASH, bold=True)
    bt = b0 + max(n_pr, 1)
    put(ws, bt, 3, "All species", align=LEFT)
    for j, cam in enumerate(cam_list):
        put(ws, bt, 4 + j, f'=COUNTIFS({LL("B")},{cam})', fmt=ZERO_DASH)
    put(ws, bt, 4 + ncam, f"=SUM(D{bt}:{L(3 + ncam)}{bt})", fmt=ZERO_DASH)
    total_row(ws, bt, 2, 4 + ncam)
    put(ws, bt + 1, 3, "Trap nights", align=LEFT, color=GREY_TXT)
    put(ws, bt + 2, 3, "Detections per 100 trap nights", align=LEFT, color=GREY_TXT)
    for j, cam in enumerate(cam_list + [None]):
        cl = L(4 + j)
        if cam is None:
            put(ws, bt + 1, 4 + j, f"={TN_TOTAL}", fmt="#,##0", color=GREY_TXT)
        else:
            put(ws, bt + 1, 4 + j, f'=IFERROR(INDEX(Setup!$G${CAM_ROWS[0]}:$G${CAM_ROWS[1]},MATCH({cam},{CAM_NUM},0)),0)',
                fmt="#,##0", color=GREY_TXT)
        put(ws, bt + 2, 4 + j, f"=IF({cl}{bt + 1}=0,0,{cl}{bt}/{cl}{bt + 1}*100)", fmt=RAI_FMT, bold=True, color=BLUE_DK)
    if cam_list and n_pr:
        heat(ws, f"D{b0}:{L(3 + ncam)}{bt - 1}", "8FB8CF")
    ws.freeze_panes = f"D{H + 1}"
    print_setup(ws, fit_height=1)

    # =====================================================================
    # PATTERNS  (monthly, time of day, temperature, seasons)
    # =====================================================================
    ws = ws_pat
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 14
    for j in range(n_pr + 4):
        ws.column_dimensions[L(3 + j)].width = 10.5
    wide = max(2 + n_pr + 3, 12)
    banner(ws, "Patterns", "When and in what conditions animals were seen. Individuals unless noted.", 2, wide)

    def sp_headers(row, first_col):
        for j, sp in enumerate(present):
            c = header(ws, row, first_col + j, sp)
            c.border = Border(bottom=Side(style="thick", color=colours[sp]))
        ws.row_dimensions[row].height = 40

    # --- Monthly
    section(ws, 6, 2, wide, "1.  MONTHLY", BLUE)
    H = MON_HEAD
    header(ws, H, 2, "Month")
    sp_headers(H, 3)
    cT, cC, cE = 3 + n_pr, 4 + n_pr, 5 + n_pr
    header(ws, H, cT, "Total", color=BLUE_DK)
    header(ws, H, cC, "Camera Temp (°C)", color=ORANGE)
    header(ws, H, cE, "ECCC Temp (°C)", color=ORANGE)
    for k, m in enumerate(months):
        r = H + 1 + k
        put(ws, r, 2, m, fmt="mmm yyyy", bold=True)
        rng_m = f'{LL("D")},">="&$B{r},{LL("D")},"<"&EDATE($B{r},1)'
        for j in range(n_pr):
            put(ws, r, 3 + j, f'=SUMIFS({LL("L")},{LL("I")},{L(3 + j)}${H},{rng_m})', fmt=ZERO_DASH)
        put(ws, r, cT, f'=SUMIFS({LL("L")},{rng_m})', fmt=ZERO_DASH, bold=True)
        put(ws, r, cC, f'=IFERROR(AVERAGEIFS({LL("J")},{rng_m}),"")', fmt="0.0")
        put(ws, r, cE, eccc.get(m), fmt="0.0", inp=True)
    mlast = H + len(months)
    put(ws, mlast + 1, 2, "Total")
    for col in range(3, cT + 1):
        put(ws, mlast + 1, col, f"=SUM({L(col)}{H + 1}:{L(col)}{mlast})", fmt=ZERO_DASH)
    total_row(ws, mlast + 1, 2, cE)
    if months and n_pr:
        heat(ws, f"C{H + 1}:{L(2 + n_pr)}{mlast}", "A9C47F")
    note(ws, mlast + 2, 2, "ECCC = Environment and Climate Change Canada monthly mean (input; blue cells).")
    r = mlast + 4
    if months and n_pr:
        ch = BarChart()
        ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
        ch.add_data(Reference(ws, min_col=3, max_col=2 + n_pr, min_row=H, max_row=mlast), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=2, min_row=H + 1, max_row=mlast))
        style_chart(ch, "Individuals per Month", y_title="Individuals", w=20, h=9)
        ch.gapWidth = 50
        colour_series(ch, [colours[s] for s in present])
        ws.add_chart(ch, f"B{r}")
        lc = LineChart()
        lc.add_data(Reference(ws, min_col=cC, max_col=cE, min_row=H, max_row=mlast), titles_from_data=True)
        lc.set_categories(Reference(ws, min_col=2, min_row=H + 1, max_row=mlast))
        style_chart(lc, "Camera vs ECCC Temperature", y_title="°C", w=13, h=9)
        colour_series(lc, [ORANGE, BLUE_DK])
        for s_ in lc.series:
            s_.smooth = False
        lc.x_axis.tickLblPos = "low"
        ws.add_chart(lc, f"{L(min(3 + n_pr + 3, 22))}{r}" if n_pr > 12 else f"M{r}")
        r += 20

    # --- Time of day
    section(ws, r, 2, wide, "2.  TIME OF DAY", BLUE)
    H = r + 1
    header(ws, H, 2, "Hour")
    sp_headers(H, 3)
    header(ws, H, 3 + n_pr, "Total", color=BLUE_DK)
    for hr in range(24):
        rr = H + 1 + hr
        put(ws, rr, 2, f"{hr:02d}:00", bold=True, bg=GOLD_LT if 7 <= hr < 19 else "DCE1EB")
        for j in range(n_pr):
            put(ws, rr, 3 + j, f'=SUMIFS({LL("L")},{LL("I")},{L(3 + j)}${H},{LL("T")},{hr})', fmt=ZERO_DASH)
        put(ws, rr, 3 + n_pr, f'=SUMIFS({LL("L")},{LL("T")},{hr})', fmt=ZERO_DASH, bold=True)
    d0 = H + 25
    put(ws, d0, 2, "Day")
    put(ws, d0 + 1, 2, "Night")
    put(ws, d0 + 2, 2, "% at Night")
    for j in range(n_pr + 1):
        cl = L(3 + j)
        nm = f"{cl}${H}" if j < n_pr else None
        if nm:
            put(ws, d0, 3 + j, f'=SUMIFS({LL("L")},{LL("I")},{nm},{LL("S")},"Day")', fmt=ZERO_DASH)
            put(ws, d0 + 1, 3 + j, f'=SUMIFS({LL("L")},{LL("I")},{nm},{LL("S")},"Night")', fmt=ZERO_DASH)
        else:
            put(ws, d0, 3 + j, f'=SUMIFS({LL("L")},{LL("S")},"Day")', fmt=ZERO_DASH)
            put(ws, d0 + 1, 3 + j, f'=SUMIFS({LL("L")},{LL("S")},"Night")', fmt=ZERO_DASH)
        put(ws, d0 + 2, 3 + j, f"=IF({cl}{d0}+{cl}{d0 + 1}=0,0,{cl}{d0 + 1}/({cl}{d0}+{cl}{d0 + 1}))", fmt=PCT, bold=True)
    for rr in (d0, d0 + 1, d0 + 2):
        for cc in range(2, 4 + n_pr):
            ws.cell(rr, cc).fill = fill(GREY)
    total_row(ws, d0, 2, 3 + n_pr)
    if n_pr:
        heat(ws, f"C{H + 1}:{L(2 + n_pr)}{H + 24}", "F4B183")
    note(ws, d0 + 3, 2, "Hour of the first photo. Gold rows = day, slate rows = night (split set on Setup).")
    r = d0 + 5
    if n_pr:
        ch = BarChart()
        ch.type = "col"
        ch.add_data(Reference(ws, min_col=2, max_col=2 + n_pr, min_row=d0, max_row=d0 + 1), from_rows=True, titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=3, max_col=2 + n_pr, min_row=H))
        style_chart(ch, "Day vs Night", y_title="Individuals", w=20, h=8)
        colour_series(ch, [GOLD, "1F3864"])
        ch.gapWidth = 60
        ws.add_chart(ch, f"B{r}")
        r += 18

    # --- Temperature
    section(ws, r, 2, wide, "3.  TEMPERATURE", BLUE)
    H = r + 1
    temps = [x["temp"] for x in rows if isinstance(x.get("temp"), (int, float))]
    lo = int(math.floor(min(temps) / 5) * 5) if temps else -30
    hi = int(math.ceil((max(temps) + 0.01) / 5) * 5) if temps else 30
    header(ws, H, 2, "°C")
    sp_headers(H, 3)
    header(ws, H, 3 + n_pr, "Total", color=BLUE_DK)
    bands = list(range(lo, hi, 5))
    hc_lo = 60  # hidden band limits
    for k, b in enumerate(bands):
        rr = H + 1 + k
        put(ws, rr, 2, f"{b} to {b + 4}", bold=True)
        ws.cell(rr, hc_lo, b)
        ws.cell(rr, hc_lo + 1, b + 5)
        cond = f'{LL("J")},">="&${L(hc_lo)}{rr},{LL("J")},"<"&${L(hc_lo + 1)}{rr}'
        for j in range(n_pr):
            put(ws, rr, 3 + j, f'=SUMIFS({LL("L")},{LL("I")},{L(3 + j)}${H},{cond})', fmt=ZERO_DASH)
        put(ws, rr, 3 + n_pr, f'=SUMIFS({LL("L")},{cond})', fmt=ZERO_DASH, bold=True)
    tl = H + len(bands)
    put(ws, tl + 1, 2, "Total")
    for col in range(3, 4 + n_pr):
        put(ws, tl + 1, col, f"=SUM({L(col)}{H + 1}:{L(col)}{tl})", fmt=ZERO_DASH)
    total_row(ws, tl + 1, 2, 3 + n_pr)
    if n_pr and bands:
        heat(ws, f"C{H + 1}:{L(2 + n_pr)}{tl}", "F4B183")
    note(ws, tl + 2, 2, "Camera temperature at the first photo of each visit, in 5 °C bands.")
    r = tl + 4
    if n_pr and bands:
        ch = BarChart()
        ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
        ch.add_data(Reference(ws, min_col=3, max_col=2 + n_pr, min_row=H, max_row=tl), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=2, min_row=H + 1, max_row=tl))
        style_chart(ch, "Individuals by Temperature", x_title="°C", y_title="Individuals", w=20, h=9)
        ch.gapWidth = 40
        colour_series(ch, [colours[s] for s in present])
        ws.add_chart(ch, f"B{r}")
        r += 20

    # --- Seasons
    section(ws, r, 2, wide, "4.  SEASONS  (RAI = detections per 100 trap nights)", BLUE)
    H = r + 1
    dmin = min([x["date"] for x in rows if x.get("date")] + [c["start"] for c in cameras.values() if c.get("start")] or [date(2000, 1, 1)])
    dmax = max([x["date"] for x in rows if x.get("date")] + [c["end"] for c in cameras.values() if c.get("end")] or [date(2100, 1, 1)])
    used = []
    for k, (nm, st) in enumerate(seasons[:SEASON_ROWS[1] - SEASON_ROWS[0] + 1]):
        nxt = seasons[k + 1][1] if k + 1 < len(seasons) else date(2100, 1, 1)
        if st <= dmax and nxt > dmin:
            used.append(k)
    used = used or list(range(min(len(seasons), 1)))
    header(ws, H, 2, "Season")
    for j, h in enumerate(["Trap Nights", "Detections", "Individuals", "RAI"], 3):
        header(ws, H, j, h, color=BLUE_DK if h == "RAI" else BLUE)
    sp_headers(H, 7)
    ws.row_dimensions[H].height = 40
    hc = 70
    ncs = CAM_ROWS[1] - CAM_ROWS[0] + 1
    for i, k in enumerate(used):
        rr = H + 1 + i
        sr = SEASON_ROWS[0] + k
        put(ws, rr, 2, f'=IF(Setup!J{sr}="","",Setup!J{sr})', align=LEFT, bold=True)
        put(ws, rr, 3, f"=SUM({L(hc)}{rr}:{L(hc + ncs - 1)}{rr})", fmt="#,##0")
        put(ws, rr, 4, f'=COUNTIFS({LL("R")},$B{rr})', fmt=ZERO_DASH)
        put(ws, rr, 5, f'=SUMIFS({LL("L")},{LL("R")},$B{rr})', fmt=ZERO_DASH)
        put(ws, rr, 6, f'=IF(C{rr}=0,"",D{rr}/C{rr}*100)', fmt=RAI_FMT, bold=True, color=BLUE_DK)
        for j in range(n_pr):
            put(ws, rr, 7 + j, f'=IF($C{rr}=0,"",COUNTIFS({LL("I")},{L(7 + j)}${H},{LL("R")},$B{rr})/$C{rr}*100)', fmt=RAI_FMT)
        endx = f'IF(Setup!$K${sr + 1}="",DATE(2100,1,1),Setup!$K${sr + 1})'
        for j in range(ncs):
            cr_ = CAM_ROWS[0] + j
            st, en = f"Setup!$E${cr_}", f"Setup!$F${cr_}"
            ws.cell(rr, hc + j, f'=IF(OR(Setup!$K${sr}="",{st}="",{en}=""),0,MAX(0,MIN({en},{endx})-MAX({st},Setup!$K${sr})))')
    sl = H + len(used)
    put(ws, sl + 1, 2, "All seasons", align=LEFT)
    for col in (3, 4, 5):
        put(ws, sl + 1, col, f"=SUM({L(col)}{H + 1}:{L(col)}{sl})", fmt="#,##0")
    put(ws, sl + 1, 6, f'=IF(C{sl + 1}=0,"",D{sl + 1}/C{sl + 1}*100)', fmt=RAI_FMT)
    total_row(ws, sl + 1, 2, 6 + n_pr)
    if n_pr:
        heat(ws, f"G{H + 1}:{L(6 + n_pr)}{sl}", "A9C47F")
    note(ws, sl + 2, 2, "Species columns show RAI. Each camera's trap nights are split across seasons by date.")
    for col in list(range(hc_lo, hc_lo + 2)) + list(range(hc, hc + ncs)):
        ws.column_dimensions[L(col)].hidden = True
    ws.freeze_panes = "C5"
    print_setup(ws)

    # =====================================================================
    # APPENDIX
    # =====================================================================
    ws = ws_app
    ws.column_dimensions["A"].width = 2
    banner(ws, "Appendix A. Trail Camera Linelist", title_text, 2, 8)
    for i, (h, w) in enumerate([("Image Number", 32), ("Camera", 9), ("Species", 24), ("Common Name", 21),
                                ("Temp (°C)", 9), ("# of Individuals", 11), ("Comments", 28)], 2):
        header(ws, 6, i, h, w)
    ws.row_dimensions[6].height = 30
    for k in range(n):
        r = 7 + k
        s = LL_FIRST + k
        for i, sc in enumerate(["A", "B", "H", "I", "J", "L", "O"], 2):
            put(ws, r, i, f'=IF(Linelist!{sc}{s}="","",Linelist!{sc}{s})', align=LEFT if i in (2, 4, 5, 8) else CENTER,
                italic=(i == 4), bg=BLUE_XLT if k % 2 else None, size=9)
    ws.freeze_panes = "A7"
    print_setup(ws, landscape=False, title_rows="6:6")

    # =====================================================================
    # DASHBOARD
    # =====================================================================
    ws = ws_dash
    ws.column_dimensions["A"].width = 2
    for c in range(2, 14):
        ws.column_dimensions[L(c)].width = 12.5
    banner(ws, title_text, f"Updated {datetime.now():%B %d, %Y}", 2, 13)
    ws.cell(2, 2).font = F(15, True, INK)

    def tile(row, col, span, label, formula, fmt, color, light):
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 2, end_column=col + span - 1)
        for rr in range(row, row + 3):
            for cc in range(col, col + span):
                ws.cell(rr, cc).fill = fill(light)
        for cc in range(col, col + span):
            ws.cell(row, cc).border = Border(top=Side(style="thick", color=color))
        c = ws.cell(row, col, label.upper())
        c.font = F(8, True, color)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c = ws.cell(row + 1, col, formula)
        c.font = F(22, True, INK)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    section(ws, 6, 2, 13, "SURVEY", INK)
    for i, (lab, key, fmt, colr, lt) in enumerate([
            ("Cameras", "Cameras", "0", BLUE, BLUE_XLT),
            ("Trap nights", "Trap nights", "#,##0", BLUE, BLUE_XLT),
            ("Detections", "Detections", "#,##0", GREEN, GREEN_LT),
            ("Individuals", "Individuals", "#,##0", GREEN, GREEN_LT),
            ("Species seen", "Species seen", "0", GOLD, GOLD_LT),
            ("Diversity (H')", "Shannon diversity (H')", "0.00", GOLD, GOLD_LT)]):
        tile(8, 2 + 2 * i, 2, lab, f"={PANEL[key]}", fmt, colr, lt)
    ws.row_dimensions[8].height = 18
    ws.row_dimensions[9].height = ws.row_dimensions[10].height = 21

    section(ws, 12, 2, 13, "TO DO", INK)
    for i, lab in enumerate(["To check", "Need direction", "Need temperature", "Missed by AI (kept)"]):
        tile(14, 2 + 3 * i, 3, lab, f"={PANEL[lab]}", "0", ORANGE if i < 3 else GREY_TXT, ORANGE_LT if i < 3 else GREY)
    ws.conditional_formatting.add("B15:M15", FormulaRule(formula=["AND(ISNUMBER(B15),B15=0)"], font=Font(color="38761D")))
    ws.row_dimensions[14].height = 18
    ws.row_dimensions[15].height = ws.row_dimensions[16].height = 21

    # ---------------- Species spotlight (pick a species from the dropdown)
    section(ws, 18, 2, 13, "SPECIES SPOTLIGHT", INK)
    ws.merge_cells("B20:C20")
    c = ws.cell(20, 2, "Pick a species  ▸")
    c.font = F(11, True, INK)
    c.alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("D20:G20")
    SEL = "$D$20"
    c = ws.cell(20, 4, present[0] if present else "")
    c.font = F(13, True, INPUT_FG)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for cc in range(4, 8):
        ws.cell(20, cc).fill = fill(INPUT_BG)
        ws.cell(20, cc).border = Border(top=Side(style="medium", color=BLUE), bottom=Side(style="medium", color=BLUE),
                                        left=Side(style="medium", color=BLUE) if cc == 4 else None,
                                        right=Side(style="medium", color=BLUE) if cc == 7 else None)
    ws.row_dimensions[20].height = 26
    note(ws, 20, 8, "  Click the box and use the arrow to choose. Everything below updates.")
    if n_pr:
        dvs = DataValidation(type="list", formula1=f"=Summary!$C$8:$C${7 + n_pr}", allow_blank=False)
        ws.add_data_validation(dvs)
        dvs.add("D20")

    # hidden helper columns for the spotlight charts
    HX = 30
    ws.cell(5, HX, "Month")
    ws.cell(5, HX + 1, f"={SEL}")
    for k, m in enumerate(months):
        r = 6 + k
        ws.cell(r, HX, m).number_format = "mmm yy"
        ws.cell(r, HX + 1, f'=SUMIFS({LL("L")},{LL("I")},{SEL},{LL("D")},">="&{L(HX)}{r},{LL("D")},"<"&EDATE({L(HX)}{r},1))')
    m_end = 5 + max(len(months), 1)
    ws.cell(5, HX + 3, "Hour")
    ws.cell(5, HX + 4, f"={SEL}")
    for hr in range(24):
        r = 6 + hr
        ws.cell(r, HX + 3, f"{hr:02d}")
        ws.cell(r, HX + 5, hr)
        ws.cell(r, HX + 4, f'=SUMIFS({LL("L")},{LL("I")},{SEL},{LL("T")},{L(HX + 5)}{r})')
    MV = f"${L(HX + 1)}$6:${L(HX + 1)}${m_end}"
    HV = f"${L(HX + 4)}$6:${L(HX + 4)}$29"

    spot = [
        ("Detections", f'=COUNTIFS({LL("I")},{SEL})', "#,##0"),
        ("Individuals", f'=SUMIFS({LL("L")},{LL("I")},{SEL})', "#,##0"),
        ("Per 100 trap nights", f'=IF({TN_TOTAL}=0,0,COUNTIFS({LL("I")},{SEL})/{TN_TOTAL}*100)', "0.00"),
        ("At night", f'=IF(SUMIFS({LL("L")},{LL("I")},{SEL})=0,0,SUMIFS({LL("L")},{LL("I")},{SEL},{LL("S")},"Night")/SUMIFS({LL("L")},{LL("I")},{SEL}))', "0%"),
        ("First seen", f'=IF(COUNTIFS({LL("I")},{SEL})=0,"–",_xlfn.MINIFS({LL("D")},{LL("I")},{SEL}))', "mmm d, yyyy"),
        ("Last seen", f'=IF(COUNTIFS({LL("I")},{SEL})=0,"–",_xlfn.MAXIFS({LL("D")},{LL("I")},{SEL}))', "mmm d, yyyy"),
        ("Busiest month", f'=IF(MAX({MV})=0,"–",TEXT(INDEX(${L(HX)}$6:${L(HX)}${m_end},MATCH(MAX({MV}),{MV},0)),"mmm yyyy"))', "General"),
        ("Busiest hour", f'=IF(MAX({HV})=0,"–",INDEX(${L(HX + 3)}$6:${L(HX + 3)}$29,MATCH(MAX({HV}),{HV},0))&":00")', "General"),
    ]
    for i, (lab, fml, fmt) in enumerate(spot):
        row = 22 if i < 4 else 26
        col = 2 + 3 * (i % 4)
        tile(row, col, 3, lab, fml, fmt, BLUE if i < 4 else GREEN, BLUE_XLT if i < 4 else GREEN_LT)
        ws.cell(row + 1, col).font = F(18, True, INK)
    for rr in (22, 26):
        ws.row_dimensions[rr].height = 18
        ws.row_dimensions[rr + 1].height = ws.row_dimensions[rr + 2].height = 19
    if n_pr and months:
        sc = BarChart()
        sc.type = "col"
        sc.add_data(Reference(ws, min_col=HX + 1, min_row=5, max_row=m_end), titles_from_data=True)
        sc.set_categories(Reference(ws, min_col=HX, min_row=6, max_row=m_end))
        style_chart(sc, "By month", y_title="Individuals", w=14.4, h=7, legend=False)
        sc.series[0].graphicalProperties.solidFill = BLUE
        sc.gapWidth = 40
        ws.add_chart(sc, "B30")
        hc_ = BarChart()
        hc_.type = "col"
        hc_.add_data(Reference(ws, min_col=HX + 4, min_row=5, max_row=29), titles_from_data=True)
        hc_.set_categories(Reference(ws, min_col=HX + 3, min_row=6, max_row=29))
        style_chart(hc_, "By hour of day", y_title="Individuals", w=14.4, h=7, legend=False)
        hc_.series[0].graphicalProperties.solidFill = GOLD
        hc_.gapWidth = 30
        ws.add_chart(hc_, "H30")
    for col in range(HX, HX + 6):
        ws.column_dimensions[L(col)].hidden = True

    # ---------------- What was seen
    w0 = 45
    section(ws, w0, 2, 13, "WHAT WAS SEEN", INK)
    ch_h = max(8.5, 0.45 * n_pr + 2.5)
    if n_pr:
        sm = wb["Summary"]
        ch = BarChart()
        ch.type = "bar"
        ch.add_data(Reference(sm, min_col=5, min_row=7, max_row=7 + n_pr), titles_from_data=True)
        ch.set_categories(Reference(sm, min_col=3, min_row=8, max_row=7 + n_pr))
        ch.x_axis.scaling.orientation = "maxMin"
        style_chart(ch, "Individuals by Species", w=14.4, h=ch_h, legend=False)
        ch.series[0].graphicalProperties.solidFill = BLUE
        ch.gapWidth = 35
        ws.add_chart(ch, f"B{w0 + 1}")
        if months:
            pt = wb[PAT_SHEET]
            mc = BarChart()
            mc.type, mc.grouping, mc.overlap = "col", "stacked", 100
            mc.add_data(Reference(pt, min_col=3, max_col=2 + n_pr, min_row=MON_HEAD, max_row=MON_HEAD + len(months)),
                        titles_from_data=True)
            mc.set_categories(Reference(pt, min_col=2, min_row=MON_HEAD + 1, max_row=MON_HEAD + len(months)))
            style_chart(mc, "All Species per Month", w=14.4, h=ch_h, legend=False)
            mc.gapWidth = 40
            colour_series(mc, [colours[s] for s in present])
            ws.add_chart(mc, f"H{w0 + 1}")
    m0 = w0 + 1 + int(ch_h / 0.53) + 2

    # ---------------- Camera map (bubble size = detections)
    section(ws, m0, 2, 13, "CAMERA MAP  (bubble size = detections)", INK)
    if cam_list:
        sm = wb["Summary"]
        ws.cell(4, HX + 7, "Camera")
        for j, cam in enumerate(cam_list):
            r = 6 + j
            cr_ = f"MATCH({cam},{CAM_NUM},0)"
            ws.cell(r, HX + 7, f"Cam {cam}")
            ws.cell(r, HX + 8, f"=IFERROR(INDEX(Setup!$C${CAM_ROWS[0]}:$C${CAM_ROWS[1]},{cr_}),0)")
            ws.cell(r, HX + 9, f"=IFERROR(INDEX(Setup!$D${CAM_ROWS[0]}:$D${CAM_ROWS[1]},{cr_}),0)")
            ws.cell(r, HX + 10, f'=MAX(1,COUNTIFS({LL("B")},{cam}))')
        for col in range(HX + 7, HX + 11):
            ws.column_dimensions[L(col)].hidden = True
        bc = BubbleChart()
        bc.style = 18
        palette = [BLUE, GREEN, GOLD, ORANGE, BLUE_DK, "8C8C8C", "5B9BD5", "C55A11"]
        for j, cam in enumerate(cam_list):
            r = 6 + j
            se = Series(values=Reference(ws, min_col=HX + 9, min_row=r), xvalues=Reference(ws, min_col=HX + 8, min_row=r),
                        zvalues=Reference(ws, min_col=HX + 10, min_row=r), title=f"Cam {cam}")
            col = palette[j % len(palette)]
            se.graphicalProperties.solidFill = col
            se.graphicalProperties.line.solidFill = "FFFFFF"
            bc.series.append(se)
        style_chart(bc, None, x_title="Easting (m)", y_title="Northing (m)", w=29.2, h=10)
        bc.bubbleScale = 60
        bc.x_axis.number_format = "#,##0"
        bc.y_axis.number_format = "#,##0"
        es = [cameras[c]["easting"] for c in cam_list if cameras[c].get("easting")]
        ns = [cameras[c]["northing"] for c in cam_list if cameras[c].get("northing")]
        if es and ns:
            pad = max(max(es) - min(es), max(ns) - min(ns), 500) * 0.25
            bc.x_axis.scaling.min, bc.x_axis.scaling.max = round(min(es) - pad, -2), round(max(es) + pad, -2)
            bc.y_axis.scaling.min, bc.y_axis.scaling.max = round(min(ns) - pad, -2), round(max(ns) + pad, -2)
        ws.add_chart(bc, f"B{m0 + 1}")
    g = m0 + 1 + int(10 / 0.53) + 2

    section(ws, g, 2, 13, "HOW TO USE", INK)
    steps = [
        ("1", "AddaxAI: run the camera folder (site named like \"Cam 10\"), check labels, Export > Spreadsheet."),
        ("2", "TrailCam Linelist app: pick the AddaxAI export and this workbook, then Build."),
        ("3", "Linelist: fill yellow Direction cells and confirm orange Check rows (click Photo to see it)."),
        ("4", "Setup: confirm camera coordinates and deployed / retrieved dates."),
    ]
    for k, (num, txt) in enumerate(steps):
        r = g + 1 + k
        c = ws.cell(r, 2, num)
        c.font = F(11, True, "FFFFFF")
        c.fill = fill(BLUE)
        c.alignment = CENTER
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=13)
        d = ws.cell(r, 3, txt)
        d.font = F(10)
        d.alignment = Alignment(vertical="center", indent=1)
        for cc in range(3, 14):
            ws.cell(r, cc).border = B_ROW
        ws.row_dimensions[r].height = 20
    ws.column_dimensions["B"].width = 12.5
    k0 = g + len(steps) + 2
    for i, (bg, fg, lab) in enumerate([(YELLOW_TODO, INK, "Yellow = fill in"), (ORANGE_CHECK, "7F3F00", "Orange = check"),
                                       (INPUT_BG, INPUT_FG, "Blue text = you can edit")]):
        ws.merge_cells(start_row=k0, start_column=2 + 4 * i, end_row=k0, end_column=4 + 4 * i)
        c = ws.cell(k0, 2 + 4 * i, lab)
        c.fill = fill(bg)
        c.font = F(10, True, fg)
        c.alignment = CENTER
        for cc in range(2 + 4 * i, 5 + 4 * i):
            ws.cell(k0, cc).fill = fill(bg)
    ws.row_dimensions[k0].height = 22
    print_setup(ws, landscape=False, fit_height=1)

    wb.active = 0
    wb.save(out_path)
