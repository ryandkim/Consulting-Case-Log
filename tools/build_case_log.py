"""
Build Case Log — creates the Case Log Excel workbook (Case Log, Theme Tracker,
Theme Explorer, Coverage Matrix, Lists, How To Use).

Input:  nothing required. Optional --tag-samples runs the AI tagger on the sample rows
        (uses the Claude Code CLI on the user's subscription, no extra cost).
Output: Case_Log.xlsx  (the one-time setup macro converts it to .xlsm)
"""

import argparse
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import case_log_ai as ai  # noqa: E402

# ── Config ────────────────────────────────────────────────────────────────────

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_OUT = os.path.join(PROJECT_DIR, "Case_Log.xlsx")

NAVY = "1F3864"
INK = "222222"
MUTED = "6B7280"
FONT = "Calibri"
MAX_ROWS = 2000            # validation / formatting reach this far down the Case Log
MATRIX_ROWS = 30           # industry slots on the Coverage Matrix
MATRIX_COLS = 20           # problem slots on the Coverage Matrix
EXPLORER_ROWS = 150

CASE_COLUMNS = [  # (header, width)
    ("Case No", 8), ("Date", 12), ("Case Name / Source", 30), ("Industry", 20),
    ("Core Problems", 28), ("What Went Well", 46), ("To Improve", 46),
    ("Strength Tags", 30), ("Improvement Tags", 36), ("Last Tagged", 16),
    ("_AllTags", 10), ("_ProblemKey", 10), ("_HasNotes", 8),
    ("_AIStrengths", 10), ("_AIGaps", 10), ("_NotesSig", 10),
    ("_ManualAdd", 10), ("_ManualRemove", 10),   # your hand edits, remembered by Update Tags
]
HIDDEN_FROM = "_AllTags"
CALC = {  # calculated columns of the Cases table
    "Case No": "ROW()-ROW(Cases[[#Headers],[Case No]])",
    "_AllTags": '"; "&Cases[[#This Row],[Strength Tags]]&"; "&Cases[[#This Row],[Improvement Tags]]&";"',
    "_ProblemKey": '","&LOWER(SUBSTITUTE(SUBSTITUTE(Cases[[#This Row],[Core Problems]]," ",""),";",","))&","',
    "_HasNotes": '--(LEN(Cases[[#This Row],[What Went Well]]&Cases[[#This Row],[To Improve]])>0)',
}

SAMPLES = [
    ("2026-11-18", "SAMPLE (delete me): Coffee chain profitability", "Restaurants", "Profit Maximization",
     "Clear structure tailored to the client. Asked good clarifying questions about the goal.",
     "Rambled during the synthesis, took 2 minutes to get to the answer. Jumped into the math without "
     "writing out the equation first. Missed the main takeaway from the cost chart."),
    ("2026-11-25", "SAMPLE (delete me): Solar panel market entry", "Energy / Utilities",
     "Market Entry, Investment Decision",
     "Fast, accurate mental math. Strong final recommendation that included risks.",
     "Framework was basically the generic market-entry framework and buckets overlapped. "
     "Didn't drive the case, kept waiting for the interviewer to prompt the next step."),
    ("2026-12-03", "SAMPLE (delete me): Hotel chain acquisition", "Hotels / Hospitality", "M&A",
     "Confident delivery, very concise. Good brainstorm of synergies grouped into revenue vs cost.",
     "Still a bit long-winded at the start. Forgot to sanity check the valuation number."),
]

# ── Style helpers ─────────────────────────────────────────────────────────────

thin = Side(style="thin", color="D9D9D9")


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, size=18, bold=True, color=NAVY)
    ws["A2"] = sub
    ws["A2"].font = Font(name=FONT, size=10, italic=True, color=MUTED)
    ws.row_dimensions[1].height = 40
    ws.sheet_view.showGridLines = False


def body_font(cell, **kw):
    cell.font = Font(name=FONT, size=10, color=kw.pop("color", INK), **kw)


def make_table(ws, name, ref, headers, style, calc=None):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    t._initialise_columns()
    for col, h in zip(t.tableColumns, headers):
        col.name = h
        if calc and h in calc:
            col.calculatedColumnFormula = TableFormula(attr_text=calc[h])
    ws.add_table(t)
    return t


def add_name(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# ── Sheets ────────────────────────────────────────────────────────────────────

def build_lists(wb):
    ws = wb.create_sheet("Lists")
    ws.sheet_view.showGridLines = False
    blocks = [("A", "Industries", ai.DEFAULT_INDUSTRIES, 28),
              ("C", "Core Problems", ai.DEFAULT_PROBLEMS, 28),
              ("E", "Theme Categories", ai.CATEGORIES, 30),
              ("G", "Theme Status", ai.STATUSES, 14),
              ("I", "Theme Type", ai.TYPES, 12)]
    for col, head, values, width in blocks:
        c = ws[f"{col}1"]
        c.value = head
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        ws.column_dimensions[col].width = width
        for i, v in enumerate(values, start=2):
            body_font(ws.cell(row=i, column=ws[f"{col}1"].column, value=v))
    ws["K1"] = "Edit freely: add a row to Industries or Core Problems and the dropdowns + Coverage Matrix pick it up."
    body_font(ws["K1"], italic=True, color=MUTED)
    add_name(wb, "IndustryList", "OFFSET(Lists!$A$2,0,0,MAX(1,COUNTA(Lists!$A$2:$A$200)),1)")
    add_name(wb, "ProblemList", "OFFSET(Lists!$C$2,0,0,MAX(1,COUNTA(Lists!$C$2:$C$200)),1)")
    add_name(wb, "CategoryList", "OFFSET(Lists!$E$2,0,0,MAX(1,COUNTA(Lists!$E$2:$E$50)),1)")
    add_name(wb, "StatusList", "Lists!$G$2:$G$4")
    add_name(wb, "TypeList", "Lists!$I$2:$I$3")
    return ws


def build_case_log(wb, samples):
    ws = wb.active
    ws.title = "Case Log"
    title(ws, "Case Interview Log",
          "Add a row per case. Type raw notes in What Went Well / To Improve, then click "
          "Update Tags. Tag columns fill automatically; edit them directly any time (your edits are kept).")
    ws["A3"] = "Highlight a theme:"
    ws["A3"].font = Font(name=FONT, size=10, bold=True, color=NAVY)
    ws.merge_cells("A3:B3")
    hl = ws["C3"]
    hl.fill = PatternFill("solid", fgColor="FFF2CC")
    hl.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font(hl, bold=True)
    ws["D3"] = "◀ pick a theme to shade every case that has it (clear the cell to turn off)"
    body_font(ws["D3"], italic=True, color=MUTED)

    headers = [h for h, _ in CASE_COLUMNS]
    hdr_row, first = 4, 5
    rows = samples or [("", "", "", "", "", "")]
    last = first + len(rows) - 1
    for i, h in enumerate(headers, start=1):
        ws.cell(row=hdr_row, column=i, value=h)
        ws.column_dimensions[get_column_letter(i)].width = CASE_COLUMNS[i - 1][1]
    for r, s in enumerate(rows, start=first):
        date, name, ind, prob, well, imp = s
        vals = {"Date": ai.dt.date.fromisoformat(date) if date else None,
                "Case Name / Source": name, "Industry": ind, "Core Problems": prob,
                "What Went Well": well, "To Improve": imp}
        for i, h in enumerate(headers, start=1):
            c = ws.cell(row=r, column=i)
            if h in CALC:
                c.value = "=" + CALC[h]
            elif h in vals:
                c.value = vals[h]
            body_font(c)
            c.alignment = Alignment(vertical="top", wrap_text=h in (
                "Case Name / Source", "Core Problems", "What Went Well", "To Improve",
                "Strength Tags", "Improvement Tags"))
    end_col = get_column_letter(len(headers))
    make_table(ws, "Cases", f"A{hdr_row}:{end_col}{last}", headers, "TableStyleMedium2", CALC)
    for c in ws[hdr_row]:
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    ws.row_dimensions[hdr_row].height = 30

    col = {h: get_column_letter(i) for i, h in enumerate(headers, start=1)}
    # formats for the whole working range (also rows added later)
    for r in range(first, MAX_ROWS + 1):
        ws[f"{col['Date']}{r}"].number_format = "mmm d, yyyy"
    for h in headers[headers.index(HIDDEN_FROM):]:
        ws.column_dimensions[col[h]].hidden = True

    dv_ind = DataValidation(type="list", formula1="=IndustryList", allow_blank=True,
                            showErrorMessage=True, errorTitle="Industry",
                            error="Pick an industry from the list (add new ones on the Lists tab).")
    dv_ind.add(f"{col['Industry']}{first}:{col['Industry']}{MAX_ROWS}")
    dv_prob = DataValidation(type="custom", formula1="=TRUE", allow_blank=True,
                             showInputMessage=True, promptTitle="Core Problems",
                             prompt="Type one or more, separated by commas, e.g. Market Entry, Pricing. "
                                    "Options are on the Lists tab. Update Tags tidies spelling.")
    dv_prob.add(f"{col['Core Problems']}{first}:{col['Core Problems']}{MAX_ROWS}")
    dv_tags = DataValidation(type="custom", formula1="=TRUE", allow_blank=True,
                             showInputMessage=True, promptTitle="Edit tags freely",
                             prompt="Theme names separated by semicolons. Add, delete or move tags; "
                                    "Update Tags keeps your edits. New names become new themes.")
    dv_tags.add(f"{col['Strength Tags']}{first}:{col['Improvement Tags']}{MAX_ROWS}")
    dv_hl = DataValidation(type="list", formula1='=INDIRECT("Themes[Theme]")', allow_blank=True)
    dv_hl.add("C3")
    for dv in (dv_ind, dv_prob, dv_tags, dv_hl):
        ws.add_data_validation(dv)

    ws.conditional_formatting.add(
        f"A{first}:{col['Last Tagged']}{MAX_ROWS}",
        FormulaRule(formula=[f'AND($C$3<>"",ISNUMBER(FIND("; "&$C$3&";",${col["_AllTags"]}{first})))'],
                    fill=PatternFill("solid", fgColor="FFE699"), font=Font(bold=True)))
    ws.freeze_panes = f"D{first}"
    return ws


def build_theme_tracker(wb, theme_rows):
    ws = wb.create_sheet("Theme Tracker")
    title(ws, "Theme Tracker: your development pattern",
          "One row per feedback theme. Edit freely: add a row, type a new name in Rename To, "
          "or set Status to Locked / Retired. Changes apply on the next Update Tags.")
    ws["A3"] = ("Status: Active = Claude may use and tidy it · Locked = Claude uses it but never rewords "
                "or merges it · Retired = removed from every case and never suggested again. "
                "Rename To an existing theme's name to merge the two.")
    body_font(ws["A3"], italic=True, color=MUTED)
    hdr = 5
    widths = [30, 10, 26, 60, 10, 22, 10, 10, 13, 13, 10, 20]
    for i, (h, w) in enumerate(zip(ai.THEME_COLUMNS, widths), start=1):
        ws.cell(row=hdr, column=i, value=h)
        ws.column_dimensions[get_column_letter(i)].width = w
    for r, row in enumerate(theme_rows, start=hdr + 1):
        for i, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=i, value=v if v != "" else None)
            body_font(c)
            c.alignment = Alignment(vertical="top", wrap_text=(i == 4))
    last = hdr + len(theme_rows)
    make_table(ws, "Themes", f"A{hdr}:L{last}", ai.THEME_COLUMNS, "TableStyleMedium4")
    for c in ws[hdr]:
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in range(hdr + 1, 501):
        ws[f"H{r}"].number_format = "0%"
        ws[f"I{r}"].number_format = "mmm d, yyyy"
        ws[f"J{r}"].number_format = "mmm d, yyyy"
    for f, rng in (("=TypeList", f"B{hdr+1}:B500"), ("=CategoryList", f"C{hdr+1}:C500"),
                   ("=StatusList", f"E{hdr+1}:E500")):
        dv = DataValidation(type="list", formula1=f, allow_blank=True)
        dv.add(rng)
        ws.add_data_validation(dv)
    rng = f"A{hdr+1}:L500"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$E{hdr+1}="Retired"'],
                                  font=Font(color="A6A6A6", italic=True, strike=True)))
    ws.conditional_formatting.add(f"B{hdr+1}:B500", FormulaRule(
        formula=[f'$B{hdr+1}="Gap"'], fill=PatternFill("solid", fgColor="FCE4E4"), font=Font(color="9C0006")))
    ws.conditional_formatting.add(f"B{hdr+1}:B500", FormulaRule(
        formula=[f'$B{hdr+1}="Strength"'], fill=PatternFill("solid", fgColor="E2F0D9"), font=Font(color="006100")))
    ws.conditional_formatting.add(f"G{hdr+1}:G500", DataBarRule(
        start_type="num", start_value=0, end_type="max", color="5B9BD5"))
    ws.conditional_formatting.add(f"L{hdr+1}:L500", FormulaRule(
        formula=[f'OR(ISNUMBER(SEARCH("Improving",$L{hdr+1})),ISNUMBER(SEARCH("stronger",$L{hdr+1})))'],
        font=Font(color="006100", bold=True)))
    ws.conditional_formatting.add(f"L{hdr+1}:L500", FormulaRule(
        formula=[f'OR(ISNUMBER(SEARCH("more",$L{hdr+1})),ISNUMBER(SEARCH("Fading",$L{hdr+1})))'],
        font=Font(color="9C0006", bold=True)))
    ws.freeze_panes = f"B{hdr+1}"
    return ws


def build_explorer(wb):
    ws = wb.create_sheet("Theme Explorer")
    title(ws, "Theme Explorer", "Pick a theme to list every case where it came up.")
    ws["A3"] = "Theme:"
    ws["A3"].font = Font(name=FONT, bold=True, color=NAVY)
    pick = ws["B3"]
    pick.fill = PatternFill("solid", fgColor="FFF2CC")
    pick.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font(pick, bold=True)
    dv = DataValidation(type="list", formula1='=INDIRECT("Themes[Theme]")', allow_blank=True)
    dv.add("B3")
    ws.add_data_validation(dv)
    lookups = [
        ("Definition", 'IFERROR(INDEX(Themes[Definition],MATCH($B$3,Themes[Theme],0)),"")'),
        ("Type", 'IFERROR(INDEX(Themes[Type],MATCH($B$3,Themes[Theme],0)),"")'),
        ("Cases hit", 'IFERROR(INDEX(Themes[Cases Hit],MATCH($B$3,Themes[Theme],0)),"")'),
        ("Trend", 'IFERROR(INDEX(Themes[Trend],MATCH($B$3,Themes[Theme],0)),"")'),
    ]
    for i, (lab, f) in enumerate(lookups):
        ws.cell(row=3, column=4 + 2 * i, value=lab + ":").font = Font(name=FONT, size=10, bold=True, color=MUTED)
        c = ws.cell(row=3, column=5 + 2 * i, value=f'=IF($B$3="","",{f})')
        body_font(c)
    hdr = 6
    cols = [("#", 5, None), ("Case No", 8, "Case No"), ("Date", 12, "Date"),
            ("Case Name / Source", 32, "Case Name / Source"), ("Industry", 20, "Industry"),
            ("Core Problems", 26, "Core Problems"), ("Strength Tags", 30, "Strength Tags"),
            ("Improvement Tags", 34, "Improvement Tags"), ("What Went Well", 44, "What Went Well"),
            ("To Improve", 44, "To Improve")]
    for i, (h, w, _) in enumerate(cols, start=1):
        c = ws.cell(row=hdr, column=i, value=h)
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in range(hdr + 1, hdr + 1 + EXPLORER_ROWS):
        k = r - hdr
        ws.cell(row=r, column=1, value=(
            f'=IF($B$3="","",IFERROR(_xlfn.AGGREGATE(15,6,(ROW(Cases[Case No])-ROW(Cases[#Headers]))'
            f'/ISNUMBER(FIND("; "&$B$3&";",Cases[_AllTags])),{k}),""))'))
        ws.cell(row=r, column=1).font = Font(name=FONT, size=9, color="A6A6A6")
        for i, (_, _, src) in enumerate(cols[1:], start=2):
            c = ws.cell(row=r, column=i, value=(
                f'=IF($A{r}="","",IF(INDEX(Cases[{src}],$A{r})="","",INDEX(Cases[{src}],$A{r})))'))
            body_font(c)
            c.alignment = Alignment(vertical="top", wrap_text=i >= 4)
            if src == "Date":
                c.number_format = "mmm d, yyyy"
    ws.freeze_panes = f"A{hdr+1}"
    return ws


def build_matrix(wb):
    ws = wb.create_sheet("Coverage Matrix")
    title(ws, "Coverage Matrix: cases done by Industry × Core Problem",
          "Counts update live from the Case Log. Darkest green = done most · darkest red = done least "
          "(including never). A case with 2 problem types counts once in each column.")
    ws["A3"] = "Total cases logged:"
    ws["A3"].font = Font(name=FONT, bold=True, color=NAVY)
    ws["B3"] = "=SUM(Cases[_HasNotes])"
    ws["B3"].font = Font(name=FONT, bold=True, size=12, color=NAVY)
    hdr, first = 5, 6
    lastr = first + MATRIX_ROWS - 1
    lastc = 1 + MATRIX_COLS
    tot_c = get_column_letter(lastc + 1)
    ws.cell(row=hdr, column=1, value="Industry ↓  /  Problem →")
    ws.column_dimensions["A"].width = 26
    for j in range(2, lastc + 1):
        L = get_column_letter(j)
        ws.cell(row=hdr, column=j, value=f'=IFERROR(INDEX(Lists!$C:$C,{j})&"","")')
        ws.column_dimensions[L].width = 11
    ws.cell(row=hdr, column=lastc + 1, value="Total cases (industry)")
    ws.column_dimensions[tot_c].width = 12
    for r in range(first, lastr + 1):
        ws.cell(row=r, column=1, value=f'=IFERROR(INDEX(Lists!$A:$A,{r - first + 2})&"","")')
        for j in range(2, lastc + 1):
            L = get_column_letter(j)
            ws.cell(row=r, column=j, value=(
                f'=IF(OR($A{r}="",{L}${hdr}=""),"",COUNTIFS(Cases[Industry],$A{r},'
                f'Cases[_ProblemKey],"*,"&LOWER(SUBSTITUTE({L}${hdr}," ",""))&",*"))'))
        ws.cell(row=r, column=lastc + 1, value=f'=IF($A{r}="","",COUNTIF(Cases[Industry],$A{r}))')
    tr = lastr + 1
    ws.cell(row=tr, column=1, value="Total cases (problem)")
    for j in range(2, lastc + 1):
        L = get_column_letter(j)
        ws.cell(row=tr, column=j, value=(
            f'=IF({L}${hdr}="","",COUNTIF(Cases[_ProblemKey],"*,"&LOWER(SUBSTITUTE({L}${hdr}," ",""))&",*"))'))
    # styling
    for j in range(1, lastc + 2):
        c = ws.cell(row=hdr, column=j)
        c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    ws.row_dimensions[hdr].height = 44
    for r in range(first, tr + 1):
        for j in range(1, lastc + 2):
            c = ws.cell(row=r, column=j)
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            bold = j == 1 or j == lastc + 1 or r == tr
            c.font = Font(name=FONT, size=10, bold=bold, color=NAVY if j == 1 else INK)
            if j > 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
            if j == lastc + 1 or r == tr:
                c.fill = PatternFill("solid", fgColor="EDEFF5")
    grid = f"B{first}:{get_column_letter(lastc)}{lastr}"
    ws.conditional_formatting.add(grid, ColorScaleRule(
        start_type="min", start_color="E06666",
        mid_type="percentile", mid_value=50, mid_color="FFE699",
        end_type="max", end_color="57BB8A"))
    ws.freeze_panes = f"B{first}"
    return ws


def build_howto(wb):
    ws = wb.create_sheet("How To Use")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 120
    lines = [
        ("How to use your Case Log", "h"),
        ("Every case", "s"),
        ("1. Case Log tab: add a row (type in the first empty row under the table; it grows automatically).", ""),
        ("2. Fill Date, Case Name / Source, Industry (dropdown) and Core Problems (comma-separated).", ""),
        ("3. Paste raw notes into What Went Well and To Improve. Messy is fine.", ""),
        ("4. Click Update Tags. Claude reads the new or changed notes and fills Strength / Improvement Tags "
         "(about 20-60 seconds). Then save (Cmd+S).", ""),
        ("Seeing patterns", "s"),
        ("• Theme Tracker: how often each theme shows up, when you first/last got it, and whether it's improving.", ""),
        ("• Theme Explorer: pick a theme to list every case where it came up.", ""),
        ("• Case Log: pick a theme in the yellow 'Highlight a theme' box, or use the column filter "
         "(Text Filters > Contains) on the tag columns.", ""),
        ("• Coverage Matrix: which Industry × Problem combinations you've practised most (green) and least (red).", ""),
        ("Manual control (your edits always win)", "s"),
        ("• Edit Strength Tags / Improvement Tags directly: add, delete or move theme names (separated by "
         "semicolons). Update Tags remembers your edits and never undoes them. A new name becomes a new theme.", ""),
        ("• Theme Tracker: add a theme row, type a new name in Rename To (or an existing name to merge), "
         "or set Status to Locked / Retired. Click Update Tags to apply.", ""),
        ("• Re-tag All Cases button: asks Claude to re-read every case from scratch (slower).", ""),
        ("One-time setup (2 minutes)", "s"),
        ("1. Open this file in Excel. Tools menu > Macro > Visual Basic Editor.", ""),
        ("2. In the editor: File > Import File… and choose excel/CaseLogUpdate.bas (in the case-log folder). Close the editor.", ""),
        ("3. Tools > Macro > Macros… > pick SetupCaseLog > Run. It adds the buttons and saves the file as "
         "Case_Log.xlsm. If Excel asks for permission to save, click Grant Access.", ""),
        ("4. From now on open Case_Log.xlsm and click Enable Macros if asked.", ""),
        ("Cost: none. Update Tags runs on the Claude app already on this Mac (your existing subscription).", "n"),
    ]
    for i, (t, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=t)
        if kind == "h":
            c.font = Font(name=FONT, size=18, bold=True, color=NAVY)
        elif kind == "s":
            c.font = Font(name=FONT, size=12, bold=True, color=NAVY)
        elif kind == "n":
            c.font = Font(name=FONT, size=10, italic=True, color=MUTED)
        else:
            body_font(c)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return ws


# ── AI pre-tagging of samples ─────────────────────────────────────────────────

def tag_samples(samples):
    """Run the real tagger on the sample rows; returns (summary, case_results, theme_rows)."""
    RS, US = ai.RS, ai.US
    recs = [US.join(["OPT", "0"])] + [US.join(["P", p]) for p in ai.DEFAULT_PROBLEMS]
    for i, (date, name, ind, prob, well, imp) in enumerate(samples, start=1):
        recs.append(US.join(["C", str(i), date, ind, prob, well, imp, "", "", "", "", ""]))
    return ai.process(RS.join(recs))


# ── Entry point ───────────────────────────────────────────────────────────────

def run():
    ap = argparse.ArgumentParser(description="Build the Case Log workbook")
    ap.add_argument("--out", default=DEFAULT_OUT)
    ap.add_argument("--no-samples", action="store_true", help="start with an empty log")
    ap.add_argument("--tag-samples", action="store_true", help="pre-tag the sample rows with Claude")
    args = ap.parse_args()

    samples = [] if args.no_samples else SAMPLES
    theme_rows = [[n, t, c, d, "Active", ""] + ai.theme_formulas() for n, t, c, d in ai.STARTER_THEMES]
    case_results = []
    if samples and args.tag_samples:
        summary, case_results, theme_rows = tag_samples(samples)
        print("AI:", summary)

    wb = Workbook()
    build_lists(wb)
    ws = build_case_log(wb, samples)
    build_theme_tracker(wb, theme_rows)
    build_explorer(wb)
    build_matrix(wb)
    build_howto(wb)
    wb.move_sheet("Lists", offset=10)

    # write AI results into the sample rows
    hdrs = [h for h, _ in CASE_COLUMNS]
    target = {"Strength Tags": 1, "Improvement Tags": 2, "_AIStrengths": 3, "_AIGaps": 4,
              "_NotesSig": 7, "Last Tagged": 8, "Core Problems": 9}
    for res in case_results:
        r = 4 + int(res[0])
        for h, idx in target.items():
            ws.cell(row=r, column=hdrs.index(h) + 1, value=res[idx] or None)

    os.makedirs(os.path.dirname(args.out), exist_ok=True)
    wb.save(args.out)
    print("Saved:", args.out)


if __name__ == "__main__":
    run()
