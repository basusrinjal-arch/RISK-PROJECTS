"""
build_excel.py
==============
Assembles the ECL Reserve Walk & Lineage Pack workbook from the engine
output in ./output.

Rule followed throughout: the engine's raw results go in as values, and
everything derived from them - coverage ratios, deltas, running totals,
weighted contributions, the roll-forward plug, the tie-outs and the whole
loan-level trace - is a live Excel formula, so the workbook recalculates
if an assumption is changed.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
OUT = HERE / "output"
XLSX = OUT / "ECL_Reserve_Walk_and_Lineage_Pack.xlsx"

ARIAL = "Arial"
NAVY = "1F3B5C"
LIGHT = "EAF0F6"
RULE = "C9D6E3"

F_TITLE = Font(name=ARIAL, size=16, bold=True, color=NAVY)
F_SUB = Font(name=ARIAL, size=10, italic=True, color="555555")
F_H1 = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
F_H2 = Font(name=ARIAL, size=11, bold=True, color=NAVY)
F_BODY = Font(name=ARIAL, size=10)
F_BOLD = Font(name=ARIAL, size=10, bold=True)
F_INPUT = Font(name=ARIAL, size=10, color="0000FF")
F_LINK = Font(name=ARIAL, size=10, color="008000")
F_NOTE = Font(name=ARIAL, size=9, italic=True, color="555555")
F_CODE = Font(name="Consolas", size=9)

FILL_H = PatternFill("solid", fgColor=NAVY)
FILL_KEY = PatternFill("solid", fgColor="FFF2CC")

THIN = Side(style="thin", color=RULE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOPRULE = Border(top=Side(style="medium", color=NAVY))

CR = '#,##0.00;(#,##0.00);"-"'
PCT = '0.00%;(0.00%);"-"'
PCT1 = '0.0%;(0.0%);"-"'
NUM = '#,##0;(#,##0);"-"'
D4 = '#,##0.0000'
D6 = '#,##0.000000'

A = {}          # anchors: cell references shared between sheets


def read(name):
    return pd.read_csv(OUT / f"{name}.csv")


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    ws.row_dimensions[1].height = 22
    if sub:
        ws["A2"] = sub
        ws["A2"].font = F_SUB


def header_row(ws, row, headers, start_col=1, widths=None, height=30):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_H1
        c.fill = FILL_H
        c.alignment = Alignment(horizontal="center", vertical="center",
                                wrap_text=True)
        c.border = BOX
    ws.row_dimensions[row].height = height
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + i)].width = w


def section(ws, row, text, span=10):
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_H2
    for i in range(span):
        ws.cell(row=row, column=1 + i).border = TOPRULE
    ws.row_dimensions[row].height = 20
    return row + 1


def note(ws, row, text, col=1):
    c = ws.cell(row=row, column=col, value=text)
    c.font = F_NOTE
    return row + 1


def para(ws, row, text, span=6, height=32):
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_BODY
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    ws.row_dimensions[row].height = height
    return row + 1


def put(ws, row, col, value, font=F_BODY, fmt=None, fill=None, border=True,
        align=None, wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BOX
    if align or wrap:
        c.alignment = Alignment(horizontal=align, wrap_text=wrap,
                                vertical="top" if wrap else None)
    return c


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


# ======================================================================
# ASSUMPTIONS
# ======================================================================
def build_assumptions(wb, macro, scalars):
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    title(ws, "Assumptions and model parameters",
          "Blue = input. Everything the engine reads is on this sheet; every "
          "other tab points here.")
    widths(ws, dict(zip("ABCDEFGHIJ", [36, 15, 15, 15, 15, 15, 15, 15, 15, 15])))

    r = 4
    r = section(ws, r, "1. SEGMENT MODEL PARAMETERS")
    header_row(ws, r, ["Parameter", "Home Loan", "LAP", "Auto Loan",
                       "Personal Loan", "Credit Card"])
    r += 1
    rows = [
        ("LGD base - Q1 model", [0.18, 0.28, 0.42, 0.72, 0.78], PCT1),
        ("LGD base - Q2 model (recalibrated)", [0.19, 0.28, 0.42, 0.68, 0.78], PCT1),
        ("CCF on undrawn - Q1", [0, 0, 0, 0, 0.45], PCT1),
        ("CCF on undrawn - Q2 (recalibrated)", [0, 0, 0, 0, 0.52], PCT1),
        ("Hazard beta, unemployment", [0.24, 0.28, 0.30, 0.38, 0.42], D4),
        ("Hazard beta, GDP growth", [0.07, 0.09, 0.10, 0.13, 0.14], D4),
        ("LGD beta, house price growth", [0.020, 0.026, 0.008, 0.0, 0.0], D4),
        ("Recovery lag once impaired (months)", [30, 26, 12, 15, 10], NUM),
        ("Overlay rate - Q1", [0.0, 0.030, 0.0, 0.070, 0.070], PCT1),
        ("Overlay rate - Q2", [0.0, 0.0, 0.0, 0.105, 0.105], PCT1),
    ]
    keys = ["lgd_q1", "lgd_q2", "ccf_q1", "ccf_q2", "b_u", "b_g", "b_h",
            "lag", "ov_q1", "ov_q2"]
    for (label, vals, fmt), key in zip(rows, keys):
        put(ws, r, 1, label, F_BOLD)
        for i, v in enumerate(vals):
            put(ws, r, 2 + i, v, F_INPUT, fmt)
        A[f"assum_{key}_row"] = r
        r += 1
    r = note(ws, r, "Q2 recalibration approved by model risk: Personal Loan LGD "
                    "72% -> 68% on three further years of recovery data; Credit "
                    "Card CCF 45% -> 52% after a pre-default drawdown study; "
                    "Home Loan LGD 18% -> 19% on a longer realisation timeline.")
    r = note(ws, r, "Q2 overlays: unsecured sector overlay raised 7% -> 10.5% on "
                    "early-vintage delinquency the model has not yet absorbed; "
                    "LAP data-quality overlay released after the collateral "
                    "revaluation backlog was cleared.")
    r += 1

    r = section(ws, r, "2. STAGING POLICY (IFRS 9 / Ind AS 109)")
    header_row(ws, r, ["Rule", "Value", "Note"], widths=[36, 15, 90])
    r += 1
    staging = [
        ("dpd3", "Stage 3 - days past due", 90, NUM,
         "Default definition; rebuttable presumption under IFRS 9"),
        ("dpd2", "Stage 2 - days past due backstop", 30, NUM,
         "Rebuttable presumption of a significant increase in credit risk"),
        ("sicr_rel", "Stage 2 - relative PD trigger", 2.0, '0.0"x"',
         "Current 12-month point-in-time PD divided by PD at origination"),
        ("sicr_abs", "Stage 2 - absolute PD floor", 0.005, PCT1,
         "Both tests must be breached before a loan moves to Stage 2"),
        ("rs", "Reasonable & supportable forecast (years)", 2, NUM,
         "Explicit macro forecast before reversion begins"),
        ("rev", "Reversion period (years)", 1, NUM,
         "Straight-line glide back to the through-the-cycle hazard"),
        ("life", "Behavioural life cap (months)", 120, NUM,
         "Lifetime ECL is capped at expected behavioural life, not "
         "contractual term"),
        ("floor", "LGD floor", 0.02, PCT1, "LGD cap is 95%"),
        ("s3up", "Stage 3 loss severity uplift", 1.10, '0.00"x"',
         "Applied to LGD once a loan is credit-impaired"),
    ]
    for key, label, val, fmt, nt in staging:
        put(ws, r, 1, label, F_BOLD)
        put(ws, r, 2, val, F_INPUT, fmt)
        put(ws, r, 3, nt, F_BODY, wrap=True)
        A[f"assum_{key}"] = f"$B${r}"
        r += 1
    r += 1

    r = section(ws, r, "3. MACRO SCENARIOS")
    header_row(ws, r, ["Quarter", "Scenario", "Weight", "Year",
                       "Unemployment %", "GDP growth %",
                       "House price growth %"],
               widths=[36, 15, 15, 15, 17, 17, 22])
    r += 1
    for _, m in macro.iterrows():
        put(ws, r, 1, m.reporting_qtr, F_BODY)
        put(ws, r, 2, m.scenario, F_BODY)
        put(ws, r, 3, m.weight, F_INPUT, PCT1)
        put(ws, r, 4, int(m.forecast_year), F_BODY, "0")
        put(ws, r, 5, m.unemployment_pct, F_INPUT, '0.00')
        put(ws, r, 6, m.gdp_growth_pct, F_INPUT, '0.00')
        put(ws, r, 7, m.hpi_growth_pct, F_INPUT, '0.00')
        r += 1
    put(ws, r, 1, "Through-the-cycle anchors", F_BOLD)
    put(ws, r, 5, 7.4, F_INPUT, '0.00')
    put(ws, r, 6, 6.5, F_INPUT, '0.00')
    put(ws, r, 7, 5.0, F_INPUT, '0.00')
    r += 1
    r = note(ws, r, "Hazard scalar for year y = 1 + w(y) x [ exp( beta_u x "
                    "(u(y) - u_ttc) - beta_g x (g(y) - g_ttc) ) - 1 ], where "
                    "w(y) is 1 through the reasonable & supportable period and "
                    "glides to zero over the reversion period. LGD scalar works "
                    "the same way off house price growth.")
    r += 1

    r = section(ws, r, "4. HAZARD AND LGD SCALARS USED BY THE ENGINE")
    header_row(ws, r, ["Quarter", "Segment", "Scenario", "Year",
                       "Hazard scalar", "LGD scalar", "Weight"])
    r += 1
    A["scal_first"] = r
    for _, s in scalars.iterrows():
        put(ws, r, 1, s.reporting_qtr, F_BODY)
        put(ws, r, 2, s.segment, F_BODY)
        put(ws, r, 3, s.scenario, F_BODY)
        put(ws, r, 4, int(s.year), F_BODY, "0")
        put(ws, r, 5, s.hazard_scalar, F_BODY, D4)
        put(ws, r, 6, s.lgd_scalar, F_BODY, D4)
        put(ws, r, 7, s.weight, F_BODY, PCT1)
        r += 1
    A["scal_last"] = r - 1
    note(ws, r, "Derived from section 3 by the engine. The Loan Trace tab reads "
                "these with SUMIFS, so a change in section 3 flows through "
                "only after the engine is re-run.")


# ======================================================================
def build_rollforward(wb, head):
    ws = wb.create_sheet("Roll Forward")
    ws.sheet_view.showGridLines = False
    title(ws, "Allowance roll-forward",
          "The accounting identity that links the balance sheet to the P&L. "
          "INR crore.")
    widths(ws, {"A": 8, "B": 52, "C": 18, "D": 10, "E": 78})

    r = 4
    header_row(ws, r, ["", "Item", "INR crore", "", "Note"],
               widths=[8, 52, 18, 10, 78])
    r += 1
    rows = {}
    rows["open"] = r
    put(ws, r, 2, "Opening allowance, 31-Mar-2027", F_BOLD)
    put(ws, r, 3, float(head.opening_ecl_cr), F_INPUT, CR)
    put(ws, r, 5, "Engine output on the opening tape, with the opening macro, "
                  "model and overlay state", F_NOTE, border=False)
    r += 1
    rows["prov"] = r
    put(ws, r, 2, "Add: provision expense charged to P&L", F_BODY)
    r += 1
    rows["co"] = r
    put(ws, r, 2, "Less: gross charge-offs", F_BODY)
    put(ws, r, 3, float(head.gross_chargeoffs_cr), F_INPUT, CR)
    put(ws, r, 5, f"85% of the balance of the "
                  f"{int(head.loans_written_off)} Stage 3 loans written off in "
                  f"the quarter", F_NOTE, border=False)
    r += 1
    rows["rec"] = r
    put(ws, r, 2, "Add: recoveries of amounts previously written off", F_BODY)
    put(ws, r, 3, float(head.recoveries_cr), F_INPUT, CR)
    put(ws, r, 5, "14% of gross charge-offs", F_NOTE, border=False)
    r += 1
    rows["close"] = r
    put(ws, r, 2, "Closing allowance, 30-Jun-2027", F_BOLD)
    put(ws, r, 3, float(head.closing_ecl_cr), F_INPUT, CR, fill=FILL_KEY)
    put(ws, r, 5, "Engine output on the closing tape, with the closing macro, "
                  "model and overlay state", F_NOTE, border=False)
    put(ws, rows["prov"], 3,
        f"=C{rows['close']}-C{rows['open']}+C{rows['co']}-C{rows['rec']}",
        F_BODY, CR)
    put(ws, rows["prov"], 5, "Falls out as the plug: closing less opening, plus "
                             "charge-offs, less recoveries", F_NOTE, border=False)
    A["rf_co"] = f"'Roll Forward'!$C${rows['co']}"
    A["rf_rec"] = f"'Roll Forward'!$C${rows['rec']}"
    A["rf_open"] = f"'Roll Forward'!$C${rows['open']}"
    A["rf_close"] = f"'Roll Forward'!$C${rows['close']}"
    A["rf_prov"] = f"'Roll Forward'!$C${rows['prov']}"
    r += 2

    r = section(ws, r, "PROVISION EXPENSE = NET CHARGE-OFFS + RESERVE BUILD")
    nco = r
    put(ws, r, 2, "Net charge-offs", F_BODY)
    put(ws, r, 3, f"=C{rows['co']}-C{rows['rec']}", F_BODY, CR)
    r += 1
    put(ws, r, 2, "Reserve build (closing less opening)", F_BODY)
    put(ws, r, 3, f"=C{rows['close']}-C{rows['open']}", F_BODY, CR)
    r += 1
    put(ws, r, 2, "Provision expense", F_BOLD)
    put(ws, r, 3, f"=C{nco}+C{nco+1}", F_BOLD, CR, fill=FILL_KEY)
    r += 1
    put(ws, r, 2, "Check: agrees with the plug above", F_BODY)
    put(ws, r, 3, f"=ROUND(C{nco+2}-C{rows['prov']},6)", F_BODY, CR)
    put(ws, r, 4, f'=IF(ABS(C{r})<0.0001,"TIE","BREAK")', F_BOLD,
        align="center")
    A["rf_nco"] = f"'Roll Forward'!$C${nco}"
    r += 2

    r = section(ws, r, "RATIOS")
    for label, formula, fmt in [
        ("Annualised net charge-off rate on opening exposure",
         f"=IFERROR(4*C{nco}/{A['sa_ead_q1']},0)", PCT),
        ("Provision expense as % of the opening allowance",
         f"=IFERROR(C{rows['prov']}/C{rows['open']},0)", PCT1),
        ("Coverage ratio, opening",
         f"=IFERROR(C{rows['open']}/{A['sa_ead_q1']},0)", PCT),
        ("Coverage ratio, closing",
         f"=IFERROR(C{rows['close']}/{A['sa_ead_q2']},0)", PCT),
    ]:
        put(ws, r, 2, label, F_BODY)
        put(ws, r, 3, formula, F_BODY, fmt)
        r += 1
    note(ws, r + 1, "Provision expense = net charge-offs + reserve build. Know "
                    "this cold: it is the line that connects the P&L charge to "
                    "the balance-sheet allowance.")


# ======================================================================
def build_segment(wb, segcmp, segsum):
    ws = wb.create_sheet("Segment Analysis")
    ws.sheet_view.showGridLines = False
    title(ws, "Segment analysis", "Where the movement actually sits. INR crore.")
    widths(ws, dict(zip("ABCDEFGHIJK",
                        [20, 14, 14, 14, 14, 13, 13, 15, 13, 13, 20])))

    r = 4
    header_row(ws, r, ["Segment", "EAD Q1", "EAD Q2", "ECL Q1", "ECL Q2",
                       "Coverage Q1", "Coverage Q2", "ECL change",
                       "ECL change %", "EAD change %",
                       "Coverage change (bps)"])
    r += 1
    first = r
    for _, s in segcmp.iterrows():
        put(ws, r, 1, s.segment, F_BOLD)
        put(ws, r, 2, float(s.ead_q1_cr), F_INPUT, CR)
        put(ws, r, 3, float(s.ead_q2_cr), F_INPUT, CR)
        put(ws, r, 4, float(s.ecl_q1_cr), F_INPUT, CR)
        put(ws, r, 5, float(s.ecl_q2_cr), F_INPUT, CR)
        put(ws, r, 6, f"=IFERROR(D{r}/B{r},0)", F_BODY, PCT)
        put(ws, r, 7, f"=IFERROR(E{r}/C{r},0)", F_BODY, PCT)
        put(ws, r, 8, f"=E{r}-D{r}", F_BODY, CR)
        put(ws, r, 9, f"=IFERROR(E{r}/D{r}-1,0)", F_BODY, PCT1)
        put(ws, r, 10, f"=IFERROR(C{r}/B{r}-1,0)", F_BODY, PCT1)
        put(ws, r, 11, f"=(G{r}-F{r})*10000", F_BODY, '#,##0')
        r += 1
    last = r - 1
    put(ws, r, 1, "Total", F_BOLD)
    for col in range(2, 6):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{first}:{L}{last})", F_BOLD, CR)
    put(ws, r, 6, f"=IFERROR(D{r}/B{r},0)", F_BOLD, PCT)
    put(ws, r, 7, f"=IFERROR(E{r}/C{r},0)", F_BOLD, PCT)
    put(ws, r, 8, f"=E{r}-D{r}", F_BOLD, CR)
    put(ws, r, 9, f"=IFERROR(E{r}/D{r}-1,0)", F_BOLD, PCT1)
    put(ws, r, 10, f"=IFERROR(C{r}/B{r}-1,0)", F_BOLD, PCT1)
    put(ws, r, 11, f"=(G{r}-F{r})*10000", F_BOLD, '#,##0')
    A["sa_ead_q1"] = f"'Segment Analysis'!$B${r}"
    A["sa_ead_q2"] = f"'Segment Analysis'!$C${r}"
    A["sa_ecl_q1"] = f"'Segment Analysis'!$D${r}"
    A["sa_ecl_q2"] = f"'Segment Analysis'!$E${r}"
    r += 2

    r = section(ws, r, "CLOSING RESERVE BY SEGMENT AND STAGE (INR crore)")
    header_row(ws, r, ["Segment", "Stage 1", "Stage 2", "Stage 3", "Total",
                       "Stage 2+3 share of ECL"],
               widths=[20, 14, 14, 14, 14, 24])
    r += 1
    q2s = segsum[segsum.reporting_qtr == "2027Q2"]
    ss_first = r
    for seg in segcmp.segment:
        put(ws, r, 1, seg, F_BOLD)
        for st in (1, 2, 3):
            v = q2s[(q2s.segment == seg) & (q2s.stage == st)]["ecl_total"].sum()
            put(ws, r, 1 + st, float(v) / 100.0, F_INPUT, CR)
        put(ws, r, 5, f"=SUM(B{r}:D{r})", F_BODY, CR)
        put(ws, r, 6, f"=IFERROR((C{r}+D{r})/E{r},0)", F_BODY, PCT1)
        r += 1
    put(ws, r, 1, "Total", F_BOLD)
    for col in range(2, 6):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{ss_first}:{L}{r-1})", F_BOLD, CR)
    put(ws, r, 6, f"=IFERROR((C{r}+D{r})/E{r},0)", F_BOLD, PCT1)
    stage_total = r
    r += 1
    put(ws, r, 1, "Check: stage split ties to the segment total above", F_BODY)
    put(ws, r, 2, f"=ROUND(E{stage_total}-{A['sa_ecl_q2']},4)", F_BODY, CR)
    put(ws, r, 3, f'=IF(ABS(B{r})<0.001,"TIE","BREAK")', F_BOLD, align="center")
    r += 2
    r = note(ws, r, "Stage 2 and 3 carry a small share of exposure and most of "
                    "the reserve. That is the cliff effect: a loan that moves "
                    "to Stage 2 without defaulting switches from a 12-month to "
                    "a lifetime loss allowance.")


# ======================================================================
def build_bridge(wb, bridge, booksplit):
    ws = wb.create_sheet("Driver Bridge")
    ws.sheet_view.showGridLines = False
    title(ws, "Reserve walk - driver bridge",
          "Each step re-runs the full ECL engine with one input set switched "
          "from its opening to its closing state. INR crore.")
    widths(ws, dict(zip("ABCDEFGH", [6, 34, 16, 18, 13, 12, 12, 12])))

    r = 4
    header_row(ws, r, ["#", "Driver", "Movement", "Running total",
                       "% of opening", "wf base", "wf up", "wf down"])
    hdr = r
    r += 1
    first = r
    put(ws, r, 2, "Opening allowance, 31-Mar-2027", F_BOLD)
    put(ws, r, 4, f"={A['rf_open']}", F_BOLD, CR)
    put(ws, r, 6, 0, F_BODY, CR)
    put(ws, r, 7, f"=D{r}", F_BODY, CR)
    put(ws, r, 8, 0, F_BODY, CR)
    r += 1
    dfirst = r
    for i, row in bridge.iterrows():
        put(ws, r, 1, i + 1, F_BODY, "0", align="center")
        put(ws, r, 2, row.driver, F_BODY)
        put(ws, r, 3, float(row.delta_cr), F_INPUT, CR)
        put(ws, r, 4, f"=D{r-1}+C{r}", F_BODY, CR)
        put(ws, r, 5, f"=IFERROR(C{r}/$D${first},0)", F_BODY, PCT1)
        put(ws, r, 6, f"=MIN(D{r-1},D{r})", F_BODY, CR)
        put(ws, r, 7, f"=MAX(C{r},0)", F_BODY, CR)
        put(ws, r, 8, f"=MAX(-C{r},0)", F_BODY, CR)
        r += 1
    dlast = r - 1
    A["bridge_book_cell"] = f"'Driver Bridge'!$C${dfirst + 1}"
    put(ws, r, 2, "Closing allowance, 30-Jun-2027", F_BOLD)
    put(ws, r, 4, f"=D{dlast}", F_BOLD, CR, fill=FILL_KEY)
    put(ws, r, 6, 0, F_BODY, CR)
    put(ws, r, 7, f"=D{r}", F_BODY, CR)
    put(ws, r, 8, 0, F_BODY, CR)
    last = r
    A["bridge_close"] = f"'Driver Bridge'!$D${last}"
    r += 1
    put(ws, r, 2, "Total movement", F_BOLD)
    put(ws, r, 3, f"=SUM(C{dfirst}:C{dlast})", F_BOLD, CR)
    put(ws, r, 5, f"=IFERROR(C{r}/D{first},0)", F_BOLD, PCT1)
    A["bridge_total"] = f"'Driver Bridge'!$C${r}"
    r += 1
    put(ws, r, 2, "Check: bridge closes to the roll-forward", F_BODY)
    put(ws, r, 3, f"=ROUND(D{last}-{A['rf_close']},6)", F_BODY, CR)
    put(ws, r, 4, f'=IF(ABS(C{r})<0.0001,"TIE","BREAK")', F_BOLD,
        align="center")
    r += 2

    r = section(ws, r, "INSIDE THE BOOK MOVEMENT")
    header_row(ws, r, ["", "Component", "INR crore",
                       "Share of book movement"],
               widths=[6, 34, 16, 24])
    r += 1
    bs_first = r
    for _, b in booksplit.iloc[:3].iterrows():
        put(ws, r, 2, b.component, F_BODY)
        put(ws, r, 3, float(b.amount_cr), F_INPUT, CR)
        put(ws, r, 4, f"=IFERROR(C{r}/$C${bs_first+3},0)", F_BODY, PCT1)
        r += 1
    put(ws, r, 2, "Total book movement", F_BOLD)
    put(ws, r, 3, f"=SUM(C{bs_first}:C{r-1})", F_BOLD, CR)
    put(ws, r, 4, f'=IF(ABS(C{r}-{A["bridge_book_cell"]})<0.0001,"TIE","BREAK")',
        F_BOLD, align="center")
    A["book_split_total"] = f"'Driver Bridge'!$C${r}"
    r += 2
    r = para(ws, r, "Pure volume grows every segment at the portfolio growth "
                    "rate and holds each segment's opening loss rate. Mix is "
                    "the reallocation between segments at those same opening "
                    "rates. The residual is new business written at different "
                    "risk from the back book, plus seasoning and amortisation "
                    "on the loans that stayed.", span=5)
    r = para(ws, r, "Read it this way: the book grew, but the book driver is "
                    "slightly negative, because amortisation and run-off on the "
                    "seasoned back book released more reserve than new business "
                    "brought in at origination-quality PDs. Volume is not the "
                    "story this quarter.", span=5)

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = "Reserve walk, 31-Mar-2027 to 30-Jun-2027 (INR crore)"
    chart.y_axis.title = "INR crore"
    chart.height, chart.width = 10, 26
    data = Reference(ws, min_col=6, max_col=8, min_row=hdr, max_row=last)
    cats = Reference(ws, min_col=2, min_row=first, max_row=last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    s_base, s_up, s_down = chart.series
    s_base.graphicalProperties = GraphicalProperties(noFill=True)
    s_up.graphicalProperties = GraphicalProperties(solidFill="C0504D")
    s_down.graphicalProperties = GraphicalProperties(solidFill="4F81BD")
    chart.legend = None
    ws.add_chart(chart, "J4")


# ======================================================================
def build_ordering(wb, attrib):
    ws = wb.create_sheet("Ordering Sensitivity")
    ws.sheet_view.showGridLines = False
    title(ws, "The ordering problem, and what to do about it",
          "A sequential walk gives every interaction to whichever driver is "
          "applied second. The total is invariant; the split is not.")
    widths(ws, dict(zip("ABCDEFG", [34, 18, 18, 18, 18, 20, 16])))

    r = 4
    header_row(ws, r, ["Driver", "Standard order", "Reversed order",
                       "Shapley value", "Spread, std less rev",
                       "Spread as % of Shapley"])
    r += 1
    first = r
    for _, a in attrib.iterrows():
        put(ws, r, 1, a.driver, F_BOLD)
        put(ws, r, 2, float(a.sequential_std_cr), F_INPUT, CR)
        put(ws, r, 3, float(a.sequential_rev_cr), F_INPUT, CR)
        put(ws, r, 4, float(a.shapley_cr), F_INPUT, CR)
        put(ws, r, 5, f"=B{r}-C{r}", F_BODY, CR)
        put(ws, r, 6, f"=IFERROR(E{r}/D{r},0)", F_BODY, PCT1)
        r += 1
    last = r - 1
    put(ws, r, 1, "Total movement", F_BOLD)
    for col in (2, 3, 4, 5):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{first}:{L}{last})", F_BOLD, CR)
    tot = r
    A["ord_std"] = f"'Ordering Sensitivity'!$B${tot}"
    A["ord_rev"] = f"'Ordering Sensitivity'!$C${tot}"
    A["ord_shap"] = f"'Ordering Sensitivity'!$D${tot}"
    r += 1
    put(ws, r, 1, "Check: all three methods reach the same total", F_BODY)
    put(ws, r, 2, f"=ROUND(MAX(B{tot}:D{tot})-MIN(B{tot}:D{tot}),6)", F_BODY, CR)
    put(ws, r, 3, f'=IF(ABS(B{r})<0.0001,"TIE","BREAK")', F_BOLD, align="center")
    r += 2

    for line in [
        "Standard order: write-offs, book, credit quality, collateral, macro, "
        "model, overlay. The reversed run applies the same seven changes from "
        "overlay backwards, with write-offs still taken first.",
        "The interaction between a bigger book and worse credit is real money. "
        "A sequential walk has to hand it to one driver or the other, and it "
        "hands it to whichever comes second - which is why credit quality and "
        "the book driver both move when only the order changes.",
        "The Shapley value is a driver's average marginal contribution over all "
        "5,040 orderings of the seven drivers. It is order-free, it still sums "
        "exactly to the total movement, and it is computed here from all 128 "
        "combinations of the drivers - each one a full re-run of the engine.",
        "Practical answer for a reporting pack: fix one order in the accounting "
        "policy, apply it every quarter, and keep the Shapley figures as a "
        "sense-check on how much of the split is an artefact of that choice.",
    ]:
        r = para(ws, r, line, span=6)


# ======================================================================
def build_migration(wb, migc, migv):
    ws = wb.create_sheet("Stage Migration")
    ws.sheet_view.showGridLines = False
    title(ws, "Stage migration, 2027Q1 to 2027Q2",
          "Loans present in both quarters.")
    widths(ws, dict(zip("ABCDEFGH", [26, 14, 14, 14, 14, 16, 18, 16])))

    r = 4
    r = section(ws, r, "A. BY LOAN COUNT")
    header_row(ws, r, ["From \\ To", "Stage 1", "Stage 2", "Stage 3", "Total",
                       "% stayed", "% deteriorated", "% improved"])
    r += 1
    first = r
    mat = migc.set_index("from_stage_2027Q1")
    for st in (1, 2, 3):
        put(ws, r, 1, f"Stage {st} at 31-Mar-2027", F_BOLD)
        for j, to in enumerate((1, 2, 3)):
            put(ws, r, 2 + j, int(mat.loc[st, str(to)]), F_INPUT, NUM)
        put(ws, r, 5, f"=SUM(B{r}:D{r})", F_BODY, NUM)
        stay = get_column_letter(1 + st)
        put(ws, r, 6, f"=IFERROR({stay}{r}/$E{r},0)", F_BODY, PCT1)
        worse = "+".join(f"{get_column_letter(1+k)}{r}"
                         for k in range(st + 1, 4))
        put(ws, r, 7, f"=IFERROR(({worse})/$E{r},0)" if worse else 0,
            F_BODY, PCT1)
        better = "+".join(f"{get_column_letter(1+k)}{r}" for k in range(1, st))
        put(ws, r, 8, f"=IFERROR(({better})/$E{r},0)" if better else 0,
            F_BODY, PCT1)
        r += 1
    put(ws, r, 1, "Total at 30-Jun-2027", F_BOLD)
    for col in range(2, 6):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{first}:{L}{r-1})", F_BOLD, NUM)
    r += 2

    r = section(ws, r, "B. BY RESERVE CARRIED (INR crore)")
    header_row(ws, r, ["From", "To", "Loans", "ECL at Q1", "ECL at Q2",
                       "Change", "Change per loan (INR lakh)"],
               widths=[26, 14, 14, 14, 14, 16, 26])
    r += 1
    mv_first = r
    for _, m in migv.iterrows():
        put(ws, r, 1, f"Stage {int(m.from_stage)}", F_BODY)
        put(ws, r, 2, f"Stage {int(m.to_stage)}", F_BODY)
        put(ws, r, 3, int(m.loans), F_INPUT, NUM)
        put(ws, r, 4, float(m.ecl_q1_cr), F_INPUT, CR)
        put(ws, r, 5, float(m.ecl_q2_cr), F_INPUT, CR)
        put(ws, r, 6, f"=E{r}-D{r}", F_BODY, CR)
        put(ws, r, 7, f"=IFERROR(F{r}*100/C{r},0)", F_BODY, '#,##0.00')
        r += 1
    put(ws, r, 1, "Total (loans in both quarters)", F_BOLD)
    for col in (3, 4, 5, 6):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{mv_first}:{L}{r-1})", F_BOLD,
            NUM if col == 3 else CR)
    r += 2
    r = para(ws, r, "The Stage 1 to Stage 2 row is the cliff effect in numbers: "
                    "those loans have not defaulted and their balances have "
                    "barely moved, but their allowance switches from a "
                    "12-month to a lifetime basis. In an IFRS 9 walk this is "
                    "usually the single largest component of the credit-quality "
                    "driver.", span=7)


# ======================================================================
def build_scenarios(wb, scen):
    ws = wb.create_sheet("Scenarios")
    ws.sheet_view.showGridLines = False
    title(ws, "Probability-weighted scenarios",
          "Why the reserve is not the base case. INR crore.")
    widths(ws, dict(zip("ABCDEFG", [30, 16, 22, 26, 18, 16, 16])))

    r = 4
    for qtr in ("2027Q1", "2027Q2"):
        r = section(ws, r, qtr)
        header_row(ws, r, ["Scenario", "Weight", "Modelled ECL",
                           "Weighted contribution", "Multiple of base"])
        r += 1
        b0 = r
        base_row = None
        for _, s in scen[scen.reporting_qtr == qtr].iterrows():
            put(ws, r, 1, s.scenario, F_BOLD)
            put(ws, r, 2, float(s.weight), F_INPUT, PCT1)
            put(ws, r, 3, float(s.modelled_ecl_cr), F_INPUT, CR)
            if s.scenario == "Base":
                base_row = r
            r += 1
        for rr in range(b0, r):
            put(ws, rr, 4, f"=B{rr}*C{rr}", F_BODY, CR)
            put(ws, rr, 5, f"=IFERROR(C{rr}/$C${base_row},0)", F_BODY, '0.00"x"')
        put(ws, r, 1, "Probability-weighted modelled ECL", F_BOLD)
        put(ws, r, 2, f"=SUM(B{b0}:B{r-1})", F_BOLD, PCT1)
        put(ws, r, 4, f"=SUM(D{b0}:D{r-1})", F_BOLD, CR, fill=FILL_KEY)
        wr = r
        r += 1
        put(ws, r, 1, "Base case ECL", F_BODY)
        put(ws, r, 4, f"=C{base_row}", F_BODY, CR)
        br = r
        r += 1
        put(ws, r, 1, "Convexity premium over base", F_BODY)
        put(ws, r, 4, f"=D{wr}-D{br}", F_BODY, CR)
        put(ws, r, 5, f"=IFERROR(D{r}/D{br},0)", F_BODY, PCT1)
        r += 2

    r = section(ws, r, "READING IT")
    for line in [
        "The weighted reserve sits above the base case in both quarters "
        "because losses rise faster in a bad state than they fall in a good "
        "one. Expected loss is convex in the macro variables, so the "
        "expectation of the loss exceeds the loss at the expected macro path - "
        "Jensen's inequality, and the most useful thing an economics degree "
        "contributes to this job.",
        "Two things changed between the quarters: the downside path deepened, "
        "and its weight went from 25% to 28%. Both push the weighted number up "
        "without a single loan changing.",
        "This is the driver a provisioning committee finds hardest to accept, "
        "because nothing observable in the book has moved. It is also the one "
        "most exposed to challenge, which is why the weights sit in the "
        "accounting policy and are approved and minuted, rather than living "
        "inside the model.",
    ]:
        r = para(ws, r, line, span=6)


# ======================================================================
def build_loan_trace(wb, trace, scalars):
    ws = wb.create_sheet("Loan Trace")
    ws.sheet_view.showGridLines = False
    title(ws, "Loan-level trace",
          "Five loans rebuilt from first principles in this sheet and tied back "
          "to the engine. This is the lineage walk a reviewer asks for: one "
          "loan, every transformation, end to end. INR lakh.")
    ws.column_dimensions["A"].width = 34
    for i, w in enumerate([9, 9, 11, 12, 11, 10] + [11] * 18):
        ws.column_dimensions[get_column_letter(2 + i)].width = w

    sc_first, sc_last = A["scal_first"], A["scal_last"]
    QQ = f"Assumptions!$A${sc_first}:$A${sc_last}"
    SG = f"Assumptions!$B${sc_first}:$B${sc_last}"
    SC = f"Assumptions!$C${sc_first}:$C${sc_last}"
    YR = f"Assumptions!$D${sc_first}:$D${sc_last}"
    HZ = f"Assumptions!$E${sc_first}:$E${sc_last}"
    LZ = f"Assumptions!$F${sc_first}:$F${sc_last}"

    scen_names = ["Upside", "Base", "Downside"]
    q2 = scalars[scalars.reporting_qtr == "2027Q2"]
    weights = {s: float(q2[q2.scenario == s].iloc[0].weight) for s in scen_names}

    r = 4
    r = section(ws, r, "SUMMARY - PYTHON ENGINE VERSUS THIS SHEET")
    header_row(ws, r, ["Loan", "Segment", "Stage", "Balance", "EAD",
                       "Engine ECL", "This sheet", "Difference", "Status"],
               widths=[34, 15, 9, 13, 13, 14, 14, 13, 11])
    r += 1
    sum_rows = []
    for _, t in trace.iterrows():
        sum_rows.append(r)
        put(ws, r, 1, t.loan_id, F_BOLD)
        put(ws, r, 2, t.segment, F_BODY)
        put(ws, r, 3, int(t.stage), F_BODY, "0", align="center")
        put(ws, r, 4, float(t.drawn_balance), F_BODY, D4)
        put(ws, r, 5, float(t.ead), F_BODY, D4)
        put(ws, r, 6, float(t.ecl_total), F_INPUT, D4)
        r += 1
    r += 2

    seg_col = {"Home Loan": "B", "LAP": "C", "Auto Loan": "D",
               "Personal Loan": "E", "Credit Card": "F"}
    results = []

    for _, t in trace.iterrows():
        seg = t.segment
        stage = int(t.stage)
        r = section(ws, r, f"LOAN {t.loan_id}   -   {seg}   -   Stage {stage} "
                           f"at 30-Jun-2027 (Stage {int(t.stage_q1)} at "
                           f"31-Mar-2027)")
        a0 = r
        attrs = [
            ("Drawn balance", float(t.drawn_balance), D4),
            ("Undrawn limit", float(t.undrawn_limit), D4),
            ("Remaining term (months)", float(t.remaining_term_m), NUM),
            ("Months on book", float(t.months_on_book), NUM),
            ("Effective interest rate", float(t.eir), PCT),
            ("Annual prepayment rate", float(t.cpr_annual), PCT1),
            ("12-month point-in-time PD", float(t.pd12_pit), PCT),
            ("12-month PD at origination", float(t.pd12_orig), PCT),
            ("Days past due", int(t.dpd), NUM),
            ("Loan LGD multiplier", float(t.lgd_mult), D4),
        ]
        for i, (label, val, fmt) in enumerate(attrs):
            put(ws, a0 + i, 1, label, F_BODY, border=False)
            put(ws, a0 + i, 2, val, F_INPUT, fmt)
        d0 = a0 + len(attrs)
        col = seg_col[seg]
        derived = [
            ("LGD base from the Q2 model",
             f"=Assumptions!${col}${A['assum_lgd_q2_row']}", PCT1),
            ("CCF from the Q2 model",
             f"=Assumptions!${col}${A['assum_ccf_q2_row']}", PCT1),
            ("Loan LGD = base x multiplier",
             f"=MIN(0.95,MAX(Assumptions!{A['assum_floor']},"
             f"$B${a0+10}*$B${a0+9}))", PCT),
            ("Monthly hazard h0 = 1-(1-PD)^(1/12)",
             f"=1-(1-$B${a0+6})^(1/12)", D6),
            ("Seasoning normaliser at months on book + 6",
             f"=0.45+1.05*EXP(-1*(($B${a0+3}+6-20)/26)^2)"
             f"+0.25*EXP(-($B${a0+3}+6)/60)", D4),
            ("Overlay rate, Q2",
             f"=Assumptions!${col}${A['assum_ov_q2_row']}", PCT1),
            ("Horizon (months)",
             f"=IF({stage}=1,12,MIN($B${a0+2},Assumptions!{A['assum_life']}))",
             NUM),
        ]
        for i, (label, val, fmt) in enumerate(derived):
            put(ws, d0 + i, 1, label, F_BODY, border=False)
            put(ws, d0 + i, 2, val, F_LINK if i in (0, 1, 5) else F_BODY, fmt)

        LGD = f"$B${d0+2}"
        H0 = f"$B${d0+3}"
        SEAS = f"$B${d0+4}"
        OVR = f"$B${d0+5}"
        HOR = f"$B${d0+6}"
        BAL, UND, REM = f"$B${a0}", f"$B${a0+1}", f"$B${a0+2}"
        MOB, EIR, CPR = f"$B${a0+3}", f"$B${a0+4}", f"$B${a0+5}"
        CCF = f"$B${d0+1}"
        r = d0 + len(derived) + 1

        if stage == 3:
            r = para(ws, r, "Stage 3 - credit-impaired. PD is 1, so the loss is "
                            "the exposure times severity, discounted over the "
                            "expected recovery lag. No term structure is "
                            "needed.", span=8, height=18)
            header_row(ws, r, ["Scenario", "Weight", "LGD scalar", "Severity",
                               "Recovery lag (m)", "Discount factor",
                               "Scenario ECL", "Weighted"],
                       widths=[34, 12, 13, 12, 16, 15, 14, 14])
            r += 1
            f0 = r
            for sname in scen_names:
                put(ws, r, 1, sname, F_BODY)
                put(ws, r, 2, weights[sname], F_INPUT, PCT1)
                put(ws, r, 3,
                    f'=SUMIFS({LZ},{QQ},"2027Q2",{SG},"{seg}",'
                    f'{SC},"{sname}",{YR},2027)', F_BODY, D4)
                put(ws, r, 4,
                    f"=MIN(0.95,MAX(Assumptions!{A['assum_floor']},"
                    f"{LGD}*Assumptions!{A['assum_s3up']}*C{r}))", F_BODY, PCT)
                put(ws, r, 5,
                    f"=Assumptions!${col}${A['assum_lag_row']}", F_BODY, NUM)
                put(ws, r, 6, f"=(1+{EIR})^(-E{r}/12)", F_BODY, D4)
                put(ws, r, 7, f"={BAL}*D{r}*F{r}", F_BODY, D4)
                put(ws, r, 8, f"=B{r}*G{r}", F_BODY, D4)
                r += 1
            put(ws, r, 1, "Probability-weighted modelled ECL", F_BOLD)
            put(ws, r, 8, f"=SUM(H{f0}:H{r-1})", F_BOLD, D4)
            mod = r
            r += 1
            put(ws, r, 1, "Overlay", F_BODY)
            put(ws, r, 8, f"=H{mod}*{OVR}", F_BODY, D4)
            r += 1
            put(ws, r, 1, "Total ECL for this loan", F_BOLD)
            put(ws, r, 8, f"=H{mod}+H{r-1}", F_BOLD, D4, fill=FILL_KEY)
            results.append(f"H{r}")
            r += 2
            continue

        n_months = 12 if stage == 1 else int(min(t.remaining_term_m, 120))
        heads = ["Month t", "Year", "MoB", "Seasoning", "EAD", "DF",
                 "In horizon"]
        for s in scen_names:
            heads += [f"{s[:4]} hz", f"{s[:4]} h", f"{s[:4]} S(t-1)",
                      f"{s[:4]} marg PD", f"{s[:4]} LGD", f"{s[:4]} loss"]
        header_row(ws, r, heads, widths=[34] + [11] * (len(heads) - 1))
        r += 1
        m0 = r
        is_rev = seg == "Credit Card"
        for k in range(1, n_months + 1):
            rr = m0 + k - 1
            put(ws, rr, 1, k, F_BODY, "0", align="center")
            put(ws, rr, 2, f"=2027+INT((A{rr}-1)/12)", F_BODY, "0")
            put(ws, rr, 3, f"={MOB}+A{rr}", F_BODY, '#,##0')
            put(ws, rr, 4,
                f"=(0.45+1.05*EXP(-1*((C{rr}-20)/26)^2)+0.25*EXP(-C{rr}/60))"
                f"/{SEAS}", F_BODY, D4)
            if is_rev:
                put(ws, rr, 5, f"=({BAL}+{CCF}*{UND})*0.985^(A{rr}/12)",
                    F_BODY, D4)
            else:
                put(ws, rr, 5,
                    f"=IFERROR({BAL}*((1-(1+{EIR}/12)^(-MAX({REM}-A{rr},0)))"
                    f"/(1-(1+{EIR}/12)^(-{REM})))*(1-{CPR})^(A{rr}/12),0)",
                    F_BODY, D4)
            put(ws, rr, 6, f"=(1+{EIR})^(-A{rr}/12)", F_BODY, D4)
            put(ws, rr, 7, f"=IF(A{rr}<={HOR},1,0)", F_BODY, "0")
            for j, sname in enumerate(scen_names):
                c0 = 8 + j * 6
                Lz, Lh, Ls, Lm, Ll, Lc = (get_column_letter(c0 + d)
                                          for d in range(6))
                put(ws, rr, c0,
                    f'=SUMIFS({HZ},{QQ},"2027Q2",{SG},"{seg}",'
                    f'{SC},"{sname}",{YR},MIN(B{rr},2029))', F_BODY, D4)
                put(ws, rr, c0 + 1,
                    f"=MIN(0.9,{H0}*$D{rr}*{Lz}{rr})", F_BODY, D6)
                if k == 1:
                    put(ws, rr, c0 + 2, 1.0, F_BODY, D6)
                else:
                    put(ws, rr, c0 + 2, f"={Ls}{rr-1}*(1-{Lh}{rr-1})",
                        F_BODY, D6)
                put(ws, rr, c0 + 3, f"={Ls}{rr}*{Lh}{rr}", F_BODY, D6)
                put(ws, rr, c0 + 4,
                    f"=MIN(0.95,MAX(Assumptions!{A['assum_floor']},{LGD}*"
                    f'SUMIFS({LZ},{QQ},"2027Q2",{SG},"{seg}",'
                    f'{SC},"{sname}",{YR},MIN(B{rr},2029))))', F_BODY, PCT)
                put(ws, rr, c0 + 5,
                    f"={Lm}{rr}*{Ll}{rr}*$E{rr}*$F{rr}*$G{rr}", F_BODY, D6)
        mlast = m0 + n_months - 1
        r = mlast + 1
        put(ws, r, 1, "Scenario ECL", F_BOLD)
        for j in range(3):
            Lc = get_column_letter(8 + j * 6 + 5)
            put(ws, r, 8 + j * 6 + 5, f"=SUM({Lc}{m0}:{Lc}{mlast})", F_BOLD, D4)
        srow = r
        r += 1
        put(ws, r, 1, "Scenario weight", F_BODY)
        for j, sname in enumerate(scen_names):
            put(ws, r, 8 + j * 6 + 5, weights[sname], F_INPUT, PCT1)
        wrow = r
        r += 1
        expr = "+".join(
            f"{get_column_letter(8 + j * 6 + 5)}{srow}"
            f"*{get_column_letter(8 + j * 6 + 5)}{wrow}" for j in range(3))
        put(ws, r, 1, "Probability-weighted modelled ECL", F_BOLD)
        put(ws, r, 2, f"={expr}", F_BOLD, D4)
        mod = r
        r += 1
        put(ws, r, 1, "Overlay", F_BODY)
        put(ws, r, 2, f"=B{mod}*{OVR}", F_BODY, D4)
        r += 1
        put(ws, r, 1, "Total ECL for this loan", F_BOLD)
        put(ws, r, 2, f"=B{mod}+B{r-1}", F_BOLD, D4, fill=FILL_KEY)
        results.append(f"B{r}")
        r += 2

    for row, cell in zip(sum_rows, results):
        put(ws, row, 7, f"={cell}", F_LINK, D4)
        put(ws, row, 8, f"=G{row}-F{row}", F_BODY, D4)
        put(ws, row, 9, f'=IF(ABS(H{row})<0.005,"TIE","BREAK")', F_BOLD,
            align="center")

    para(ws, r, "Every cell in these blocks is a formula reading the "
                "Assumptions tab. Change an LGD, a scenario weight or a "
                "staging threshold there and these loans reprice - which is "
                "the point: the sheet is the model, not a picture of it.",
         span=8, height=18)


# ======================================================================
def build_controls(wb, controls, head):
    ws = wb.create_sheet("Controls")
    ws.sheet_view.showGridLines = False
    title(ws, "Controls and tie-outs",
          "What was checked before the number left the model.")
    widths(ws, {"A": 60, "B": 16, "C": 16, "D": 14, "E": 14, "F": 4, "G": 76})

    r = 4
    r = section(ws, r, "A. DATA-QUALITY CONTROLS ON THE CLOSING TAPE")
    header_row(ws, r, ["Control", "Expected", "Actual", "Status", "", "",
                       "Why it matters"],
               widths=[60, 14, 14, 12, 4, 4, 76])
    r += 1
    why = {
        "C1": "A short opening tape means loans were dropped in ingestion - "
              "most often an INNER JOIN upstream that silently lost the "
              "non-matching rows.",
        "C2": "The same test on the closing tape. A break here shows up in the "
              "walk as a false volume movement.",
        "C3": "Duplicate keys inflate the reserve without any error being "
              "raised. This is the control pandas enforces with "
              "validate='one_to_one'.",
        "C4": "Null or negative exposure means a balance field did not land, "
              "or landed as text.",
        "C5": "ECL above EAD is arithmetically impossible and points straight "
              "at an LGD or CCF error.",
        "C6": "Stage 3 without 90+ DPD or an impairment flag means the staging "
              "rule and the tape disagree about what a default is.",
    }
    first = r
    for _, c in controls.iterrows():
        put(ws, r, 1, c.control, F_BODY)
        put(ws, r, 2, int(c.expected), F_INPUT, NUM)
        put(ws, r, 3, int(c.actual), F_INPUT, NUM)
        put(ws, r, 4, f'=IF(B{r}=C{r},"PASS","FAIL")', F_BOLD, align="center")
        put(ws, r, 7, why[c.control.split()[0]], F_NOTE, border=False)
        r += 1
    put(ws, r, 1, "Controls passed", F_BOLD)
    put(ws, r, 3, f'=COUNTIF(D{first}:D{r-1},"PASS")&" of "&{r-first}', F_BOLD)
    r += 2

    r = section(ws, r, "B. TIE-OUTS BETWEEN THE TABS IN THIS PACK")
    header_row(ws, r, ["Check", "This pack", "Target", "Difference", "Status"],
               widths=[60, 16, 16, 14, 14])
    r += 1
    checks = [
        ("Driver bridge closes to the closing allowance",
         f"={A['bridge_close']}", f"={A['rf_close']}"),
        ("Sequential bridge sums to the movement",
         f"={A['bridge_total']}", f"={A['rf_close']}-{A['rf_open']}"),
        ("Reversed-order walk reaches the same total",
         f"={A['ord_rev']}", f"={A['ord_std']}"),
        ("Shapley attribution sums to the movement",
         f"={A['ord_shap']}", f"={A['rf_close']}-{A['rf_open']}"),
        ("Segment analysis ties to the closing allowance",
         f"={A['sa_ecl_q2']}", f"={A['rf_close']}"),
        ("Segment analysis ties to the opening allowance",
         f"={A['sa_ecl_q1']}", f"={A['rf_open']}"),
        ("Roll-forward closes",
         f"={A['rf_open']}+{A['rf_prov']}-{A['rf_co']}+{A['rf_rec']}",
         f"={A['rf_close']}"),
        ("Book split sums to the book driver",
         f"={A['book_split_total']}", f"={A['bridge_book_cell']}"),
    ]
    tf = r
    for label, a, b in checks:
        put(ws, r, 1, label, F_BODY)
        put(ws, r, 2, a, F_BODY, CR)
        put(ws, r, 3, b, F_BODY, CR)
        put(ws, r, 4, f"=ROUND(B{r}-C{r},6)", F_BODY, CR)
        put(ws, r, 5, f'=IF(ABS(D{r})<0.0001,"TIE","BREAK")', F_BOLD,
            align="center")
        r += 1
    put(ws, r, 1, "Tie-outs clean", F_BOLD)
    put(ws, r, 2, f'=COUNTIF(E{tf}:E{r-1},"TIE")&" of "&{r-tf}', F_BOLD)
    r += 2

    r = section(ws, r, "C. WHAT A REVIEWER WOULD ASK NEXT")
    for line in [
        "Which loans moved from Stage 1 to Stage 2, and was it the 30-DPD "
        "backstop or the relative PD test that triggered it?",
        "Is each overlay documented, owned and dated, with a stated condition "
        "for release?",
        "Was the model change approved by model risk before the quarter-end "
        "run, and is the reserve disclosed both pre- and post-change?",
        "Do the scenario weights match the ones used for planning and stress "
        "testing? If not, why not?",
        "Which critical data elements changed source or definition this "
        "quarter, and what did that do to the walk?",
        "Are the loans written off this quarter the ones that were fully "
        "provided at the last quarter-end, and if not, where did the shortfall "
        "go through the P&L?",
    ]:
        r = note(ws, r, "-  " + line)


# ======================================================================
def build_lineage(wb):
    ws = wb.create_sheet("Lineage Register")
    ws.sheet_view.showGridLines = False
    title(ws, "Critical data element register",
          "Where every number in the reserve comes from, what happens to it on "
          "the way, and what stops it going wrong.")
    widths(ws, dict(zip("ABCDEFGH",
                        [9, 22, 20, 30, 48, 16, 20, 34])))

    r = 4
    header_row(ws, r, ["CDE", "Field", "Source system", "Source table.column",
                       "Transformation on the way to ECL", "Pipeline stage",
                       "Owner", "Control"])
    r += 1
    rows = [
        ("CDE-01", "loan_id", "Core banking", "cb_loan_master.acct_no",
         "Cast to text, strip leading zeros, prefix with the product code to "
         "form the warehouse key", "Ingestion", "Data engineering",
         "Uniqueness test; anti-join back to source"),
        ("CDE-02", "drawn_balance", "Core banking",
         "cb_loan_balance.prin_os_amt",
         "Principal outstanding at the snapshot date; excludes accrued "
         "interest and unamortised fees", "Ingestion", "Finance control",
         "Reconciled to the GL control account"),
        ("CDE-03", "undrawn_limit", "Cards platform",
         "cards_acct.credit_limit - cards_acct.stmt_bal",
         "Floored at zero; enters EAD through the CCF", "Transformation",
         "Cards MIS", "Limit-versus-balance reasonableness check"),
        ("CDE-04", "dpd", "Collections", "coll_delinquency.days_past_due",
         "Maximum DPD across all facilities of the same borrower, so staging "
         "is applied at borrower level", "Transformation", "Collections MIS",
         "Bucket distribution compared with the prior quarter"),
        ("CDE-05", "bureau_score", "Bureau feed", "bureau_pull.cibil_score",
         "Latest pull within 90 days; missing scores mapped to a segment "
         "default and flagged", "Enrichment", "Credit risk",
         "Null rate monitored; PSI on the score distribution"),
        ("CDE-06", "collateral_value", "Collateral system",
         "coll_valuation.market_value",
         "Latest valuation indexed to the reporting date on the regional house "
         "price index; drives LTV and the LGD multiplier", "Enrichment",
         "Credit risk", "Valuation age report; stale valuations overlaid"),
        ("CDE-07", "pd12_pit", "PD model", "model_pd_output.pd_12m",
         "Logistic regression scored on the current tape, calibrated to a "
         "point-in-time central tendency", "Model execution",
         "Model development", "Gini and calibration back-test each quarter"),
        ("CDE-08", "pd12_orig", "PD model archive",
         "model_pd_history.pd_12m_at_orig",
         "PD as at origination, retained for the life of the loan; the "
         "denominator of the SICR test", "Model execution",
         "Model development", "Coverage check - every loan must carry one"),
        ("CDE-09", "lgd_base", "LGD model", "model_lgd_param.lgd_segment",
         "Segment best-estimate LGD from realised recoveries, net of cost, "
         "discounted at the EIR", "Model execution", "Model development",
         "Recalibration approved by model risk"),
        ("CDE-10", "ccf", "EAD model", "model_ead_param.ccf_segment",
         "Credit conversion factor from a pre-default drawdown study on "
         "revolving lines", "Model execution", "Model development",
         "Drawdown study refreshed annually"),
        ("CDE-11", "eir", "Core banking", "cb_loan_master.eff_int_rate",
         "Contractual effective interest rate; the discount rate for ECL",
         "Ingestion", "Finance control", "Range check by product"),
        ("CDE-12", "stage", "ECL engine", "ecl_stage_assignment.stage",
         "90 DPD or impairment flag to Stage 3; 30 DPD, relative PD trigger or "
         "watchlist to Stage 2; else Stage 1", "Transformation", "Credit risk",
         "Migration matrix reviewed each quarter"),
        ("CDE-13", "macro paths", "Economics", "macro_scenario.path_value",
         "Unemployment, GDP growth and house price growth by scenario and "
         "year; feed the hazard and LGD scalars", "Model inputs",
         "Chief economist", "Committee approval of paths"),
        ("CDE-14", "scenario weights", "Economics",
         "macro_scenario.probability",
         "Probability weights applied to the scenario ECLs", "ECL engine",
         "Chief economist", "Approved and minuted; must sum to one"),
        ("CDE-15", "overlay_rate", "Finance", "mgmt_overlay.overlay_pct",
         "Management overlay as a percentage uplift on modelled ECL, by "
         "segment", "Overlays", "CFO / provisioning committee",
         "Documented rationale, owner and release condition"),
        ("CDE-16", "ecl_total", "ECL engine", "ecl_output.ecl_total",
         "Modelled ECL plus overlay - the number that posts to the general "
         "ledger", "Outputs", "Finance control",
         "Roll-forward and driver bridge signed off before posting"),
    ]
    for row in rows:
        for i, v in enumerate(row):
            put(ws, r, 1 + i, v, F_BOLD if i in (0, 1) else F_BODY, wrap=True)
        ws.row_dimensions[r].height = 44
        r += 1

    r += 1
    r = section(ws, r, "THE PIPELINE, END TO END")
    for line in [
        "1   Source systems - loan origination, core banking and servicing, "
        "collections and recoveries, collateral, bureau, general ledger, macro "
        "scenarios",
        "2   Ingestion and staging into the data warehouse",
        "3   Data quality and reconciliation - completeness, duplicates, "
        "nulls, balances tied to the GL",
        "4   Transformation and enrichment - DPD buckets, segments, vintage, "
        "LTV, risk grade, staging flags",
        "5   Model inputs - risk drivers and macro variables, by scenario",
        "6   Model execution - PD, LGD and EAD term structures by segment",
        "7   ECL engine - combine, discount at the EIR, probability-weight the "
        "scenarios",
        "8   Overlays and qualitative adjustments",
        "9   Review - roll-forward, driver bridge, committee sign-off",
        "10  Outputs - GL posting of the provision expense, financial and "
        "regulatory reporting, MIS dashboards",
    ]:
        r = note(ws, r, line)
    r += 1
    r = note(ws, r, "Method: start from the reported number and trace backwards "
                    "- the report, the table behind it, the table behind that, "
                    "down to source - capturing for each node the table, the "
                    "key fields, the transformation rule, the owner, the "
                    "frequency and the control. Then validate by running a "
                    "handful of individual loans end to end. The Loan Trace tab "
                    "is that validation.")
    r = note(ws, r, "Why it matters: auditability (every reserve number must be "
                    "traceable), BCBS 239 risk data aggregation principles, "
                    "SR 11-7 model risk management, root-causing a variance "
                    "(data, model or economy), and change impact when a source "
                    "field moves.")


# ======================================================================
def build_powerbi(wb):
    ws = wb.create_sheet("Power BI Guide")
    ws.sheet_view.showGridLines = False
    title(ws, "Power BI model",
          "The star schema and DAX behind the dashboard built on this pack.")
    widths(ws, {"A": 30, "B": 20, "C": 96, "D": 20})

    r = 4
    r = section(ws, r, "TABLES")
    header_row(ws, r, ["Table", "Type", "Grain and key columns"],
               widths=[30, 20, 96])
    r += 1
    for t, kind, grain in [
        ("fact_loan_ecl", "Fact",
         "One row per loan per reporting quarter: loan_id, date_key, "
         "segment_key, region, stage, ead, ecl_modelled, overlay, ecl_total, "
         "pd12_pit, dpd, drawn_balance"),
        ("fact_driver_bridge", "Fact",
         "One row per driver per quarter: step, driver, movement_cr. Feeds the "
         "waterfall visual"),
        ("dim_date", "Dimension",
         "One row per quarter-end date, marked as a date table so time "
         "intelligence works: date_key, quarter, year"),
        ("dim_segment", "Dimension",
         "segment_key, segment, secured flag, product family"),
        ("dim_stage", "Dimension",
         "stage, stage label, ECL basis (12-month or lifetime)"),
        ("dim_scenario", "Dimension", "scenario, weight by quarter"),
    ]:
        put(ws, r, 1, t, F_BOLD)
        put(ws, r, 2, kind, F_BODY)
        put(ws, r, 3, grain, F_BODY, wrap=True)
        ws.row_dimensions[r].height = 34
        r += 1
    r += 1

    r = section(ws, r, "RELATIONSHIPS")
    for line in [
        "dim_date[date_key]        1 -> *   fact_loan_ecl[date_key]",
        "dim_segment[segment_key]  1 -> *   fact_loan_ecl[segment_key]",
        "dim_stage[stage]          1 -> *   fact_loan_ecl[stage]",
        "dim_date[date_key]        1 -> *   fact_driver_bridge[date_key]",
        "All single-direction, one-to-many, filtering from dimension to fact.",
    ]:
        r = note(ws, r, line)
    r += 1

    r = section(ws, r, "DAX MEASURES")
    header_row(ws, r, ["Measure", "Definition"], widths=[30, 20, 96])
    r += 1
    for name, dax in [
        ("Total ECL", "SUM ( fact_loan_ecl[ecl_total] )"),
        ("Total EAD", "SUM ( fact_loan_ecl[ead] )"),
        ("Coverage %", "DIVIDE ( [Total ECL], [Total EAD] )"),
        ("ECL PQ",
         "CALCULATE ( [Total ECL], PREVIOUSQUARTER ( dim_date[date_key] ) )"),
        ("ECL QoQ", "[Total ECL] - [ECL PQ]"),
        ("ECL QoQ %", "DIVIDE ( [ECL QoQ], [ECL PQ] )"),
        ("Coverage PQ",
         "CALCULATE ( [Coverage %], PREVIOUSQUARTER ( dim_date[date_key] ) )"),
        ("Coverage change bps", "( [Coverage %] - [Coverage PQ] ) * 10000"),
        ("Stage 2+3 ECL",
         "CALCULATE ( [Total ECL], fact_loan_ecl[stage] IN { 2, 3 } )"),
        ("Stage 2+3 share", "DIVIDE ( [Stage 2+3 ECL], [Total ECL] )"),
        ("Bridge movement", "SUM ( fact_driver_bridge[movement_cr] )"),
        ("Bridge running total",
         "CALCULATE ( [Bridge movement], FILTER ( ALLSELECTED ( "
         "fact_driver_bridge ), fact_driver_bridge[step] <= MAX ( "
         "fact_driver_bridge[step] ) ) )"),
    ]:
        put(ws, r, 1, name, F_BOLD)
        c = put(ws, r, 2, dax, F_CODE, wrap=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1

    r = section(ws, r, "BUILDING THE WATERFALL")
    for line in [
        "1  Load fact_driver_bridge.csv and insert a Waterfall visual.",
        "2  Category: driver. Y axis: [Bridge movement]. Sort by the step "
        "column ascending so the drivers stay in policy order.",
        "3  Leave Breakdown empty - the categories are already the breakdown.",
        "4  Add cards for [Total ECL] and [ECL QoQ %], and a line chart of "
        "[Coverage %] by quarter.",
        "5  Slicers on segment, region and stage; the waterfall responds "
        "because the bridge fact is filtered by the same dimensions.",
        "6  Measure versus calculated column, if asked: [Total ECL] is a "
        "measure - it evaluates in whatever filter context the slicers create. "
        "A DPD bucket label is a calculated column - it is a property of the "
        "row and is fixed at refresh.",
    ]:
        r = note(ws, r, line)


# ======================================================================
def build_cover(ws, head):
    ws.sheet_view.showGridLines = False
    widths(ws, {"A": 34, "B": 14, "C": 18, "D": 14, "E": 14, "F": 14})
    ws["A1"] = "ECL Reserve Walk & Lineage Pack"
    ws["A1"].font = Font(name=ARIAL, size=20, bold=True, color=NAVY)
    ws.row_dimensions[1].height = 26
    ws["A2"] = ("IFRS 9 / Ind AS 109 expected credit loss on a retail loan "
                "book  -  31-Mar-2027 to 30-Jun-2027")
    ws["A2"].font = F_SUB
    ws["A3"] = ("Srinjal Basu  -  PGDM 2026-28, Great Lakes Institute of "
                "Management, Gurgaon")
    ws["A3"].font = F_SUB
    ws["A4"] = ("All amounts in INR crore unless stated. The portfolio is "
                "synthetic; the engine, the walk, the lineage and the controls "
                "are the work.")
    ws["A4"].font = F_NOTE

    r = 6
    r = section(ws, r, "HEADLINE")
    h0 = r
    items = [
        ("Opening allowance, 31-Mar-2027", f"={A['rf_open']}", CR),
        ("Closing allowance, 30-Jun-2027", f"={A['rf_close']}", CR),
        ("Movement in the quarter", f"=C{h0+1}-C{h0}", CR),
        ("Movement %", f"=IFERROR(C{h0+2}/C{h0},0)", PCT1),
        ("Gross exposure, opening", f"={A['sa_ead_q1']}", CR),
        ("Gross exposure, closing", f"={A['sa_ead_q2']}", CR),
        ("Exposure growth %", f"=IFERROR(C{h0+5}/C{h0+4}-1,0)", PCT1),
        ("Coverage ratio, opening", f"=IFERROR(C{h0}/C{h0+4},0)", PCT),
        ("Coverage ratio, closing", f"=IFERROR(C{h0+1}/C{h0+5},0)", PCT),
        ("Provision expense charged to P&L", f"={A['rf_prov']}", CR),
        ("Loans on the book, closing", int(head.loans_closing), NUM),
    ]
    for label, val, fmt in items:
        put(ws, r, 1, label, F_BOLD)
        put(ws, r, 3, val, F_BODY, fmt, fill=FILL_KEY)
        r += 1
    r += 1

    r = section(ws, r, "THE ONE-LINE STORY")
    c = ws.cell(row=r, column=1,
                value=("The reserve rose about a fifth on exposure growth of "
                       "under two per cent. Almost none of it is volume: it is "
                       "credit quality and the macro forecast."))
    c.font = Font(name=ARIAL, size=11, italic=True, color=NAVY)
    r += 2

    r = section(ws, r, "CONTENTS")
    header_row(ws, r, ["Tab", "What it holds"], widths=[34, 14])
    ws.column_dimensions["B"].width = 100
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    r += 1
    for tab, desc in [
        ("Assumptions", "Every model parameter, staging rule, macro path, "
                        "scenario weight and overlay rate for both quarters. "
                        "Blue cells are inputs."),
        ("Roll Forward", "Opening to closing allowance with charge-offs and "
                         "recoveries; provision expense falls out as the plug."),
        ("Driver Bridge", "The reserve walk - seven drivers, a running total "
                          "and a waterfall chart."),
        ("Ordering Sensitivity", "The same walk in a different order, plus a "
                                 "Shapley attribution averaged over all 5,040 "
                                 "orderings."),
        ("Segment Analysis", "Exposure, ECL, coverage and stage mix by segment, "
                             "quarter on quarter."),
        ("Stage Migration", "Stage 1/2/3 transition matrix, by loan count and "
                            "by reserve carried."),
        ("Scenarios", "Scenario ECLs, weights, and the convexity check against "
                      "the base case."),
        ("Loan Trace", "Five loans rebuilt month by month in live formulas and "
                       "tied back to the engine."),
        ("Controls", "Data-quality controls and the tie-outs between every tab "
                     "in this pack."),
        ("Lineage Register", "Critical data elements: source system, table and "
                             "column, transformation, owner and control."),
        ("Power BI Guide", "Star schema, relationships and the DAX behind the "
                           "dashboard."),
    ]:
        put(ws, r, 1, tab, F_BOLD)
        put(ws, r, 2, desc, F_BODY, wrap=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        ws.row_dimensions[r].height = 28
        r += 1
    r += 1

    r = section(ws, r, "HOW THE NUMBERS WERE PRODUCED")
    for line in [
        "ecl_engine.py       hazard-based IFRS 9 ECL - monthly PD term "
        "structure, macro satellite scalars, staging, EIR discounting, "
        "scenario weighting, overlays",
        "build_portfolio.py  two quarter-end snapshots of a synthetic retail "
        "book, and the macro / model / overlay state attached to each",
        "run_walk.py         re-runs the engine over all 128 combinations of "
        "the seven drivers - which is what makes both the bridge and the "
        "Shapley attribution possible",
        "build_excel.py      this workbook",
    ]:
        r = note(ws, r, line)
    r += 1
    r = note(ws, r, "Colour convention: blue = input or engine output, black = "
                    "formula, green = link to another sheet, yellow fill = key "
                    "figure.")


# ======================================================================
def main():
    head = read("headline").iloc[0]
    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"

    build_assumptions(wb, read("macro_paths"), read("macro_scalars"))
    build_segment(wb, read("segment_compare"), read("segment_summary"))
    build_rollforward(wb, head)
    build_bridge(wb, read("bridge_standard"), read("book_split"))
    build_ordering(wb, read("attribution"))
    build_migration(wb, read("migration_counts"), read("migration_value"))
    build_scenarios(wb, read("scenarios"))
    build_loan_trace(wb, read("trace_loans"), read("macro_scalars"))
    build_controls(wb, read("controls"), head)
    build_lineage(wb)
    build_powerbi(wb)
    build_cover(cover, head)

    order = ["Cover", "Assumptions", "Roll Forward", "Driver Bridge",
             "Ordering Sensitivity", "Segment Analysis", "Stage Migration",
             "Scenarios", "Loan Trace", "Controls", "Lineage Register",
             "Power BI Guide"]
    wb._sheets = [wb[s] for s in order]
    wb.save(XLSX)
    print(f"written {XLSX}")


if __name__ == "__main__":
    main()
