"""
Writes the UPR Automation output workbook, styled consistently with the
rest of GIMS (navy header, Arial body, thin borders) and mirroring the
real manually-built working file this module was reverse-engineered from
(UPR_Conventional_<Month>_<Year>.xlsx). Four kinds of sheet, in this order:

  1. "Premium Earned Breakup" - company / report title / "For the period
     ended ..." header, then the GL reconciliation: each of the four
     premium-income GL accounts (code, description, Amount as per Ledger),
     Gross Premium, Opening and Closing UPR, Premium Earned - side by side
     with an "Amount as per Register" column built from the current-year
     register sheet, and the Ledger-minus-Register difference.
  2. "Unearned Premium Working" - one Gross Premium block PER REGISTER YEAR
     (each department x [Previous, Jan..Dec, Future Policies], totalled and
     labelled e.g. "Gross Premium - Jan to Oct 2026"), then the combined
     "Total Gross Premium" block, the 1/24 and 1/6 driver rows, and the
     "Unearned Premium Working <Mon YYYY>" block whose grand total is the
     Closing UPR. Every Gross Premium cell is a live SUMIFS over the register
     sheet below (Period bucket + Department), so the working can be audited
     down to individual policies.
  3. One "Premium Register <year>" sheet per register year - the register
     rows themselves (the 25 display columns the manual file keeps) with the
     "Period" bucket column driven by the period start/end dates in X2/X3.
  4. (Takaful runs say "Contribution" instead of "Premium" throughout.)

Cell layout deliberately matches the manual file (header on row 2 / first
block from row 4 of the working sheet; GL rows 9-12 and Premium Earned on
row 17 of the breakup; Period in column X of the register sheets), so a
person used to the manual workbook finds everything where they expect it.

Every formula cell is written WITH its computed value. That matters twice
over: the file opens with correct figures in any viewer (Excel recalculates
on load anyway), and no external recalculation is needed - a LibreOffice
pass over ~230,000 register rows x SUMIFS would not finish in any
reasonable time. Written with xlsxwriter in constant-memory mode because
openpyxl would need several GB to hold the embedded register rows.
"""
import calendar
import os
import sys
from datetime import date, datetime

import pandas as pd
import xlsxwriter

import upr_processor as up

# ---------------------------------------------------------------------------
# Look & feel (same palette/fonts the previous openpyxl version used)
# ---------------------------------------------------------------------------
NAVY = "#1F4E78"
TOTAL_FILL = "#D9E1F2"
BORDER_COLOR = "#BFBFBF"
GREY = "#6C7A89"
FONT = "Arial"
NUM_FORMAT = "#,##0;(#,##0);-"
NUM_FORMAT_2DP = "#,##0.00;(#,##0.00);-"
DATE_FORMAT = "dd-mmm-yyyy"

SUMMARY_SHEET = "Premium Earned Breakup"

COMPANY_NAMES = {
    "conventional": "IGI General Insurance Company Limited",
    "takaful": "IGI General Takaful Limited",
}

# Text overrides for business_type="takaful" - the calculation is identical
# either way (see upr_processor.GROSS_AMOUNT_ALIASES_BY_TYPE); only the
# display wording changes.
WORKING_SHEET_LABELS = {
    "conventional": {
        "working_sheet": "Unearned Premium Working",
        "breakup_title": "Premium Earned Working - Conventional",
        "register_sheet_prefix": "Premium Register",
        "register_title": "Gross Premium Register",
        "gross_header": "Gross Premium/Contribution",
        "gross_block_prefix": "Gross Premium",
        "total_gross_label": "Total Gross Premium",
        "unearned_block_prefix": "Unearned Premium Working",
        "closing_row_label": "Less: Closing Unearned Premium Revenue",
    },
    "takaful": {
        "working_sheet": "Unearned Contribution Working",
        "breakup_title": "Contribution Earned Working - Takaful",
        "register_sheet_prefix": "Contribution Register",
        "register_title": "Gross Contribution Register",
        "gross_header": "Gross Premium/Contribution",
        "gross_block_prefix": "Gross Contribution",
        "total_gross_label": "Total Gross Contribution",
        "unearned_block_prefix": "Unearned Contribution Working",
        "closing_row_label": "Less: Closing Unearned Contribution Revenue",
    },
}

# GL accounts feeding Section 1 - (section1 key, default GL code, default
# description). The code is taken from the Ledger Balance PDF when one was
# loaded (section1_inputs["gl_codes"]); otherwise these are the Conventional
# chart-of-accounts codes from the manual working file. Takaful has no known
# default codes, so its GL Code column stays blank unless the PDF supplied them.
GL_LINES = [
    ("premium_direct", 401001001, "PREMIUM DIRECT"),
    ("premium_coinsurance", 401001004, "PREMIUM INCOME COINSURANCE -  ACCEPTED"),
    ("premium_reinsurance", 401001006, "PREMIUM INCOME REINSURANCE -  ACCEPTED"),
    ("admin_surcharge", 401002001, "ADMINISTRATIVE SURCHARGE"),
]

# Register sheet columns - (header, source dataframe column, kind, width).
# The column POSITIONS are fixed and identical to the manual file (F = Department,
# J = Comm Date, P = Gross Premium, Q = Admin, X = Period) because the working
# sheet's SUMIFS formulas address them directly.
#   kind: sr = running number, s = text, d = date, n = number, period = bucket formula
REGISTER_COLUMNS = [
    ("Sr.", None, "sr", 7),
    ("Doc Ref #", "Doc Ref", "s", 24),
    ("Base doc#", "Base doc#", "s", 24),
    ("Client /Participant", "Client /Participant", "s", 42),
    ("Branch", "Branch", "s", 18),
    ("Department/Class", "Department", "s", 16),
    ("Agency", "Agency", "s", 30),
    ("Actual Client", "Actual Client", "s", 34),
    ("Issue Date", "Issue Date", "d", 12),
    ("Comm Date", "Comm Date", "d", 12),
    ("Expiry Date", "Expiry Date", "d", 12),
    ("Old Document #", "Old Document #", "s", 18),
    ("Insurance/Takaful Type", "Insurance/Takaful Type", "s", 20),
    ("Business Class", "Business Class", "s", 32),
    ("Sum Insured /Covered", "Sum Insured /Covered", "n", 17),
    ("{gross}", "Gross Premium", "n", 16),
    ("Admin", "Admin", "n", 11),
    ("Wakala Fee", "Wakala Fee", "n", 11),
    ("C.E.D", "C.E.D", "n", 11),
    ("F.I.F/FTF", "F.I.F/FTF", "n", 11),
    ("S.D", "S.D", "n", 10),
    ("NP/NC", "NP/NC", "n", 14),
    ("Co-ins/Tak. Share", "Co-ins/Tak. Share", "n", 15),
    ("Period", None, "period", 15),
    ("Installment Mode", "Installment Mode", "s", 15),
]
REG_COL_DEPT, REG_COL_COMM, REG_COL_GROSS, REG_COL_ADMIN, REG_COL_PERIOD = 5, 9, 15, 16, 23  # 0-based
REG_HEADER_ROW = 5   # 0-based -> Excel row 6
REG_FIRST_DATA_ROW = 7  # 0-based -> Excel row 8 (row 7 left blank, as in the manual file)

# Working sheet columns: B = Department, C..P = Previous/Jan..Dec/Future (14), Q = Total
W_FIRST_COL = 2  # 0-based index of column C
W_LAST_COL = W_FIRST_COL + len(up.TABLE_COLUMNS) - 1   # column P
W_TOTAL_COL = W_LAST_COL + 1                            # column Q

_EPOCH = datetime(1899, 12, 30)


def _col(idx):
    return xlsxwriter.utility.xl_col_to_name(idx)


def _excel_serial(d):
    if isinstance(d, datetime):
        return (d - _EPOCH).total_seconds() / 86400.0
    return float((datetime(d.year, d.month, d.day) - _EPOCH).days)


def _quote(sheet_name):
    return "'" + sheet_name.replace("'", "''") + "'"


class _Formats:
    """Cached xlsxwriter formats (a workbook may only hold ~64k, and every
    add_format() call would otherwise create a new one)."""

    def __init__(self, wb):
        self.wb = wb
        self._cache = {}

    def get(self, **props):
        base = {"font_name": FONT, "font_size": 10}
        base.update(props)
        key = tuple(sorted(base.items()))
        if key not in self._cache:
            self._cache[key] = self.wb.add_format(base)
        return self._cache[key]

    # --- named styles used throughout (extras override the defaults) ---
    def _styled(self, defaults, extra):
        props = dict(defaults)
        props.update(extra)
        return self.get(**props)

    def bordered(self, **extra):
        return self._styled({"border": 1, "border_color": BORDER_COLOR}, extra)

    def header(self, **extra):
        return self._styled({"bold": True, "font_color": "#FFFFFF", "bg_color": NAVY, "border": 1,
                             "border_color": BORDER_COLOR, "align": "center", "valign": "vcenter",
                             "text_wrap": True}, extra)

    def total(self, **extra):
        return self._styled({"bold": True, "bg_color": TOTAL_FILL, "border": 1, "border_color": BORDER_COLOR,
                             "top": 1, "top_color": NAVY}, extra)


class _BufferedSheet:
    """The workbook is opened in constant_memory mode (see module docstring),
    which only allows a worksheet to be written strictly row by row. The
    breakup and working sheets are small and are naturally built block by
    block, so their cells are collected here and flushed in row order."""

    def __init__(self, ws):
        self.ws = ws
        self._cells = {}
        self._heights = {}

    def string(self, r, c, value, fmt=None):
        self._cells[(r, c)] = ("s", value, fmt, None)

    def number(self, r, c, value, fmt=None):
        self._cells[(r, c)] = ("n", value, fmt, None)

    def blank(self, r, c, fmt):
        self._cells[(r, c)] = ("b", None, fmt, None)

    def formula(self, r, c, formula, fmt=None, value=0):
        self._cells[(r, c)] = ("f", formula, fmt, value)

    def height(self, r, h):
        self._heights[r] = h

    def flush(self):
        last_row = None
        for (r, c) in sorted(self._cells):
            if r != last_row:
                if r in self._heights:
                    self.ws.set_row(r, self._heights[r])
                last_row = r
            kind, value, fmt, cached = self._cells[(r, c)]
            if kind == "s":
                self.ws.write_string(r, c, value, fmt)
            elif kind == "n":
                self.ws.write_number(r, c, value, fmt)
            elif kind == "b":
                self.ws.write_blank(r, c, None, fmt)
            else:
                self.ws.write_formula(r, c, value, fmt, cached)


# ---------------------------------------------------------------------------
# Layout - computed up front so the breakup sheet can point at cells on the
# working sheet (and vice-versa) before either is written.
# ---------------------------------------------------------------------------

def _plan_working_layout(n_depts, n_groups):
    """All row numbers are 1-based EXCEL rows (what formulas use)."""
    layout = {"header_row": 2, "groups": []}
    r = 4
    for _ in range(n_groups):
        first, total = r, r + n_depts
        layout["groups"].append({"first": first, "total": total, "caption": first - 1})
        r = total + 2          # one blank row (which carries the next block's caption)
    if n_groups > 1:
        combined_caption = r   # second blank row of the gap
        first = r + 1
        total = first + n_depts
        layout["combined"] = {"first": first, "total": total, "caption": combined_caption}
        r = total + 3
    else:
        # a single register: its own block IS the combined gross premium
        layout["combined"] = dict(layout["groups"][0])
        r = layout["groups"][0]["total"] + 3
    layout["driver_24"] = (r, r + 1)
    layout["driver_6"] = (r + 3, r + 4)
    first = r + 6
    layout["unearned"] = {"first": first, "total": first + n_depts, "caption": first - 1}
    return layout


# ---------------------------------------------------------------------------
# Working sheet
# ---------------------------------------------------------------------------

def _write_working_sheet(bs, fm, result, layout, labels, group_sheet_names, subtitle):
    departments = result["departments"]
    groups = result["register_groups"]
    methods = result["methods"]
    gross_table = result["gross_table"]
    unearned_table = result["unearned_table"]
    period_start, period_end = result["period_start"], result["period_end"]
    working_sheet_name = labels["working_sheet"]
    n_depts = len(departments)
    cols = up.TABLE_COLUMNS

    caption_fmt = fm.get(bold=True, font_color=NAVY, font_size=11)
    note_fmt = fm.get(italic=True, font_color=GREY, font_size=9)
    body = fm.bordered()
    num = fm.bordered(num_format=NUM_FORMAT)
    num_bold = fm.bordered(num_format=NUM_FORMAT, bold=True)
    dept_fmt = fm.bordered(indent=0)

    bs.string(0, 1, f"{working_sheet_name}  \u2022  {subtitle}", fm.get(bold=True, font_size=13, font_color=NAVY))

    # ---- header row (row 2): these cells are the SUMIFS criteria, so they must read exactly as the register's Period buckets
    hr = layout["header_row"] - 1
    bs.string(hr, 1, "Department", fm.header(align="left", indent=1))
    for j, col in enumerate(cols):
        bs.string(hr, W_FIRST_COL + j, col, fm.header())
    bs.string(hr, W_TOTAL_COL, up.TOTAL_LABEL, fm.header())
    bs.height(hr, 30)

    def write_block(first_row, total_row, label, cell_fn, value_fn, caption=None, caption_row=None):
        """One department block: n_depts rows + a bold total row."""
        if caption:
            bs.string(caption_row - 1, 1, caption, caption_fmt)
        col_sums = [0.0] * len(cols)
        for i, dept in enumerate(departments):
            r = first_row + i            # 1-based excel row
            bs.string(r - 1, 1, dept, dept_fmt)
            row_sum = 0.0
            for j, col in enumerate(cols):
                v = value_fn(dept, col)
                row_sum += v
                col_sums[j] += v
                bs.formula(r - 1, W_FIRST_COL + j, cell_fn(i, dept, j, r), num, v)
            bs.formula(r - 1, W_TOTAL_COL, f"=SUM({_col(W_FIRST_COL)}{r}:{_col(W_LAST_COL)}{r})", num_bold, row_sum)
        bs.string(total_row - 1, 1, label, fm.total())
        for j in range(len(cols)):
            L = _col(W_FIRST_COL + j)
            bs.formula(total_row - 1, W_FIRST_COL + j, f"=SUM({L}{first_row}:{L}{total_row - 1})", fm.total(num_format=NUM_FORMAT), col_sums[j])
        L1, L2 = _col(W_FIRST_COL), _col(W_LAST_COL)
        QL = _col(W_TOTAL_COL)
        bs.formula(total_row - 1, W_TOTAL_COL, f"=SUM({QL}{first_row}:{QL}{total_row - 1})", fm.total(num_format=NUM_FORMAT), sum(col_sums))

    # ---- one Gross Premium block per register year, SUMIFS-driven
    for gi, (g, gl, sheet_name) in enumerate(zip(groups, layout["groups"], group_sheet_names)):
        q = _quote(sheet_name)

        def sumifs(i, dept, j, r, q=q):
            L = _col(W_FIRST_COL + j)
            return (f"=SUMIFS({q}!${_col(REG_COL_GROSS)}:${_col(REG_COL_GROSS)},"
                    f"{q}!${_col(REG_COL_PERIOD)}:${_col(REG_COL_PERIOD)},{L}$2,"
                    f"{q}!${_col(REG_COL_DEPT)}:${_col(REG_COL_DEPT)},$B{r})")

        write_block(gl["first"], gl["total"], f"{labels['gross_block_prefix']} - {g['label']}",
                    sumifs, lambda dept, col, g=g: g["gross_table"][dept][col],
                    caption=f"{labels['gross_block_prefix']} per {sheet_name}", caption_row=gl["caption"])

    # ---- combined block (only when there is more than one register)
    cmb = layout["combined"]
    if len(groups) > 1:
        def combined(i, dept, j, r):
            L = _col(W_FIRST_COL + j)
            return "=" + "+".join(f"{L}{gl['first'] + i}" for gl in layout["groups"])
        write_block(cmb["first"], cmb["total"], labels["total_gross_label"], combined,
                    lambda dept, col: gross_table[dept][col],
                    caption="Combined - all registers", caption_row=cmb["caption"])

    # ---- driver rows (numerator over a fixed denominator, per column) - same
    # transparency device as the manual file: the fractions are visible, not buried in formulas
    month_to_position = up._month_to_period_position(period_start)
    bs.string(layout["driver_24"][0] - 2, 1, "Driver rows below feed the Unearned Premium block's formulas (numerator / denominator per column).", note_fmt)
    for label, (prow, drow) in (("1/24", layout["driver_24"]), ("1/6", layout["driver_6"])):
        denom = 24 if label == "1/24" else 6
        bs.string(prow - 1, 1, f"{label} Period", fm.get(italic=True, font_color=GREY, font_size=9))
        bs.string(drow - 1, 1, f"{label} Denominator", fm.get(italic=True, font_color=GREY, font_size=9))
        for j, col in enumerate(cols):
            if col == up.PREVIOUS_LABEL:
                numerator = 0
            elif col == up.FUTURE_LABEL:
                numerator = denom
            else:
                n = month_to_position[up.MONTH_NAMES.index(col) + 1]
                numerator = (2 * n - 1) if label == "1/24" else {10: 1, 11: 3, 12: 5}.get(n, 0)
            bs.number(prow - 1, W_FIRST_COL + j, numerator, fm.get(italic=True, font_color=GREY, font_size=9, align="center"))
            bs.number(drow - 1, W_FIRST_COL + j, denom, fm.get(italic=True, font_color=GREY, font_size=9, align="center"))

    # ---- Unearned Premium block
    un = layout["unearned"]

    def unearned(i, dept, j, r):
        L = _col(W_FIRST_COL + j)
        src = f"{L}{cmb['first'] + i}"
        method = methods[dept]
        pr, dr = layout["driver_24"] if method != up.METHOD_1_6 else layout["driver_6"]
        expr = f"={src}*{L}${pr}/{L}${dr}"
        return expr + "*0" if method == up.METHOD_ZERO else expr

    write_block(un["first"], un["total"], f"{labels['unearned_block_prefix']} {period_end:%b %Y}",
                unearned, lambda dept, col: unearned_table[dept][col],
                caption=f"{labels['unearned_block_prefix']} (gross premium x unearned fraction)", caption_row=un["caption"])


# ---------------------------------------------------------------------------
# Breakup sheet
# ---------------------------------------------------------------------------

def _write_breakup_sheet(bs, fm, result, layout, labels, section1, business_type, group_sheet_names, period_text):
    groups = result["register_groups"]
    working_q = _quote(labels["working_sheet"])
    closing_cell = f"{working_q}!{_col(W_TOTAL_COL)}{layout['unearned']['total']}"
    closing_upr = result["closing_upr"]

    bs.string(1, 0, COMPANY_NAMES.get(business_type, COMPANY_NAMES["conventional"]), fm.get(bold=True, font_size=14, font_color=NAVY))
    bs.string(2, 0, labels["breakup_title"], fm.get(bold=True, font_size=12))
    bs.string(3, 0, f"For the period ended {period_text}", fm.get(font_size=10, font_color=GREY))

    # header row 7
    for c, h in ((1, "GL Code"), (2, "GL Descriptions"), (3, "Amount as per Ledger"), (4, "Amount as per Register")):
        bs.string(6, c, h, fm.header(align="left" if c <= 2 else "right", indent=1))
    bs.height(6, 22)

    num = fm.bordered(num_format=NUM_FORMAT_2DP)
    num_bold = fm.total(num_format=NUM_FORMAT_2DP)
    text = fm.bordered()
    code_fmt = fm.bordered(align="left")

    current_year = result.get("current_register_year")
    cur_sheet = None
    cur_group = None
    if current_year is not None:
        for g, sn in zip(groups, group_sheet_names):
            if g["year"] == current_year:
                cur_group, cur_sheet = g, sn
    qcur = _quote(cur_sheet) if cur_sheet else None

    gl_codes = section1.get("gl_codes") or {}
    default_codes = {k: code for k, code, _d in GL_LINES} if business_type != "takaful" else {}
    ledger_values = []
    for i, (key, _code, description) in enumerate(GL_LINES):
        r = 9 + i  # excel row
        code = gl_codes.get(key, default_codes.get(key))
        if isinstance(code, str) and code.strip().isdigit():
            code = int(code.strip())
        if code is None:
            bs.blank(r - 1, 1, code_fmt)
        elif isinstance(code, (int, float)):
            bs.number(r - 1, 1, code, code_fmt)
        else:
            bs.string(r - 1, 1, str(code), code_fmt)
        bs.string(r - 1, 2, description, text)
        val = float(section1.get(key, 0) or 0)
        ledger_values.append(val)
        bs.number(r - 1, 3, val, num)
        if key == "admin_surcharge" and cur_group is not None:
            bs.formula(r - 1, 4, f"={qcur}!{_col(REG_COL_ADMIN)}4", num, cur_group["admin_total"])
        else:
            bs.blank(r - 1, 4, num)

    ledger_gross = sum(ledger_values)
    opening = float(section1.get("opening_upr", 0) or 0)
    ledger_earned = ledger_gross + opening - closing_upr

    def line(r, label, ledger_formula, ledger_val, reg_formula, reg_val, bold=False):
        lf = num_bold if bold else num
        tf = fm.total() if bold else text
        bs.string(r - 1, 2, label, tf)
        if bold:
            bs.blank(r - 1, 1, fm.total())
        bs.formula(r - 1, 3, ledger_formula, lf, ledger_val)
        if reg_formula is None:
            bs.blank(r - 1, 4, lf)
        else:
            bs.formula(r - 1, 4, reg_formula, lf, reg_val)

    reg_gross = reg_closing = reg_opening = reg_earned = None
    if cur_group is not None:
        reg_gross = cur_group["gross_total"] + cur_group["admin_total"]
        reg_earned = reg_gross + opening - closing_upr
    line(14, "Gross Premium", "=SUM(D9:D13)", ledger_gross,
         f"={qcur}!{_col(REG_COL_GROSS)}4+E12" if cur_group else None, reg_gross, bold=True)
    # Opening UPR (manual input) - the register side simply mirrors it
    bs.string(14, 2, "Add: Opening Unearned Premium Revenue", text)
    bs.blank(14, 1, text)
    bs.number(14, 3, opening, num)
    if cur_group:
        bs.formula(14, 4, "=D15", num, opening)
    else:
        bs.blank(14, 4, num)
    # Closing UPR - straight from the working sheet's grand total
    bs.string(15, 2, labels["closing_row_label"], text)
    bs.blank(15, 1, text)
    bs.formula(15, 3, f"=-{closing_cell}", num, -closing_upr)
    if cur_group:
        bs.formula(15, 4, "=D16", num, -closing_upr)
    else:
        bs.blank(15, 4, num)
    line(17, "Premium Earned", "=SUM(D14:D16)", ledger_earned,
         "=SUM(E14:E16)" if cur_group else None, reg_earned, bold=True)
    if cur_group:
        bs.string(15, 5, "Difference", fm.get(italic=True, font_color=GREY, font_size=9, align="right"))
        bs.formula(16, 5, "=D17-E17", fm.get(bold=True, num_format=NUM_FORMAT_2DP), ledger_earned - reg_earned)

    # ---- notes
    note_fmt = fm.get(italic=True, font_color=GREY, font_size=9)
    nr = 19
    if cur_group is None:
        bs.string(nr, 1, f"Note: none of the uploaded registers is for {result['period_end'].year}, so the "
                         f"'Amount as per Register' column could not be built.", note_fmt)
        nr += 1
    else:
        bs.string(nr, 1, f"Amount as per Register is taken from the '{cur_sheet}' sheet: Gross Premium is its column total "
                         f"and the Administrative Surcharge is its Admin column total.", note_fmt)
        nr += 1
    for w in result.get("warnings", []):
        bs.string(nr, 1, f"Note: {w}", note_fmt)
        nr += 1
    if result.get("excluded_rows"):
        bs.string(nr, 1, f"Note: {result['excluded_rows']:,} source row(s) were excluded (missing Department, Comm Date, or Gross "
                         f"Premium - typically the report's own footer/total lines) and are not in the register sheets.", note_fmt)
        nr += 1
    sheets_used = ", ".join(f"{fn} [{sn}]" for fn, sn in result.get("sheets_used", []))
    if sheets_used:
        bs.string(nr, 1, f"Source sheet(s): {sheets_used}", note_fmt)


# ---------------------------------------------------------------------------
# Register sheets
# ---------------------------------------------------------------------------

def _write_register_sheet(ws, fm, group, sheet_index, first_sheet_name, company, labels, period_start, period_end,
                          report=None):
    """One register year's rows, written strictly row-by-row (constant_memory)."""
    rows = group["rows"]
    n = len(rows)
    gross_hdr = labels["gross_header"]
    is_first = sheet_index == 0

    f_title = fm.get(bold=True, font_size=14, font_color=NAVY)
    f_sub = fm.get(bold=True, font_size=12)
    f_note = fm.get(font_size=10, font_color=GREY)
    f_lbl = fm.get(italic=True, font_color=GREY, font_size=9, align="right")
    f_tot = fm.get(bold=True, num_format=NUM_FORMAT)
    f_date_hdr = fm.get(bold=True, num_format=DATE_FORMAT, align="center")
    f_text = fm.get()
    f_int = fm.get(num_format="0", align="center")
    f_num = fm.get(num_format=NUM_FORMAT)
    f_date = fm.get(num_format=DATE_FORMAT, align="center")
    f_period = fm.get(align="center")

    for c, (_h, _k, _kind, width) in enumerate(REGISTER_COLUMNS):
        ws.set_column(c, c, width)

    # --- header block (rows 2-4), in row order
    first_q = _quote(first_sheet_name)
    L_gross, L_admin, L_period = _col(REG_COL_GROSS), _col(REG_COL_ADMIN), _col(REG_COL_PERIOD)
    last_row_excel = REG_FIRST_DATA_ROW + n  # excel row of the last data row (0-based idx + 1)

    ws.write_string(1, 0, company, f_title)
    ws.write_string(1, REG_COL_PERIOD - 1, "Period start", f_lbl)
    if is_first:
        ws.write_datetime(1, REG_COL_PERIOD, datetime(period_start.year, period_start.month, period_start.day), f_date_hdr)
    else:
        ws.write_formula(1, REG_COL_PERIOD, f"={first_q}!{L_period}2", f_date_hdr, _excel_serial(period_start))

    ws.write_string(2, 0, labels["register_title"], f_sub)
    ws.write_string(2, REG_COL_GROSS, "Gross + Admin", f_lbl)
    ws.write_formula(2, REG_COL_ADMIN, f"={L_gross}4+{L_admin}4", f_tot, group["gross_total"] + group["admin_total"])
    ws.write_string(2, REG_COL_PERIOD - 1, "Period end", f_lbl)
    if is_first:
        ws.write_datetime(2, REG_COL_PERIOD, datetime(period_end.year, period_end.month, period_end.day), f_date_hdr)
    else:
        ws.write_formula(2, REG_COL_PERIOD, f"={first_q}!{L_period}3", f_date_hdr, _excel_serial(period_end))

    ws.write_string(3, 0, f"For the period ended {group['period_end_text']}", f_note)
    ws.write_string(3, REG_COL_GROSS - 1, "Column totals", f_lbl)
    ws.write_formula(3, REG_COL_GROSS, f"=SUM({L_gross}8:{L_gross}1048576)", f_tot, group["gross_total"])
    ws.write_formula(3, REG_COL_ADMIN, f"=SUM({L_admin}8:{L_admin}1048576)", f_tot, group["admin_total"])

    # --- column headers (row 6)
    ws.set_row(REG_HEADER_ROW, 32)
    hdr_fmt = fm.header()
    for c, (h, _k, _kind, _w) in enumerate(REGISTER_COLUMNS):
        ws.write_string(REG_HEADER_ROW, c, h.replace("{gross}", gross_hdr), hdr_fmt)

    # --- data
    arrays = []
    for c, (h, key, kind, _w) in enumerate(REGISTER_COLUMNS):
        if kind in ("sr", "period"):
            continue
        if key in rows.columns:
            series = rows[key]
            if kind == "d":
                arr = [None if pd.isna(x) else x.to_pydatetime() for x in series]
            elif kind == "n":
                arr = series.tolist()
            else:
                lst = series.astype(object).where(series.notna(), None).tolist()
                arr = [None if x is None else str(x) for x in lst]
        else:
            arr = [None] * n
        arrays.append((c, kind, arr))
    buckets = rows["Bucket"].tolist()
    comm_letter = _col(REG_COL_COMM)

    ws_s, ws_n, ws_d, ws_f = ws.write_string, ws.write_number, ws.write_datetime, ws.write_formula
    step = max(1, n // 5)
    for i in range(n):
        r = REG_FIRST_DATA_ROW + i
        xr = r + 1
        ws_n(r, 0, i + 1, f_int)
        for c, kind, arr in arrays:
            v = arr[i]
            if v is None:
                continue
            if kind == "s":
                if v != "":
                    ws_s(r, c, v, f_text)
            elif kind == "n":
                if v == v:  # not NaN
                    ws_n(r, c, v, f_num)
            else:
                ws_d(r, c, v, f_date)
        ws_f(r, REG_COL_PERIOD,
             f'=IF({comm_letter}{xr}<${L_period}$2,"Previous",'
             f'IF(AND({comm_letter}{xr}>=${L_period}$2,{comm_letter}{xr}<=${L_period}$3),'
             f'TEXT({comm_letter}{xr},"MMMM"),"Future Policies"))',
             f_period, buckets[i])
        if report and i and i % step == 0:
            report(f"  {ws.get_name()}: {i:,} / {n:,} rows written...")

    ws.autofilter(REG_HEADER_ROW, 0, max(REG_HEADER_ROW, REG_FIRST_DATA_ROW + n - 1), len(REGISTER_COLUMNS) - 1)
    ws.freeze_panes(REG_HEADER_ROW + 1, 0)


# ---------------------------------------------------------------------------
# Public entry points
# ---------------------------------------------------------------------------

def build_upr_workbook(result, section1_inputs, output_path, run_date=None, business_type="conventional", report=None):
    """
    result: the dict returned by upr_processor.calculate_from_df() /
        run_upr_calculation() - it must carry "register_groups" (the
        per-register-year rows the register sheets and blocks are built from).
    section1_inputs: dict with keys "premium_direct", "premium_coinsurance",
        "premium_reinsurance", "admin_surcharge", "opening_upr" - plain
        numbers - and optionally "gl_codes": {section1 key: GL code} (taken
        from the Ledger Balance PDF when one was loaded; see
        upr_ledger_processor.matched_lines). Without it the Conventional
        default GL codes are shown (none for Takaful).
    business_type: "conventional" (default) or "takaful" - wording only, see
        WORKING_SHEET_LABELS.
    report: optional progress callback taking a string.
    Returns output_path.
    """
    if not result.get("register_groups"):
        raise ValueError("The calculation result has no register data to build the workbook from - re-run Calculate "
                         "(the result must come from upr_processor.calculate_from_df / run_upr_calculation).")
    run_date = run_date or date.today()
    labels = WORKING_SHEET_LABELS.get(business_type, WORKING_SHEET_LABELS["conventional"])
    company = COMPANY_NAMES.get(business_type, COMPANY_NAMES["conventional"])
    groups = result["register_groups"]
    period_start, period_end = result["period_start"], result["period_end"]
    period_text = f"{calendar.month_name[period_end.month]} {period_end.day}, {period_end.year}"
    subtitle = f"Period: {period_start:%d-%b-%Y} to {period_end:%d-%b-%Y}  \u2022  generated {run_date:%d-%b-%Y}"
    group_sheet_names = [f"{labels['register_sheet_prefix']} {g['year']}" for g in groups]

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    wb = xlsxwriter.Workbook(output_path, {"constant_memory": True, "nan_inf_to_errors": True,
                                           "default_date_format": DATE_FORMAT})
    try:
        fm = _Formats(wb)
        # create every sheet first so the tab order is fixed regardless of write order
        ws_summary = wb.add_worksheet(SUMMARY_SHEET)
        ws_working = wb.add_worksheet(labels["working_sheet"])
        reg_sheets = [wb.add_worksheet(name) for name in group_sheet_names]

        layout = _plan_working_layout(len(result["departments"]), len(groups))

        # --- Breakup
        ws_summary.hide_gridlines(2)
        ws_summary.set_column(0, 0, 2)
        ws_summary.set_column(1, 1, 14)
        ws_summary.set_column(2, 2, 46)
        ws_summary.set_column(3, 4, 24)
        ws_summary.set_column(5, 5, 18)
        bs = _BufferedSheet(ws_summary)
        _write_breakup_sheet(bs, fm, result, layout, labels, section1_inputs, business_type, group_sheet_names, period_text)
        bs.flush()

        # --- Working
        ws_working.hide_gridlines(2)
        ws_working.set_column(0, 0, 2)
        ws_working.set_column(1, 1, 38)
        ws_working.set_column(W_FIRST_COL, W_LAST_COL, 16)
        ws_working.set_column(W_TOTAL_COL, W_TOTAL_COL, 20)
        ws_working.freeze_panes(layout["header_row"], 2)
        bw = _BufferedSheet(ws_working)
        _write_working_sheet(bw, fm, result, layout, labels, group_sheet_names, subtitle)
        bw.flush()

        # --- Register sheets (the big ones)
        for idx, (ws, g) in enumerate(zip(reg_sheets, groups)):
            if report:
                report(f"Writing '{group_sheet_names[idx]}' ({len(g['rows']):,} rows)...")
            _write_register_sheet(ws, fm, g, idx, group_sheet_names[0], company, labels, period_start, period_end, report=report)
    finally:
        wb.close()
    if report:
        report(f"Saved {output_path}")
    return output_path


def build_output_filename(period_end, run_date=None, business_type="conventional"):
    """business_type: "conventional" (default) or "takaful" - a Takaful
    run inserts "_Takaful" into the filename, same convention used by
    Claims Register / Premium Register (split) for their own Business
    Type toggle."""
    run_date = run_date or date.today()
    type_part = "_Takaful" if business_type == "takaful" else ""
    return f"UPR_Working{type_part}_{period_end:%b%Y}_{run_date:%d%m%Y}.xlsx"


if __name__ == "__main__":
    # Usage: python upr_generator.py <period_year> <period_month 1-12> <output.xlsx> <register file> [<register file> ...]
    #        [--opening N] [--direct N] [--coins N] [--reins N] [--admin N]
    import argparse
    ap = argparse.ArgumentParser(description="Generate a UPR working workbook from premium register file(s).")
    ap.add_argument("year", type=int)
    ap.add_argument("month", type=int)
    ap.add_argument("output")
    ap.add_argument("registers", nargs="+")
    ap.add_argument("--opening", type=float, default=0)
    ap.add_argument("--direct", type=float, default=0)
    ap.add_argument("--coins", type=float, default=0)
    ap.add_argument("--reins", type=float, default=0)
    ap.add_argument("--admin", type=float, default=0)
    ap.add_argument("--takaful", action="store_true")
    a = ap.parse_args()
    btype = "takaful" if a.takaful else "conventional"
    res = up.run_upr_calculation(a.registers, a.year, a.month, report=print, business_type=btype)
    s1 = {"premium_direct": a.direct, "premium_coinsurance": a.coins, "premium_reinsurance": a.reins,
          "admin_surcharge": a.admin, "opening_upr": a.opening}
    build_upr_workbook(res, s1, a.output, business_type=btype, report=print)
    print("Wrote:", a.output)
