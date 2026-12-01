"""
UPR (Unearned Premium Revenue) Automation - Finance module.

WHAT THIS DOES: given one or more uploaded Premium Register files (a
single consolidated file spanning several years, or several separate
per-year files - either works, since everything is concatenated before
any calculation happens) and a selected PERIOD (a month/year - e.g.
"June 2026" - meaning the 12-month period ending on that month), this
computes the CLOSING UNEARNED PREMIUM REVENUE for that period using the
same two-table method as the real, manually-built working file this
module was reverse-engineered from (see the uploaded example workbook):

  TABLE 1 (Gross Premium Distribution): every premium register row is
  bucketed by its own Comm Date into one of 14 columns - "Previous" (any
  date before the period started), the 12 calendar months Jan-Dec (each
  representing whichever year that calendar month actually falls in
  within the selected period), or "Future Policies" (any date after the
  period ended) - and summed per Department. Departments are the rows.

  TABLE 2 (Unearned Premium Working): the SAME department x column grid,
  but every cell is multiplied by a fraction that reflects how much of
  that month's premium is still unearned as of the period end date:
    - Every department except Marine/Travel/BIMA follows the "1/24"
      method: the Nth month of the 12-month period (N=1 for the first
      month, N=12 for the period's own last/current month) is weighted
      (2N-1)/24 - i.e. 1/24, 3/24, 5/24, ... 23/24 - and "Future
      Policies" is weighted the full 24/24 (entirely unearned, since no
      time has passed against it at all).
    - Marine and Travel follow the "1/6" method: every month is weighted
      0 EXCEPT the last three months of the period (N=10 -> 1/6, N=11 ->
      3/6, N=12 -> 5/6), and "Future Policies" is weighted 6/6.
    - BIMA is excluded entirely - every cell is 0, per instruction (BIMA
      business isn't included in this working at all).
    - "Previous" is always weighted 0 for every department (that
      premium's amortization period has already fully elapsed by the
      period end date).
  The grand total of Table 2 (the sum of every department's own row
  total) is the CLOSING UNEARNED PREMIUM REVENUE for the period.

COVERAGE VALIDATION: the whole point of the "Previous"/"Future Policies"
buckets is that they represent premium OUTSIDE the 12-month period, which
this method treats as fully earned/fully unearned respectively without
needing to know precisely how much of it there is beyond "some". But if
the uploaded register(s) simply don't reach far enough back (no rows
before the period's own start) or far enough forward (no rows at or past
the period's own end), that's not really a "Previous"/"Future Policies"
situation at all - it means the file is missing real, in-period data,
and the whole calculation would be silently wrong in a way that's very
easy to miss. So this is checked explicitly and raises a clear,
actionable error rather than quietly producing an understated/overstated
number.
"""
import calendar
import os
import re
from datetime import date

import pandas as pd

from premium_register_processor import _read_workbook_any_engine, _dedupe_columns

try:
    from perf_utils import fast_read_excel_rows, estimate_row_count
    _PERF_AVAILABLE = True
except ImportError:  # perf_utils.py not yet added to this checkout, degrade gracefully
    _PERF_AVAILABLE = False

FAST_READ_ROW_THRESHOLD = 100000

# ---------------------------------------------------------------------------
# Departments and their amortization method - fixed list/order, confirmed
# against the real working file and Notes_for_UPR_Automation.xlsx. Any
# department found in the source data that ISN'T on this list is still
# included (appended after the known ones, sorted) using the "1/24"
# method by default, with a warning surfaced to the caller - rather than
# silently dropping unrecognized business or guessing it should be
# excluded entirely.
# ---------------------------------------------------------------------------
DEPARTMENT_ORDER = ["Fire", "Marine", "Motor", "Miscellaneous", "Travel", "Engineering", "Bond", "Health", "BIMA"]

METHOD_1_24 = "1/24"
METHOD_1_6 = "1/6"
METHOD_ZERO = "zero"

DEPARTMENT_METHOD = {
    "FIRE": METHOD_1_24,
    "MARINE": METHOD_1_6,
    "MOTOR": METHOD_1_24,
    "MISCELLANEOUS": METHOD_1_24,
    "TRAVEL": METHOD_1_6,
    "ENGINEERING": METHOD_1_24,
    "BOND": METHOD_1_24,
    "HEALTH": METHOD_1_24,
    "BIMA": METHOD_ZERO,
}

# See load_premium_registers' own comment above the plausibility check for
# the full rationale - this is a corruption filter (catches a Comm Date
# that's decades or centuries off, from a bad Excel date serial in the
# source export), not a "recent years only" filter, so it's kept
# deliberately generous rather than tied to "this year".
MIN_PLAUSIBLE_COMM_YEAR = 1990
MAX_PLAUSIBLE_COMM_YEAR_AHEAD = 20  # years beyond today - wide enough for legitimate multi-year installment/travel schedules; also controls how far out the period dropdown extends (raised from 15 so the dropdown reaches 2035 instead of cutting off at 2030)

MONTH_NAMES = ["January", "February", "March", "April", "May", "June",
               "July", "August", "September", "October", "November", "December"]
PREVIOUS_LABEL = "Previous"
FUTURE_LABEL = "Future Policies"
TABLE_COLUMNS = [PREVIOUS_LABEL] + MONTH_NAMES + [FUTURE_LABEL]
TOTAL_LABEL = "Total"


class UPRError(Exception):
    """Raised for a problem that should stop the run with a clear,
    actionable message - a missing required column, or (most
    importantly) the register(s) not covering the full selected period."""
    pass


# ---------------------------------------------------------------------------
# Column alias matching (same pattern as every other GIMS loader)
# ---------------------------------------------------------------------------

# "Gross Premium" is the canonical amount column downstream (Table 1/
# Table 2, every bucketing/amortization function) always sums under -
# for a Takaful run this same canonical column is populated from the
# Contribution Register's own "Gross Contribution" column instead of a
# Premium Register's "Gross Premium/Contribution" column (see
# GROSS_AMOUNT_ALIASES_BY_TYPE below). Nothing downstream of loading
# needs to know which business type produced the figure - only the
# generator's own display labels (build_upr_workbook's business_type
# parameter) need to say "Contribution" instead of "Premium".
ALIASES = {
    "Department": ["department/class", "department / class", "department", "class", "class of business"],
    "Comm Date": ["comm date", "commencement date", "comm. date", "comm  date"],
    "Doc Ref": ["doc ref #", "doc ref#", "doc ref number", "document no", "document number", "doc ref"],
}

# The amount-column aliases are business-type-specific: a Conventional
# run reads the Premium Register's own "Gross Premium/Contribution"
# column; a Takaful run reads the Contribution Register's own "Gross
# Contribution" column (confirmed real header text: "Gross \nContribution"
# - a literal newline inside the cell - which normalizes down to "gross
# contribution" via _normalize_header's own "\n" -> " " replacement).
# Both are always mapped to the SAME canonical "Gross Premium" field
# below, so every downstream function (build_gross_premium_table,
# assign_buckets, etc.) stays completely unchanged regardless of which
# business type produced the figure.
GROSS_AMOUNT_ALIASES_BY_TYPE = {
    "conventional": [
        "gross premium/contribution", "gross premium / contribution", "gross premium contribution",
        "gross premium", "grosspremium", "premium/contribution", "premium",
    ],
    "takaful": [
        "gross contribution", "gross  contribution", "grosscontribution", "contribution",
    ],
}


# ---------------------------------------------------------------------------
# Register DISPLAY columns - the extra, human-readable columns carried
# through from each source register so the generated UPR workbook can
# embed the register rows themselves (the real manual working file does:
# one "Premium Register <year>" sheet per register, with a "Period"
# bucket column that Table 1's SUMIFS formulas read). These are ONLY
# used after the header row has been found and the canonical columns
# (Department / Comm Date / Gross Premium / Doc Ref) have been mapped
# above - they never take part in header-row scoring, so adding or
# changing an entry here can't change which row is detected as the
# header or which sheets qualify. A display column that a given file
# simply doesn't have is left blank, never an error.
#   key = the header the generated register sheet shows,
#   value = normalized (see _normalize_header) source-header aliases.
# ---------------------------------------------------------------------------
REGISTER_DISPLAY_ALIASES = {
    "Base doc#": ["base doc#", "base doc #", "base doc", "base document #", "base document no"],
    "Client /Participant": ["client /participant", "client/participant", "client / participant", "client", "participant"],
    "Branch": ["branch"],
    "Agency": ["agency"],
    "Actual Client": ["actual client", "actual participant"],
    "Issue Date": ["issue date"],
    "Expiry Date": ["expiry date"],
    "Old Document #": ["old document #", "old document#", "old document no"],
    "Insurance/Takaful Type": ["insurance/takaful type", "insurance / takaful type", "insurance type", "takaful type"],
    "Business Class": ["business class"],
    "Sum Insured /Covered": ["suminsured /covered", "sum insured /covered", "suminsured / covered",
                             "suminsured/covered", "sum insured", "suminsured"],
    "Admin": ["admin", "admin surcharge"],
    "Wakala Fee": ["wakala fee"],
    "C.E.D": ["c.e.d", "ced"],
    "F.I.F/FTF": ["f.i.f/ftf", "f.i.f / ftf", "fif/ftf", "f.i.f"],
    "S.D": ["s.d", "sd", "stamp duty"],
    "NP/NC": ["np/nc"],
    "Co-ins/Tak. Share": ["co-ins/tak. share", "co-ins/tak share", "co-ins/tak.share", "coins/tak. share"],
    "Installment Mode": ["installment mode", "instalment mode"],
}
REGISTER_DISPLAY_DATE_COLUMNS = ("Issue Date", "Expiry Date")
REGISTER_DISPLAY_NUMERIC_COLUMNS = ("Sum Insured /Covered", "Admin", "Wakala Fee", "C.E.D", "F.I.F/FTF", "S.D", "NP/NC",
                                    "Co-ins/Tak. Share")
SOURCE_FILE_COLUMN = "Source File"


def _map_display_columns(columns):
    """{display_header: original_column_name} for every REGISTER_DISPLAY_
    ALIASES entry found among `columns` (first match wins - repeated/blank
    source headers were already made unique by _dedupe_columns)."""
    norm_to_col = {}
    for col in columns:
        norm_to_col.setdefault(_normalize_header(col), col)
    found = {}
    for display, aliases in REGISTER_DISPLAY_ALIASES.items():
        for a in aliases:
            if a in norm_to_col:
                found[display] = norm_to_col[a]
                break
    return found


def _normalize_header(value):
    text = str(value).replace("\n", " ")
    text = re.sub(r"[()]", " ", text)
    text = re.sub(r"\s+", " ", text).strip().lower()
    return text


def _build_alias_lookup(business_type="conventional"):
    """{normalized_header: canonical_name} for a given business type -
    the base Department/Comm Date/Doc Ref aliases plus whichever amount-
    column aliases apply for `business_type` (see
    GROSS_AMOUNT_ALIASES_BY_TYPE above), all mapped to the same
    canonical "Gross Premium" field. Falls back to the conventional
    amount aliases for an unrecognized business_type value, rather than
    raising, so a stale/unexpected caller degrades gracefully instead of
    failing to find a header row at all."""
    lookup = {}
    for canonical, aliases in ALIASES.items():
        for a in aliases:
            lookup[a] = canonical
    for a in GROSS_AMOUNT_ALIASES_BY_TYPE.get(business_type, GROSS_AMOUNT_ALIASES_BY_TYPE["conventional"]):
        lookup[a] = "Gross Premium"
    return lookup


# Module-level default (conventional) - kept for any external caller that
# still imports _ALIAS_LOOKUP directly; load_premium_registers below
# always builds its own lookup from business_type instead of relying on
# this module-level one.
_ALIAS_LOOKUP = _build_alias_lookup("conventional")


def _map_columns_to_canonical(columns, alias_lookup=None):
    alias_lookup = alias_lookup if alias_lookup is not None else _ALIAS_LOOKUP
    mapping = {}
    for col in columns:
        norm = _normalize_header(col)
        if norm in alias_lookup:
            mapping[col] = alias_lookup[norm]
    return mapping


def _find_header_row(preview_df, max_scan=25, min_score=2, alias_lookup=None):
    """Scan the first `max_scan` rows for whichever one scores highest
    against the alias list - handles banner/title rows sitting above the
    real header (confirmed: the real Premium Register has 5 such rows
    above its own header). Returns (row_index_or_None, score).

    alias_lookup: which alias set to score against - defaults to the
        module-level conventional lookup for backward compatibility;
        load_premium_registers always passes its own business-type-
        specific lookup explicitly (see _build_alias_lookup)."""
    alias_lookup = alias_lookup if alias_lookup is not None else _ALIAS_LOOKUP
    best_row, best_score = None, 0
    for i in range(min(max_scan, len(preview_df))):
        score = 0
        for v in preview_df.iloc[i].tolist():
            if pd.isna(v):
                continue
            if _normalize_header(v) in alias_lookup:
                score += 1
        if score > best_score:
            best_score, best_row = score, i
    if best_score < min_score:
        return None, best_score
    return best_row, best_score


def _read_full_sheet(xls, resolved_filepath, filepath, sheet_name, report=None):
    """Read every raw row of one sheet (header=None) - uses the fast
    streaming reader above FAST_READ_ROW_THRESHOLD rows, same pattern as
    claims_register_processor.py / premium_register_processor.py."""
    ext = os.path.splitext(filepath)[1].lower()
    if _PERF_AVAILABLE and ext == ".xlsx":
        est_rows = estimate_row_count(resolved_filepath, sheet_name)
        if est_rows and est_rows > FAST_READ_ROW_THRESHOLD:
            if report:
                report(f"  Large sheet detected (~{est_rows:,} rows) - using the fast streaming reader.")
            rows, _n = fast_read_excel_rows(resolved_filepath, sheet_name, report=report)
            return pd.DataFrame(rows)
    return pd.read_excel(xls, sheet_name=sheet_name, header=None)


def load_premium_registers(filepaths, report=None, business_type="conventional"):
    """
    Load and concatenate every qualifying sheet across every given
    filepath. "Qualifying" means: its own header row (auto-detected,
    skipping any banner/title rows above it) scores at least 2 against
    the alias list AND, once mapped, actually has Department, Comm Date,
    and Gross Premium columns identified.

    business_type: "conventional" (default) or "takaful" - selects which
        amount-column aliases are used to identify the Gross Premium
        column (see GROSS_AMOUNT_ALIASES_BY_TYPE): a Conventional run
        reads a Premium Register's own "Gross Premium/Contribution"
        column; a Takaful run reads a Contribution Register's own
        "Gross Contribution" column instead. Either way the loaded
        figure lands in the same canonical "Gross Premium" column below,
        so every downstream function is unaffected by which business
        type was selected.

    Every sheet in every uploaded workbook that qualifies is included -
    not just the single best-scoring one - since the whole point of this
    loader is to support the register being uploaded as one consolidated
    multi-year file (several qualifying sheets in one workbook) OR as
    several separate per-year files (one qualifying sheet per file) with
    no difference in outcome either way.

    Returns (df, meta):
      df - concatenated rows with canonical columns "Department",
          "Comm Date" (datetime), "Gross Premium" (float), and "Doc Ref"
          if that column was found in at least one sheet (else omitted).
          A row is only EXCLUDED for missing Department/Comm Date/Gross
          Premium, or a Comm Date implausibly far in the PAST (see
          MIN_PLAUSIBLE_COMM_YEAR below - catches a corrupted Excel date
          serial landing centuries before any real policy could exist).
          A Comm Date implausibly far in the FUTURE is never excluded -
          see the plausibility check further down for why - it's kept
          and always lands in the Future Policies bucket regardless of
          how far out it is. excluded_rows in meta reports how many rows
          were dropped for the reasons above.
      meta - dict: {"sheets_used": [(filename, sheet_name), ...],
          "sheets_skipped": [(filename, sheet_name, reason), ...],
          "excluded_rows": int, "implausible_date_rows": int,
          "implausible_date_samples": [{"department", "comm_date",
              "doc_ref"}, ...] (up to 10, for surfacing in the UI) -
          these are the EXCLUDED, implausibly-OLD rows,
          "far_future_rows": int, "far_future_date_samples": [...] -
          these are NOT excluded (they're included, folded into Future
          Policies) - reported purely so an unusually far-out date is
          still visible to the person running the report, not silently
          invisible either way,
          "total_rows_read": int}
    """
    if not filepaths:
        raise UPRError("No premium register file(s) provided.")

    alias_lookup = _build_alias_lookup(business_type)

    frames = []
    sheets_used, sheets_skipped = [], []
    total_rows_read = 0

    for filepath in filepaths:
        if not os.path.exists(filepath):
            raise UPRError(f"File not found: {filepath}")
        fname = os.path.basename(filepath)
        xls, resolved_filepath = _read_workbook_any_engine(filepath)

        for sheet_name in xls.sheet_names:
            preview = pd.read_excel(xls, sheet_name=sheet_name, header=None, nrows=25)
            header_row, score = _find_header_row(preview, alias_lookup=alias_lookup)
            if header_row is None:
                sheets_skipped.append((fname, sheet_name, "no recognizable header row found"))
                continue

            if report:
                report(f"Reading '{fname}' - sheet '{sheet_name}'...")
            raw = _read_full_sheet(xls, resolved_filepath, filepath, sheet_name, report=report)
            columns = _dedupe_columns(raw.iloc[header_row].tolist())
            data = raw.iloc[header_row + 1:].reset_index(drop=True)
            data.columns = columns
            data = data.dropna(how="all")

            colmap = _map_columns_to_canonical(data.columns, alias_lookup=alias_lookup)
            inv = {}
            for orig, canon in colmap.items():
                inv.setdefault(canon, orig)

            missing = [c for c in ("Department", "Comm Date", "Gross Premium") if c not in inv]
            if missing:
                sheets_skipped.append((fname, sheet_name, f"missing required column(s): {missing}"))
                continue

            keep_cols = {inv["Department"]: "Department", inv["Comm Date"]: "Comm Date", inv["Gross Premium"]: "Gross Premium"}
            if "Doc Ref" in inv:
                keep_cols[inv["Doc Ref"]] = "Doc Ref"
            sub = data[list(keep_cols.keys())].rename(columns=keep_cols)
            # Extra display columns for the generated workbook's embedded
            # register sheets (see REGISTER_DISPLAY_ALIASES) + which uploaded
            # file each row came from (several sheets of one file - e.g. a
            # legacy .xls split across Sheet1/Sheet2 - share one Source File).
            display_map = _map_display_columns(data.columns)
            for display, orig in display_map.items():
                if display not in sub.columns and orig not in keep_cols:
                    sub[display] = data[orig].values
            sub[SOURCE_FILE_COLUMN] = fname
            total_rows_read += len(sub)
            frames.append(sub)
            sheets_used.append((fname, sheet_name))

    if not frames:
        raise UPRError(
            "Could not find a usable Premium Register sheet in any of the uploaded file(s) - "
            "none had a recognizable Department/Comm Date/Gross Premium header. "
            f"Sheets checked: {sheets_skipped}"
        )

    df = pd.concat(frames, ignore_index=True, sort=False)
    df["Comm Date"] = pd.to_datetime(df["Comm Date"], errors="coerce")
    df["Gross Premium"] = pd.to_numeric(df["Gross Premium"], errors="coerce")
    df["Department"] = df["Department"].astype(str).str.strip()
    for c in REGISTER_DISPLAY_DATE_COLUMNS:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")
    for c in REGISTER_DISPLAY_NUMERIC_COLUMNS:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")

    base_valid_mask = df["Comm Date"].notna() & df["Gross Premium"].notna() & (df["Department"] != "") & (df["Department"].str.lower() != "nan")

    # ---- Comm Date plausibility check ----
    # CONFIRMED against a real Crystal Reports export: a handful of rows
    # carry a Comm Date cell that Excel itself already stored as a
    # genuine date type, but whose underlying numeric date SERIAL is
    # corrupted (a real example: raw serial 1,141,848, which is what a
    # normal Excel date serial looks like roughly 3,000 years from now).
    # pandas/xlrd faithfully convert that into a nonsense calendar date -
    # year 5026, 2302, 2206, 2066, 2062, etc. This isn't a parsing bug on
    # this module's side, the file's own stored value is wrong.
    #
    # PAST vs FUTURE are handled differently here, per instruction:
    #   - An implausibly OLD date (before MIN_PLAUSIBLE_COMM_YEAR) is
    #     still EXCLUDED - a corrupted date landing decades/centuries
    #     before any real policy could exist has no sensible bucket to
    #     land in anyway (it isn't really "Previous", it's garbage), and
    #     including it would silently inflate Table 1's Previous column
    #     and the Gross Premium total with a bogus figure.
    #   - An implausibly FAR-FUTURE date is NO LONGER excluded. Per
    #     spec: any Comm Date after the selected period's own end is, by
    #     definition, not yet earned - genuinely far-future installment/
    #     travel schedules already land here correctly (confirmed: real
    #     rows several years out under sibling Doc Refs), and an
    #     obviously-corrupted far-future serial (year 5026 etc.) still
    #     describes a date after the period end either way. Rather than
    #     dropping that row's premium from the register entirely (which
    #     would understate Gross Premium), it's kept and folded into the
    #     "Future Policies" bucket at its normal, fully-unearned (weight
    #     1.0) treatment - assign_buckets()'s own is_future check
    #     (Comm Date > period_end) already does this correctly for any
    #     date, however far out, once the row isn't excluded up front.
    #     far_future_rows/far_future_date_samples below are still
    #     reported (not acted on) purely so an unusually far-out date
    #     stays visible to whoever's running the report, in case it's
    #     worth a source-data cleanup, without silently changing the
    #     calculated figures.
    today_year = date.today().year
    low_plausible_mask = df["Comm Date"].dt.year >= MIN_PLAUSIBLE_COMM_YEAR
    valid_mask = base_valid_mask & low_plausible_mask

    implausible_date_rows = int((base_valid_mask & ~low_plausible_mask).sum())
    implausible_date_samples = []
    if implausible_date_rows:
        sample_df = df.loc[base_valid_mask & ~low_plausible_mask].head(10)
        for _, r in sample_df.iterrows():
            implausible_date_samples.append({
                "department": r["Department"],
                "comm_date": r["Comm Date"],
                "doc_ref": r["Doc Ref"] if "Doc Ref" in df.columns else None,
            })

    far_future_mask = df["Comm Date"].dt.year > (today_year + MAX_PLAUSIBLE_COMM_YEAR_AHEAD)
    far_future_included_mask = base_valid_mask & low_plausible_mask & far_future_mask
    far_future_rows = int(far_future_included_mask.sum())
    far_future_date_samples = []
    if far_future_rows:
        sample_df = df.loc[far_future_included_mask].head(10)
        for _, r in sample_df.iterrows():
            far_future_date_samples.append({
                "department": r["Department"],
                "comm_date": r["Comm Date"],
                "doc_ref": r["Doc Ref"] if "Doc Ref" in df.columns else None,
            })

    excluded_rows = int((~valid_mask).sum())
    clean_df = df.loc[valid_mask].reset_index(drop=True)

    meta = {
        "sheets_used": sheets_used,
        "sheets_skipped": sheets_skipped,
        "excluded_rows": excluded_rows,
        "implausible_date_rows": implausible_date_rows,
        "implausible_date_samples": implausible_date_samples,
        "far_future_rows": far_future_rows,
        "far_future_date_samples": far_future_date_samples,
        "total_rows_read": total_rows_read,
    }
    return clean_df, meta


# ---------------------------------------------------------------------------
# Period selection
# ---------------------------------------------------------------------------

def get_available_period_options(df, date_col="Comm Date"):
    """
    Every distinct (year, month) found in the loaded data's Comm Date
    column, most recent first - each one is a candidate period END month
    for the dropdown (e.g. year=2026, month=6 -> "June 2026", meaning the
    12-month period July 2025 - June 2026). Whether a given option
    actually has enough surrounding data to be valid is checked
    separately at generation time (validate_coverage) - every distinct
    month present is offered here rather than pre-filtering, since a
    file with a narrower range than expected should surface as a clear
    validation error when picked, not silently disappear from the list.

    A far-future, likely-corrupted Comm Date (see load_premium_registers'
    own plausibility check - year 5026 etc.) is no longer EXCLUDED from
    the loaded data (it's kept and folded into whatever period's own
    Future Policies bucket), but it still has no business showing up as
    its own SELECTABLE PERIOD here - nobody is ever choosing "January
    5026" as the period they're closing. So this list is capped at
    MAX_PLAUSIBLE_COMM_YEAR_AHEAD years out from today, same bound the
    loader uses to decide what counts as "far-future" - only the
    candidate-period list is filtered by it; the underlying row is still
    present in df and still counted at calculation time.

    Returns a list of dicts: {"year": int, "month": int, "label": str}.
    """
    dates = df[date_col].dropna()
    if len(dates) == 0:
        return []
    max_selectable_year = date.today().year + MAX_PLAUSIBLE_COMM_YEAR_AHEAD
    pairs = sorted({(d.year, d.month) for d in dates if d.year <= max_selectable_year}, reverse=True)
    return [{"year": y, "month": m, "label": f"{calendar.month_name[m]} {y}"} for y, m in pairs]


def compute_period_bounds(period_end_year, period_end_month):
    """Returns (period_start_date, period_end_date) - both plain `date`
    objects. period_end is the LAST calendar day of the selected month;
    period_start is the FIRST calendar day of the month 11 months
    earlier (so the period is exactly 12 calendar months long, ending on
    the selected month)."""
    end_last_day = calendar.monthrange(period_end_year, period_end_month)[1]
    period_end = date(period_end_year, period_end_month, end_last_day)

    start_month_index = period_end_month - 11  # may go <= 0, normalized below
    start_year = period_end_year
    while start_month_index <= 0:
        start_month_index += 12
        start_year -= 1
    period_start = date(start_year, start_month_index, 1)
    return period_start, period_end


def validate_coverage(df, period_start, period_end, date_col="Comm Date"):
    """
    Raises UPRError if the loaded register(s) don't actually reach back
    to period_start and forward to period_end - i.e. the "Previous" and
    "Future Policies" buckets would silently be standing in for real
    missing in-period data rather than genuinely out-of-period business.
    """
    dates = df[date_col].dropna()
    if len(dates) == 0:
        raise UPRError("The premium register has no usable Comm Date values to check coverage against.")

    min_date, max_date = dates.min().date(), dates.max().date()
    problems = []
    if min_date > period_start:
        problems.append(
            f"the earliest Comm Date in the uploaded register(s) is {min_date:%b %Y}, but the selected "
            f"period needs data going back to {period_start:%b %Y}"
        )
    if max_date < period_end:
        problems.append(
            f"the latest Comm Date in the uploaded register(s) is {max_date:%b %Y}, but the selected "
            f"period runs through {period_end:%b %Y}"
        )
    if problems:
        raise UPRError(
            "The premium register doesn't have values for the entire selected year: " + "; ".join(problems) + "."
        )


# ---------------------------------------------------------------------------
# Bucketing
# ---------------------------------------------------------------------------

def _month_to_period_position(period_start):
    """{calendar_month_number (1-12): period_position (1-12)} - which
    position within the 12-month period each calendar month falls at,
    given the period's own start month. E.g. period starting July -> July=1,
    Aug=2, ..., June=12."""
    mapping = {}
    m = period_start.month
    for position in range(1, 13):
        mapping[m] = position
        m = 1 if m == 12 else m + 1
    return mapping


def assign_buckets(df, period_start, period_end, date_col="Comm Date"):
    """Adds two columns to a COPY of df: "Bucket" (Previous / one of the
    12 month names / Future Policies) and "Period Position" (1-12 for a
    month bucket, else None)."""
    out = df.copy()
    month_to_position = _month_to_period_position(period_start)

    dates = out[date_col]
    is_previous = dates.dt.date < period_start
    is_future = dates.dt.date > period_end

    bucket = pd.Series(MONTH_NAMES[0], index=out.index, dtype=object)
    bucket = dates.dt.month.map(lambda m: MONTH_NAMES[m - 1])
    bucket = bucket.mask(is_previous, PREVIOUS_LABEL).mask(is_future, FUTURE_LABEL)

    position = dates.dt.month.map(month_to_position)
    position = position.mask(is_previous | is_future, other=pd.NA)

    out["Bucket"] = bucket
    out["Period Position"] = position
    return out


def resolve_department_list(df):
    """DEPARTMENT_ORDER (canonical order) followed by any other distinct
    department names actually present in the data, sorted, appended at
    the end. Returns (departments, warnings) - warnings lists any
    unrecognized department name (which will default to the "1/24"
    method, since silently dropping real business would be worse)."""
    present = set(df["Department"].unique())
    warnings = []
    ordered = []
    used_raw_names = set()

    for canon in DEPARTMENT_ORDER:
        match = next((p for p in present if p.strip().upper() == canon.upper()), None)
        if match is not None:
            ordered.append(match)
            used_raw_names.add(match)

    extras = sorted(p for p in present if p not in used_raw_names)
    for e in extras:
        ordered.append(e)
        warnings.append(f"Unrecognized department '{e}' - not on the standard list, defaulting to the 1/24 method.")

    return ordered, warnings


def _method_for(department_name):
    key = department_name.strip().upper()
    return DEPARTMENT_METHOD.get(key, METHOD_1_24)


# ---------------------------------------------------------------------------
# Table building
# ---------------------------------------------------------------------------

def build_gross_premium_table(bucketed_df, departments):
    """
    Table 1: Department x [Previous, Jan..Dec, Future Policies] grid of
    summed Gross Premium, as a plain nested dict {department: {column:
    amount}} (every column always present, 0.0 if no rows landed there).
    Row/column totals are computed separately by the caller (kept out of
    this dict so it stays a clean department x column grid).
    """
    grouped = bucketed_df.groupby(["Department", "Bucket"])["Gross Premium"].sum()
    table = {}
    for dept in departments:
        row = {}
        for col in TABLE_COLUMNS:
            row[col] = float(grouped.get((dept, col), 0.0))
        table[dept] = row
    return table


def _fraction(method, bucket, position):
    if method == METHOD_ZERO:
        return 0.0
    if bucket == PREVIOUS_LABEL:
        return 0.0
    if bucket == FUTURE_LABEL:
        return 1.0
    # bucket is a month name; position is 1-12 (guaranteed non-null here)
    n = int(position)
    if method == METHOD_1_24:
        return (2 * n - 1) / 24.0
    if method == METHOD_1_6:
        if n == 10:
            return 1 / 6.0
        if n == 11:
            return 3 / 6.0
        if n == 12:
            return 5 / 6.0
        return 0.0
    return 0.0


def build_unearned_table(gross_table, departments, period_start):
    """
    Table 2: same department x column grid as Table 1, with each cell
    multiplied by its amortization fraction (see the module docstring).
    Returns (table, methods) where methods = {department: "1/24"|"1/6"|"zero"}.
    """
    month_to_position = _month_to_period_position(period_start)
    methods = {dept: _method_for(dept) for dept in departments}

    table = {}
    for dept in departments:
        method = methods[dept]
        row = {}
        for col in TABLE_COLUMNS:
            position = None
            if col not in (PREVIOUS_LABEL, FUTURE_LABEL):
                position = month_to_position[MONTH_NAMES.index(col) + 1]
            frac = _fraction(method, col, position)
            row[col] = gross_table[dept][col] * frac
        table[dept] = row
    return table, methods


def row_total(table_row):
    return sum(table_row[c] for c in TABLE_COLUMNS)


def column_totals(table, departments):
    return {col: sum(table[d][col] for d in departments) for col in TABLE_COLUMNS}


def grand_total(table, departments):
    return sum(row_total(table[d]) for d in departments)


# ---------------------------------------------------------------------------
# Per-register breakdown (feeds the generated workbook's per-year blocks,
# the embedded "Premium Register <year>" sheets, and the ledger-vs-register
# reconciliation on the Premium Earned Breakup sheet)
# ---------------------------------------------------------------------------

def _register_year_per_row(df):
    """Series (aligned to df) holding the REGISTER YEAR each row belongs to.

    A premium register is booked by ISSUE date - the "2026" register is
    everything issued Jan-Oct 2026, even though many of its policies carry
    a Comm Date back in 2025 - so the year is taken from Issue Date, not
    Comm Date (which is what the Previous / month / Future bucketing uses).
    It is decided per uploaded FILE (the most common Issue Date year among
    that file's rows) rather than per row, so a stray row with an odd Issue
    Date can't spawn a bogus extra register. Files sharing a year (e.g.
    Jan-Jun and Jul-Oct uploaded separately) merge into the one register for
    that year. Falls back to Comm Date where a file has no usable Issue Date.
    """
    comm_year = df["Comm Date"].dt.year
    if "Issue Date" in df.columns:
        row_year = df["Issue Date"].dt.year.where(df["Issue Date"].notna(), comm_year)
    else:
        row_year = comm_year
    if SOURCE_FILE_COLUMN not in df.columns:
        files = pd.Series("", index=df.index)
    else:
        files = df[SOURCE_FILE_COLUMN].fillna("")
    modal = {}
    for fname, years in row_year.groupby(files):
        years = years.dropna()
        modal[fname] = int(years.mode().iloc[0]) if len(years) else None
    return files.map(modal)


def split_register_groups(bucketed_df, departments):
    """Split the bucketed rows into one group per register year, LATEST
    YEAR FIRST (the order the real working file uses). Each group is a dict:
      year, label ("Jan to Oct 2026"), period_end_text ("October 31, 2026"),
      rows (the group's slice of bucketed_df, original row order),
      gross_table ({department: {column: amount}} - same shape/method as the
      combined gross table, so the groups always add up to it),
      gross_total, admin_total, files (source file names).
    """
    years = _register_year_per_row(bucketed_df)
    groups = []
    for year in sorted({int(y) for y in years.dropna().unique()}, reverse=True):
        sub = bucketed_df[years == year]
        dates = sub["Issue Date"] if "Issue Date" in sub.columns else sub["Comm Date"]
        in_year = dates[dates.dt.year == year]
        if in_year.empty:
            in_year = sub["Comm Date"][sub["Comm Date"].dt.year == year]
        if in_year.empty:
            first_dt = last_dt = None
        else:
            first_dt, last_dt = in_year.min(), in_year.max()
        if last_dt is None:
            label, end_text = str(year), f"December 31, {year}"
        else:
            last_day = calendar.monthrange(last_dt.year, last_dt.month)[1]
            end_text = f"{calendar.month_name[last_dt.month]} {last_day}, {last_dt.year}"
            if first_dt.month == last_dt.month:
                label = f"{calendar.month_abbr[last_dt.month]} {year}"
            else:
                label = f"{calendar.month_abbr[first_dt.month]} to {calendar.month_abbr[last_dt.month]} {year}"
        admin_total = float(sub["Admin"].fillna(0).sum()) if "Admin" in sub.columns else 0.0
        groups.append({
            "year": year,
            "label": label,
            "period_end_text": end_text,
            "rows": sub,
            "gross_table": build_gross_premium_table(sub, departments),
            "gross_total": float(sub["Gross Premium"].sum()),
            "admin_total": admin_total,
            "files": sorted(set(sub[SOURCE_FILE_COLUMN].dropna())) if SOURCE_FILE_COLUMN in sub.columns else [],
        })
    return groups


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------

def calculate_from_df(df, period_year, period_month, report=None, meta=None):
    """Steps 2-4 of the pipeline on an ALREADY-LOADED register dataframe
    (see load_premium_registers): validate coverage -> bucket -> build both
    tables (+ the per-register-year breakdown the generated workbook uses).
    The GUI loads the registers once on tab 1 and calls this on tab 2, and
    run_upr_calculation() below calls it after loading - one implementation
    so the two can never drift apart.

    meta: the meta dict load_premium_registers returned (optional) - only
        used to fill excluded_rows / sheets_used in the result.
    Returns the same result dict as run_upr_calculation().
    """
    period_start, period_end = compute_period_bounds(period_year, period_month)
    if report:
        report(f"Selected period: {period_start:%d-%b-%Y} to {period_end:%d-%b-%Y}.")

    validate_coverage(df, period_start, period_end)

    bucketed = assign_buckets(df, period_start, period_end)
    departments, dept_warnings = resolve_department_list(bucketed)

    gross_table = build_gross_premium_table(bucketed, departments)
    unearned_table, methods = build_unearned_table(gross_table, departments, period_start)
    closing_upr = grand_total(unearned_table, departments)
    register_groups = split_register_groups(bucketed, departments)

    if report:
        report(f"Closing Unearned Premium Revenue: {closing_upr:,.2f}")

    meta = meta or {}
    return {
        "period_start": period_start,
        "period_end": period_end,
        "departments": departments,
        "methods": methods,
        "gross_table": gross_table,
        "unearned_table": unearned_table,
        "closing_upr": closing_upr,
        "register_groups": register_groups,
        # The register whose year matches the period's own year is the YTD
        # one the ledger (Jan -> period end) is reconciled against; None if
        # none of the uploaded registers is for that year.
        "current_register_year": period_end.year if any(g["year"] == period_end.year for g in register_groups) else None,
        "warnings": dept_warnings,
        "excluded_rows": meta.get("excluded_rows", 0),
        "sheets_used": meta.get("sheets_used", []),
    }


def run_upr_calculation(filepaths, period_year, period_month, report=None, business_type="conventional"):
    """
    Full pipeline: load -> validate coverage -> bucket -> build both
    tables. business_type: "conventional" (default) or "takaful" -
    passed straight through to load_premium_registers (see its own
    docstring) so a Takaful run reads a Contribution Register's own
    "Gross Contribution" column instead of a Premium Register's "Gross
    Premium/Contribution" column. Returns a result dict:
      {
        "period_start", "period_end": date,
        "departments": [str, ...],
        "methods": {department: "1/24"|"1/6"|"zero"},
        "gross_table": {department: {column: amount}},
        "unearned_table": {department: {column: amount}},
        "closing_upr": float,   # grand total of unearned_table
        "register_groups": [ {year, label, period_end_text, rows,
            gross_table, gross_total, admin_total, files}, ... ],
            # one per register year, latest first - see split_register_groups
        "current_register_year": int | None,
        "warnings": [str, ...],
        "excluded_rows": int,
        "sheets_used": [(filename, sheet_name), ...],
      }
    Raises UPRError (with a clear, user-facing message) if the file(s)
    can't be read, don't have the required columns, or don't cover the
    full selected period.
    """
    df, meta = load_premium_registers(filepaths, report=report, business_type=business_type)
    if report:
        report(f"Loaded {len(df):,} usable row(s) from {len(meta['sheets_used'])} sheet(s) "
               f"({meta['excluded_rows']:,} row(s) excluded - missing Department/Comm Date/Gross Premium).")
    return calculate_from_df(df, period_year, period_month, report=report, meta=meta)


if __name__ == "__main__":
    # Usage: python upr_processor.py <year> <month> <register file> [<register file> ...]
    #   e.g. python upr_processor.py 2026 10 "Register 2025.xls" "Register Oct 2026.xls"
    import sys
    if len(sys.argv) < 4:
        sys.exit("Usage: python upr_processor.py <period_year> <period_month 1-12> <register file> [<register file> ...]")
    p_year, p_month, files = int(sys.argv[1]), int(sys.argv[2]), sys.argv[3:]

    result = run_upr_calculation(files, p_year, p_month, report=print)
    print("\nDepartments:", result["departments"])
    print("Methods:", result["methods"])
    print("\nClosing UPR:", f"{result['closing_upr']:,.2f}")
    for dept in result["departments"]:
        print(f"  {dept:15s} gross_total={row_total(result['gross_table'][dept]):>15,.0f}  "
              f"unearned_total={row_total(result['unearned_table'][dept]):>15,.0f}")
    for g in result["register_groups"]:
        print(f"  Register {g['year']}: {len(g['rows']):,} rows, gross {g['gross_total']:,.0f} ({g['label']})")
