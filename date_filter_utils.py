"""Shared parsing / formatting for the typed Date Filter boxes.

Every Date Filter in GIMS is typed as DD-MM-YYYY (e.g. 20-10-2026). Claims
Register and Premium Register Split use these helpers so they behave
identically; Trading Reports has its own (already DD-MM-YYYY) parser.
"""
import re
from datetime import date, datetime

DATE_FILTER_FORMAT = "%d-%m-%Y"
DATE_FILTER_LABEL = "DD-MM-YYYY"
DATE_FILTER_EXAMPLE = "20-10-2026"

# 1 or 2 digit day / month and a 4 digit year. "/" and "." are accepted as
# separators too (normalised to "-"), but a year-first value such as
# 2026-10-20 is deliberately NOT accepted, so a day/month can never be
# silently swapped.
_DATE_RE = re.compile(r"^(\d{1,2})-(\d{1,2})-(\d{4})$")


def parse_filter_date(text, label="Date"):
    """Typed DD-MM-YYYY text -> date, or None when blank.

    Raises ValueError, with a message ready to show the user, if the text is
    not a real DD-MM-YYYY date (including impossible ones like 31-02-2026).
    """
    raw = "" if text is None else str(text).strip()
    if not raw:
        return None
    m = _DATE_RE.match(raw.replace("/", "-").replace(".", "-"))
    if m:
        day, month, year = (int(g) for g in m.groups())
        try:
            return date(year, month, day)
        except ValueError:
            pass
    raise ValueError(f"{label} must be in {DATE_FILTER_LABEL} format, e.g. {DATE_FILTER_EXAMPLE} "
                     f"(or left blank), got '{raw}'.")


def format_filter_date(value):
    """date / datetime -> 'DD-MM-YYYY'; None -> '(any)'."""
    if value is None:
        return "(any)"
    return value.strftime(DATE_FILTER_FORMAT)


def format_range(start, end):
    """'01-01-2026 to 31-07-2026' ('(any)' stands in for an open side)."""
    return f"{format_filter_date(start)} to {format_filter_date(end)}"


def long_date_text(raw):
    """Typed DD-MM-YYYY -> '01 January 2026' for e-mail wording. Text that
    can't be parsed is returned as typed (never dropped); blank -> None."""
    raw = (raw or "").strip()
    if not raw:
        return None
    try:
        return parse_filter_date(raw).strftime("%d %B %Y")
    except ValueError:
        return raw
