"""Tests for the DD-MM-YYYY Date Filter helpers.
Run from the GIMS folder:  python -m pytest test_date_filter_utils.py -q"""
from datetime import date, datetime
import pytest
import date_filter_utils as dfu


def test_blank_is_none():
    assert dfu.parse_filter_date("") is None
    assert dfu.parse_filter_date("   ") is None
    assert dfu.parse_filter_date(None) is None


def test_dd_mm_yyyy_parses_day_first():
    assert dfu.parse_filter_date("20-10-2026") == date(2026, 10, 20)
    # ambiguous-looking value: must be 5 November, never 11 May
    assert dfu.parse_filter_date("05-11-2026") == date(2026, 11, 5)


def test_single_digit_day_month_and_other_separators():
    assert dfu.parse_filter_date("1-2-2026") == date(2026, 2, 1)
    assert dfu.parse_filter_date("01/02/2026") == date(2026, 2, 1)
    assert dfu.parse_filter_date("01.02.2026") == date(2026, 2, 1)
    assert dfu.parse_filter_date("  31-12-2026 ") == date(2026, 12, 31)


@pytest.mark.parametrize("bad", ["2026-10-20", "31-02-2026", "20-13-2026", "20-10-26", "abc", "20 Oct 2026", "00-01-2026"])
def test_invalid_dates_rejected_with_clear_message(bad):
    with pytest.raises(ValueError) as e:
        dfu.parse_filter_date(bad, "Date Filter 'From'")
    assert "DD-MM-YYYY" in str(e.value) and "Date Filter 'From'" in str(e.value) and bad.strip() in str(e.value)


def test_formatting():
    assert dfu.format_filter_date(date(2026, 1, 5)) == "05-01-2026"
    assert dfu.format_filter_date(datetime(2026, 1, 5, 13, 0)) == "05-01-2026"
    assert dfu.format_filter_date(None) == "(any)"
    assert dfu.format_range(date(2026, 1, 1), None) == "01-01-2026 to (any)"
    assert dfu.format_range(None, None) == "(any) to (any)"


def test_roundtrip():
    d = date(2026, 7, 31)
    assert dfu.parse_filter_date(dfu.format_filter_date(d)) == d


def test_long_date_text_for_emails():
    assert dfu.long_date_text("01-01-2026") == "01 January 2026"
    assert dfu.long_date_text("") is None
    assert dfu.long_date_text("garbage") == "garbage"   # shown as typed, never silently dropped
