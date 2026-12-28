"""Tests for the configurable invoicing calendar of the synthetic data generator."""

from __future__ import annotations

from datetime import date

import pytest

from generate_data import _business_days, load_invoicing_calendar


def test_calendar_parses_fixed_and_movable_holidays() -> None:
    """Fixed 'MM-DD' dates apply to the generated year; full dates only to their own year."""
    cfg = {"calendar": {"workdays": [0, 1, 2, 3, 4], "holidays": ["01-01", "2026-04-03", "2027-03-26"]}}
    workdays, holidays = load_invoicing_calendar(cfg, 2026)
    assert workdays == {0, 1, 2, 3, 4}
    assert holidays == {date(2026, 1, 1), date(2026, 4, 3)}


def test_business_days_skip_weekends_and_holidays() -> None:
    """January 2026 in Spain: 1st and 6th are holidays, weekends are skipped."""
    cfg = {"calendar": {"holidays": ["01-01", "01-06"]}}
    workdays, holidays = load_invoicing_calendar(cfg, 2026)
    days = _business_days(2026, 1, 31, workdays, holidays)
    assert date(2026, 1, 1) not in days and date(2026, 1, 6) not in days
    assert all(d.weekday() < 5 for d in days)
    assert len(days) == 20


def test_calendar_defaults_and_invalid_entry() -> None:
    """Without a calendar section the generator invoices Monday to Friday; bad dates fail loudly."""
    workdays, holidays = load_invoicing_calendar({}, 2026)
    assert workdays == {0, 1, 2, 3, 4} and holidays == set()
    with pytest.raises(ValueError):
        load_invoicing_calendar({"calendar": {"holidays": ["25/12"]}}, 2026)
