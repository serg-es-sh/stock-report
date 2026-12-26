"""Unit tests for SKU normalization and numeric text parsing."""

from __future__ import annotations

import pytest

from stock_report.loader import normalize_sku, parse_numeric_text


@pytest.mark.parametrize(
    ("raw", "pad_length", "expected_sku", "expected_modified"),
    [
        ("000123", 6, "000123", False),
        ("  000123 ", 6, "000123", True),
        (123, 6, "000123", True),
        (123.0, 6, "000123", True),
        ("ab-45 ", 6, "AB-45", True),
        ("ab-45", None, "AB-45", True),
        (None, 6, "", True),
    ],
)
def test_normalize_sku(
    raw: object,
    pad_length: int | None,
    expected_sku: str,
    expected_modified: bool,
) -> None:
    """Verify SKU normalization across whitespace, ints, floats, and alphanumeric codes."""
    sku, modified = normalize_sku(raw, pad_length=pad_length)
    assert sku == expected_sku
    assert modified is expected_modified


@pytest.mark.parametrize(
    ("raw", "expected_value", "expected_cleaned"),
    [
        (12, 12.0, False),
        ("12 uds", 12.0, True),
        ("3,45 EUR", 3.45, True),
        ("14.90", 14.90, False),
        ("invalid", None, True),
        (None, None, False),
    ],
)
def test_parse_numeric_text(
    raw: object,
    expected_value: float | None,
    expected_cleaned: bool,
) -> None:
    """Verify numeric extraction from dirty ERP text cells."""
    value, cleaned = parse_numeric_text(raw)
    assert value == expected_value
    assert cleaned is expected_cleaned