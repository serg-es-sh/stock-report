"""Unit tests for ABC/XYZ classification, margins, and inventory alerts on 6 manual SKUs."""

from __future__ import annotations

import math
from datetime import date
from typing import Any

import pandas as pd
import pytest

from stock_report.analytics import run_analysis
from stock_report.models import LoadedDatasets


def _build_test_settings() -> dict[str, Any]:
    """Return deterministic settings matching config/settings.yaml defaults."""
    return {
        "abc": {
            "class_a_max_share": 0.80,
            "class_b_max_share": 0.95,
        },
        "xyz": {
            "class_x_max_cv": 0.25,
            "class_y_max_cv": 0.50,
        },
        "inventory": {
            "coverage_window_days": 90,
            "dead_stock_days": 90,
            "overstock_days": 180,
            "overstock_days_cz": 120,
            "replenishment_horizon_days": 30,
            "safety_stock_days": {"X": 7, "Y": 14, "Z": 21},
            "reorder_classes": ["A", "B"],
        },
    }


def _sale_row(sku: str, month: int, day: int, qty: float, price: float) -> dict[str, Any]:
    """Build a single normalized sales row for year 2026."""
    return {
        "date": pd.Timestamp(date(2026, month, day)),
        "invoice_id": f"INV-{sku}-{month}-{day}",
        "sku": sku,
        "description": f"Item {sku}",
        "quantity": qty,
        "unit_price": price,
        "customer": "CUST-001",
        "revenue": qty * price,
    }


def _build_manual_datasets() -> LoadedDatasets:
    """Create the hand-calculated 6-SKU dataset totaling 1000.0 EUR revenue."""
    rows: list[dict[str, Any]] = []

    # S1: 4 units every month at 10 EUR -> 480 EUR (48% share, cum 48% -> A, CV=0 -> X)
    for m in range(1, 13):
        rows.append(_sale_row("S1", m, 15, 4, 10.0))

    # S2: monthly net qty [2,2,2,2,2,2,3,3,3,4,4,1] -> 300 EUR (cum 78% -> A, CV~0.346 -> Y)
    # Dec includes a return (+2 and -1 = net 1)
    s2_pattern: list[int] = [2, 2, 2, 2, 2, 2, 3, 3, 3, 4, 4]
    for m, qty in enumerate(s2_pattern, start=1):
        rows.append(_sale_row("S2", m, 15, qty, 10.0))
    rows.append(_sale_row("S2", 12, 10, 2, 10.0))
    rows.append(_sale_row("S2", 12, 20, -1, 10.0))

    # S3: sales only in Q4 [4,4,2] at 10 EUR -> 100 EUR (cum 88% -> B, CV~1.82 -> Z)
    rows.append(_sale_row("S3", 10, 15, 4, 10.0))
    rows.append(_sale_row("S3", 11, 15, 4, 10.0))
    rows.append(_sale_row("S3", 12, 15, 2, 10.0))

    # S4: 1 unit every month at 5 EUR -> 60 EUR (cum 94% -> B, CV=0 -> X, missing cost)
    for m in range(1, 13):
        rows.append(_sale_row("S4", m, 15, 1, 5.0))

    # S5: +5 in June, return -1 in Dec -> 40 EUR (cum 98% -> C, Z, 199 days since positive sale)
    rows.append(_sale_row("S5", 6, 15, 5, 10.0))
    rows.append(_sale_row("S5", 12, 1, -1, 10.0))

    # S6: 1 in Nov, 1 in Dec at 10 EUR -> 20 EUR (cum 100% -> C, Z, stock=0 -> NOT reorder)
    rows.append(_sale_row("S6", 11, 15, 1, 10.0))
    rows.append(_sale_row("S6", 12, 15, 1, 10.0))

    sales_df: pd.DataFrame = pd.DataFrame(rows)
    stock_df: pd.DataFrame = pd.DataFrame(
        [
            {"sku": "S1", "stock_units": 1.0, "last_entry_date": pd.Timestamp("2026-12-01")},
            {"sku": "S2", "stock_units": 5.0, "last_entry_date": pd.Timestamp("2026-12-01")},
            {"sku": "S3", "stock_units": 15.0, "last_entry_date": pd.Timestamp("2026-12-01")},
            {"sku": "S4", "stock_units": 2.0, "last_entry_date": pd.Timestamp("2026-12-01")},
            {"sku": "S5", "stock_units": 10.0, "last_entry_date": pd.Timestamp("2026-05-01")},
            {"sku": "S6", "stock_units": 0.0, "last_entry_date": pd.Timestamp("2026-11-01")},
        ]
    )
    suppliers_df: pd.DataFrame = pd.DataFrame(
        [
            {"sku": "S1", "cost": 6.0, "lead_time_days": 10.0, "family": "A", "supplier": "Sup1"},
            {"sku": "S2", "cost": 5.0, "lead_time_days": 10.0, "family": "A", "supplier": "Sup1"},
            {"sku": "S3", "cost": 7.0, "lead_time_days": 7.0, "family": "B", "supplier": "Sup2"},
            {"sku": "S4", "cost": None, "lead_time_days": 7.0, "family": "B", "supplier": "Sup2"},
            {"sku": "S5", "cost": 4.0, "lead_time_days": 10.0, "family": "C", "supplier": "Sup2"},
            {"sku": "S6", "cost": 5.0, "lead_time_days": 14.0, "family": "C", "supplier": "Sup2"},
        ]
    )
    return LoadedDatasets(
        sales=sales_df,
        stock=stock_df,
        suppliers=suppliers_df,
        as_of_date=date(2026, 12, 31),
    )


def test_abc_xyz_and_inventory_alerts_manual_example() -> None:
    """Verify exact ABC/XYZ labels, coverage, margins, alerts, and KPIs on 6 SKUs."""
    result = run_analysis(_build_manual_datasets(), _build_test_settings())
    by_sku = result.sku_detail.set_index("sku")

    expected_classes: dict[str, tuple[str, str, str]] = {
        "S1": ("A", "X", "reorder"),
        "S2": ("A", "Y", "ok"),
        "S3": ("B", "Z", "overstock"),
        "S4": ("B", "X", "ok"),
        "S5": ("C", "Z", "liquidate"),
        "S6": ("C", "Z", "ok"),
    }
    for sku, (abc, xyz, status) in expected_classes.items():
        assert by_sku.loc[sku, "abc_class"] == abc
        assert by_sku.loc[sku, "xyz_class"] == xyz
        assert by_sku.loc[sku, "status"] == status

    # Verify S1 exact coverage, CV, margin, and suggested order quantity
    assert by_sku.loc["S1", "cv"] == pytest.approx(0.0)
    assert by_sku.loc["S1", "coverage_days"] == pytest.approx(7.5)
    assert by_sku.loc["S1", "suggested_order"] == 6
    assert by_sku.loc["S1", "margin"] == pytest.approx(192.0)

    # Verify S2 CV = sqrt(0.75) / 2.5
    assert by_sku.loc["S2", "cv"] == pytest.approx(math.sqrt(0.75) / 2.5)

    # Verify S3 triggers stricter Z-class overstock threshold (135 > 120, even though < 180)
    assert by_sku.loc["S3", "coverage_days"] == pytest.approx(135.0)

    # Verify missing supplier cost leaves margin as NaN
    assert pd.isna(by_sku.loc["S4", "margin"])

    # Verify return in December does NOT reset S5 dead stock timer (Jun 15 -> Dec 31 = 199 days)
    assert by_sku.loc["S5", "days_without_sales"] == 199
    assert by_sku.loc["S5", "frozen_capital"] == pytest.approx(40.0)

    # Verify KPIs (gross margin computed over SKUs with known cost: 406 / 940)
    assert result.kpis.total_revenue == pytest.approx(1000.0)
    assert result.kpis.gross_margin_pct == pytest.approx((406.0 / 940.0) * 100.0)
    assert result.kpis.dead_stock_value == pytest.approx(40.0)
    assert result.kpis.dead_stock_count == 1
    assert result.kpis.reorder_count == 1
    assert result.kpis.reorder_class_a_count == 1
    assert result.kpis.overstock_count == 1

    # Verify action tables and monthly series dimensions
    assert list(result.reorder["sku"]) == ["S1"]
    assert list(result.liquidate["sku"]) == ["S5"]
    assert result.monthly_revenue.shape == (12, 3)
    assert result.matrix_counts.loc["A", "X"] == 1
    assert result.matrix_revenue_pct.loc["A", "X"] == pytest.approx(48.0)

def test_gross_margin_ignores_missing_cost_after_sort() -> None:
    """Ensure gross margin KPI excludes SKUs without cost even after revenue sorting."""
    sales_df: pd.DataFrame = pd.DataFrame(
        [
            _sale_row("A_LOW_NO_COST", 6, 15, 1, 100.0),
            _sale_row("B_HIGH_WITH_COST", 6, 15, 10, 100.0),
        ]
    )
    stock_df: pd.DataFrame = pd.DataFrame(
        [
            {"sku": "A_LOW_NO_COST", "stock_units": 5.0, "last_entry_date": pd.Timestamp("2026-06-01")},
            {"sku": "B_HIGH_WITH_COST", "stock_units": 5.0, "last_entry_date": pd.Timestamp("2026-06-01")},
        ]
    )
    suppliers_df: pd.DataFrame = pd.DataFrame(
        [
            {"sku": "A_LOW_NO_COST", "cost": None, "lead_time_days": 7.0, "family": "A", "supplier": "Sup1"},
            {"sku": "B_HIGH_WITH_COST", "cost": 60.0, "lead_time_days": 7.0, "family": "A", "supplier": "Sup1"},
        ]
    )
    datasets = LoadedDatasets(
        sales=sales_df,
        stock=stock_df,
        suppliers=suppliers_df,
        as_of_date=date(2026, 12, 31),
    )
    result = run_analysis(datasets, _build_test_settings())
    # Only B_HIGH_WITH_COST (rev 1000, cost 600, margin 400) has a known cost -> 40.0%
    assert result.kpis.gross_margin_pct == pytest.approx(40.0)


def test_partial_month_info_detects_month_in_progress() -> None:
    """A report date before month-end marks the month as partial; month-end does not."""
    from stock_report.analytics import partial_month_info

    assert partial_month_info(date(2026, 12, 18)) == ("2026-12", (18, 31))
    assert partial_month_info(date(2026, 11, 30)) == (None, None)
    assert partial_month_info(date(2028, 2, 29)) == (None, None)


def test_xyz_excludes_partial_month_and_months_before_data() -> None:
    """A stable SKU must stay X even though the current month is only half sold."""
    from stock_report.analytics import classify_xyz, select_xyz_months

    periods = pd.period_range(end=pd.Period("2026-12", freq="M"), periods=12, freq="M")
    # 100 units every complete month, only 58 so far in December (18 of 31 days)
    stable = [100.0] * 11 + [58.0]
    matrix = pd.DataFrame([stable], index=["000001"], columns=periods)
    sales = pd.DataFrame({"date": pd.to_datetime(["2026-01-02", "2026-12-18"])})

    full_labels, _ = classify_xyz(matrix, 0.10, 0.50)
    assert full_labels["000001"] == "Y"  # partial month inflates the CV

    kept = select_xyz_months(matrix, sales, date(2026, 12, 18), exclude_partial_month=True)
    assert list(kept.columns) == list(periods[:-1])
    kept_labels, kept_cv = classify_xyz(kept, 0.10, 0.50)
    assert kept_labels["000001"] == "X"
    assert kept_cv["000001"] == pytest.approx(0.0)

    # Months before the first sale in the export are missing data, not zero demand
    late_sales = pd.DataFrame({"date": pd.to_datetime(["2026-04-01", "2026-12-18"])})
    kept_late = select_xyz_months(matrix, late_sales, date(2026, 12, 18), exclude_partial_month=True)
    assert str(kept_late.columns[0]) == "2026-04"
    assert len(kept_late.columns) == 8
