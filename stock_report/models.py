"""Data models and custom exceptions for the stock report pipeline."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date

import pandas as pd


class UserFacingError(Exception):
    """Exception carrying a clean, localized message for non-technical users."""


@dataclass(frozen=True)
class QualityRecord:
    """Single entry in the data quality audit log."""

    file_name: str
    issue_key: str
    action: str
    count: int
    details: str = ""


@dataclass(frozen=True)
class LoadedDatasets:
    """Normalized DataFrames produced by the loader stage."""

    sales: pd.DataFrame
    stock: pd.DataFrame
    suppliers: pd.DataFrame
    as_of_date: date


@dataclass(frozen=True)
class ReportKPIs:
    """Top-level summary metrics shown in Excel KPI cards and notifications."""

    total_revenue: float
    gross_margin_pct: float
    dead_stock_value: float
    dead_stock_count: int
    reorder_count: int
    reorder_class_a_count: int
    overstock_count: int


@dataclass(frozen=True)
class AnalysisResult:
    """Complete output of the inventory analytics stage."""

    sku_detail: pd.DataFrame
    reorder: pd.DataFrame
    liquidate: pd.DataFrame
    matrix_counts: pd.DataFrame
    matrix_revenue_pct: pd.DataFrame
    monthly_revenue: pd.DataFrame
    kpis: ReportKPIs
    as_of_date: date
    # Current month when the report date is not its last day: (days covered, days in month)
    partial_month: str | None = None
    partial_month_days: tuple[int, int] | None = None
    xyz_months_used: int = 12