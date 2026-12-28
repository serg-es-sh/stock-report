"""Inventory analytics: ABC/XYZ classification, margins, coverage, and action alerts."""

from __future__ import annotations

import calendar

import math
from datetime import date, timedelta
from typing import Any

import numpy as np
import pandas as pd

from stock_report.constants import (
    ABC_CLASSES,
    CLASS_A,
    CLASS_B,
    CLASS_C,
    CLASS_X,
    CLASS_Y,
    CLASS_Z,
    CV_DDOF,
    DAYS_IN_YEAR,
    FLOAT_ROUND_PRECISION,
    MIN_XYZ_MONTHS,
    MONTHS_IN_YEAR,
    OVERSTOCK_STRICT_ABC,
    OVERSTOCK_STRICT_XYZ,
    PERCENT_SCALE,
    STATUS_LIQUIDATE,
    STATUS_OK,
    STATUS_OVERSTOCK,
    STATUS_REORDER,
    XYZ_CLASSES,
    ZERO_FLOAT,
)
from stock_report.models import AnalysisResult, LoadedDatasets, ReportKPIs


def classify_abc(
    sku_revenue: pd.Series,
    class_a_max_share: float,
    class_b_max_share: float,
) -> pd.Series:
    """Assign ABC classes by descending cumulative revenue share.

    Args:
        sku_revenue: Series of 12-month revenue indexed by SKU.
        class_a_max_share: Maximum cumulative share for class A (e.g., 0.80).
        class_b_max_share: Maximum cumulative share for class B (e.g., 0.95).

    Returns:
        Series of ABC class labels aligned to the input index.
    """
    if sku_revenue.empty:
        return pd.Series(dtype=str)

    sorted_rev: pd.Series = sku_revenue.fillna(ZERO_FLOAT).sort_values(ascending=False)
    positive_total: float = float(sorted_rev.clip(lower=ZERO_FLOAT).sum())

    if positive_total <= ZERO_FLOAT:
        return pd.Series(CLASS_C, index=sku_revenue.index, dtype=str)

    cum_share: pd.Series = sorted_rev.clip(lower=ZERO_FLOAT).cumsum() / positive_total
    labels: pd.Series = pd.Series(CLASS_C, index=sorted_rev.index, dtype=str)
    labels.loc[cum_share <= class_b_max_share] = CLASS_B
    labels.loc[cum_share <= class_a_max_share] = CLASS_A
    return labels.reindex(sku_revenue.index)



def classify_xyz(
    monthly_quantities: pd.DataFrame,
    class_x_max_cv: float,
    class_y_max_cv: float,
) -> tuple[pd.Series, pd.Series]:
    """Compute monthly demand CV and assign XYZ stability classes.

    All calendar months in the matrix are included (missing months must be 0.0),
    using population standard deviation (ddof=0).

    Args:
        monthly_quantities: DataFrame indexed by SKU with one column per month.
        class_x_max_cv: Maximum CV for class X (e.g., 0.25).
        class_y_max_cv: Maximum CV for class Y (e.g., 0.50).

    Returns:
        Tuple of (xyz_class_series, cv_series) indexed by SKU.
    """
    if monthly_quantities.empty:
        return pd.Series(dtype=str), pd.Series(dtype=float)

    means: pd.Series = monthly_quantities.mean(axis=1)
    stds: pd.Series = monthly_quantities.std(axis=1, ddof=CV_DDOF)

    cv_values: pd.Series = pd.Series(np.nan, index=monthly_quantities.index, dtype=float)
    positive_mean_mask: pd.Series = means > ZERO_FLOAT
    cv_values.loc[positive_mean_mask] = stds.loc[positive_mean_mask] / means.loc[
        positive_mean_mask
    ]

    labels: pd.Series = pd.Series(CLASS_Z, index=monthly_quantities.index, dtype=str)
    labels.loc[positive_mean_mask & (cv_values <= class_y_max_cv)] = CLASS_Y
    labels.loc[positive_mean_mask & (cv_values <= class_x_max_cv)] = CLASS_X
    return labels, cv_values


def partial_month_info(as_of_date: date) -> tuple[str | None, tuple[int, int] | None]:
    """Detect whether the report month is still in progress.

    Args:
        as_of_date: Reference report date.

    Returns:
        Tuple of ('YYYY-MM', (days covered, days in month)) when the month is
        incomplete, otherwise (None, None).
    """
    days_in_month: int = calendar.monthrange(as_of_date.year, as_of_date.month)[1]
    if as_of_date.day >= days_in_month:
        return None, None
    return f"{as_of_date:%Y-%m}", (as_of_date.day, days_in_month)


def select_xyz_months(
    monthly_quantities: pd.DataFrame,
    sales_df: pd.DataFrame,
    as_of_date: date,
    exclude_partial_month: bool,
) -> pd.DataFrame:
    """Keep only the months that are fully covered by the sales export for XYZ.

    An incomplete current month looks like a demand drop and inflates the CV;
    months before the first sale in the export are missing data, not zero demand.

    Args:
        monthly_quantities: SKU x month quantity matrix (12 Period columns).
        sales_df: Normalized sales DataFrame.
        as_of_date: Reference report date.
        exclude_partial_month: Drop the current month when it is incomplete.

    Returns:
        Matrix restricted to complete, covered months (falls back to the full
        matrix if fewer than MIN_XYZ_MONTHS would remain).
    """
    periods: list[pd.Period] = [
        pd.Period(col, freq="M") for col in monthly_quantities.columns
    ]
    partial_label, _ = partial_month_info(as_of_date)
    current: pd.Period | None = (
        pd.Period(as_of_date, freq="M")
        if exclude_partial_month and partial_label is not None
        else None
    )
    first_period: pd.Period | None = (
        sales_df["date"].min().to_period("M") if not sales_df.empty else None
    )
    keep_mask: list[bool] = [
        (current is None or p != current)
        and (first_period is None or p >= first_period)
        for p in periods
    ]
    if sum(keep_mask) < MIN_XYZ_MONTHS:
        return monthly_quantities
    return monthly_quantities.loc[:, keep_mask]


def _build_monthly_quantity_matrix(
    sales_df: pd.DataFrame,
    all_skus: list[str],
    as_of_date: date,
) -> pd.DataFrame:
    """Pivot monthly net sales quantities across the trailing 12-month window.

    Args:
        sales_df: Normalized sales DataFrame.
        all_skus: Complete list of SKUs to include.
        as_of_date: Reference report date.

    Returns:
        DataFrame indexed by SKU with 12 Period columns ending at as_of_date.
    """
    periods: pd.PeriodIndex = pd.period_range(
        end=pd.Period(as_of_date, freq="M"),
        periods=MONTHS_IN_YEAR,
        freq="M",
    )
    if sales_df.empty:
        return pd.DataFrame(ZERO_FLOAT, index=all_skus, columns=periods)

    dated: pd.DataFrame = sales_df.copy()
    dated["period"] = dated["date"].dt.to_period("M")
    dated = dated.loc[dated["period"].isin(periods)]

    pivoted: pd.DataFrame = dated.pivot_table(
        index="sku",
        columns="period",
        values="quantity",
        aggfunc="sum",
        fill_value=ZERO_FLOAT,
    )
    return pivoted.reindex(index=all_skus, columns=periods, fill_value=ZERO_FLOAT)


def _compute_suggested_order(row: pd.Series, horizon_days: int) -> int:
    """Calculate suggested reorder quantity rounded up to whole units.

    Formula: ceil(avg_daily_sales * (lead_time + safety_stock + horizon) - stock).

    Args:
        row: Series representing a single SKU row.
        horizon_days: Target replenishment horizon in days.

    Returns:
        Non-negative integer quantity to order.
    """
    avg_daily: float = float(row["avg_daily_sales"])
    lead_time: float = float(row["lead_time_days"])
    safety_days: float = float(row["safety_stock_days"])
    stock_units: float = float(row["stock_units"])

    target_stock: float = avg_daily * (lead_time + safety_days + float(horizon_days))
    raw_order: float = round(target_stock - stock_units, FLOAT_ROUND_PRECISION)
    if raw_order <= ZERO_FLOAT:
        return 0
    return int(math.ceil(raw_order))


def _build_abc_xyz_matrices(
    detail_df: pd.DataFrame,
    total_revenue: float,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Build 3x3 ABC x XYZ matrices for SKU counts and revenue percentage shares.

    Args:
        detail_df: Full SKU analytics DataFrame.
        total_revenue: Total 12-month revenue across all SKUs.

    Returns:
        Tuple of (matrix_counts, matrix_revenue_pct).
    """
    counts: pd.DataFrame = pd.crosstab(
        detail_df["abc_class"],
        detail_df["xyz_class"],
    ).reindex(index=list(ABC_CLASSES), columns=list(XYZ_CLASSES), fill_value=0)

    rev_pivot: pd.DataFrame = detail_df.pivot_table(
        index="abc_class",
        columns="xyz_class",
        values="revenue",
        aggfunc="sum",
        fill_value=ZERO_FLOAT,
    ).reindex(index=list(ABC_CLASSES), columns=list(XYZ_CLASSES), fill_value=ZERO_FLOAT)

    if total_revenue > ZERO_FLOAT:
        rev_pct: pd.DataFrame = (rev_pivot / total_revenue) * PERCENT_SCALE
    else:
        rev_pct = rev_pivot * ZERO_FLOAT
    return counts, rev_pct


def _build_monthly_revenue_by_abc(
    sales_df: pd.DataFrame,
    abc_map: dict[str, str],
    as_of_date: date,
) -> pd.DataFrame:
    """Aggregate monthly revenue split by ABC class over the trailing 12 months.

    Args:
        sales_df: Normalized sales DataFrame.
        abc_map: Mapping of SKU to ABC class label.
        as_of_date: Reference report date.

    Returns:
        DataFrame indexed by 'YYYY-MM' strings with columns A, B, C.
    """
    periods: pd.PeriodIndex = pd.period_range(
        end=pd.Period(as_of_date, freq="M"),
        periods=MONTHS_IN_YEAR,
        freq="M",
    )
    if sales_df.empty:
        return pd.DataFrame(
            ZERO_FLOAT,
            index=[str(p) for p in periods],
            columns=list(ABC_CLASSES),
        )

    dated: pd.DataFrame = sales_df.copy()
    dated["period"] = dated["date"].dt.to_period("M")
    dated = dated.loc[dated["period"].isin(periods)].copy()
    dated["abc_class"] = dated["sku"].map(abc_map).fillna(CLASS_C)

    pivoted: pd.DataFrame = dated.pivot_table(
        index="period",
        columns="abc_class",
        values="revenue",
        aggfunc="sum",
        fill_value=ZERO_FLOAT,
    ).reindex(index=periods, columns=list(ABC_CLASSES), fill_value=ZERO_FLOAT)
    pivoted.index = [str(p) for p in pivoted.index]
    return pivoted


def run_analysis(datasets: LoadedDatasets, settings: dict[str, Any]) -> AnalysisResult:
    """Run the full inventory analytics pipeline on normalized ERP datasets.

    Args:
        datasets: LoadedDatasets bundle from the loader stage.
        settings: Parsed settings.yaml dictionary.

    Returns:
        AnalysisResult containing detailed tables, alerts, matrices, and KPIs.
    """
    sales_df: pd.DataFrame = datasets.sales
    stock_df: pd.DataFrame = datasets.stock
    suppliers_df: pd.DataFrame = datasets.suppliers
    as_of_date: date = datasets.as_of_date

    abc_cfg: dict[str, Any] = settings["abc"]
    xyz_cfg: dict[str, Any] = settings["xyz"]
    inv_cfg: dict[str, Any] = settings["inventory"]

    coverage_window: int = int(inv_cfg["coverage_window_days"])
    dead_stock_days: int = int(inv_cfg["dead_stock_days"])
    overstock_days: int = int(inv_cfg["overstock_days"])
    overstock_days_cz: int = int(inv_cfg["overstock_days_cz"])
    horizon_days: int = int(inv_cfg["replenishment_horizon_days"])
    safety_map: dict[str, int] = {k: int(v) for k, v in inv_cfg["safety_stock_days"].items()}
    reorder_classes: set[str] = set(inv_cfg["reorder_classes"])

    # Aggregate 12-month sales metrics per SKU
    sales_agg: pd.DataFrame = (
        sales_df.groupby("sku", as_index=False)
        .agg(
            description=("description", "last"),
            total_units_sold=("quantity", "sum"),
            revenue=("revenue", "sum"),
        )
        if not sales_df.empty
        else pd.DataFrame(columns=["sku", "description", "total_units_sold", "revenue"])
    )

    # Last positive sale date (returns do not reset dead-stock inactivity)
    positive_sales: pd.DataFrame = sales_df.loc[sales_df["quantity"] > ZERO_FLOAT]
    last_sale_df: pd.DataFrame = (
        positive_sales.groupby("sku", as_index=False)
        .agg(last_sale_date=("date", "max"))
        if not positive_sales.empty
        else pd.DataFrame(columns=["sku", "last_sale_date"])
    )

    # Average daily demand over the inclusive trailing coverage window
    window_start: pd.Timestamp = pd.Timestamp(as_of_date - timedelta(days=coverage_window - 1))
    window_end: pd.Timestamp = pd.Timestamp(as_of_date)
    recent_sales: pd.DataFrame = sales_df.loc[
        (sales_df["date"] >= window_start) & (sales_df["date"] <= window_end)
    ]
    recent_agg: pd.DataFrame = (
        recent_sales.groupby("sku", as_index=False)
        .agg(recent_units=("quantity", "sum"))
        if not recent_sales.empty
        else pd.DataFrame(columns=["sku", "recent_units"])
    )

    # Build SKU universe from both sales and stock so unsold stocked items are caught
    all_skus: list[str] = sorted(
        set(sales_agg["sku"].tolist()) | set(stock_df["sku"].tolist())
    )
    detail: pd.DataFrame = pd.DataFrame({"sku": all_skus})
    detail = detail.merge(sales_agg, on="sku", how="left")
    detail = detail.merge(
        stock_df[["sku", "stock_units"]],
        on="sku",
        how="left",
    )
    detail = detail.merge(
        suppliers_df[["sku", "cost", "lead_time_days", "family", "supplier"]],
        on="sku",
        how="left",
    )
    detail = detail.merge(last_sale_df, on="sku", how="left")
    detail = detail.merge(recent_agg, on="sku", how="left")

    detail["description"] = detail["description"].fillna("")
    detail["family"] = detail["family"].fillna("")
    detail["supplier"] = detail["supplier"].fillna("")

    for numeric_col in ("total_units_sold", "revenue", "stock_units", "recent_units"):
        detail[numeric_col] = pd.to_numeric(detail[numeric_col], errors="coerce").fillna(ZERO_FLOAT)
    
    # ABC & XYZ classification
    detail = detail.set_index("sku")
    detail["abc_class"] = classify_abc(
        detail["revenue"],
        class_a_max_share=float(abc_cfg["class_a_max_share"]),
        class_b_max_share=float(abc_cfg["class_b_max_share"]),
    )
    monthly_qty: pd.DataFrame = _build_monthly_quantity_matrix(sales_df, all_skus, as_of_date)
    xyz_qty: pd.DataFrame = select_xyz_months(
        monthly_qty,
        sales_df,
        as_of_date,
        exclude_partial_month=bool(xyz_cfg.get("exclude_partial_month", True)),
    )
    xyz_labels, cv_values = classify_xyz(
        xyz_qty,
        class_x_max_cv=float(xyz_cfg["class_x_max_cv"]),
        class_y_max_cv=float(xyz_cfg["class_y_max_cv"]),
    )
    detail["xyz_class"] = xyz_labels
    detail["cv"] = cv_values
    detail = detail.reset_index()
    detail["abc_xyz"] = detail["abc_class"] + detail["xyz_class"]

    # Margins (NaN where supplier cost is missing)
    detail = detail.rename(columns={"cost": "unit_cost"})
    has_cost: pd.Series = detail["unit_cost"].notna()
    detail["margin"] = np.where(
        has_cost,
        detail["revenue"] - (detail["total_units_sold"] * detail["unit_cost"]),
        np.nan,
    )
    detail["margin_pct"] = np.where(
        has_cost & (detail["revenue"] > ZERO_FLOAT),
        (detail["margin"] / detail["revenue"]) * PERCENT_SCALE,
        np.nan,
    )

    # Coverage, safety stock, and reorder point
    detail["avg_daily_sales"] = (detail["recent_units"] / float(coverage_window)).clip(
        lower=ZERO_FLOAT
    )
    detail["coverage_days"] = np.where(
        detail["avg_daily_sales"] > ZERO_FLOAT,
        detail["stock_units"] / detail["avg_daily_sales"],
        np.nan,
    )
    detail["safety_stock_days"] = detail["xyz_class"].map(safety_map).fillna(safety_map[CLASS_Z])
    
    raw_reorder_point: pd.Series = detail["avg_daily_sales"] * (
        detail["lead_time_days"] + detail["safety_stock_days"]
    )
    detail["reorder_point"] = np.where(
        detail["lead_time_days"].notna(),
        np.ceil(np.round(raw_reorder_point, FLOAT_ROUND_PRECISION)),
        np.nan,
    )
    
    # Days without positive sales and frozen capital
    as_of_ts: pd.Timestamp = pd.Timestamp(as_of_date)
    detail["days_without_sales"] = np.where(
        detail["last_sale_date"].notna(),
        (as_of_ts - detail["last_sale_date"]).dt.days,
        DAYS_IN_YEAR,
    ).astype(int)
    detail["frozen_capital"] = np.where(
        has_cost,
        detail["stock_units"] * detail["unit_cost"],
        np.nan,
    )

    # Action flags and status assignment
    reorder_threshold_days: pd.Series = detail["lead_time_days"] + detail["safety_stock_days"]
    is_reorder: pd.Series = (
        detail["coverage_days"].notna()
        & detail["lead_time_days"].notna()
        & (detail["avg_daily_sales"] > ZERO_FLOAT)
        & (detail["coverage_days"] < reorder_threshold_days)
        & detail["abc_class"].isin(reorder_classes)
    )
    is_liquidate: pd.Series = (
        (detail["days_without_sales"] > dead_stock_days) & (detail["stock_units"] > ZERO_FLOAT)
    )

    overstock_limit: pd.Series = pd.Series(
        float(overstock_days),
        index=detail.index,
        dtype=float,
    )
    strict_mask: pd.Series = (
        (detail["abc_class"] == OVERSTOCK_STRICT_ABC)
        | (detail["xyz_class"] == OVERSTOCK_STRICT_XYZ)
    )
    overstock_limit.loc[strict_mask] = float(overstock_days_cz)
    
    is_overstock: pd.Series = (
        (~is_liquidate)
        & (~is_reorder)
        & detail["coverage_days"].notna()
        & (detail["stock_units"] > ZERO_FLOAT)
        & (detail["coverage_days"] > overstock_limit)
    )

    detail["status"] = STATUS_OK
    detail.loc[is_overstock, "status"] = STATUS_OVERSTOCK
    detail.loc[is_liquidate, "status"] = STATUS_LIQUIDATE
    detail.loc[is_reorder, "status"] = STATUS_REORDER

    # Suggested order quantity for reorder items
    detail["suggested_order"] = 0
    if bool(is_reorder.any()):
        detail.loc[is_reorder, "suggested_order"] = detail.loc[is_reorder].apply(
            _compute_suggested_order,
            axis=1,
            horizon_days=horizon_days,
        )

    # Action tables sorted for the business owner
    reorder_df: pd.DataFrame = (
        detail.loc[is_reorder]
        .sort_values(by=["coverage_days", "abc_class", "sku"], ascending=[True, True, True])
        .reset_index(drop=True)
    )
    liquidate_df: pd.DataFrame = (
        detail.loc[is_liquidate]
        .sort_values(by=["frozen_capital", "days_without_sales"], ascending=[False, False], na_position="last")
        .reset_index(drop=True)
    )
    detail = detail.sort_values(by=["revenue", "sku"], ascending=[False, True]).reset_index(
        drop=True
    )

    # Matrices, monthly series, and KPIs
    # Recompute mask after sorting/reset_index so indices stay aligned
    known_cost_mask: pd.Series = detail["unit_cost"].notna()
    total_revenue: float = float(detail["revenue"].sum())
    revenue_with_cost: float = float(detail.loc[known_cost_mask, "revenue"].sum())
    total_margin_known: float = float(detail.loc[known_cost_mask, "margin"].sum())
    gross_margin_pct: float = (
        (total_margin_known / revenue_with_cost) * PERCENT_SCALE
        if revenue_with_cost > ZERO_FLOAT
        else ZERO_FLOAT
    )
    dead_stock_value: float = float(liquidate_df["frozen_capital"].fillna(ZERO_FLOAT).sum())
    reorder_class_a_count: int = int((reorder_df["abc_class"] == CLASS_A).sum())

    matrix_counts, matrix_revenue_pct = _build_abc_xyz_matrices(detail, total_revenue)
    abc_map: dict[str, str] = dict(zip(detail["sku"], detail["abc_class"]))
    monthly_revenue: pd.DataFrame = _build_monthly_revenue_by_abc(sales_df, abc_map, as_of_date)
    partial_label, partial_days = partial_month_info(as_of_date)

    kpis: ReportKPIs = ReportKPIs(
        total_revenue=total_revenue,
        gross_margin_pct=gross_margin_pct,
        dead_stock_value=dead_stock_value,
        dead_stock_count=len(liquidate_df),
        reorder_count=len(reorder_df),
        reorder_class_a_count=reorder_class_a_count,
        overstock_count=int(is_overstock.sum()),
    )

    return AnalysisResult(
        sku_detail=detail,
        reorder=reorder_df,
        liquidate=liquidate_df,
        matrix_counts=matrix_counts,
        matrix_revenue_pct=matrix_revenue_pct,
        monthly_revenue=monthly_revenue,
        partial_month=partial_label,
        partial_month_days=partial_days,
        xyz_months_used=int(xyz_qty.shape[1]),
        kpis=kpis,
        as_of_date=as_of_date,
    )