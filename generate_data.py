"""Generate deterministic synthetic ERP exports with realistic data quality issues.

The catalog model lives in ``config/generator.yaml``: product types with real-world
price ranges, families, typical order line sizes and seasonality. Demand stability is
tied to sales volume (best sellers are mostly stable, the tail is mostly irregular),
and stock levels are derived from each SKU's lead time and recent demand so that
only a realistic share of items ends up in the reorder, overstock or dead-stock lists.
"""

from __future__ import annotations

import argparse
import calendar
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
import yaml

from stock_report.constants import (
    DEFAULT_GENERATOR_CONFIG_PATH,
    DEFAULT_MAPPING_PATH,
    DUPLICATE_SALES_RATE,
    FAMILY_TYPO_RATE,
    MISSING_COST_SKU_COUNT,
    MONTHS_IN_YEAR,
    MULTI_LOCATION_SKU_RATE,
    RECENT_WINDOW_DAYS,
    SKU_WHITESPACE_RATE,
    SUPPLIER_DUPLICATE_SKU_COUNT,
    UNITS_TEXT_CORRUPTION_RATE,
)

PROFILE_STABLE: str = "stable"
PROFILE_SUMMER: str = "seasonal_summer"
PROFILE_WINTER: str = "seasonal_winter"
PROFILE_IRREGULAR: str = "irregular"
PROFILE_MILD_SUMMER: str = "mild_summer"
PROFILE_MILD_WINTER: str = "mild_winter"
SEASONAL_PROFILES: tuple[str, ...] = (PROFILE_SUMMER, PROFILE_WINTER)
MILD_PROFILES: tuple[str, ...] = (PROFILE_MILD_SUMMER, PROFILE_MILD_WINTER)

SUMMER_PEAK_MONTHS: tuple[int, ...] = (5, 6, 7, 8)
WINTER_PEAK_MONTHS: tuple[int, ...] = (11, 12, 1, 2)
LAST_QUARTER_START_MONTH: int = 10
MIN_LINES_PER_SKU_YEAR: int = 6


def load_yaml(path: Path) -> dict[str, Any]:
    """Load a YAML configuration file.

    Args:
        path: Path to the YAML file.

    Returns:
        Parsed dictionary content.
    """
    with path.open("r", encoding="utf-8") as file_handle:
        return yaml.safe_load(file_handle)


def _expand_product_types(gen_cfg: dict[str, Any]) -> pd.DataFrame:
    """Expand product types x variants x tiers into candidate catalog items.

    Args:
        gen_cfg: Generator configuration dictionary.

    Returns:
        DataFrame of candidate items with price, family, line size and selection weight.
    """
    tiers: list[dict[str, Any]] = gen_cfg["tiers"]
    candidates: list[dict[str, Any]] = []
    for type_idx, ptype in enumerate(gen_cfg["product_types"]):
        variants: list[str] = ptype["variants"]
        price_min, price_max = (float(v) for v in ptype["price"])
        n_variants: int = len(variants)
        for var_idx, variant in enumerate(variants):
            # Bigger variants cost more: interpolate within the type's price range
            position: float = var_idx / (n_variants - 1) if n_variants > 1 else 0.5
            list_price: float = price_min + (price_max - price_min) * position
            for tier_idx, tier in enumerate(tiers):
                suffix: str = str(tier["suffix"])
                description: str = f"{ptype['name']} {variant}" + (f" {suffix}" if suffix else "")
                candidates.append(
                    {
                        "type_idx": type_idx,
                        "variant_idx": var_idx,
                        "tier_idx": tier_idx,
                        "description": description,
                        "family": ptype["family"],
                        "season": ptype.get("season"),
                        "list_price": list_price * float(tier["price_factor"]),
                        "line_qty_min": int(ptype["line_qty"][0]),
                        "line_qty_max": int(ptype["line_qty"][1]),
                        "volume_factor": float(tier["volume_factor"]),
                        "pick_weight": float(ptype["share"]) * float(tier["volume_factor"]),
                    }
                )
    return pd.DataFrame(candidates)


def _cap_shares(weights: np.ndarray, max_share: float) -> np.ndarray:
    """Normalize weights to shares and redistribute any excess above max_share.

    Args:
        weights: Positive raw weights.
        max_share: Maximum share allowed for a single item.

    Returns:
        Shares summing to 1.0 with no item above max_share (when feasible).
    """
    shares: np.ndarray = weights / weights.sum()
    if max_share * len(shares) <= 1.0:
        return shares
    for _ in range(50):
        over: np.ndarray = shares > max_share
        if not over.any():
            break
        excess: float = float((shares[over] - max_share).sum())
        shares[over] = max_share
        under: np.ndarray = ~over
        shares[under] += excess * shares[under] / shares[under].sum()
    return shares


def _profile_for_rank(
    rank_pct: float,
    season: str | None,
    demand_cfg: dict[str, Any],
    rng: np.random.Generator,
) -> str:
    """Draw a demand profile whose stability depends on the SKU's revenue rank.

    Args:
        rank_pct: Revenue rank scaled to [0, 1] (0 = best seller).
        season: Season of the product type ("summer", "winter") or None.
        demand_cfg: Demand section of the generator configuration.
        rng: NumPy random generator.

    Returns:
        Demand profile name.
    """
    if season and rng.random() < float(demand_cfg["seasonal_type_prob"]):
        return PROFILE_SUMMER if season == "summer" else PROFILE_WINTER

    p_stable: float = float(demand_cfg["stable_prob_top"]) + rank_pct * (
        float(demand_cfg["stable_prob_tail"]) - float(demand_cfg["stable_prob_top"])
    )
    p_irregular: float = float(demand_cfg["irregular_prob_top"]) + rank_pct * (
        float(demand_cfg["irregular_prob_tail"]) - float(demand_cfg["irregular_prob_top"])
    )
    draw: float = float(rng.random())
    if draw < p_stable:
        return PROFILE_STABLE
    if draw < p_stable + p_irregular:
        return PROFILE_IRREGULAR
    # Year-round products with a mild seasonal swing (construction slows down in winter, etc.)
    return PROFILE_MILD_SUMMER if rng.random() < 0.5 else PROFILE_MILD_WINTER


def build_sku_catalog(
    rng: np.random.Generator,
    gen_cfg: dict[str, Any],
    pad_length: int,
) -> pd.DataFrame:
    """Create the synthetic SKU catalog with realistic prices, families and demand.

    Args:
        rng: NumPy random generator with fixed seed.
        gen_cfg: Generator configuration dictionary.
        pad_length: Zero-padding length for numeric SKUs.

    Returns:
        DataFrame describing all SKUs, their prices, costs, volumes and demand profiles.
    """
    sku_count: int = int(gen_cfg["sku_count"])
    demand_cfg: dict[str, Any] = gen_cfg["demand"]
    family_typos: dict[str, str] = {f["canonical"]: f["typo"] for f in gen_cfg["families"]}
    lead_time_options: list[list[int]] = gen_cfg["supplier_lead_times"]

    candidates: pd.DataFrame = _expand_product_types(gen_cfg)
    if sku_count > len(candidates):
        raise ValueError(
            f"sku_count={sku_count} exceeds the {len(candidates)} catalog combinations "
            "defined in generator.yaml (add variants or tiers)."
        )
    weights: np.ndarray = candidates["pick_weight"].to_numpy(dtype=float)
    picked_idx: np.ndarray = rng.choice(
        len(candidates), size=sku_count, replace=False, p=weights / weights.sum()
    )
    # ERP-style numbering: SKUs grouped by product type, variant and tier
    catalog: pd.DataFrame = (
        candidates.iloc[picked_idx]
        .sort_values(["type_idx", "variant_idx", "tier_idx"])
        .reset_index(drop=True)
    )

    # Revenue shares: lognormal weights (long tail), dampened for secondary tiers,
    # with a cap so no single SKU dominates the business
    raw_weights: np.ndarray = rng.lognormal(0.0, float(demand_cfg["revenue_lognormal_sigma"]), sku_count)
    raw_weights = raw_weights * catalog["volume_factor"].to_numpy(dtype=float)
    revenue_share: np.ndarray = _cap_shares(raw_weights, float(demand_cfg["max_sku_revenue_share"]))
    annual_revenue: float = float(gen_cfg["annual_revenue"])

    catalog["sku_num"] = np.arange(1, sku_count + 1)
    catalog["sku"] = [str(n).zfill(pad_length) for n in catalog["sku_num"]]
    catalog["family_typo"] = catalog["family"].map(family_typos)
    catalog["unit_price"] = np.round(
        catalog["list_price"] * rng.uniform(0.9, 1.1, sku_count), 2
    ).clip(lower=0.5)
    catalog["unit_cost"] = np.round(catalog["unit_price"] * rng.uniform(0.58, 0.78, sku_count), 2)
    catalog["weight"] = revenue_share
    catalog["annual_units"] = np.maximum(
        np.round(revenue_share * annual_revenue / catalog["unit_price"]), MIN_LINES_PER_SKU_YEAR
    ).astype(int)

    # Lead time follows the supplier sheet the SKU will be listed on (by position)
    n_suppliers: int = len(lead_time_options)
    catalog["lead_time_days"] = [
        int(rng.choice(lead_time_options[pos % n_suppliers])) for pos in range(sku_count)
    ]

    # Demand profile correlated with revenue rank
    rank_pct: np.ndarray = (
        pd.Series(revenue_share).rank(ascending=False, method="first").to_numpy() - 1
    ) / max(sku_count - 1, 1)
    catalog["rank_pct"] = rank_pct
    
    seasons: list[Any] = catalog["season"].tolist()
    catalog["profile"] = [
        _profile_for_rank(
            float(rank_pct[i]),
            seasons[i] if isinstance(seasons[i], str) else None,
            demand_cfg,
            rng,
        )
        for i in range(sku_count)
    ]
    
    # Special stock situations
    catalog["is_dead_stock"] = False
    catalog["is_low_stock"] = False
    catalog["is_overstock"] = False

    # Dead stock: slow movers outside the top 30%, pricier items more likely
    # (a discontinued drill ties up more capital than a bag of washers)
    dead_pool: np.ndarray = catalog.index[
        (catalog["rank_pct"] >= 0.3) & catalog["season"].isna()
    ].to_numpy()
    dead_n: int = min(max(1, round(sku_count * float(demand_cfg["dead_stock_share"]))), len(dead_pool))
    dead_p: np.ndarray = catalog.loc[dead_pool, "unit_price"].to_numpy(dtype=float)
    catalog.loc[
        rng.choice(dead_pool, size=dead_n, replace=False, p=dead_p / dead_p.sum()), "is_dead_stock"
    ] = True

    # Low stock among year-round best sellers (a summer item running out in December is no news)
    top_quarter: np.ndarray = catalog.index[
        (catalog["rank_pct"] < 0.25)
        & ~catalog["is_dead_stock"]
        & ~catalog["profile"].isin(SEASONAL_PROFILES + (PROFILE_IRREGULAR,))
    ].to_numpy()
    low_n: int = min(max(1, round(sku_count * float(demand_cfg["low_stock_share"]))), len(top_quarter))
    catalog.loc[rng.choice(top_quarter, size=low_n, replace=False), "is_low_stock"] = True

    rest: np.ndarray = catalog.index[~catalog["is_dead_stock"] & ~catalog["is_low_stock"]].to_numpy()
    over_n: int = min(round(len(rest) * float(demand_cfg["overstock_share"])), len(rest))
    catalog.loc[rng.choice(rest, size=over_n, replace=False), "is_overstock"] = True

    # Line size scaled so the total number of sales lines lands near target_sales_rows
    mean_line_qty: pd.Series = (catalog["line_qty_min"] + catalog["line_qty_max"]) / 2.0
    expected_lines: float = float((catalog["annual_units"] / mean_line_qty).sum())
    line_scale: float = expected_lines / float(gen_cfg["target_sales_rows"])
    catalog["line_qty_mean"] = (mean_line_qty * line_scale).clip(lower=1.0)
    lines_per_year: pd.Series = catalog["annual_units"] / catalog["line_qty_mean"]
    too_few: pd.Series = lines_per_year < MIN_LINES_PER_SKU_YEAR
    catalog.loc[too_few, "line_qty_mean"] = (
        catalog.loc[too_few, "annual_units"] / MIN_LINES_PER_SKU_YEAR
    ).clip(lower=1.0)
    return catalog


def _month_multipliers(profile: str, rng: np.random.Generator, demand_cfg: dict[str, Any]) -> np.ndarray:
    """Return 12 monthly demand multipliers (mean 1.0) for a demand profile.

    Args:
        profile: Demand profile name.
        rng: NumPy random generator.
        demand_cfg: Demand section of the generator configuration.

    Returns:
        Array of 12 non-negative multipliers, January first.
    """
    months: np.ndarray = np.arange(1, MONTHS_IN_YEAR + 1)
    if profile == PROFILE_STABLE:
        mult = rng.normal(1.0, float(demand_cfg["stable_noise_sd"]), MONTHS_IN_YEAR).clip(min=0.75)
    elif profile in SEASONAL_PROFILES + MILD_PROFILES:
        is_summer: bool = profile in (PROFILE_SUMMER, PROFILE_MILD_SUMMER)
        peak: tuple[int, ...] = SUMMER_PEAK_MONTHS if is_summer else WINTER_PEAK_MONTHS
        strong: bool = profile in SEASONAL_PROFILES
        mult = np.where(
            np.isin(months, peak),
            rng.uniform(1.6, 2.1, MONTHS_IN_YEAR) if strong else rng.uniform(1.15, 1.35, MONTHS_IN_YEAR),
            rng.uniform(0.55, 0.8, MONTHS_IN_YEAR) if strong else rng.uniform(0.82, 0.95, MONTHS_IN_YEAR),
        )
    else:
        mult = rng.lognormal(0.0, float(demand_cfg["irregular_sigma"]), MONTHS_IN_YEAR)
        mult[rng.random(MONTHS_IN_YEAR) < float(demand_cfg["irregular_zero_month_prob"])] = 0.0
        if mult[LAST_QUARTER_START_MONTH - 1 :].sum() == 0.0:
            # Keep irregular items alive in the coverage window
            mult[int(rng.integers(LAST_QUARTER_START_MONTH - 1, MONTHS_IN_YEAR))] = 1.0
    return mult / mult.mean()


def load_invoicing_calendar(gen_cfg: dict[str, Any], year: int) -> tuple[set[int], set[date]]:
    """Read invoicing weekdays and holidays from the generator configuration.

    Holidays are country-agnostic: fixed dates repeat every year ("MM-DD"),
    movable ones (Easter, regional days) are given as full dates ("YYYY-MM-DD").

    Args:
        gen_cfg: Generator configuration dictionary.
        year: Calendar year being generated.

    Returns:
        Tuple of (weekday numbers with Monday = 0, holiday dates within the year).

    Raises:
        ValueError: If a holiday entry is not "MM-DD" or "YYYY-MM-DD".
    """
    cal_cfg: dict[str, Any] = gen_cfg.get("calendar", {}) or {}
    workdays: set[int] = {int(d) for d in cal_cfg.get("workdays", [0, 1, 2, 3, 4])}
    holidays: set[date] = set()
    for raw in cal_cfg.get("holidays", []) or []:
        text: str = str(raw).strip()
        parts: list[str] = text.split("-")
        try:
            if len(parts) == 2:
                holidays.add(date(year, int(parts[0]), int(parts[1])))
            elif len(parts) == 3:
                holiday: date = date.fromisoformat(text)
                if holiday.year == year:
                    holidays.add(holiday)
            else:
                raise ValueError
        except ValueError as exc:
            raise ValueError(
                f"Invalid holiday '{text}' in generator.yaml: use 'MM-DD' or 'YYYY-MM-DD'."
            ) from exc
    return workdays, holidays


def _business_days(
    year: int,
    month: int,
    last_day: int,
    workdays: set[int],
    holidays: set[date],
) -> list[date]:
    """List invoicing days of a month up to last_day (working weekdays, no holidays).

    Args:
        year: Calendar year.
        month: Calendar month (1-12).
        last_day: Last day of the month to include.
        workdays: Weekday numbers when the business invoices (Monday = 0).
        holidays: Non-working dates.

    Returns:
        List of business dates.
    """
    days: list[date] = [date(year, month, d) for d in range(1, last_day + 1)]
    return [d for d in days if d.weekday() in workdays and d not in holidays]


def generate_sales_csv(
    catalog: pd.DataFrame,
    rng: np.random.Generator,
    gen_cfg: dict[str, Any],
    mapping: dict[str, Any],
    output_dir: Path,
) -> dict[str, float]:
    """Generate the dirty sales CSV for the calendar year up to end_date.

    The last month is partial (sales only up to end_date), as in a real export.

    Args:
        catalog: Base SKU catalog DataFrame.
        rng: NumPy random generator.
        gen_cfg: Generator configuration dictionary.
        mapping: Column and format mapping dictionary.
        output_dir: Target directory for generated files.

    Returns:
        Mapping of SKU to average net daily units sold over the trailing 90 days.
    """
    sales_cfg: dict[str, Any] = mapping["sales"]
    cols: dict[str, str] = sales_cfg["columns"]
    demand_cfg: dict[str, Any] = gen_cfg["demand"]
    cust_cfg: dict[str, Any] = gen_cfg["customers"]
    end_dt: date = date.fromisoformat(gen_cfg["end_date"])
    recent_cutoff: date = end_dt - timedelta(days=RECENT_WINDOW_DAYS - 1)
    dead_last_month: int = int(demand_cfg["dead_stock_last_month"])
    return_rate: float = float(demand_cfg["return_line_rate"])

    workdays, holidays = load_invoicing_calendar(gen_cfg, end_dt.year)
    month_days: dict[int, list[date]] = {
        m: _business_days(
            end_dt.year,
            m,
            end_dt.day if m == end_dt.month else calendar.monthrange(end_dt.year, m)[1],
            workdays,
            holidays,
        )
        for m in range(1, end_dt.month + 1)
    }
    full_month_days: dict[int, int] = {
        m: len(
            _business_days(
                end_dt.year, m, calendar.monthrange(end_dt.year, m)[1], workdays, holidays
            )
        )
        for m in month_days
    }

    # (date, sku_row_position, quantity) before invoices are assembled
    lines: list[tuple[date, int, int]] = []
    recent_sales_90d: dict[str, float] = {str(sku): 0.0 for sku in catalog["sku"]}

    for pos, (_, sku_row) in enumerate(catalog.iterrows()):
        annual_units: float = float(sku_row["annual_units"])
        line_mean: float = float(sku_row["line_qty_mean"])
        mults: np.ndarray = _month_multipliers(str(sku_row["profile"]), rng, demand_cfg)
        if bool(sku_row["is_dead_stock"]):
            mults[dead_last_month:] = 0.0

        for month, days in month_days.items():
            if not days:
                continue
            # Partial last month gets proportionally fewer units
            month_units_expected: float = (
                annual_units / MONTHS_IN_YEAR * mults[month - 1] * len(days) / full_month_days[month]
            )
            month_units: int = int(rng.poisson(month_units_expected)) if month_units_expected > 0 else 0
            if month_units <= 0:
                continue
            n_lines: int = int(min(month_units, max(1, round(month_units / line_mean))))
            qtys: np.ndarray = rng.multinomial(month_units - n_lines, np.full(n_lines, 1.0 / n_lines)) + 1
            line_dates: np.ndarray = rng.choice(len(days), size=n_lines)
            for qty, day_idx in zip(qtys, line_dates):
                sale_dt: date = days[int(day_idx)]
                qty_val: int = int(qty)
                if (
                    not bool(sku_row["is_low_stock"])
                    and rng.random() < return_rate
                ):
                    qty_val = -int(rng.integers(1, max(2, qty_val // 3) + 1))
                lines.append((sale_dt, pos, qty_val))
                if sale_dt >= recent_cutoff:
                    recent_sales_90d[str(sku_row["sku"])] += float(qty_val)

    # Assemble invoices: lines of the same day grouped per customer
    n_customers: int = int(cust_cfg["count"])
    cust_weights: np.ndarray = rng.pareto(float(cust_cfg["pareto_alpha"]), n_customers) + 0.1
    cust_weights = cust_weights / cust_weights.sum()
    cust_discount: np.ndarray = rng.choice(
        np.array(cust_cfg["discounts_pct"], dtype=float), size=n_customers
    )
    mean_lines: float = float(cust_cfg["lines_per_invoice_mean"])

    lines_df: pd.DataFrame = pd.DataFrame(lines, columns=["date", "pos", "qty"])
    lines_df = lines_df.sample(frac=1.0, random_state=int(rng.integers(0, 2**31 - 1)))
    lines_df = lines_df.sort_values("date", kind="stable").reset_index(drop=True)

    line_dates_col: list[date] = lines_df["date"].tolist()
    line_pos_col: list[int] = [int(v) for v in lines_df["pos"].tolist()]
    line_qty_col: list[int] = [int(v) for v in lines_df["qty"].tolist()]

    catalog_skus: list[str] = [str(v) for v in catalog["sku"].tolist()]
    catalog_descs: list[str] = [str(v) for v in catalog["description"].tolist()]
    catalog_prices: list[float] = [float(v) for v in catalog["unit_price"].tolist()]

    invoice_seq: int = 10000
    rows: list[dict[str, Any]] = []
    start: int = 0
    total_lines: int = len(lines_df)
    while start < total_lines:
        day: date = line_dates_col[start]
        size: int = int(rng.geometric(1.0 / mean_lines))
        end: int = start
        while end < total_lines and end - start < size and line_dates_col[end] == day:
            end += 1
        invoice_seq += 1
        cust_idx: int = int(rng.choice(n_customers, p=cust_weights))
        discount: float = float(cust_discount[cust_idx]) / 100.0
        # One line per SKU and sign on an invoice: repeated SKUs are merged
        merged: dict[tuple[int, bool], int] = {}
        for line_idx in range(start, end):
            pos_val: int = line_pos_col[line_idx]
            qty_val_line: int = line_qty_col[line_idx]
            key: tuple[int, bool] = (pos_val, qty_val_line < 0)
            merged[key] = merged.get(key, 0) + qty_val_line
        for (sku_pos, _), qty_total in merged.items():
            sku_str: str = catalog_skus[sku_pos]
            sku_value: str = f"  {sku_str} " if rng.random() < SKU_WHITESPACE_RATE else sku_str
            unit_price: float = round(catalog_prices[sku_pos] * (1.0 - discount), 2)
            rows.append(
                {
                    cols["date"]: day.strftime(sales_cfg["date_format"]),
                    cols["invoice_id"]: f"{gen_cfg['invoice_prefix']}{invoice_seq}",
                    cols["sku"]: sku_value,
                    cols["description"]: catalog_descs[sku_pos],
                    cols["quantity"]: qty_total,
                    cols["unit_price"]: f"{unit_price:.2f}".replace(".", sales_cfg["decimal"]),
                    cols["customer"]: f"{gen_cfg['customer_prefix']}{cust_idx + 1:04d}",
                }
            )
        start = end
    
    # Inject exact duplicate rows (~1%), as produced by double ERP exports
    dup_count: int = int(len(rows) * DUPLICATE_SALES_RATE)
    dup_indices: np.ndarray = rng.choice(len(rows), size=dup_count, replace=False)

    for dup_idx in sorted((int(i) for i in dup_indices), reverse=True):
        rows.insert(dup_idx + 1, dict(rows[dup_idx]))
    
    sales_df: pd.DataFrame = pd.DataFrame(rows)
    output_path: Path = output_dir / sales_cfg["filename"]
    sales_df.to_csv(
        output_path,
        sep=sales_cfg["delimiter"],
        index=False,
        encoding=sales_cfg["encoding"],
    )
    return {sku: total / float(RECENT_WINDOW_DAYS) for sku, total in recent_sales_90d.items()}


def _target_stock_units(
    sku_row: pd.Series,
    avg_daily: float,
    demand_cfg: dict[str, Any],
    rng: np.random.Generator,
) -> int:
    """Derive on-hand units from lead time, safety stock and the SKU's situation.

    Args:
        sku_row: Catalog row of the SKU.
        avg_daily: Net average daily demand over the trailing 90 days.
        demand_cfg: Demand section of the generator configuration.
        rng: NumPy random generator.

    Returns:
        Non-negative units on hand.
    """
    if bool(sku_row["is_dead_stock"]):
        # Leftover from the last purchase before demand stopped
        return max(int(round(float(sku_row["annual_units"]) * rng.uniform(0.6, 1.3))), 3)

    daily: float = max(avg_daily, 0.05)
    if bool(sku_row["is_low_stock"]):
        low_min, low_max = demand_cfg["low_stock_coverage_days"]
        coverage: float = float(rng.uniform(low_min, low_max))
    elif bool(sku_row["is_overstock"]):
        over_min, over_max = demand_cfg["overstock_coverage_days"]
        coverage = float(rng.uniform(over_min, over_max))
    else:
        profile: str = str(sku_row["profile"])
        profile_key: str = (
            "seasonal" if profile in SEASONAL_PROFILES
            else "stable" if profile in MILD_PROFILES
            else profile
        )
        safety: int = int(demand_cfg["safety_days_by_profile"][profile_key])
        buf_min, buf_max = demand_cfg["normal_buffer_days"]
        coverage = float(sku_row["lead_time_days"]) + safety + float(rng.uniform(buf_min, buf_max))
    return max(int(round(daily * coverage)), 1)


def generate_stock_xlsx(
    catalog: pd.DataFrame,
    daily_demand: dict[str, float],
    rng: np.random.Generator,
    gen_cfg: dict[str, Any],
    mapping: dict[str, Any],
    output_dir: Path,
) -> None:
    """Generate the dirty warehouse stock XLSX with header offset and merged cells.

    Args:
        catalog: Base SKU catalog DataFrame.
        daily_demand: Recent average daily sales per SKU.
        rng: NumPy random generator.
        gen_cfg: Generator configuration dictionary.
        mapping: Column and format mapping dictionary.
        output_dir: Target directory for generated files.
    """
    stock_cfg: dict[str, Any] = mapping["stock"]
    cols: dict[str, str] = stock_cfg["columns"]
    header_row: int = int(stock_cfg["header_row"])
    end_dt: date = date.fromisoformat(gen_cfg["end_date"])
    demand_cfg: dict[str, Any] = gen_cfg["demand"]

    wb: openpyxl.Workbook = openpyxl.Workbook()
    ws = wb.active
    if ws is None:
        raise RuntimeError("Workbook did not initialize an active worksheet.")
    ws.title = "Stock"

    # Dirty ERP title rows with merged cells before the actual header row
    ws.merge_cells("A1:D1")
    ws["A1"] = gen_cfg["warehouse_title"]
    ws.merge_cells("A2:D2")
    ws["A2"] = f"{gen_cfg['warehouse_subtitle']} ({end_dt.isoformat()})"

    headers: list[str] = [
        cols["sku"],
        cols["location"],
        cols["units"],
        cols["last_entry_date"],
    ]
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=header_row, column=col_idx, value=header)

    current_row: int = header_row + 1
    for _, sku_row in catalog.iterrows():
        sku: str = str(sku_row["sku"])
        total_units: int = _target_stock_units(sku_row, daily_demand.get(sku, 0.0), demand_cfg, rng)

        split_locations: bool = bool(rng.random() < MULTI_LOCATION_SKU_RATE and total_units > 4)
        parts: list[int] = (
            [total_units // 2, total_units - (total_units // 2)]
            if split_locations
            else [total_units]
        )

        last_entry_max_days: int = 300 if bool(sku_row["is_dead_stock"]) else 60
        last_entry_min_days: int = 160 if bool(sku_row["is_dead_stock"]) else 2
        for part_idx, part_units in enumerate(parts):
            entry_dt: date = end_dt - timedelta(
                days=int(rng.integers(last_entry_min_days, last_entry_max_days))
            )
            units_cell: Any = (
                f"{part_units} {gen_cfg['units_suffix']}"
                if rng.random() < UNITS_TEXT_CORRUPTION_RATE
                else part_units
            )
            # Store SKU as integer without leading zeros (classic Excel corruption)
            ws.cell(row=current_row, column=1, value=int(sku_row["sku_num"]))
            ws.cell(
                row=current_row,
                column=2,
                value=f"{gen_cfg['location_prefix']}{int(rng.integers(1, 15))}-{part_idx + 1}",
            )
            ws.cell(row=current_row, column=3, value=units_cell)
            ws.cell(row=current_row, column=4, value=entry_dt.strftime("%d/%m/%Y"))
            current_row += 1

    output_path: Path = output_dir / stock_cfg["filename"]
    wb.save(output_path)


def generate_suppliers_xlsx(
    catalog: pd.DataFrame,
    rng: np.random.Generator,
    gen_cfg: dict[str, Any],
    mapping: dict[str, Any],
    output_dir: Path,
) -> None:
    """Generate the multi-sheet supplier tariff XLSX with dirty prices and balanced tiers.

    Args:
        catalog: Base SKU catalog DataFrame.
        rng: NumPy random generator.
        gen_cfg: Generator configuration dictionary.
        mapping: Column and format mapping dictionary.
        output_dir: Target directory for generated files.
    """
    sup_cfg: dict[str, Any] = mapping["suppliers"]
    cols: dict[str, str] = sup_cfg["columns"]
    sheets: list[str] = sup_cfg["sheets"]
    currency: str = gen_cfg["currency_symbol"]

    missing_cost_skus: set[str] = set(
        rng.choice(catalog["sku"].to_numpy(), size=MISSING_COST_SKU_COUNT, replace=False)
    )
    
    dup_candidates: np.ndarray = catalog.loc[
        ~catalog["sku"].isin(missing_cost_skus), "sku"
    ].to_numpy()
    dup_skus: set[str] = set(
        rng.choice(dup_candidates, size=SUPPLIER_DUPLICATE_SKU_COUNT, replace=False)
    )
    
    # Interleave SKUs across suppliers (lead times in the catalog follow the same order)
    output_path: Path = output_dir / sup_cfg["filename"]
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_idx, sheet_name in enumerate(sheets):
            subset: pd.DataFrame = catalog.iloc[sheet_idx :: len(sheets)]
            records: list[dict[str, Any]] = []
            for _, sku_row in subset.iterrows():
                sku: str = str(sku_row["sku"])
                family_val: str = (
                    str(sku_row["family_typo"])
                    if rng.random() < FAMILY_TYPO_RATE
                    else str(sku_row["family"])
                )
                if sku in missing_cost_skus:
                    cost_val: Any = None
                else:
                    cost_val = f"{float(sku_row['unit_cost']):.2f} {currency}".replace(".", ",")

                records.append(
                    {
                        cols["sku"]: sku,
                        cols["cost"]: cost_val,
                        cols["lead_time_days"]: int(sku_row["lead_time_days"]),
                        cols["family"]: family_val,
                    }
                )

                # Add duplicate row with updated price (last row should win)
                if sku in dup_skus and sku not in missing_cost_skus:
                    updated_cost: float = float(np.round(float(sku_row["unit_cost"]) * 1.05, 2))
                    records.append(
                        {
                            cols["sku"]: sku,
                            cols["cost"]: f"{updated_cost:.2f} {currency}".replace(".", ","),
                            cols["lead_time_days"]: int(sku_row["lead_time_days"]),
                            cols["family"]: family_val,
                        }
                    )

            pd.DataFrame(records).to_excel(writer, sheet_name=sheet_name, index=False)


def main() -> None:
    """CLI entry point to generate all synthetic ERP files."""
    parser: argparse.ArgumentParser = argparse.ArgumentParser(
        description="Generate synthetic ERP datasets for the stock report demo."
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=Path("data"),
        help="Output directory for generated files (default: data).",
    )
    args: argparse.Namespace = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)

    gen_cfg: dict[str, Any] = load_yaml(DEFAULT_GENERATOR_CONFIG_PATH)
    mapping: dict[str, Any] = load_yaml(DEFAULT_MAPPING_PATH)
    rng: np.random.Generator = np.random.default_rng(int(gen_cfg["seed"]))

    pad_length: int = int(mapping["sku"]["pad_length"])
    catalog: pd.DataFrame = build_sku_catalog(rng, gen_cfg, pad_length)
    daily_demand: dict[str, float] = generate_sales_csv(catalog, rng, gen_cfg, mapping, args.out)
    generate_stock_xlsx(catalog, daily_demand, rng, gen_cfg, mapping, args.out)
    generate_suppliers_xlsx(catalog, rng, gen_cfg, mapping, args.out)

    print(f"Generated synthetic ERP files in '{args.out.resolve()}' (seed={gen_cfg['seed']}).")


if __name__ == "__main__":
    main()
