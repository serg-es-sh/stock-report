"""Generate deterministic synthetic ERP exports with realistic data quality issues."""

from __future__ import annotations

import argparse
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
import yaml

from stock_report.constants import (
    BASE_ORDERS_PER_SKU,
    DAYS_IN_WEEK,
    DEAD_STOCK_MAX_MONTH,
    DEAD_STOCK_MAX_ORDERS,
    DEAD_STOCK_MIN_ORDERS,
    DEAD_STOCK_SKU_COUNT,
    DEFAULT_GENERATOR_CONFIG_PATH,
    DEFAULT_MAPPING_PATH,
    DEMAND_SHARE_SEASONAL,
    DEMAND_SHARE_STABLE,
    DUPLICATE_SALES_RATE,
    FAMILY_TYPO_RATE,
    IRREGULAR_MIN_ORDERS,
    IRREGULAR_RETURN_RATE,
    LOW_STOCK_SKU_COUNT,
    MAX_DEFAULT_MONTH_DAY,
    MISSING_COST_SKU_COUNT,
    MONTHS_IN_YEAR,
    MULTI_LOCATION_SKU_RATE,
    PARETO_ALPHA,
    PARETO_BASE_SHIFT,
    RECENT_WINDOW_DAYS,
    SKU_WHITESPACE_RATE,
    SUPPLIER_DUPLICATE_SKU_COUNT,
    TOP_LOW_STOCK_POOL,
    UNITS_TEXT_CORRUPTION_RATE,
)


def load_yaml(path: Path) -> dict[str, Any]:
    """Load a YAML configuration file.

    Args:
        path: Path to the YAML file.

    Returns:
        Parsed dictionary content.
    """
    with path.open("r", encoding="utf-8") as file_handle:
        return yaml.safe_load(file_handle)


def build_sku_catalog(
    rng: np.random.Generator,
    gen_cfg: dict[str, Any],
    pad_length: int,
) -> pd.DataFrame:
    """Create the base synthetic SKU catalog with Pareto weights and demand profiles.

    Args:
        rng: NumPy random generator with fixed seed.
        gen_cfg: Generator configuration dictionary.
        pad_length: Zero-padding length for numeric SKUs.

    Returns:
        DataFrame describing all SKUs, their prices, costs, and demand profiles.
    """
    sku_count: int = int(gen_cfg["sku_count"])
    prefixes: list[str] = gen_cfg["product_prefixes"]
    families: list[dict[str, str]] = gen_cfg["families"]

    raw_weights: np.ndarray = rng.pareto(PARETO_ALPHA, size=sku_count) + PARETO_BASE_SHIFT
    raw_weights = np.sort(raw_weights)[::-1]
    revenue_weights: np.ndarray = raw_weights / raw_weights.sum()

    stable_cut: int = int(sku_count * DEMAND_SHARE_STABLE)
    seasonal_cut: int = stable_cut + int(sku_count * DEMAND_SHARE_SEASONAL)
    summer_count: int = (seasonal_cut - stable_cut) // 2
    winter_count: int = (seasonal_cut - stable_cut) - summer_count

    profiles: list[str] = (
        ["stable"] * stable_cut
        + ["seasonal_summer"] * summer_count
        + ["seasonal_winter"] * winter_count
        + ["irregular"] * (sku_count - seasonal_cut)
    )
    rng.shuffle(profiles)

    records: list[dict[str, Any]] = []
    for idx in range(sku_count):
        sku_num: int = idx + 1
        sku_code: str = str(sku_num).zfill(pad_length)
        prefix: str = prefixes[idx % len(prefixes)]
        family_entry: dict[str, str] = families[idx % len(families)]
        base_price: float = float(np.round(rng.uniform(4.5, 180.0), 2))
        margin_factor: float = float(rng.uniform(0.55, 0.78))
        base_cost: float = float(np.round(base_price * margin_factor, 2))
        lead_time: int = int(rng.choice([5, 7, 10, 14, 21]))

        records.append(
            {
                "sku_num": sku_num,
                "sku": sku_code,
                "description": f"{prefix} {sku_code}",
                "family": family_entry["canonical"],
                "family_typo": family_entry["typo"],
                "unit_price": base_price,
                "unit_cost": base_cost,
                "lead_time_days": lead_time,
                "profile": profiles[idx],
                "weight": float(revenue_weights[idx]),
                "is_dead_stock": False,
                "is_low_stock": False,
            }
        )

    catalog: pd.DataFrame = pd.DataFrame(records)

    # Mark dead stock candidates (from lower-revenue tail) and low stock candidates (from top pool)
    dead_indices: np.ndarray = rng.choice(
        catalog.index[sku_count // 2 :],
        size=DEAD_STOCK_SKU_COUNT,
        replace=False,
    )
    catalog.loc[dead_indices, "is_dead_stock"] = True

    top_pool: int = min(TOP_LOW_STOCK_POOL, sku_count)
    low_candidates: list[int] = [
        idx for idx in range(top_pool) if not bool(catalog.loc[idx, "is_dead_stock"])
    ]
    low_stock_indices: np.ndarray = rng.choice(
        np.array(low_candidates, dtype=int),
        size=min(LOW_STOCK_SKU_COUNT, len(low_candidates)),
        replace=False,
    )
    catalog.loc[low_stock_indices, "is_low_stock"] = True
    return catalog


def _month_multiplier(profile: str, month: int, rng: np.random.Generator) -> float:
    """Return a monthly demand multiplier calibrated to X/Y/Z CV bands.

    Args:
        profile: Demand profile name.
        month: Calendar month (1-12).
        rng: NumPy random generator.

    Returns:
        Non-negative demand multiplier.
    """
    if profile == "stable":
        return float(rng.uniform(0.85, 1.15))
    if profile == "seasonal_summer":
        return float(rng.uniform(1.50, 1.80)) if month in (6, 7, 8) else float(rng.uniform(0.70, 0.88))
    if profile == "seasonal_winter":
        return float(rng.uniform(1.50, 1.80)) if month in (11, 12, 1) else float(rng.uniform(0.70, 0.88))
    return float(rng.choice([0.0, 0.0, 0.0, 0.3, 1.6, 3.0]))


def _pick_date_in_month(end_dt: date, month: int, rng: np.random.Generator) -> date:
    """Pick a valid date within the given calendar month up to end_dt.

    Args:
        end_dt: Report cutoff date.
        month: Calendar month (1-12).
        rng: NumPy random generator.

    Returns:
        Date strictly within [YYYY-01-01, end_dt].
    """
    max_day: int = end_dt.day if month == end_dt.month else MAX_DEFAULT_MONTH_DAY
    return date(end_dt.year, month, int(rng.integers(1, max_day + 1)))


def generate_sales_csv(
    catalog: pd.DataFrame,
    rng: np.random.Generator,
    gen_cfg: dict[str, Any],
    mapping: dict[str, Any],
    output_dir: Path,
) -> dict[str, float]:
    """Generate the dirty sales CSV strictly inside the 12-month report year.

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
    end_dt: date = date.fromisoformat(gen_cfg["end_date"])
    recent_cutoff: date = end_dt - timedelta(days=RECENT_WINDOW_DAYS - 1)
    target_rows: int = int(gen_cfg["target_sales_rows"])
    sku_count: int = len(catalog)

    # Reserve a baseline of monthly rows per SKU, then allocate extras by Pareto weight
    extra_rows: int = max(target_rows - (sku_count * BASE_ORDERS_PER_SKU), 0)
    sku_probs: np.ndarray = catalog["weight"].to_numpy(dtype=float)
    sku_probs = sku_probs / sku_probs.sum()
    extra_counts: np.ndarray = rng.multinomial(extra_rows, sku_probs)

    rows: list[dict[str, Any]] = []
    recent_sales_90d: dict[str, float] = {str(sku): 0.0 for sku in catalog["sku"]}
    invoice_seq: int = 10000

    def append_sale(sku_row: pd.Series, sale_dt: date, qty: int) -> None:
        """Append a single formatted ERP sales record."""
        nonlocal invoice_seq
        sku_str: str = str(sku_row["sku"])
        if sale_dt >= recent_cutoff:
            recent_sales_90d[sku_str] += float(qty)

        sku_value: str = f"  {sku_str} " if rng.random() < SKU_WHITESPACE_RATE else sku_str
        invoice_seq += 1
        unit_price: float = float(sku_row["unit_price"])
        price_str: str = f"{unit_price:.2f}".replace(".", sales_cfg["decimal"])
        rows.append(
            {
                cols["date"]: sale_dt.strftime(sales_cfg["date_format"]),
                cols["invoice_id"]: f"{gen_cfg['invoice_prefix']}{invoice_seq}",
                cols["sku"]: sku_value,
                cols["description"]: str(sku_row["description"]),
                cols["quantity"]: qty,
                cols["unit_price"]: price_str,
                cols["customer"]: f"{gen_cfg['customer_prefix']}{int(rng.integers(100, 999))}",
            }
        )

    for pos, (_, sku_row) in enumerate(catalog.iterrows()):
        profile: str = str(sku_row["profile"])
        is_dead: bool = bool(sku_row["is_dead_stock"])
        is_low: bool = bool(sku_row["is_low_stock"])
        qty_scale: float = max(1.0, float(sku_row["weight"]) * sku_count * 2.0)
        base_qty_unit: int = max(1, int(round(qty_scale * float(rng.uniform(1.0, 2.5)))))

        if is_dead:
            # Sell only in Jan..Jul so every dead-stock item stays inactive >125 days
            n_orders: int = max(
                DEAD_STOCK_MIN_ORDERS,
                min(int(extra_counts[pos]) + 6, DEAD_STOCK_MAX_ORDERS),
            )
            chosen_months: np.ndarray = rng.choice(
                np.arange(1, DEAD_STOCK_MAX_MONTH + 1),
                size=n_orders,
                replace=True,
            )
            for month_val in chosen_months:
                sale_dt: date = _pick_date_in_month(end_dt, int(month_val), rng)
                qty: int = int(rng.integers(1, max(3, base_qty_unit + 2)))
                append_sale(sku_row, sale_dt, qty)
        elif profile in ("stable", "seasonal_summer", "seasonal_winter"):
            # Guarantee steady monthly presence so CV reflects the designed demand profile
            mults: dict[int, float] = {
                m: _month_multiplier(profile, m, rng) for m in range(1, MONTHS_IN_YEAR + 1)
            }
            n_extra: int = int(extra_counts[pos])
            if n_extra > 0:
                m_weights: np.ndarray = np.array(
                    [mults[m] for m in range(1, MONTHS_IN_YEAR + 1)],
                    dtype=float,
                )
                extra_by_month: np.ndarray = rng.multinomial(n_extra, m_weights / m_weights.sum())
            else:
                extra_by_month = np.zeros(MONTHS_IN_YEAR, dtype=int)

            for m in range(1, MONTHS_IN_YEAR + 1):
                target_month_units: int = max(2, int(round(base_qty_unit * 8.0 * mults[m])))
                n_orders_m: int = 1 + int(extra_by_month[m - 1])
                if n_orders_m >= target_month_units:
                    qtys: list[int] = [1] * n_orders_m
                else:
                    base_q, rem_q = divmod(target_month_units, n_orders_m)
                    qtys = [base_q + (1 if i < rem_q else 0) for i in range(n_orders_m)]
                for q in qtys:
                    sale_dt = _pick_date_in_month(end_dt, m, rng)
                    append_sale(sku_row, sale_dt, int(q))
        else:
            # Irregular demand with sporadic zero months and at least one Q4 sale
            m_weights = np.array(
                [_month_multiplier(profile, m, rng) for m in range(1, MONTHS_IN_YEAR + 1)],
                dtype=float,
            )
            if m_weights.sum() == 0.0:
                m_weights[int(rng.integers(0, MONTHS_IN_YEAR))] = 1.0
            if m_weights[9:].sum() == 0.0:
                m_weights[int(rng.integers(9, MONTHS_IN_YEAR))] = 1.0

            n_orders = max(IRREGULAR_MIN_ORDERS, int(extra_counts[pos]) + 8)
            chosen_months = rng.choice(
                np.arange(1, MONTHS_IN_YEAR + 1),
                size=n_orders,
                p=m_weights / m_weights.sum(),
            )
            if not any(int(m) >= 10 for m in chosen_months):
                chosen_months[0] = int(rng.integers(10, MONTHS_IN_YEAR + 1))

            for month_val in chosen_months:
                sale_dt = _pick_date_in_month(end_dt, int(month_val), rng)
                qty = int(rng.integers(1, max(3, int(round(base_qty_unit * 4.0)) + 2)))
                if not is_low and rng.random() < IRREGULAR_RETURN_RATE and qty > 1:
                    qty = -int(rng.integers(1, 3))
                append_sale(sku_row, sale_dt, qty)

    # Inject exact duplicate rows (~1%)
    dup_count: int = int(len(rows) * DUPLICATE_SALES_RATE)
    dup_indices: np.ndarray = rng.choice(len(rows), size=dup_count, replace=False)
    for dup_idx in dup_indices:
        rows.append(dict(rows[int(dup_idx)]))

    shuffled_indices: np.ndarray = rng.permutation(len(rows))
    sales_df: pd.DataFrame = pd.DataFrame([rows[int(idx)] for idx in shuffled_indices])
    output_path: Path = output_dir / sales_cfg["filename"]
    sales_df.to_csv(
        output_path,
        sep=sales_cfg["delimiter"],
        index=False,
        encoding=sales_cfg["encoding"],
    )
    return {sku: total / float(RECENT_WINDOW_DAYS) for sku, total in recent_sales_90d.items()}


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
        avg_daily: float = max(daily_demand.get(sku, 0.0), 0.1)

        if bool(sku_row["is_low_stock"]):
            total_units: int = max(int(avg_daily * rng.uniform(1.0, DAYS_IN_WEEK - 2)), 1)
        elif bool(sku_row["is_dead_stock"]):
            total_units = int(rng.integers(15, 90))
        else:
            total_units = int(avg_daily * rng.uniform(25.0, 220.0))

        split_locations: bool = bool(rng.random() < MULTI_LOCATION_SKU_RATE and total_units > 4)
        parts: list[int] = (
            [total_units // 2, total_units - (total_units // 2)]
            if split_locations
            else [total_units]
        )

        for part_idx, part_units in enumerate(parts):
            entry_dt: date = end_dt - timedelta(days=int(rng.integers(5, 240)))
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
    dup_skus: set[str] = set(
        rng.choice(catalog["sku"].to_numpy(), size=SUPPLIER_DUPLICATE_SKU_COUNT, replace=False)
    )

    # Interleave SKUs across suppliers so every supplier carries A, B, and C items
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
