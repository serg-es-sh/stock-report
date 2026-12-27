"""Load and normalize dirty ERP exports (sales CSV, stock XLSX, supplier tariff XLSX)."""

from __future__ import annotations

import re
import unicodedata
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd

from stock_report.i18n import Translator
from stock_report.models import LoadedDatasets, UserFacingError
from stock_report.quality import (
    ACTION_CONVERTED,
    ACTION_CORRECTED,
    ACTION_DISCARDED,
    ACTION_INFO,
    QualityLog,
)

NUMERIC_REGEX: re.Pattern[str] = re.compile(r"-?\d+(?:[.,]\d+)?")
MAX_DETAIL_SKUS: int = 5


def _format_sku_examples(skus: list[str], max_items: int = MAX_DETAIL_SKUS) -> str:
    """Format a compact comma-separated preview of unique SKU codes.

    Args:
        skus: SKU codes affected by a data quality event.
        max_items: Maximum number of example codes shown inline.

    Returns:
        Formatted preview string (e.g., '000012, 000045 (+3)').
    """
    unique_skus: list[str] = list(dict.fromkeys(sku for sku in skus if sku))
    if not unique_skus:
        return ""
    preview: str = ", ".join(unique_skus[:max_items])
    remaining: int = len(unique_skus) - max_items
    return f"{preview} (+{remaining})" if remaining > 0 else preview


def normalize_sku(raw_value: Any, pad_length: int | None = None) -> tuple[str, bool]:
    """Normalize an SKU value as text, trimming whitespace and optionally zero-padding.

    Args:
        raw_value: Raw cell value (str, int, float, or None).
        pad_length: Optional target length for purely numeric SKUs.

    Returns:
        Tuple of (normalized_sku, was_modified).
    """
    if pd.isna(raw_value):
        return "", True

    original_str: str = str(raw_value)
    cleaned: str = original_str.strip()

    # Handle Excel floats like '123.0'
    if cleaned.endswith(".0") and cleaned[:-2].isdigit():
        cleaned = cleaned[:-2]

    if pad_length is not None and cleaned.isdigit() and len(cleaned) < pad_length:
        cleaned = cleaned.zfill(pad_length)

    cleaned = cleaned.upper()
    return cleaned, (cleaned != original_str)


def parse_numeric_text(raw_value: Any) -> tuple[float | None, bool]:
    """Extract a numeric value from dirty text (e.g., '12 uds', '3,45 EUR').

    Args:
        raw_value: Raw cell value.

    Returns:
        Tuple of (parsed_float_or_none, was_text_cleaned).
    """
    if pd.isna(raw_value):
        return None, False
    if isinstance(raw_value, (int, float)):
        return float(raw_value), False

    text: str = str(raw_value).strip()
    match: re.Match[str] | None = NUMERIC_REGEX.search(text)
    if not match:
        return None, True

    num_str: str = match.group(0).replace(",", ".")
    value: float = float(num_str)
    was_cleaned: bool = text != num_str
    return value, was_cleaned


def _fold_accents(text: str) -> str:
    """Return an accent-free lowercase key for comparing category names.

    Args:
        text: Input string.

    Returns:
        Lowercase ASCII-folded string.
    """
    normalized: str = unicodedata.normalize("NFKD", text.strip())
    return "".join(ch for ch in normalized if not unicodedata.combining(ch)).lower()


def _validate_columns(
    df: pd.DataFrame,
    required_columns: list[str],
    file_name: str,
    translator: Translator,
) -> None:
    """Ensure all mapped columns exist in the DataFrame.

    Args:
        df: Loaded DataFrame.
        required_columns: Expected column names from mapping.yaml.
        file_name: Source filename for error reporting.
        translator: Active Translator instance.

    Raises:
        UserFacingError: If any required column is missing.
    """
    for col in required_columns:
        if col not in df.columns:
            raise UserFacingError(
                translator.t("errors.missing_column", file=file_name, column=col)
            )


def _check_file_exists(path: Path, translator: Translator) -> None:
    """Verify that an input file exists before reading.

    Args:
        path: Path to the input file.
        translator: Active Translator instance.

    Raises:
        UserFacingError: If the file does not exist.
    """
    if not path.is_file():
        raise UserFacingError(translator.t("errors.file_not_found", path=str(path)))


def load_sales(
    input_dir: Path,
    mapping: dict[str, Any],
    quality_log: QualityLog,
    translator: Translator,
) -> pd.DataFrame:
    """Load and clean the sales CSV export.

    Args:
        input_dir: Directory containing ERP export files.
        mapping: Parsed mapping.yaml dictionary.
        quality_log: QualityLog instance to record issues.
        translator: Active Translator instance.

    Returns:
        Normalized sales DataFrame with canonical column names.
    """
    sales_cfg: dict[str, Any] = mapping["sales"]
    cols: dict[str, str] = sales_cfg["columns"]
    pad_length: int | None = mapping.get("sku", {}).get("pad_length")
    file_name: str = sales_cfg["filename"]
    file_path: Path = input_dir / file_name
    _check_file_exists(file_path, translator)

    try:
        raw_df: pd.DataFrame = pd.read_csv(
            file_path,
            sep=sales_cfg["delimiter"],
            decimal=sales_cfg["decimal"],
            encoding=sales_cfg["encoding"],
            dtype={cols["sku"]: str},
        )
    except PermissionError as exc:
        raise UserFacingError(translator.t("errors.file_locked", path=str(file_path))) from exc

    _validate_columns(raw_df, list(cols.values()), file_name, translator)
    raw_sku_col: str = cols["sku"]
    read_skus: list[str] = [normalize_sku(val, pad_length)[0] for val in raw_df[raw_sku_col]]
    quality_log.add(
        file_name,
        "rows_read",
        ACTION_INFO,
        len(raw_df),
        details=_format_sku_examples(read_skus),
    )

    # Remove exact duplicate rows and record example SKU codes
    dup_mask: pd.Series = raw_df.duplicated(keep="first")
    dup_skus: list[str] = [
        normalize_sku(val, pad_length)[0] for val in raw_df.loc[dup_mask, raw_sku_col]
    ]
    df: pd.DataFrame = raw_df.loc[~dup_mask].copy()
    quality_log.add(
        file_name,
        "duplicate_sales_removed",
        ACTION_DISCARDED,
        int(dup_mask.sum()),
        details=_format_sku_examples(dup_skus),
    )

    # Rename to canonical internal columns
    rename_map: dict[str, str] = {v: k for k, v in cols.items()}
    df = df.rename(columns=rename_map)

    # Normalize SKUs as text
    norm_results: list[tuple[str, bool]] = [
        normalize_sku(val, pad_length) for val in df["sku"]
    ]
    df["sku"] = [res[0] for res in norm_results]
    norm_skus: list[str] = [res[0] for res in norm_results if res[1]]
    quality_log.add(
        file_name,
        "sku_normalized",
        ACTION_CORRECTED,
        len(norm_skus),
        details=_format_sku_examples(norm_skus),
    )

    # Parse dates and numeric fields
    df["date"] = pd.to_datetime(df["date"], format=sales_cfg["date_format"], errors="coerce")
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(df["unit_price"], errors="coerce")

    # Discard rows with invalid critical fields
    invalid_mask: pd.Series = (
        (df["sku"] == "") | df["date"].isna() | df["quantity"].isna() | df["unit_price"].isna()
    )
    invalid_count: int = int(invalid_mask.sum())
    if invalid_count > 0:
        invalid_skus: list[str] = [str(s) for s in df.loc[invalid_mask, "sku"].tolist()]
        df = df.loc[~invalid_mask].copy()
        quality_log.add(
            file_name,
            "invalid_rows_discarded",
            ACTION_DISCARDED,
            invalid_count,
            details=_format_sku_examples(invalid_skus),
        )

    # Track returns (negative quantities) without deleting them
    returns_mask: pd.Series = df["quantity"] < 0
    returns_count: int = int(returns_mask.sum())
    if returns_count > 0:
        return_pct: float = (returns_count / len(df)) * 100.0
        return_skus: list[str] = [str(s) for s in df.loc[returns_mask, "sku"].tolist()]
        return_examples: str = _format_sku_examples(return_skus)
        return_details: str = (
            f"{return_pct:.2f}% · {return_examples}" if return_examples else f"{return_pct:.2f}%"
        )
        quality_log.add(
            file_name,
            "returns_detected",
            ACTION_INFO,
            returns_count,
            details=return_details,
        )
        
    df["revenue"] = df["quantity"] * df["unit_price"]
    return df


def load_stock(
    input_dir: Path,
    mapping: dict[str, Any],
    quality_log: QualityLog,
    translator: Translator,
) -> pd.DataFrame:
    """Load, clean, and aggregate warehouse stock by SKU.

    Args:
        input_dir: Directory containing ERP export files.
        mapping: Parsed mapping.yaml dictionary.
        quality_log: QualityLog instance to record issues.
        translator: Active Translator instance.

    Returns:
        Aggregated stock DataFrame with columns: sku, stock_units, last_entry_date.
    """
    stock_cfg: dict[str, Any] = mapping["stock"]
    cols: dict[str, str] = stock_cfg["columns"]
    pad_length: int | None = mapping.get("sku", {}).get("pad_length")
    file_name: str = stock_cfg["filename"]
    file_path: Path = input_dir / file_name
    _check_file_exists(file_path, translator)

    header_index: int = max(int(stock_cfg["header_row"]) - 1, 0)
    try:
        raw_df: pd.DataFrame = pd.read_excel(file_path, header=header_index)
    except PermissionError as exc:
        raise UserFacingError(translator.t("errors.file_locked", path=str(file_path))) from exc

    _validate_columns(raw_df, list(cols.values()), file_name, translator)
    df: pd.DataFrame = raw_df.rename(columns={v: k for k, v in cols.items()}).copy()

    # Normalize SKUs
    norm_results: list[tuple[str, bool]] = [
        normalize_sku(val, pad_length) for val in df["sku"]
    ]
    df["sku"] = [res[0] for res in norm_results]
    quality_log.add(
        file_name,
        "rows_read",
        ACTION_INFO,
        len(raw_df),
        details=_format_sku_examples(df["sku"].tolist()),
    )
    norm_skus: list[str] = [res[0] for res in norm_results if res[1]]
    quality_log.add(
        file_name,
        "sku_normalized",
        ACTION_CONVERTED,
        len(norm_skus),
        details=_format_sku_examples(norm_skus),
    )

    # Clean units text (e.g., '12 uds' -> 12)
    parsed_units: list[tuple[float | None, bool]] = [
        parse_numeric_text(val) for val in df["units"]
    ]
    df["units"] = [res[0] for res in parsed_units]
    cleaned_unit_skus: list[str] = [
        sku for sku, res in zip(df["sku"].tolist(), parsed_units) if res[1] and res[0] is not None
    ]
    quality_log.add(
        file_name,
        "units_text_cleaned",
        ACTION_CORRECTED,
        len(cleaned_unit_skus),
        details=_format_sku_examples(cleaned_unit_skus),
    )

    invalid_mask: pd.Series = (df["sku"] == "") | df["units"].isna()
    invalid_count: int = int(invalid_mask.sum())
    if invalid_count > 0:
        invalid_skus: list[str] = [str(s) for s in df.loc[invalid_mask, "sku"].tolist()]
        df = df.loc[~invalid_mask].copy()
        quality_log.add(
            file_name,
            "invalid_rows_discarded",
            ACTION_DISCARDED,
            invalid_count,
            details=_format_sku_examples(invalid_skus),
        )

    df["last_entry_date"] = pd.to_datetime(
        df["last_entry_date"], dayfirst=True, errors="coerce"
    )

    # Aggregate SKUs split across multiple warehouse locations
    sku_loc_counts: pd.Series = df.groupby("sku").size()
    multi_loc_sku_list: list[str] = [
        str(sku) for sku in sku_loc_counts.loc[sku_loc_counts > 1].index.tolist()
    ]
    quality_log.add(
        file_name,
        "multi_location_aggregated",
        ACTION_INFO,
        len(multi_loc_sku_list),
        details=_format_sku_examples(multi_loc_sku_list),
    )
       
    aggregated: pd.DataFrame = (
        df.groupby("sku", as_index=False)
        .agg(
            stock_units=("units", "sum"),
            last_entry_date=("last_entry_date", "max"),
        )
    )
    return aggregated


def load_suppliers(
    input_dir: Path,
    mapping: dict[str, Any],
    quality_log: QualityLog,
    translator: Translator,
) -> pd.DataFrame:
    """Load and merge multi-sheet supplier tariffs, keeping the last row on duplicates.

    Args:
        input_dir: Directory containing ERP export files.
        mapping: Parsed mapping.yaml dictionary.
        quality_log: QualityLog instance to record issues.
        translator: Active Translator instance.

    Returns:
        Normalized supplier DataFrame with columns: sku, cost, lead_time_days, family, supplier.
    """
    sup_cfg: dict[str, Any] = mapping["suppliers"]
    cols: dict[str, str] = sup_cfg["columns"]
    pad_length: int | None = mapping.get("sku", {}).get("pad_length")
    file_name: str = sup_cfg["filename"]
    file_path: Path = input_dir / file_name
    _check_file_exists(file_path, translator)

    frames: list[pd.DataFrame] = []
    try:
        for sheet_name in sup_cfg["sheets"]:
            sheet_df: pd.DataFrame = pd.read_excel(file_path, sheet_name=sheet_name)
            _validate_columns(sheet_df, list(cols.values()), f"{file_name}:{sheet_name}", translator)
            renamed: pd.DataFrame = sheet_df.rename(columns={v: k for k, v in cols.items()}).copy()
            renamed["supplier"] = sheet_name
            frames.append(renamed)
    except PermissionError as exc:
        raise UserFacingError(translator.t("errors.file_locked", path=str(file_path))) from exc

    df: pd.DataFrame = pd.concat(frames, ignore_index=True)

    # Normalize SKUs
    norm_results: list[tuple[str, bool]] = [
        normalize_sku(val, pad_length) for val in df["sku"]
    ]
    df["sku"] = [res[0] for res in norm_results]
    quality_log.add(
        file_name,
        "rows_read",
        ACTION_INFO,
        len(df),
        details=_format_sku_examples(df["sku"].tolist()),
    )
    norm_skus: list[str] = [res[0] for res in norm_results if res[1]]
    quality_log.add(
        file_name,
        "sku_normalized",
        ACTION_CONVERTED,
        len(norm_skus),
        details=_format_sku_examples(norm_skus),
    )

    # Clean currency-formatted costs
    parsed_costs: list[tuple[float | None, bool]] = [
        parse_numeric_text(val) for val in df["cost"]
    ]
    df["cost"] = [res[0] for res in parsed_costs]
    cleaned_cost_skus: list[str] = [
        sku for sku, res in zip(df["sku"].tolist(), parsed_costs) if res[1] and res[0] is not None
    ]
    quality_log.add(
        file_name,
        "price_text_cleaned",
        ACTION_CONVERTED,
        len(cleaned_cost_skus),
        details=_format_sku_examples(cleaned_cost_skus),
    )

    df["lead_time_days"] = pd.to_numeric(df["lead_time_days"], errors="coerce")

    # Normalize family typos/accents by picking the most frequent spelling per folded key
    df["family"] = df["family"].fillna("").astype(str).str.strip()
    folded_keys: pd.Series = df["family"].map(_fold_accents)
    canonical_map: dict[str, str] = {}
    for key, group in df.groupby(folded_keys):
        if not key:
            continue
        canonical_map[key] = str(group["family"].mode().iloc[0])

    normalized_families: pd.Series = folded_keys.map(
        lambda k: canonical_map.get(k, "") if isinstance(k, str) else ""
    )
    typo_mask: pd.Series = df["family"] != normalized_families
    typo_skus: list[str] = [str(s) for s in df.loc[typo_mask, "sku"].tolist()]
    df["family"] = normalized_families
    quality_log.add(
        file_name,
        "family_typo_normalized",
        ACTION_CORRECTED,
        len(typo_skus),
        details=_format_sku_examples(typo_skus),
    )

    # Deduplicate SKUs keeping the last row
    dup_mask: pd.Series = df.duplicated(subset=["sku"], keep="last")
    if bool(dup_mask.any()):
        dup_skus: list[str] = [str(s) for s in df.loc[dup_mask, "sku"].tolist()]
        df = df.loc[~dup_mask].copy()
        quality_log.add(
            file_name,
            "supplier_duplicate_sku",
            ACTION_CORRECTED,
            len(dup_skus),
            details=_format_sku_examples(dup_skus),
        )

    # Log SKUs with missing cost along with sample affected SKU codes
    missing_cost_skus: list[str] = [str(s) for s in df.loc[df["cost"].isna(), "sku"].tolist()]
    quality_log.add(
        file_name,
        "missing_cost",
        ACTION_INFO,
        len(missing_cost_skus),
        details=_format_sku_examples(missing_cost_skus),
    )
        
    return df[["sku", "cost", "lead_time_days", "family", "supplier"]]


def load_all_datasets(
    input_dir: Path,
    mapping: dict[str, Any],
    quality_log: QualityLog,
    translator: Translator,
    as_of_date: date | None = None,
) -> LoadedDatasets:
    """Load and normalize all three ERP files.

    Args:
        input_dir: Directory containing the ERP export files.
        mapping: Parsed mapping.yaml dictionary.
        quality_log: QualityLog instance.
        translator: Active Translator instance.
        as_of_date: Optional reference date; defaults to max sales date.

    Returns:
        LoadedDatasets bundle with normalized DataFrames and reference date.
    """
    sales_df: pd.DataFrame = load_sales(input_dir, mapping, quality_log, translator)
    stock_df: pd.DataFrame = load_stock(input_dir, mapping, quality_log, translator)
    suppliers_df: pd.DataFrame = load_suppliers(input_dir, mapping, quality_log, translator)

    resolved_date: date = (
        as_of_date if as_of_date is not None else sales_df["date"].max().date()
    )
    return LoadedDatasets(
        sales=sales_df,
        stock=stock_df,
        suppliers=suppliers_df,
        as_of_date=resolved_date,
    )