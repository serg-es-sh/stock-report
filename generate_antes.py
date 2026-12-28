"""Generate the annotated 'before' slide (docs/antes.png) from real dirty ERP files."""

from __future__ import annotations

import argparse
import unicodedata
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import yaml
from matplotlib.axes import Axes
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.patches import FancyBboxPatch, Rectangle

from stock_report.constants import (
    DEFAULT_LOCALE,
    DEFAULT_MAPPING_PATH,
    SUPPORTED_LOCALES,
)
from stock_report.i18n import Translator

# Visual palette matching stock_report/notifier.py (docs/despues.png)
PNG_WIDTH_INCHES: float = 12.0
PNG_HEIGHT_INCHES: float = 6.8
PNG_DPI: int = 140

COLOR_NAVY: str = "#1E3A5F"
COLOR_BG: str = "#FFFFFF"
COLOR_CARD_BG: str = "#F8FAFC"
COLOR_HEADER_BG: str = "#E2E8F0"
COLOR_EXCEL_HDR: str = "#EEF2F7"
COLOR_BORDER: str = "#CBD5E1"
COLOR_TEXT_DARK: str = "#0F172A"
COLOR_TEXT_MUTED: str = "#475569"

COLOR_RED_BG: str = "#FEE2E2"
COLOR_RED_BORDER: str = "#DC2626"
COLOR_RED_FG: str = "#991B1B"
COLOR_AMBER_BG: str = "#FEF3C7"
COLOR_AMBER_BORDER: str = "#D97706"
COLOR_AMBER_FG: str = "#92400E"

MAX_CSV_DESC_LEN: int = 28
MAX_CSV_LINE_LEN: int = 86
MAX_TITLE_TEXT_LEN: int = 44
MAX_STOCK_HEADER_LEN: int = 16
MAX_SUPPLIER_HEADER_LEN: int = 14
MAX_CSV_SAMPLES: int = 5
MAX_STOCK_SAMPLES: int = 4
MAX_SUPPLIER_SAMPLES: int = 5


def _load_yaml(path: Path) -> dict[str, Any]:
    """Load a YAML configuration file.

    Args:
        path: Path to the YAML file.

    Returns:
        Parsed dictionary content.
    """
    with path.open("r", encoding="utf-8") as file_handle:
        return yaml.safe_load(file_handle) or {}


def _truncate(text: str, max_len: int) -> str:
    """Truncate text with an ASCII ellipsis when exceeding max_len.

    Args:
        text: Input text.
        max_len: Maximum allowed length.

    Returns:
        Original or truncated text.
    """
    if len(text) <= max_len:
        return text
    return f"{text[: max_len - 3]}..."


def _truncate_csv_description(line: str, sep: str, desc_col_idx: int) -> str:
    """Shorten only the description column of a CSV line so trailing columns remain visible.

    Args:
        line: Raw CSV line.
        sep: Field delimiter.
        desc_col_idx: Zero-based index of the description column.

    Returns:
        Compact CSV line preserving SKU, quantity, price, and customer fields.
    """
    parts: list[str] = line.split(sep)
    if 0 <= desc_col_idx < len(parts):
        parts[desc_col_idx] = _truncate(parts[desc_col_idx], MAX_CSV_DESC_LEN)
    return _truncate(sep.join(parts), MAX_CSV_LINE_LEN)


def _fold_accents(text: str) -> str:
    """Return an accent-free lowercase key for comparing category spellings.

    Args:
        text: Raw text value.

    Returns:
        Lowercase ASCII-folded string.
    """
    normalized: str = unicodedata.normalize("NFKD", text.strip())
    return "".join(ch for ch in normalized if not unicodedata.combining(ch)).lower()


def _extract_csv_samples(
    csv_path: Path,
    sales_cfg: dict[str, Any],
) -> tuple[str, list[tuple[str, str]], int]:
    """Extract representative dirty rows from the raw sales CSV file.

    Args:
        csv_path: Path to the sales CSV file.
        sales_cfg: Sales section from mapping.yaml.

    Returns:
        Tuple of (header_line, list of (raw_line, issue_tag), description_col_index).
    """
    sep: str = str(sales_cfg["delimiter"])
    encoding: str = str(sales_cfg["encoding"])
    cols: dict[str, str] = sales_cfg["columns"]

    raw_lines: list[str] = csv_path.read_text(encoding=encoding).splitlines()
    header: str = raw_lines[0]
    header_parts: list[str] = header.split(sep)

    sku_idx: int = header_parts.index(cols["sku"])
    qty_idx: int = header_parts.index(cols["quantity"])
    desc_idx: int = header_parts.index(cols["description"])
    data_lines: list[str] = raw_lines[1:]

    dup_pair: tuple[str, str] | None = None
    for idx in range(len(data_lines) - 1):
        if data_lines[idx] == data_lines[idx + 1]:
            dup_pair = (data_lines[idx], data_lines[idx + 1])
            break

    normal_line: str | None = None
    ws_line: str | None = None
    ret_line: str | None = None
    dup_ref: str = dup_pair[0] if dup_pair is not None else ""

    for line in data_lines:
        if line == dup_ref:
            continue
        parts: list[str] = line.split(sep)
        if len(parts) <= max(sku_idx, qty_idx):
            continue
        sku_field: str = parts[sku_idx]
        qty_field: str = parts[qty_idx].strip()
        is_ws: bool = sku_field != sku_field.strip()
        is_ret: bool = qty_field.startswith("-")

        if is_ws and not is_ret and ws_line is None:
            ws_line = line
        elif is_ret and not is_ws and ret_line is None:
            ret_line = line
        elif not is_ws and not is_ret and normal_line is None:
            normal_line = line

        if normal_line and ws_line and ret_line:
            break

    selected: list[tuple[str, str]] = []
    if normal_line is not None:
        selected.append((normal_line, "ok"))
    if ws_line is not None:
        selected.append((ws_line, "whitespace"))
    if dup_pair is not None:
        selected.append((dup_pair[0], "duplicate"))
        selected.append((dup_pair[1], "duplicate"))
    if ret_line is not None:
        selected.append((ret_line, "return"))
    return header, selected[:MAX_CSV_SAMPLES], desc_idx


def _extract_stock_samples(
    xlsx_path: Path,
    stock_cfg: dict[str, Any],
) -> tuple[list[str], list[str], list[tuple[list[str], str]]]:
    """Extract title rows, headers, and dirty examples from warehouse stock XLSX.

    Args:
        xlsx_path: Path to the warehouse stock workbook.
        stock_cfg: Stock section from mapping.yaml.

    Returns:
        Tuple of (title_rows, headers, list of (row_values, issue_tag)).
    """
    header_row: int = int(stock_cfg["header_row"])
    wb: openpyxl.Workbook = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    if ws is None:
        raise RuntimeError("Stock workbook has no active worksheet.")

    titles: list[str] = [
        str(ws.cell(1, 1).value or ""),
        str(ws.cell(2, 1).value or ""),
    ]
    headers: list[str] = [str(ws.cell(header_row, c).value or "") for c in range(1, 5)]

    all_rows: list[list[Any]] = []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        vals: list[Any] = [ws.cell(row_idx, c).value for c in range(1, 5)]
        if vals[0] is not None:
            all_rows.append(vals)

    sku_counts: dict[str, int] = {}
    for vals in all_rows:
        key: str = str(vals[0]).strip()
        sku_counts[key] = sku_counts.get(key, 0) + 1

    text_units_row: list[Any] | None = None
    multi_rows: list[list[Any]] | None = None
    plain_num_row: list[Any] | None = None

    for vals in all_rows:
        key = str(vals[0]).strip()
        is_text_unit: bool = isinstance(vals[2], str)
        is_multi: bool = sku_counts[key] > 1
        if is_text_unit and not is_multi and text_units_row is None:
            text_units_row = vals
        elif is_multi and multi_rows is None:
            multi_rows = [row for row in all_rows if str(row[0]).strip() == key][:2]
        elif not is_text_unit and not is_multi and plain_num_row is None:
            plain_num_row = vals

    selected: list[tuple[list[str], str]] = []
    if text_units_row is not None:
        selected.append(([str(v) for v in text_units_row], "text_units"))
    if multi_rows is not None:
        for row in multi_rows:
            selected.append(([str(v) for v in row], "multi_loc"))
    if plain_num_row is not None:
        selected.append(([str(v) for v in plain_num_row], "num_sku"))
    return titles, headers, selected[:MAX_STOCK_SAMPLES]


def _extract_supplier_samples(
    xlsx_path: Path,
    sup_cfg: dict[str, Any],
) -> tuple[list[str], list[tuple[list[str], str]]]:
    """Extract representative dirty rows from the first sheet of the supplier tariff XLSX.

    Args:
        xlsx_path: Path to the supplier tariff workbook.
        sup_cfg: Suppliers section from mapping.yaml.

    Returns:
        Tuple of (headers, list of (row_values, issue_tag)).
    """
    sheets: list[str] = list(sup_cfg["sheets"])
    cols: dict[str, str] = sup_cfg["columns"]
    sku_col: str = cols["sku"]
    cost_col: str = cols["cost"]
    lead_col: str = cols["lead_time_days"]
    fam_col: str = cols["family"]

    df: pd.DataFrame = pd.read_excel(xlsx_path, sheet_name=sheets[0], dtype={sku_col: str})
    headers: list[str] = [sku_col, cost_col, lead_col, fam_col]

    skus: list[str] = [str(v) for v in df[sku_col].tolist()]
    costs: list[Any] = df[cost_col].tolist()
    leads: list[Any] = df[lead_col].tolist()
    fams: list[str] = ["" if pd.isna(v) else str(v) for v in df[fam_col].tolist()]

    fam_series: pd.Series = pd.Series(fams, dtype=str)
    folded: pd.Series = fam_series.map(_fold_accents)
    canonical_map: dict[str, str] = {
        str(k): str(group.mode().iloc[0])
        for k, group in fam_series.groupby(folded)
        if k
    }

    def format_row(idx: int) -> list[str]:
        """Format a single supplier row as display strings."""
        cost_str: str = "" if pd.isna(costs[idx]) else str(costs[idx])
        lead_str: str = "" if pd.isna(leads[idx]) else str(int(float(leads[idx])))
        return [skus[idx], cost_str, lead_str, fams[idx]]

    dup_idx_pair: tuple[int, int] | None = None
    for idx in range(len(skus) - 1):
        if skus[idx] == skus[idx + 1]:
            dup_idx_pair = (idx, idx + 1)
            break

    dup_sku: str = skus[dup_idx_pair[0]] if dup_idx_pair is not None else ""
    currency_idx: int | None = None
    missing_idx: int | None = None
    typo_idx: int | None = None

    for idx in range(len(skus)):
        if skus[idx] == dup_sku:
            continue
        is_missing: bool = bool(pd.isna(costs[idx]))
        is_typo: bool = fams[idx] != canonical_map.get(_fold_accents(fams[idx]), fams[idx])
        if is_missing and missing_idx is None:
            missing_idx = idx
        elif is_typo and not is_missing and typo_idx is None:
            typo_idx = idx
        elif not is_missing and not is_typo and currency_idx is None:
            currency_idx = idx

    selected: list[tuple[list[str], str]] = []
    if currency_idx is not None:
        selected.append((format_row(currency_idx), "currency"))
    if missing_idx is not None:
        selected.append((format_row(missing_idx), "missing_cost"))
    if dup_idx_pair is not None:
        selected.append((format_row(dup_idx_pair[0]), "dup_price"))
        selected.append((format_row(dup_idx_pair[1]), "dup_price"))
    if typo_idx is not None:
        selected.append((format_row(typo_idx), "typo"))
    return headers, selected[:MAX_SUPPLIER_SAMPLES]


def _draw_pill(
    ax: Axes,
    x: float,
    y: float,
    text: str,
    bg: str,
    fg: str,
    border: str,
    ha: str = "left",
    fontsize: float = 7.5,
) -> None:
    """Render a rounded status badge pill on the overlay axes.

    Args:
        ax: Target matplotlib axes.
        x: Horizontal anchor coordinate in [0, 1].
        y: Vertical anchor coordinate in [0, 1].
        text: Badge text.
        bg: Fill hex color.
        fg: Text hex color.
        border: Border hex color.
        ha: Horizontal alignment ('left', 'center', or 'right').
        fontsize: Font size in points.
    """
    ax.text(
        x,
        y,
        f" {text} ",
        color=fg,
        fontsize=fontsize,
        fontweight="bold",
        ha=ha,
        va="center",
        bbox={
            "boxstyle": "round,pad=0.22,rounding_size=0.18",
            "facecolor": bg,
            "edgecolor": border,
            "linewidth": 0.9,
        },
    )


def render_before_slide(
    input_dir: Path,
    mapping: dict[str, Any],
    translator: Translator,
    output_path: Path,
) -> Path:
    """Render the annotated 'before' slide highlighting real dirty ERP rows.

    Args:
        input_dir: Directory containing the three ERP export files.
        mapping: Parsed mapping.yaml dictionary.
        translator: Active Translator instance.
        output_path: Target PNG output path.

    Returns:
        Path to the saved PNG image.
    """
    # Every issue badge drawn on the slide is registered here, so the footer count
    # always matches what the reader actually sees
    issue_badges: list[str] = []

    def pill(ax_: Axes, x: float, y: float, text: str, *args: Any, issue: bool = True, **kwargs: Any) -> None:
        _draw_pill(ax_, x, y, text, *args, **kwargs)
        if issue:
            issue_badges.append(text)

    sales_cfg: dict[str, Any] = mapping["sales"]
    stock_cfg: dict[str, Any] = mapping["stock"]
    sup_cfg: dict[str, Any] = mapping["suppliers"]

    csv_hdr, csv_rows, desc_idx = _extract_csv_samples(
        input_dir / sales_cfg["filename"],
        sales_cfg,
    )
    st_titles, st_hdr, st_rows = _extract_stock_samples(
        input_dir / stock_cfg["filename"],
        stock_cfg,
    )
    sup_hdr, sup_rows = _extract_supplier_samples(
        input_dir / sup_cfg["filename"],
        sup_cfg,
    )

    fig: Figure = Figure(figsize=(PNG_WIDTH_INCHES, PNG_HEIGHT_INCHES), dpi=PNG_DPI)
    fig.set_facecolor(COLOR_BG)
    FigureCanvasAgg(fig)

    ax: Axes = fig.add_axes((0.0, 0.0, 1.0, 1.0))
    ax.set_xlim(0.0, 1.0)
    ax.set_ylim(0.0, 1.0)
    ax.axis("off")

    # Top header banner (matching docs/despues.png)
    ax.add_patch(Rectangle((0.0, 0.87), 1.0, 0.13, facecolor=COLOR_NAVY, edgecolor="none"))
    ax.text(
        0.03,
        0.935,
        translator.t("before_slide.title"),
        color="#FFFFFF",
        fontsize=17,
        fontweight="bold",
        va="center",
        ha="left",
    )

    # ===== CARD 1 (TOP): Sales CSV =====
    c1_x, c1_y, c1_w, c1_h = 0.03, 0.545, 0.94, 0.295
    c1_card: FancyBboxPatch = FancyBboxPatch(
        (c1_x, c1_y),
        c1_w,
        c1_h,
        boxstyle="round,pad=0.002,rounding_size=0.010",
        facecolor=COLOR_CARD_BG,
        edgecolor=COLOR_BORDER,
        linewidth=1.1,
    )
    ax.add_patch(c1_card)
    c1_bar: Rectangle = Rectangle(
        (c1_x - 0.005, c1_y + c1_h - 0.044),
        c1_w + 0.01,
        0.050,
        facecolor=COLOR_HEADER_BG,
        edgecolor="none",
    )
    c1_bar.set_clip_path(c1_card)
    ax.add_patch(c1_bar)
    ax.text(
        c1_x + 0.015,
        c1_y + c1_h - 0.022,
        f"1. {sales_cfg['filename']}",
        color=COLOR_NAVY,
        fontsize=10.5,
        fontweight="bold",
        va="center",
    )
    pill(
        ax,
        c1_x + c1_w - 0.012,
        c1_y + c1_h - 0.022,
        translator.t(
            "before_slide.csv_format_badge",
            sep=sales_cfg["delimiter"],
            dec=sales_cfg["decimal"],
        ),
        COLOR_AMBER_BG,
        COLOR_AMBER_FG,
        COLOR_AMBER_BORDER,
        ha="right",
        fontsize=7.8,
    )

    y_cursor: float = c1_y + c1_h - 0.072
    row_step: float = 0.037
    sep: str = str(sales_cfg["delimiter"])
    ax.add_patch(
        Rectangle((c1_x + 0.012, y_cursor - 0.014), 0.725, 0.030, facecolor=COLOR_HEADER_BG, edgecolor="none")
    )
    ax.text(
        c1_x + 0.018,
        y_cursor,
        _truncate(csv_hdr, MAX_CSV_LINE_LEN),
        family="monospace",
        fontsize=8.0,
        fontweight="bold",
        color=COLOR_NAVY,
        va="center",
    )

    csv_tags: dict[str, tuple[str, str, str, str]] = {
        "whitespace": (
            translator.t("before_slide.csv_whitespace"),
            COLOR_AMBER_BG,
            COLOR_AMBER_FG,
            COLOR_AMBER_BORDER,
        ),
        "duplicate": (
            translator.t("before_slide.csv_duplicate"),
            COLOR_RED_BG,
            COLOR_RED_FG,
            COLOR_RED_BORDER,
        ),
        "return": (
            translator.t("before_slide.csv_return"),
            COLOR_AMBER_BG,
            COLOR_AMBER_FG,
            COLOR_AMBER_BORDER,
        ),
    }
    dup_seen: int = 0
    for line, tag in csv_rows:
        y_cursor -= row_step
        line_disp: str = _truncate_csv_description(line, sep, desc_idx)
        if tag in csv_tags:
            lbl, bg, fg, brd = csv_tags[tag]
            ax.add_patch(
                Rectangle(
                    (c1_x + 0.012, y_cursor - 0.014),
                    0.725,
                    0.030,
                    facecolor=bg,
                    edgecolor=brd,
                    linewidth=0.9,
                )
            )
            ax.text(
                c1_x + 0.018,
                y_cursor,
                line_disp,
                family="monospace",
                fontsize=7.9,
                color=fg,
                fontweight="bold",
                va="center",
            )
            if tag == "duplicate":
                dup_seen += 1
                if dup_seen == 1:
                    pill(ax, c1_x + 0.752, y_cursor - row_step / 2.0, lbl, bg, fg, brd, fontsize=7.8)
            else:
                pill(ax, c1_x + 0.752, y_cursor, lbl, bg, fg, brd, fontsize=7.8)
        else:
            ax.add_patch(
                Rectangle(
                    (c1_x + 0.012, y_cursor - 0.014),
                    0.725,
                    0.030,
                    facecolor="#FFFFFF",
                    edgecolor=COLOR_HEADER_BG,
                    linewidth=0.6,
                )
            )
            ax.text(
                c1_x + 0.018,
                y_cursor,
                line_disp,
                family="monospace",
                fontsize=7.9,
                color=COLOR_TEXT_DARK,
                va="center",
            )

    # ===== CARD 2 (BOTTOM-LEFT): Stock XLSX =====
    c2_x, c2_y, c2_w, c2_h = 0.03, 0.095, 0.455, 0.425
    c2_card: FancyBboxPatch = FancyBboxPatch(
        (c2_x, c2_y),
        c2_w,
        c2_h,
        boxstyle="round,pad=0.002,rounding_size=0.010",
        facecolor=COLOR_CARD_BG,
        edgecolor=COLOR_BORDER,
        linewidth=1.1,
    )
    ax.add_patch(c2_card)
    c2_bar: Rectangle = Rectangle(
        (c2_x - 0.005, c2_y + c2_h - 0.044),
        c2_w + 0.01,
        0.050,
        facecolor=COLOR_HEADER_BG,
        edgecolor="none",
    )
    c2_bar.set_clip_path(c2_card)
    ax.add_patch(c2_bar)
    ax.text(
        c2_x + 0.015,
        c2_y + c2_h - 0.022,
        f"2. {stock_cfg['filename']}",
        color=COLOR_NAVY,
        fontsize=10.5,
        fontweight="bold",
        va="center",
    )
    pill(
        ax,
        c2_x + c2_w - 0.012,
        c2_y + c2_h - 0.022,
        translator.t("before_slide.stock_header_badge", row=stock_cfg["header_row"]),
        COLOR_AMBER_BG,
        COLOR_AMBER_FG,
        COLOR_AMBER_BORDER,
        ha="right",
        fontsize=7.5,
    )

    gx: float = c2_x + 0.014
    col_ws: list[float] = [0.026, 0.068, 0.115, 0.095, 0.123]
    row_h: float = 0.034
    y_top: float = c2_y + c2_h - 0.070

    cx: float = gx
    for letter, cw in zip(["", "A", "B", "C", "D"], col_ws):
        ax.add_patch(
            Rectangle((cx, y_top - row_h / 2), cw, row_h * 0.85, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6)
        )
        ax.text(cx + cw / 2, y_top - 0.002, letter, fontsize=7.5, fontweight="bold", color=COLOR_TEXT_MUTED, ha="center", va="center")
        cx += cw

    merged_w: float = sum(col_ws[1:])
    for r_num, title_txt in [(1, _truncate(st_titles[0], MAX_TITLE_TEXT_LEN)), (2, _truncate(st_titles[1], MAX_TITLE_TEXT_LEN))]:
        y_top -= row_h
        ax.add_patch(
            Rectangle((gx, y_top - row_h / 2), col_ws[0], row_h, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6)
        )
        ax.text(gx + col_ws[0] / 2, y_top, str(r_num), fontsize=7.2, color=COLOR_TEXT_MUTED, ha="center", va="center")
        ax.add_patch(
            Rectangle((gx + col_ws[0], y_top - row_h / 2), merged_w, row_h, facecolor=COLOR_AMBER_BG, edgecolor=COLOR_AMBER_BORDER, linewidth=0.8)
        )
        ax.text(
            gx + col_ws[0] + 0.008,
            y_top,
            title_txt,
            fontsize=7.3,
            fontweight="bold" if r_num == 1 else "normal",
            color=COLOR_AMBER_FG,
            va="center",
        )

    # Blank spacer row 3
    y_top -= row_h * 0.65
    ax.add_patch(Rectangle((gx, y_top - row_h * 0.32), col_ws[0], row_h * 0.65, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6))
    ax.text(gx + col_ws[0] / 2, y_top, "3", fontsize=7.0, color=COLOR_TEXT_MUTED, ha="center", va="center")
    ax.add_patch(Rectangle((gx + col_ws[0], y_top - row_h * 0.32), merged_w, row_h * 0.65, facecolor="#FFFFFF", edgecolor=COLOR_BORDER, linewidth=0.5))

    # Header row 4
    y_top -= row_h * 0.85
    cx = gx
    ax.add_patch(Rectangle((cx, y_top - row_h / 2), col_ws[0], row_h, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6))
    ax.text(cx + col_ws[0] / 2, y_top, str(stock_cfg["header_row"]), fontsize=7.2, fontweight="bold", color=COLOR_NAVY, ha="center", va="center")
    cx += col_ws[0]
    for hdr_txt, cw in zip(st_hdr, col_ws[1:]):
        ax.add_patch(Rectangle((cx, y_top - row_h / 2), cw, row_h, facecolor=COLOR_NAVY, edgecolor=COLOR_BORDER, linewidth=0.6))
        ax.text(cx + cw / 2, y_top, _truncate(hdr_txt, MAX_STOCK_HEADER_LEN), fontsize=7.3, fontweight="bold", color="#FFFFFF", ha="center", va="center")
        cx += cw

    # Stock data rows
    first_data_row: int = int(stock_cfg["header_row"]) + 1
    for idx, (vals, tag) in enumerate(st_rows, start=first_data_row):
        y_top -= row_h
        cx = gx
        ax.add_patch(Rectangle((cx, y_top - row_h / 2), col_ws[0], row_h, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6))
        ax.text(cx + col_ws[0] / 2, y_top, str(idx), fontsize=7.2, color=COLOR_TEXT_MUTED, ha="center", va="center")
        cx += col_ws[0]
        for c_i, (val, cw) in enumerate(zip(vals, col_ws[1:])):
            cell_bg, cell_brd, cell_fg, is_bold = "#FFFFFF", COLOR_BORDER, COLOR_TEXT_DARK, False
            if c_i == 0:
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_AMBER_BG, COLOR_AMBER_BORDER, COLOR_AMBER_FG, True
            if tag == "text_units" and c_i == 2:
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_RED_BG, COLOR_RED_BORDER, COLOR_RED_FG, True
            if tag == "multi_loc" and c_i in (0, 1):
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_RED_BG, COLOR_RED_BORDER, COLOR_RED_FG, True
            ax.add_patch(
                Rectangle((cx, y_top - row_h / 2), cw, row_h, facecolor=cell_bg, edgecolor=cell_brd, linewidth=0.9 if is_bold else 0.5)
            )
            ax.text(cx + cw / 2, y_top, val, fontsize=7.6, fontweight="bold" if is_bold else "normal", color=cell_fg, ha="center", va="center")
            cx += cw

    pill(ax, c2_x + 0.016, c2_y + 0.044, translator.t("before_slide.stock_sku_badge"), COLOR_AMBER_BG, COLOR_AMBER_FG, COLOR_AMBER_BORDER, fontsize=7.3)
    pill(ax, c2_x + 0.140, c2_y + 0.044, translator.t("before_slide.stock_units_badge"), COLOR_RED_BG, COLOR_RED_FG, COLOR_RED_BORDER, fontsize=7.3)
    pill(ax, c2_x + 0.295, c2_y + 0.044, translator.t("before_slide.stock_multi_badge"), COLOR_RED_BG, COLOR_RED_FG, COLOR_RED_BORDER, fontsize=7.3)
    ax.text(c2_x + 0.016, c2_y + 0.016, translator.t("before_slide.stock_note"), fontsize=7.2, color=COLOR_TEXT_MUTED, va="center")

    # ===== CARD 3 (BOTTOM-RIGHT): Supplier Tariff XLSX =====
    c3_x, c3_y, c3_w, c3_h = 0.515, 0.095, 0.455, 0.425
    c3_card: FancyBboxPatch = FancyBboxPatch(
        (c3_x, c3_y),
        c3_w,
        c3_h,
        boxstyle="round,pad=0.002,rounding_size=0.010",
        facecolor=COLOR_CARD_BG,
        edgecolor=COLOR_BORDER,
        linewidth=1.1,
    )
    ax.add_patch(c3_card)
    c3_bar: Rectangle = Rectangle(
        (c3_x - 0.005, c3_y + c3_h - 0.044),
        c3_w + 0.01,
        0.050,
        facecolor=COLOR_HEADER_BG,
        edgecolor="none",
    )
    c3_bar.set_clip_path(c3_card)
    ax.add_patch(c3_bar)
    ax.text(
        c3_x + 0.015,
        c3_y + c3_h - 0.022,
        f"3. {sup_cfg['filename']}",
        color=COLOR_NAVY,
        fontsize=10.5,
        fontweight="bold",
        va="center",
    )
    sup_sheets: list[str] = list(sup_cfg["sheets"])
    pill(
        ax,
        c3_x + c3_w - 0.012,
        c3_y + c3_h - 0.022,
        translator.t("before_slide.suppliers_sheets_badge", count=len(sup_sheets)),
        COLOR_AMBER_BG,
        COLOR_AMBER_FG,
        COLOR_AMBER_BORDER,
        ha="right",
        fontsize=7.5,
        issue=False,  # file structure, not a data issue
    )

    gx3: float = c3_x + 0.014
    col_ws3: list[float] = [0.026, 0.088, 0.095, 0.098, 0.120]
    row_h3: float = 0.032
    y3: float = c3_y + c3_h - 0.068

    cx = gx3
    for letter, cw in zip(["", "A", "B", "C", "D"], col_ws3):
        ax.add_patch(Rectangle((cx, y3 - row_h3 / 2), cw, row_h3 * 0.85, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6))
        ax.text(cx + cw / 2, y3 - 0.002, letter, fontsize=7.5, fontweight="bold", color=COLOR_TEXT_MUTED, ha="center", va="center")
        cx += cw

    # Header row 1
    y3 -= row_h3
    cx = gx3
    ax.add_patch(Rectangle((cx, y3 - row_h3 / 2), col_ws3[0], row_h3, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6))
    ax.text(cx + col_ws3[0] / 2, y3, "1", fontsize=7.2, fontweight="bold", color=COLOR_NAVY, ha="center", va="center")
    cx += col_ws3[0]
    for hdr_txt, cw in zip(sup_hdr, col_ws3[1:]):
        ax.add_patch(Rectangle((cx, y3 - row_h3 / 2), cw, row_h3, facecolor=COLOR_NAVY, edgecolor=COLOR_BORDER, linewidth=0.6))
        ax.text(cx + cw / 2, y3, _truncate(hdr_txt, MAX_SUPPLIER_HEADER_LEN), fontsize=7.3, fontweight="bold", color="#FFFFFF", ha="center", va="center")
        cx += cw

    # Supplier data rows (up to 5)
    empty_label: str = translator.t("before_slide.suppliers_empty_cell")
    for idx, (vals, tag) in enumerate(sup_rows, start=2):
        y3 -= row_h3
        cx = gx3
        ax.add_patch(Rectangle((cx, y3 - row_h3 / 2), col_ws3[0], row_h3, facecolor=COLOR_EXCEL_HDR, edgecolor=COLOR_BORDER, linewidth=0.6))
        ax.text(cx + col_ws3[0] / 2, y3, str(idx), fontsize=7.2, color=COLOR_TEXT_MUTED, ha="center", va="center")
        cx += col_ws3[0]
        for c_i, (val, cw) in enumerate(zip(vals, col_ws3[1:])):
            cell_bg, cell_brd, cell_fg, is_bold = "#FFFFFF", COLOR_BORDER, COLOR_TEXT_DARK, False
            disp: str = val
            if c_i == 1 and val:
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_AMBER_BG, COLOR_AMBER_BORDER, COLOR_AMBER_FG, True
            if tag == "missing_cost" and c_i == 1:
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_RED_BG, COLOR_RED_BORDER, COLOR_RED_FG, True
                disp = empty_label
            if tag == "dup_price" and c_i in (0, 1):
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_RED_BG, COLOR_RED_BORDER, COLOR_RED_FG, True
            if tag == "typo" and c_i == 3:
                cell_bg, cell_brd, cell_fg, is_bold = COLOR_AMBER_BG, COLOR_AMBER_BORDER, COLOR_AMBER_FG, True
            ax.add_patch(
                Rectangle((cx, y3 - row_h3 / 2), cw, row_h3, facecolor=cell_bg, edgecolor=cell_brd, linewidth=0.9 if is_bold else 0.5)
            )
            ax.text(cx + cw / 2, y3, disp, fontsize=7.6, fontweight="bold" if is_bold else "normal", color=cell_fg, ha="center", va="center")
            cx += cw

    # Sheet tabs below table
    y_tab: float = y3 - row_h3 * 0.90
    tab_x: float = gx3 + col_ws3[0]
    for tab_idx, sheet_name in enumerate(sup_sheets[:2]):
        tab_w: float = 0.132
        is_active: bool = tab_idx == 0
        ax.add_patch(
            Rectangle(
                (tab_x, y_tab - 0.012),
                tab_w,
                0.025,
                facecolor="#FFFFFF" if is_active else COLOR_HEADER_BG,
                edgecolor=COLOR_NAVY if is_active else COLOR_BORDER,
                linewidth=1.0 if is_active else 0.8,
            )
        )
        ax.text(
            tab_x + tab_w / 2,
            y_tab,
            sheet_name,
            fontsize=7.2,
            fontweight="bold" if is_active else "normal",
            color=COLOR_NAVY if is_active else COLOR_TEXT_MUTED,
            ha="center",
            va="center",
        )
        tab_x += tab_w + 0.006

    pill(ax, c3_x + 0.016, c3_y + 0.044, translator.t("before_slide.suppliers_currency_badge"), COLOR_AMBER_BG, COLOR_AMBER_FG, COLOR_AMBER_BORDER, fontsize=7.0)
    pill(ax, c3_x + 0.145, c3_y + 0.044, translator.t("before_slide.suppliers_missing_badge"), COLOR_RED_BG, COLOR_RED_FG, COLOR_RED_BORDER, fontsize=7.0)
    pill(ax, c3_x + 0.244, c3_y + 0.044, translator.t("before_slide.suppliers_dup_badge"), COLOR_RED_BG, COLOR_RED_FG, COLOR_RED_BORDER, fontsize=7.0)
    pill(ax, c3_x + 0.354, c3_y + 0.044, translator.t("before_slide.suppliers_typo_badge"), COLOR_AMBER_BG, COLOR_AMBER_FG, COLOR_AMBER_BORDER, fontsize=7.0)
    ax.text(c3_x + 0.016, c3_y + 0.016, translator.t("before_slide.suppliers_note"), fontsize=7.2, color=COLOR_TEXT_MUTED, va="center")

    # Footer
    ax.text(
        0.5,
        0.042,
        translator.t("before_slide.footer", count=len(dict.fromkeys(issue_badges))),
        color=COLOR_TEXT_MUTED,
        fontsize=10,
        ha="center",
        va="center",
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(output_path), dpi=PNG_DPI, facecolor=COLOR_BG)
    return output_path


def main() -> None:
    """CLI entry point to render docs/antes.png from dirty ERP files."""
    parser: argparse.ArgumentParser = argparse.ArgumentParser(
        description="Render an annotated 'before' PNG slide from dirty ERP exports."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=Path("data"),
        help="Input directory containing ERP export files (default: data).",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=Path("docs/antes.png"),
        help="Output PNG path (default: docs/antes.png).",
    )
    parser.add_argument(
        "--locale",
        choices=SUPPORTED_LOCALES,
        default=DEFAULT_LOCALE,
        help="Slide language (es or en).",
    )
    parser.add_argument(
        "--mapping",
        type=Path,
        default=DEFAULT_MAPPING_PATH,
        help="Path to mapping.yaml.",
    )
    args: argparse.Namespace = parser.parse_args()
    mapping: dict[str, Any] = _load_yaml(args.mapping)
    translator: Translator = Translator(locale=args.locale)
    saved_path: Path = render_before_slide(args.input, mapping, translator, args.out)
    print(f"Generated before slide: {saved_path.resolve()}")


if __name__ == "__main__":
    main()
