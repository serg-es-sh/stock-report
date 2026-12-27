"""Build the formatted multi-sheet Excel inventory report without formulas."""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import NumFmt
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from openpyxl.chart.text import RichText, Text as ChartText
from openpyxl.chart.title import Title
from openpyxl.drawing.text import (
    CharacterProperties,
    Paragraph,
    ParagraphProperties,
    RegularTextRun,
)

from stock_report.constants import (
    ABC_CLASSES,
    STATUS_LIQUIDATE,
    STATUS_OK,
    STATUS_OVERSTOCK,
    STATUS_REORDER,
    XYZ_CLASSES,
    ZERO_FLOAT,
)
from stock_report.i18n import Translator
from stock_report.models import AnalysisResult, UserFacingError
from stock_report.quality import QualityLog

# Styling constants
FONT_FAMILY: str = "Calibri"
COLOR_NAVY: str = "1E3A5F"
COLOR_BLUE_MID: str = "3B82F6"
COLOR_BLUE_LIGHT: str = "93C5FD"
COLOR_BLUE_SOFT: str = "DBEAFE"
COLOR_SLATE_BG: str = "F1F5F9"
COLOR_BORDER: str = "CBD5E1"
COLOR_TEXT_DARK: str = "0F172A"
COLOR_TEXT_MUTED: str = "475569"
COLOR_WHITE: str = "FFFFFF"

COLOR_REORDER_BG: str = "FEE2E2"
COLOR_REORDER_FG: str = "991B1B"
COLOR_LIQUIDATE_BG: str = "FEF3C7"
COLOR_LIQUIDATE_FG: str = "92400E"
COLOR_OVERSTOCK_BG: str = "FEF9C3"
COLOR_OVERSTOCK_FG: str = "854D0E"
COLOR_OK_BG: str = "DCFCE7"
COLOR_OK_FG: str = "166534"

COLOR_SCALE_LOW: str = "FCA5A5"
COLOR_SCALE_MID: str = "FEF08A"
COLOR_SCALE_HIGH: str = "86EFAC"

ABC_SERIES_COLORS: tuple[str, ...] = (COLOR_NAVY, COLOR_BLUE_MID, COLOR_BLUE_LIGHT)
PARTIAL_MONTH_TINT: float = 0.55  # share of white mixed into the bar colour of an incomplete month
PARTIAL_MONTH_MARK: str = "*"

# Matrix shading RGB endpoints (pale blue -> deep navy)
MATRIX_LIGHT_RGB: tuple[int, int, int] = (239, 246, 255)
MATRIX_DARK_RGB: tuple[int, int, int] = (30, 58, 95)
MATRIX_WHITE_TEXT_THRESHOLD: float = 0.55

# Number formats (percentages are pre-scaled to 0..100 in analytics)
FMT_EUR_DEC: str = '#,##0.00 "€"'
FMT_EUR_INT: str = '#,##0 "€"'
FMT_PCT: str = '0.0"%"'
FMT_DEC_1: str = "#,##0.0"
FMT_INT: str = "#,##0"
FMT_TEXT: str = "@"

# Layout constants
SUMMARY_LAST_COL: int = 9
KPI_COL_SPANS: tuple[tuple[int, int], ...] = ((1, 2), (3, 4), (6, 7), (8, 9))

SUMMARY_COL_WIDTHS: dict[int, float] = {
    1: 13.0,
    2: 16.0,
    3: 16.0,
    4: 16.0,
    5: 3.5,
    6: 19.0,
    7: 19.0,
    8: 19.0,
    9: 19.0,
}
TITLE_ROW: int = 1
KPI_LABEL_ROW: int = 3
KPI_VALUE_ROW: int = 4
MATRIX_TITLE_ROW: int = 7
MATRIX_HEADER_ROW: int = 8
MATRIX_FIRST_DATA_ROW: int = 9
MONTHLY_HEADER_ROW: int = 13
MONTHLY_FIRST_DATA_ROW: int = 14
CHART_ANCHOR_CELL: str = "F7"
CHART_WIDTH_CM: int = 15
CHART_HEIGHT_CM: int = 11

PRINT_MARGIN_SIDE_IN: float = 0.4
PRINT_MARGIN_TOP_BOTTOM_IN: float = 0.5
PRINT_MARGIN_HEADER_FOOTER_IN: float = 0.25

CHART_STACKED_OVERLAP: int = 100
CHART_TITLE_FONT_SIZE: int = 1150
AXIS_TITLE_FONT_SIZE: int = 950

SUMMARY_TITLE_HEIGHT: float = 34.0
KPI_LABEL_HEIGHT: float = 20.0
KPI_VALUE_HEIGHT: float = 34.0
MATRIX_ROW_HEIGHT: float = 40.0
TABLE_HEADER_HEIGHT: float = 28.0
TABLE_DATA_HEIGHT: float = 20.0

MIN_COL_WIDTH: float = 10.0
MAX_COL_WIDTH: float = 60.0
COL_WIDTH_PADDING: float = 4.0
WIDTH_SAMPLE_ROWS: int = 200

COVERAGE_SCALE_LOW: float = 0.0
COVERAGE_SCALE_MID: float = 30.0
COVERAGE_SCALE_HIGH: float = 180.0

THIN_SIDE: Side = Side(style="thin", color=COLOR_BORDER)
ACCENT_SIDE: Side = Side(style="medium", color=COLOR_NAVY)
CARD_BORDER: Border = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=ACCENT_SIDE)
CELL_BORDER: Border = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _to_excel_value(value: Any) -> str | int | float | None:
    """Convert pandas/NumPy scalars to native Python values accepted by openpyxl.

    Args:
        value: Cell value from a DataFrame or Series.

    Returns:
        Native str, int, float, or None when missing/NaN.
    """
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    if pd.isna(value):
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float, str)):
        return value
    if hasattr(value, "item"):
        scalar: Any = value.item()
        if isinstance(scalar, (int, float, str)):
            return scalar
    return str(value)


def _interpolate_hex(intensity: float) -> str:
    """Interpolate a hex RGB fill color between pale blue and navy.

    Args:
        intensity: Normalized value in [0.0, 1.0].

    Returns:
        Six-character uppercase RGB hex string without '#'.
    """
    clamped: float = max(0.0, min(1.0, intensity))
    channels: list[int] = [
        int(round(light + (dark - light) * clamped))
        for light, dark in zip(MATRIX_LIGHT_RGB, MATRIX_DARK_RGB)
    ]
    return f"{channels[0]:02X}{channels[1]:02X}{channels[2]:02X}"


def _autosize_columns(
    ws: Worksheet,
    header_row: int,
    num_cols: int,
    last_row: int,
) -> None:
    """Set readable column widths based on header and sampled cell lengths.

    Args:
        ws: Target worksheet.
        header_row: Row index of table headers.
        num_cols: Number of table columns.
        last_row: Last row containing table data.
    """
    sample_end: int = min(last_row, header_row + WIDTH_SAMPLE_ROWS)
    for col_idx in range(1, num_cols + 1):
        max_len: int = 0
        for row_idx in range(header_row, sample_end + 1):
            val: Any = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        width: float = min(max(float(max_len) + COL_WIDTH_PADDING, MIN_COL_WIDTH), MAX_COL_WIDTH)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _tint_hex(hex_color: str, white_share: float) -> str:
    """Blend an RRGGBB colour with white.

    Args:
        hex_color: Colour as 'RRGGBB'.
        white_share: Fraction of white to mix in (0 = unchanged, 1 = white).

    Returns:
        Blended colour as 'RRGGBB'.
    """
    rgb: list[int] = [int(hex_color[i : i + 2], 16) for i in (0, 2, 4)]
    mixed: list[int] = [round(c + (255 - c) * white_share) for c in rgb]
    return "".join(f"{c:02X}" for c in mixed)


def _format_month_label(period_str: str, translator: Translator) -> str:
    """Convert a 'YYYY-MM' period string into a localized short month label.

    Args:
        period_str: Year-month string such as '2026-01'.
        translator: Active Translator instance.

    Returns:
        Localized short month name (e.g., 'ene' or 'Jan').
    """
    parts: list[str] = period_str.split("-")
    if len(parts) == 2 and parts[1].isdigit():
        return translator.t(f"months.m{int(parts[1]):02d}")
    return period_str


def _configure_print_layout(
    ws: Worksheet,
    fit_to_height: int = 0,
    print_title_row: int | None = None,
    print_area: str | None = None,
) -> None:
    """Configure A4 landscape print settings fitting all columns onto one page width.

    Args:
        ws: Target worksheet.
        fit_to_height: Number of pages tall (1 for single-page summary, 0 for auto).
        print_title_row: Optional 1-based row index repeated as header on every printed page.
        print_area: Optional cell range restricting the printed area (e.g., 'A1:I25').
    """
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    if ws.sheet_properties.pageSetUpPr is not None:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_to_height

    ws.page_margins.left = PRINT_MARGIN_SIDE_IN
    ws.page_margins.right = PRINT_MARGIN_SIDE_IN
    ws.page_margins.top = PRINT_MARGIN_TOP_BOTTOM_IN
    ws.page_margins.bottom = PRINT_MARGIN_TOP_BOTTOM_IN
    ws.page_margins.header = PRINT_MARGIN_HEADER_FOOTER_IN
    ws.page_margins.footer = PRINT_MARGIN_HEADER_FOOTER_IN

    if print_title_row is not None:
        ws.print_title_rows = f"{print_title_row}:{print_title_row}"
    if print_area is not None:
        ws.print_area = print_area


def _write_styled_table(
    ws: Worksheet,
    headers: list[str],
    rows: list[list[Any]],
    num_formats: dict[int, str],
    highlight_col_idx: int | None = None,
    highlight_fill: PatternFill | None = None,
    header_row: int = 1,
    freeze_col: str = "A",
) -> int:
    """Write a formatted table with navy header, zebra stripes, autofilter, and freeze panes.

    Args:
        ws: Target worksheet.
        headers: Display column headers.
        rows: Row-major data values.
        num_formats: Mapping of 1-based column index to Excel number format string.
        highlight_col_idx: Optional 1-based column index to bold and shade.
        highlight_fill: Optional fill color for the highlighted column.
        header_row: Row index where table headers begin.

    Returns:
        Row index of the last written row.
    """
    header_fill: PatternFill = PatternFill("solid", fgColor=COLOR_NAVY)
    header_font: Font = Font(name=FONT_FAMILY, bold=True, color=COLOR_WHITE, size=10)
    zebra_fill: PatternFill = PatternFill("solid", fgColor=COLOR_SLATE_BG)
    body_font: Font = Font(name=FONT_FAMILY, color=COLOR_TEXT_DARK, size=10)
    bold_font: Font = Font(name=FONT_FAMILY, bold=True, color=COLOR_TEXT_DARK, size=10)

    ws.row_dimensions[header_row].height = TABLE_HEADER_HEIGHT
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    last_row: int = header_row
    for row_offset, row_values in enumerate(rows, start=1):
        row_idx: int = header_row + row_offset
        last_row = row_idx
        ws.row_dimensions[row_idx].height = TABLE_DATA_HEIGHT
        is_zebra: bool = (row_offset % 2) == 0

        for col_idx, raw_val in enumerate(row_values, start=1):
            val = _to_excel_value(raw_val)
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = CELL_BORDER
            cell.font = body_font

            if highlight_col_idx == col_idx:
                cell.font = bold_font
                if highlight_fill is not None:
                    cell.fill = highlight_fill
            elif is_zebra:
                cell.fill = zebra_fill

            if col_idx in num_formats:
                cell.number_format = num_formats[col_idx]
                h_align: str = "left" if num_formats[col_idx] == FMT_TEXT else "right"
                cell.alignment = Alignment(horizontal=h_align, vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
    
    num_cols: int = len(headers)
    if num_cols > 0:
        last_col_letter: str = get_column_letter(num_cols)
        ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{last_row}"
        ws.freeze_panes = f"{freeze_col}{header_row + 1}"
        _autosize_columns(ws, header_row, num_cols, last_row)

    _configure_print_layout(ws, fit_to_height=0, print_title_row=header_row)
    return last_row


def _build_summary_sheet(
    ws: Worksheet,
    result: AnalysisResult,
    translator: Translator,
) -> None:
    """Populate the executive Summary sheet with KPI cards, matrix, and monthly chart.

    Args:
        ws: Summary worksheet.
        result: Complete AnalysisResult bundle.
        translator: Active Translator instance.
    """
    if ws.views.sheetView:
        ws.views.sheetView[0].showGridLines = False

    for col_idx, width in SUMMARY_COL_WIDTHS.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    date_str: str = result.as_of_date.strftime("%d/%m/%Y")
    ws.merge_cells(start_row=TITLE_ROW, start_column=1, end_row=TITLE_ROW, end_column=SUMMARY_LAST_COL)
    title_cell = ws.cell(
        row=TITLE_ROW,
        column=1,
        value=translator.t("notifications.title", date=date_str),
    )
    title_cell.fill = PatternFill("solid", fgColor=COLOR_NAVY)
    title_cell.font = Font(name=FONT_FAMILY, bold=True, color=COLOR_WHITE, size=14)
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[TITLE_ROW].height = SUMMARY_TITLE_HEIGHT

    # Four KPI cards spanning columns A:H (2 columns per card)
    kpis = result.kpis
    kpi_specs: list[tuple[str, float | int, str, str]] = [
        (translator.t("kpi.revenue"), kpis.total_revenue, FMT_EUR_INT, COLOR_NAVY),
        (translator.t("kpi.margin_pct"), kpis.gross_margin_pct, FMT_PCT, COLOR_BLUE_MID),
        (translator.t("kpi.dead_stock_eur"), kpis.dead_stock_value, FMT_EUR_INT, COLOR_LIQUIDATE_FG),
        (translator.t("kpi.reorder_count"), kpis.reorder_count, FMT_INT, COLOR_REORDER_FG),
    ]
    ws.row_dimensions[KPI_LABEL_ROW].height = KPI_LABEL_HEIGHT
    ws.row_dimensions[KPI_VALUE_ROW].height = KPI_VALUE_HEIGHT
    card_fill: PatternFill = PatternFill("solid", fgColor=COLOR_SLATE_BG)

    for (col_start, col_end), (label, value, num_fmt, value_color) in zip(KPI_COL_SPANS, kpi_specs):
        ws.merge_cells(
            start_row=KPI_LABEL_ROW, start_column=col_start, end_row=KPI_LABEL_ROW, end_column=col_end
        )
        ws.merge_cells(
            start_row=KPI_VALUE_ROW, start_column=col_start, end_row=KPI_VALUE_ROW, end_column=col_end
        )
        for r_idx in (KPI_LABEL_ROW, KPI_VALUE_ROW):
            for c_idx in (col_start, col_end):
                bg_cell = ws.cell(row=r_idx, column=c_idx)
                bg_cell.fill = card_fill
                bg_cell.border = CARD_BORDER if r_idx == KPI_VALUE_ROW else Border(
                    left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE
                )

        label_cell = ws.cell(row=KPI_LABEL_ROW, column=col_start, value=label)
        label_cell.font = Font(name=FONT_FAMILY, bold=True, color=COLOR_TEXT_MUTED, size=10)
        label_cell.alignment = Alignment(horizontal="center", vertical="center")

        value_cell = ws.cell(row=KPI_VALUE_ROW, column=col_start, value=value)
        value_cell.number_format = num_fmt
        value_cell.font = Font(name=FONT_FAMILY, bold=True, color=value_color, size=16)
        value_cell.alignment = Alignment(horizontal="center", vertical="center")

    # ABC x XYZ 3x3 Matrix
    ws.merge_cells(
        start_row=MATRIX_TITLE_ROW, start_column=1, end_row=MATRIX_TITLE_ROW, end_column=4
    )
    m_title = ws.cell(
        row=MATRIX_TITLE_ROW,
        column=1,
        value=translator.t("charts.matrix_title"),
    )
    m_title.font = Font(name=FONT_FAMILY, bold=True, color=COLOR_TEXT_DARK, size=11)
    m_title.alignment = Alignment(horizontal="left", vertical="center")

    header_fill: PatternFill = PatternFill("solid", fgColor=COLOR_NAVY)
    header_font: Font = Font(name=FONT_FAMILY, bold=True, color=COLOR_WHITE, size=10)
    corner = ws.cell(row=MATRIX_HEADER_ROW, column=1, value="ABC / XYZ")
    corner.fill = header_fill
    corner.font = header_font
    corner.border = CELL_BORDER
    corner.alignment = Alignment(horizontal="center", vertical="center")

    for c_offset, xyz_label in enumerate(XYZ_CLASSES, start=2):
        cell = ws.cell(row=MATRIX_HEADER_ROW, column=c_offset, value=xyz_label)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    max_pct: float = float(result.matrix_revenue_pct.to_numpy().max()) if not result.matrix_revenue_pct.empty else ZERO_FLOAT
    for r_offset, abc_label in enumerate(ABC_CLASSES):
        row_idx: int = MATRIX_FIRST_DATA_ROW + r_offset
        ws.row_dimensions[row_idx].height = MATRIX_ROW_HEIGHT
        row_hdr = ws.cell(row=row_idx, column=1, value=abc_label)
        row_hdr.fill = header_fill
        row_hdr.font = header_font
        row_hdr.border = CELL_BORDER
        row_hdr.alignment = Alignment(horizontal="center", vertical="center")
        
        for c_offset, xyz_label in enumerate(XYZ_CLASSES, start=2):
            raw_count: Any = result.matrix_counts.loc[abc_label, xyz_label]
            raw_pct: Any = result.matrix_revenue_pct.loc[abc_label, xyz_label]
            sku_count: int = int(raw_count)
            rev_pct: float = float(raw_pct)
            intensity: float = (rev_pct / max_pct) if max_pct > ZERO_FLOAT else ZERO_FLOAT
            fill_hex: str = _interpolate_hex(intensity)
            text_color: str = (
                COLOR_WHITE if intensity > MATRIX_WHITE_TEXT_THRESHOLD else COLOR_TEXT_DARK
            )

            cell = ws.cell(
                row=row_idx,
                column=c_offset,
                value=f"{sku_count} SKU\n{rev_pct:.1f}%",
            )
            cell.fill = PatternFill("solid", fgColor=fill_hex)
            cell.font = Font(name=FONT_FAMILY, bold=True, color=text_color, size=10)
            cell.border = CELL_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Monthly revenue table feeding the stacked bar chart
    month_headers: list[str] = [translator.t("charts.month_axis"), *ABC_CLASSES]
    ws.row_dimensions[MONTHLY_HEADER_ROW].height = TABLE_HEADER_HEIGHT
    for col_idx, hdr in enumerate(month_headers, start=1):
        h_cell = ws.cell(row=MONTHLY_HEADER_ROW, column=col_idx, value=hdr)
        h_cell.fill = header_fill
        h_cell.font = header_font
        h_cell.border = CELL_BORDER
        h_cell.alignment = Alignment(horizontal="center", vertical="center")

    monthly_df: pd.DataFrame = result.monthly_revenue
    monthly_last_row: int = MONTHLY_HEADER_ROW
    partial_idx: int | None = None
    for r_offset, (period_str, row_data) in enumerate(monthly_df.iterrows()):
        row_idx = MONTHLY_FIRST_DATA_ROW + r_offset
        monthly_last_row = row_idx
        ws.row_dimensions[row_idx].height = TABLE_DATA_HEIGHT
        
        is_partial: bool = str(period_str) == result.partial_month
        month_label: str = _format_month_label(str(period_str), translator)
        if is_partial:
            partial_idx = r_offset
            month_label += PARTIAL_MONTH_MARK
        row_font: Font = Font(
            name=FONT_FAMILY,
            color=COLOR_TEXT_MUTED if is_partial else COLOR_TEXT_DARK,
            size=9,
            italic=is_partial,
        )
        m_cell = ws.cell(row=row_idx, column=1, value=month_label)
        m_cell.font = row_font
        m_cell.border = CELL_BORDER
        m_cell.alignment = Alignment(horizontal="center", vertical="center")

        for c_offset, abc_label in enumerate(ABC_CLASSES, start=2):
            v_cell = ws.cell(
                row=row_idx,
                column=c_offset,
                value=_to_excel_value(round(float(row_data[abc_label]), 2)),
            )
            v_cell.font = row_font
            v_cell.number_format = FMT_EUR_INT
            v_cell.border = CELL_BORDER
            v_cell.alignment = Alignment(horizontal="right", vertical="center")

    # Stacked bar chart: Monthly revenue by ABC class
    chart: BarChart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.overlap = CHART_STACKED_OVERLAP
    
    chart.title = _build_chart_title(
        translator.t("charts.monthly_revenue_title"),
        font_size=CHART_TITLE_FONT_SIZE,
        bold=True,
    )
    chart.x_axis.axPos = "b"
    chart.y_axis.axPos = "l"
    chart.x_axis.tickLblPos = "nextTo"
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.numFmt = NumFmt(formatCode=FMT_INT, sourceLinked=False)
    chart.x_axis.title = _build_chart_title(
        translator.t("charts.month_axis"),
        font_size=AXIS_TITLE_FONT_SIZE,
    )
    chart.y_axis.title = _build_chart_title(
        translator.t("charts.revenue_axis"),
        font_size=AXIS_TITLE_FONT_SIZE,
    )
    
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if chart.legend is not None:
        chart.legend.position = "t"
        chart.legend.overlay = False
    chart.width = CHART_WIDTH_CM
    chart.height = CHART_HEIGHT_CM    
    
    data_ref: Reference = Reference(
        ws,
        min_col=2,
        min_row=MONTHLY_HEADER_ROW,
        max_col=1 + len(ABC_CLASSES),
        max_row=monthly_last_row,
    )
    cats_ref: Reference = Reference(
        ws,
        min_col=1,
        min_row=MONTHLY_FIRST_DATA_ROW,
        max_row=monthly_last_row,
    )
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    for idx, series in enumerate(chart.series):
        if idx < len(ABC_SERIES_COLORS) and series.graphicalProperties is not None:
            series.graphicalProperties.solidFill = ABC_SERIES_COLORS[idx]
            if partial_idx is not None:
                # Lighter bar for the month in progress
                point: DataPoint = DataPoint(idx=partial_idx)
                point.graphicalProperties = GraphicalProperties(
                    solidFill=_tint_hex(ABC_SERIES_COLORS[idx], PARTIAL_MONTH_TINT)
                )
                series.dPt.append(point)

    ws.add_chart(chart, CHART_ANCHOR_CELL)

    summary_last_row: int = monthly_last_row
    if result.partial_month is not None and result.partial_month_days is not None:
        note_row: int = monthly_last_row + 1
        days_done, days_total = result.partial_month_days
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=1 + len(ABC_CLASSES))
        note_cell = ws.cell(
            row=note_row,
            column=1,
            value=translator.t(
                "charts.partial_month_note",
                month=_format_month_label(result.partial_month, translator),
                date=result.as_of_date.strftime("%d/%m/%Y"),
                days=days_done,
                total=days_total,
                xyz_months=result.xyz_months_used,
            ),
        )
        note_cell.font = Font(name=FONT_FAMILY, color=COLOR_TEXT_MUTED, size=8, italic=True)
        note_cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[note_row].height = 36
        summary_last_row = note_row

    summary_area: str = f"A1:{get_column_letter(SUMMARY_LAST_COL)}{summary_last_row}"
    _configure_print_layout(ws, fit_to_height=1, print_area=summary_area)


def _build_chart_title(text: str, font_size: int, bold: bool = False) -> Title:
    """Create a non-overlapping openpyxl chart or axis title.

    Args:
        text: Display title text.
        font_size: Font size in hundredths of a point (e.g., 1150 = 11.5pt).
        bold: Whether to render the title in bold.

    Returns:
        Configured Title object with overlay disabled.
    """
    return Title(
        tx=ChartText(
            rich=RichText(
                p=[
                    Paragraph(
                        pPr=ParagraphProperties(
                            defRPr=CharacterProperties(sz=font_size, b=bold)
                        ),
                        r=[RegularTextRun(t=text)],
                    )
                ]
            )
        ),
        overlay=False,
    )


def _build_reorder_sheet(
    ws: Worksheet,
    reorder_df: pd.DataFrame,
    translator: Translator,
) -> None:
    """Populate the Reorder Now action sheet sorted by urgency.

    Args:
        ws: Reorder worksheet.
        reorder_df: Filtered reorder DataFrame.
        translator: Active Translator instance.
    """
    headers: list[str] = [
        translator.t("columns.sku"),
        translator.t("columns.description"),
        translator.t("columns.abc_xyz"),
        translator.t("columns.coverage_days"),
        translator.t("columns.lead_time_days"),
        translator.t("columns.safety_stock_days"),
        translator.t("columns.stock_units"),
        translator.t("columns.reorder_point"),
        translator.t("columns.suggested_order"),
        translator.t("columns.supplier"),
    ]
    rows: list[list[Any]] = [
        [
            row["sku"],
            row["description"],
            row["abc_xyz"],
            row["coverage_days"],
            row["lead_time_days"],
            row["safety_stock_days"],
            row["stock_units"],
            row["reorder_point"],
            row["suggested_order"],
            row["supplier"],
        ]
        for _, row in reorder_df.iterrows()
    ]
    num_formats: dict[int, str] = {
        1: FMT_TEXT,
        4: FMT_DEC_1,
        5: FMT_INT,
        6: FMT_INT,
        7: FMT_INT,
        8: FMT_DEC_1,
        9: FMT_INT,
    }
    _write_styled_table(
        ws,
        headers=headers,
        rows=rows,
        num_formats=num_formats,
        highlight_col_idx=9,
        highlight_fill=PatternFill("solid", fgColor=COLOR_BLUE_SOFT),
    )


def _build_liquidate_sheet(
    ws: Worksheet,
    liquidate_df: pd.DataFrame,
    translator: Translator,
) -> None:
    """Populate the Liquidate dead-stock action sheet sorted by frozen capital.

    Args:
        ws: Liquidate worksheet.
        liquidate_df: Filtered liquidate DataFrame.
        translator: Active Translator instance.
    """
    headers: list[str] = [
        translator.t("columns.sku"),
        translator.t("columns.description"),
        translator.t("columns.abc_xyz"),
        translator.t("columns.days_without_sales"),
        translator.t("columns.stock_units"),
        translator.t("columns.unit_cost"),
        translator.t("columns.frozen_capital"),
    ]
    rows: list[list[Any]] = [
        [
            row["sku"],
            row["description"],
            row["abc_xyz"],
            row["days_without_sales"],
            row["stock_units"],
            row["unit_cost"],
            row["frozen_capital"],
        ]
        for _, row in liquidate_df.iterrows()
    ]
    num_formats: dict[int, str] = {
        1: FMT_TEXT,
        4: FMT_INT,
        5: FMT_INT,
        6: FMT_EUR_DEC,
        7: FMT_EUR_DEC,
    }
    _write_styled_table(
        ws,
        headers=headers,
        rows=rows,
        num_formats=num_formats,
        highlight_col_idx=7,
        highlight_fill=PatternFill("solid", fgColor=COLOR_LIQUIDATE_BG),
    )


def _build_detail_sheet(
    ws: Worksheet,
    detail_df: pd.DataFrame,
    translator: Translator,
) -> None:
    """Populate the full SKU Detail sheet with conditional formatting.

    Args:
        ws: SKU Detail worksheet.
        detail_df: Complete SKU analytics DataFrame.
        translator: Active Translator instance.
    """
    headers: list[str] = [
        translator.t("columns.sku"),
        translator.t("columns.description"),
        translator.t("columns.family"),
        translator.t("columns.abc_class"),
        translator.t("columns.xyz_class"),
        translator.t("columns.abc_xyz"),
        translator.t("columns.revenue"),
        translator.t("columns.margin"),
        translator.t("columns.margin_pct"),
        translator.t("columns.stock_units"),
        translator.t("columns.avg_daily_sales"),
        translator.t("columns.coverage_days"),
        translator.t("columns.lead_time_days"),
        translator.t("columns.safety_stock_days"),
        translator.t("columns.reorder_point"),
        translator.t("columns.suggested_order"),
        translator.t("columns.days_without_sales"),
        translator.t("columns.unit_cost"),
        translator.t("columns.frozen_capital"),
        translator.t("columns.supplier"),
        translator.t("columns.status"),
    ]
    rows: list[list[Any]] = [
        [
            row["sku"],
            row["description"],
            row["family"],
            row["abc_class"],
            row["xyz_class"],
            row["abc_xyz"],
            row["revenue"],
            row["margin"],
            row["margin_pct"],
            row["stock_units"],
            row["avg_daily_sales"],
            row["coverage_days"],
            row["lead_time_days"],
            row["safety_stock_days"],
            row["reorder_point"],
            row["suggested_order"],
            row["days_without_sales"],
            row["unit_cost"],
            row["frozen_capital"],
            row["supplier"],
            translator.t(f"statuses.{row['status']}"),
        ]
        for _, row in detail_df.iterrows()
    ]
    num_formats: dict[int, str] = {
        1: FMT_TEXT,
        7: FMT_EUR_DEC,
        8: FMT_EUR_DEC,
        9: FMT_PCT,
        10: FMT_INT,
        11: FMT_DEC_1,
        12: FMT_DEC_1,
        13: FMT_INT,
        14: FMT_INT,
        15: FMT_DEC_1,
        16: FMT_INT,
        17: FMT_INT,
        18: FMT_EUR_DEC,
        19: FMT_EUR_DEC,
    }

    last_row: int = _write_styled_table(
        ws,
        headers=headers,
        rows=rows,
        num_formats=num_formats,
        freeze_col="B",
    )
    
    if last_row >= 2:
        coverage_range: str = f"L2:L{last_row}"
        ws.conditional_formatting.add(
            coverage_range,
            ColorScaleRule(
                start_type="num",
                start_value=COVERAGE_SCALE_LOW,
                start_color=COLOR_SCALE_LOW,
                mid_type="num",
                mid_value=COVERAGE_SCALE_MID,
                mid_color=COLOR_SCALE_MID,
                end_type="num",
                end_value=COVERAGE_SCALE_HIGH,
                end_color=COLOR_SCALE_HIGH,
            ),
        )

        status_col_letter: str = get_column_letter(len(headers))
        status_range: str = f"{status_col_letter}2:{status_col_letter}{last_row}"
        status_styles: list[tuple[str, str, str]] = [
            (STATUS_REORDER, COLOR_REORDER_BG, COLOR_REORDER_FG),
            (STATUS_LIQUIDATE, COLOR_LIQUIDATE_BG, COLOR_LIQUIDATE_FG),
            (STATUS_OVERSTOCK, COLOR_OVERSTOCK_BG, COLOR_OVERSTOCK_FG),
            (STATUS_OK, COLOR_OK_BG, COLOR_OK_FG),
        ]
        for status_key, bg_hex, fg_hex in status_styles:
            label: str = translator.t(f"statuses.{status_key}")
            ws.conditional_formatting.add(
                status_range,
                CellIsRule(
                    operator="equal",
                    formula=[f'"{label}"'],
                    fill=PatternFill("solid", fgColor=bg_hex),
                    font=Font(name=FONT_FAMILY, bold=True, color=fg_hex, size=10),
                ),
            )


def _build_quality_sheet(
    ws: Worksheet,
    quality_log: QualityLog,
    translator: Translator,
) -> None:
    """Populate the Data Quality audit sheet with summary banner and issue log.

    Args:
        ws: Data Quality worksheet.
        quality_log: Collected QualityLog instance.
        translator: Active Translator instance.
    """
    quality_df: pd.DataFrame = quality_log.to_dataframe(translator)
    headers: list[str] = list(quality_df.columns)
    num_cols: int = len(headers)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    banner = ws.cell(
        row=1,
        column=1,
        value=translator.t(
            "notifications.quality_line",
            corrected=quality_log.total_corrected,
            converted=quality_log.total_converted,
            discarded=quality_log.total_discarded,
        ),
    )
    banner.fill = PatternFill("solid", fgColor=COLOR_SLATE_BG)
    banner.font = Font(name=FONT_FAMILY, bold=True, color=COLOR_NAVY, size=11)
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    banner.border = CARD_BORDER
    ws.row_dimensions[1].height = SUMMARY_TITLE_HEIGHT

    rows: list[list[Any]] = [list(row) for row in quality_df.itertuples(index=False, name=None)]
    _write_styled_table(
        ws,
        headers=headers,
        rows=rows,
        num_formats={4: FMT_INT},
        header_row=3,
    )


def build_excel_report(
    result: AnalysisResult,
    quality_log: QualityLog,
    translator: Translator,
    output_dir: Path,
) -> Path:
    """Generate and save the formatted Excel stock report.

    Args:
        result: Complete AnalysisResult bundle.
        quality_log: Data quality audit log.
        translator: Active Translator instance.
        output_dir: Directory where the XLSX report will be saved.

    Returns:
        Path to the saved XLSX file.

    Raises:
        UserFacingError: If the target file is locked by another application.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path: Path = output_dir / f"stock_report_{result.as_of_date.isoformat()}.xlsx"

    workbook: Workbook = Workbook()
    summary_ws = workbook.active
    if summary_ws is None:
        raise RuntimeError("Workbook did not initialize an active worksheet.")

    summary_ws.title = translator.t("sheets.summary")
    reorder_ws = workbook.create_sheet(title=translator.t("sheets.reorder"))
    liquidate_ws = workbook.create_sheet(title=translator.t("sheets.liquidate"))
    detail_ws = workbook.create_sheet(title=translator.t("sheets.sku_detail"))
    quality_ws = workbook.create_sheet(title=translator.t("sheets.data_quality"))

    _build_summary_sheet(summary_ws, result, translator)
    _build_reorder_sheet(reorder_ws, result.reorder, translator)
    _build_liquidate_sheet(liquidate_ws, result.liquidate, translator)
    _build_detail_sheet(detail_ws, result.sku_detail, translator)
    _build_quality_sheet(quality_ws, quality_log, translator)

    try:
        workbook.save(output_path)
    except PermissionError as exc:
        raise UserFacingError(translator.t("errors.file_locked", path=str(output_path))) from exc

    return output_path