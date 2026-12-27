"""Generate the PNG executive summary and deliver reports via Telegram or SMTP."""

from __future__ import annotations

import os
import smtplib
from email.message import EmailMessage
from pathlib import Path

import numpy as np
import requests
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.patches import FancyBboxPatch, Rectangle
from matplotlib.ticker import FuncFormatter

from stock_report.constants import ABC_CLASSES, XYZ_CLASSES, ZERO_FLOAT
from stock_report.i18n import Translator
from stock_report.models import AnalysisResult, UserFacingError
from stock_report.quality import QualityLog

# PNG visual constants
PNG_WIDTH_INCHES: float = 12.0
PNG_HEIGHT_INCHES: float = 6.8
PNG_DPI: int = 140

COLOR_NAVY: str = "#1E3A5F"
COLOR_BLUE_MID: str = "#3B82F6"
COLOR_BLUE_LIGHT: str = "#93C5FD"
COLOR_BG: str = "#FFFFFF"
COLOR_CARD_BG: str = "#F1F5F9"
COLOR_BORDER: str = "#CBD5E1"
COLOR_TEXT_DARK: str = "#0F172A"
COLOR_TEXT_MUTED: str = "#475569"
COLOR_ALERT_AMBER: str = "#92400E"
COLOR_ALERT_RED: str = "#991B1B"

ABC_BAR_COLORS: tuple[str, ...] = (COLOR_NAVY, COLOR_BLUE_MID, COLOR_BLUE_LIGHT)
WHITE_TEXT_THRESHOLD: float = 0.55

# Delivery constants
TELEGRAM_API_BASE: str = "https://api.telegram.org"
TELEGRAM_MAX_CAPTION_LENGTH: int = 1024
HTTP_TIMEOUT_SECONDS: int = 20
SMTP_TIMEOUT_SECONDS: int = 20
XLSX_MIME_MAIN: str = "application"
XLSX_MIME_SUB: str = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _format_int_amount(value: float, locale: str) -> str:
    """Format an integer currency amount using locale-appropriate thousands separator.

    Args:
        value: Numeric value to format.
        locale: Active locale code ('es' uses '.', 'en' uses ',').

    Returns:
        Formatted integer string.
    """
    formatted: str = f"{value:,.0f}"
    return formatted.replace(",", ".") if locale == "es" else formatted


def _format_revenue_tick(value: float, _pos: float) -> str:
    """Format Y-axis revenue ticks in compact k/M units without scientific notation."""
    if abs(value) >= 1_000_000.0:
        return f"{value / 1_000_000.0:.1f}M"
    if abs(value) >= 1_000.0:
        return f"{value / 1_000.0:.0f}k"
    return f"{value:.0f}"


PARTIAL_BAR_ALPHA: float = 0.45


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


def format_summary_message(
    result: AnalysisResult,
    quality_log: QualityLog,
    translator: Translator,
) -> str:
    """Build the short localized notification text for Telegram or email.

    Args:
        result: Complete AnalysisResult bundle.
        quality_log: Data quality audit log.
        translator: Active Translator instance.

    Returns:
        Multi-line localized summary message.
    """
    date_str: str = result.as_of_date.strftime("%d/%m/%Y")
    amount_str: str = _format_int_amount(result.kpis.dead_stock_value, translator.locale)

    lines: list[str] = [
        f"\U0001F4E6 {translator.t('notifications.title', date=date_str)}",
        translator.t(
            "notifications.reorder_line",
            total=result.kpis.reorder_count,
            class_a=result.kpis.reorder_class_a_count,
        ),
        translator.t(
            "notifications.dead_stock_line",
            total=result.kpis.dead_stock_count,
            amount=amount_str,
        ),
        translator.t("notifications.overstock_line", total=result.kpis.overstock_count),
        translator.t(
            "notifications.quality_line",
            corrected=quality_log.total_corrected,
            converted=quality_log.total_converted,
            discarded=quality_log.total_discarded,
        ),
    ]
    return "\n".join(lines)


def render_summary_png(
    result: AnalysisResult,
    quality_log: QualityLog,
    translator: Translator,
    output_dir: Path,
) -> Path:
    """Render a headless PNG dashboard containing KPI cards, ABCxXYZ matrix, and chart.

    Args:
        result: Complete AnalysisResult bundle.
        quality_log: Data quality audit log.
        translator: Active Translator instance.
        output_dir: Directory where the PNG summary will be saved.

    Returns:
        Path to the saved PNG image.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path: Path = output_dir / f"stock_summary_{result.as_of_date.isoformat()}.png"

    fig: Figure = Figure(figsize=(PNG_WIDTH_INCHES, PNG_HEIGHT_INCHES), dpi=PNG_DPI)
    fig.set_facecolor(COLOR_BG)
    FigureCanvasAgg(fig)

    # Full-figure overlay axes for header banner, KPI cards, and footer
    bg_ax = fig.add_axes((0.0, 0.0, 1.0, 1.0))
    bg_ax.set_xlim(0.0, 1.0)
    bg_ax.set_ylim(0.0, 1.0)
    bg_ax.axis("off")

    date_str: str = result.as_of_date.strftime("%d/%m/%Y")
    bg_ax.add_patch(Rectangle((0.0, 0.87), 1.0, 0.13, facecolor=COLOR_NAVY, edgecolor="none"))
    bg_ax.text(
        0.03,
        0.935,
        translator.t("notifications.title", date=date_str),
        color="#FFFFFF",
        fontsize=18,
        fontweight="bold",
        va="center",
        ha="left",
    )

    # Four KPI cards
    kpis = result.kpis
    card_specs: list[tuple[str, str, str]] = [
        (
            translator.t("kpi.revenue"),
            f"{_format_int_amount(kpis.total_revenue, translator.locale)} €",
            COLOR_NAVY,
        ),
        (
            translator.t("kpi.margin_pct"),
            f"{kpis.gross_margin_pct:.1f}%",
            COLOR_BLUE_MID,
        ),
        (
            translator.t("kpi.dead_stock_eur"),
            f"{_format_int_amount(kpis.dead_stock_value, translator.locale)} €",
            COLOR_ALERT_AMBER,
        ),
        (
            translator.t("kpi.reorder_count"),
            f"{kpis.reorder_count}",
            COLOR_ALERT_RED,
        ),
    ]
    card_width: float = 0.22
    card_gap: float = 0.02
    card_bottom: float = 0.67
    card_height: float = 0.155

    for idx, (label, val_text, accent_color) in enumerate(card_specs):
        x_left: float = 0.03 + idx * (card_width + card_gap)
        card_patch: FancyBboxPatch = FancyBboxPatch(
            (x_left, card_bottom),
            card_width,
            card_height,
            boxstyle="round,pad=0.004,rounding_size=0.012",
            facecolor=COLOR_CARD_BG,
            edgecolor=COLOR_BORDER,
            linewidth=1.0,
        )
        bg_ax.add_patch(card_patch)
        accent_bar: Rectangle = Rectangle(
            (x_left - 0.01, card_bottom + card_height - 0.010),
            card_width + 0.02,
            0.020,
            facecolor=accent_color,
            edgecolor="none",
        )
        accent_bar.set_clip_path(card_patch)
        bg_ax.add_patch(accent_bar)
        bg_ax.text(
            x_left + card_width / 2.0,
            card_bottom + 0.098,
            label,
            color=COLOR_TEXT_MUTED,
            fontsize=10,
            fontweight="bold",
            ha="center",
            va="center",
        )
        bg_ax.text(
            x_left + card_width / 2.0,
            card_bottom + 0.042,
            val_text,
            color=accent_color,
            fontsize=20,
            fontweight="bold",
            ha="center",
            va="center",
        )
    
    # Section labels well above both axes
    bg_ax.text(
        0.055,
        0.605,
        translator.t("charts.matrix_title"),
        color=COLOR_TEXT_DARK,
        fontsize=11,
        fontweight="bold",
        ha="left",
        va="center",
    )
    
    bg_ax.text(
        0.50,
        0.605,
        translator.t("charts.monthly_revenue_title"),
        color=COLOR_TEXT_DARK,
        fontsize=11,
        fontweight="bold",
        ha="left",
        va="center",
    )

    # 3x3 ABC x XYZ Heatmap (right edge at 0.385 -> generous gap to chart at 0.50)
    ax_matrix = fig.add_axes((0.055, 0.14, 0.33, 0.39))
    
    pct_grid: np.ndarray = result.matrix_revenue_pct.to_numpy(dtype=float)
    max_pct: float = float(pct_grid.max()) if pct_grid.size > 0 else ZERO_FLOAT
    vmax: float = max_pct if max_pct > ZERO_FLOAT else 1.0

    ax_matrix.imshow(pct_grid, cmap="Blues", aspect="auto", vmin=0.0, vmax=vmax)
    ax_matrix.set_xticks(range(len(XYZ_CLASSES)))
    ax_matrix.set_xticklabels(list(XYZ_CLASSES), fontsize=11, fontweight="bold", color=COLOR_NAVY)
    ax_matrix.set_yticks(range(len(ABC_CLASSES)))
    ax_matrix.set_yticklabels(list(ABC_CLASSES), fontsize=11, fontweight="bold", color=COLOR_NAVY)
    ax_matrix.xaxis.tick_top()
    ax_matrix.tick_params(axis="x", pad=4)
    
    counts_grid: np.ndarray = result.matrix_counts.to_numpy(dtype=int)
    for r_idx in range(len(ABC_CLASSES)):
        for c_idx in range(len(XYZ_CLASSES)):
            sku_count: int = int(counts_grid[r_idx, c_idx])
            rev_pct: float = float(pct_grid[r_idx, c_idx])
            norm_val: float = rev_pct / vmax
            txt_color: str = "#FFFFFF" if norm_val > WHITE_TEXT_THRESHOLD else COLOR_TEXT_DARK
            ax_matrix.text(
                c_idx,
                r_idx,
                f"{sku_count} SKU\n{rev_pct:.1f}%",
                ha="center",
                va="center",
                fontsize=10,
                fontweight="bold",
                color=txt_color,
            )

    for spine in ax_matrix.spines.values():
        spine.set_edgecolor(COLOR_BORDER)

    # Stacked bar chart (left=0.50 -> generous gap from matrix right edge 0.385)
    ax_chart = fig.add_axes((0.50, 0.14, 0.47, 0.39))
    ax_chart.yaxis.set_major_formatter(FuncFormatter(_format_revenue_tick))
    
    monthly_df = result.monthly_revenue
    x_pos: np.ndarray = np.arange(len(monthly_df.index))
    bottom_vals: np.ndarray = np.zeros(len(monthly_df.index), dtype=float)

    period_labels: list[str] = [str(p) for p in monthly_df.index]
    partial_idx: int | None = (
        period_labels.index(result.partial_month)
        if result.partial_month in period_labels
        else None
    )
    for idx, abc_label in enumerate(ABC_CLASSES):
        heights: np.ndarray = monthly_df[abc_label].to_numpy(dtype=float)
        bars = ax_chart.bar(
            x_pos,
            heights,
            bottom=bottom_vals,
            color=ABC_BAR_COLORS[idx],
            label=abc_label,
            width=0.68,
        )
        if partial_idx is not None:
            # Month in progress: faded and hatched so it is not read as a demand drop
            bars[partial_idx].set_alpha(PARTIAL_BAR_ALPHA)
            bars[partial_idx].set_hatch("///")
            bars[partial_idx].set_edgecolor("#FFFFFF")
        bottom_vals = bottom_vals + heights

    month_labels: list[str] = [_format_month_label(p, translator) for p in period_labels]
    if partial_idx is not None:
        month_labels[partial_idx] += "*"
    ax_chart.set_xticks(x_pos)
    ax_chart.set_xticklabels(month_labels, fontsize=8.5, color=COLOR_TEXT_MUTED)
    
    ax_chart.tick_params(axis="y", labelsize=8, colors=COLOR_TEXT_MUTED, pad=5)
    ax_chart.set_ylabel(
        translator.t("charts.revenue_axis"),
        fontsize=9,
        color=COLOR_TEXT_MUTED,
        labelpad=10,
    )
    ax_chart.grid(axis="y", linestyle="--", alpha=0.35, color=COLOR_BORDER)
    ax_chart.set_axisbelow(True)
    ax_chart.spines["top"].set_visible(False)
    ax_chart.spines["right"].set_visible(False)
    ax_chart.spines["left"].set_color(COLOR_BORDER)
    ax_chart.spines["bottom"].set_color(COLOR_BORDER)
    ax_chart.legend(frameon=False, ncol=3, loc="lower right", bbox_to_anchor=(1.0, 1.01), fontsize=9)
    
    if result.partial_month is not None and result.partial_month_days is not None:
        days_done, days_total = result.partial_month_days
        bg_ax.text(
            0.97,
            0.085,
            translator.t(
                "charts.partial_month_note",
                month=_format_month_label(result.partial_month, translator),
                date=result.as_of_date.strftime("%d/%m/%Y"),
                days=days_done,
                total=days_total,
                xyz_months=result.xyz_months_used,
            ),
            color=COLOR_TEXT_MUTED,
            fontsize=8.5,
            style="italic",
            ha="right",
            va="center",
        )

    # Data quality footer
    bg_ax.text(
        0.5,
        0.04,
        translator.t(
            "notifications.quality_line",
            corrected=quality_log.total_corrected,
            converted=quality_log.total_converted,
            discarded=quality_log.total_discarded,
        ),
        color=COLOR_TEXT_MUTED,
        fontsize=10,
        ha="center",
        va="center",
    )

    fig.savefig(str(output_path), dpi=PNG_DPI, facecolor=COLOR_BG)
    return output_path


def _require_env_vars(var_names: tuple[str, ...], translator: Translator) -> dict[str, str]:
    """Read required environment variables or raise a localized UserFacingError.

    Args:
        var_names: Required environment variable names.
        translator: Active Translator instance.

    Returns:
        Dictionary mapping variable names to non-empty string values.

    Raises:
        UserFacingError: If any variable is missing or blank.
    """
    values: dict[str, str] = {}
    missing: list[str] = []
    for name in var_names:
        val: str = os.getenv(name, "").strip()
        if not val:
            missing.append(name)
        else:
            values[name] = val
    if missing:
        raise UserFacingError(translator.t("errors.missing_env", vars=", ".join(missing)))
    return values


def send_telegram(
    image_path: Path,
    message: str,
    translator: Translator,
    timeout_seconds: int = HTTP_TIMEOUT_SECONDS,
) -> None:
    """Send the PNG summary and caption to Telegram via Bot API using requests.

    Args:
        image_path: Path to the PNG summary image.
        message: Summary text caption.
        translator: Active Translator instance.
        timeout_seconds: HTTP request timeout in seconds.

    Raises:
        UserFacingError: On missing credentials or delivery failure.
    """
    env: dict[str, str] = _require_env_vars(("TELEGRAM_BOT_TOKEN", "TELEGRAM_CHAT_ID"), translator)
    url: str = f"{TELEGRAM_API_BASE}/bot{env['TELEGRAM_BOT_TOKEN']}/sendPhoto"
    caption: str = message[:TELEGRAM_MAX_CAPTION_LENGTH]

    try:
        with image_path.open("rb") as photo_handle:
            response: requests.Response = requests.post(
                url,
                data={"chat_id": env["TELEGRAM_CHAT_ID"], "caption": caption},
                files={"photo": photo_handle},
                timeout=timeout_seconds,
            )
            response.raise_for_status()
    except requests.RequestException as exc:
        # Never expose the full bot URL containing the token in error messages
        raise UserFacingError(
            translator.t("errors.telegram_failed", error=type(exc).__name__)
        ) from exc


def send_email(
    image_path: Path,
    excel_path: Path,
    subject: str,
    message: str,
    translator: Translator,
    timeout_seconds: int = SMTP_TIMEOUT_SECONDS,
) -> None:
    """Send the stock report (PNG summary + Excel workbook) via SMTP with STARTTLS.

    Args:
        image_path: Path to the PNG summary image.
        excel_path: Path to the XLSX report workbook.
        subject: Email subject line.
        message: Plain-text email body.
        translator: Active Translator instance.
        timeout_seconds: SMTP connection timeout in seconds.

    Raises:
        UserFacingError: On missing/invalid credentials or SMTP failure.
    """
    required: tuple[str, ...] = (
        "SMTP_HOST",
        "SMTP_PORT",
        "SMTP_USER",
        "SMTP_PASSWORD",
        "SMTP_FROM",
        "SMTP_TO",
    )
    env: dict[str, str] = _require_env_vars(required, translator)
    
    try:
        port: int = int(env["SMTP_PORT"])
    except ValueError as exc:
        raise UserFacingError(
            translator.t("errors.invalid_smtp_port", value=env["SMTP_PORT"])
        ) from exc
    
    email_msg: EmailMessage = EmailMessage()
    email_msg["Subject"] = subject
    email_msg["From"] = env["SMTP_FROM"]
    email_msg["To"] = env["SMTP_TO"]
    email_msg.set_content(message)

    email_msg.add_attachment(
        image_path.read_bytes(),
        maintype="image",
        subtype="png",
        filename=image_path.name,
    )
    email_msg.add_attachment(
        excel_path.read_bytes(),
        maintype=XLSX_MIME_MAIN,
        subtype=XLSX_MIME_SUB,
        filename=excel_path.name,
    )

    try:
        with smtplib.SMTP(env["SMTP_HOST"], port, timeout=timeout_seconds) as server:
            server.starttls()
            server.login(env["SMTP_USER"], env["SMTP_PASSWORD"])
            server.send_message(email_msg)
    except (smtplib.SMTPException, OSError) as exc:
        raise UserFacingError(
            translator.t("errors.smtp_failed", error=type(exc).__name__)
        ) from exc
