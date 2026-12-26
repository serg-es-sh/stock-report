"""CLI entry point for generating and optionally sending the stock report."""

from __future__ import annotations

import argparse
import sys
import time
from datetime import date
from pathlib import Path
from typing import Any

import yaml
from dotenv import load_dotenv

from stock_report.analytics import run_analysis
from stock_report.constants import (
    DEFAULT_LOCALE,
    DEFAULT_MAPPING_PATH,
    DEFAULT_SETTINGS_PATH,
    SUPPORTED_LOCALES,
)
from stock_report.excel_builder import build_excel_report
from stock_report.i18n import Translator
from stock_report.loader import load_all_datasets
from stock_report.models import UserFacingError
from stock_report.notifier import format_summary_message, render_summary_png, send_email, send_telegram
from stock_report.quality import QualityLog

SEND_TELEGRAM: str = "telegram"
SEND_EMAIL: str = "email"
SEND_BOTH: str = "both"
SEND_CHOICES: tuple[str, ...] = (SEND_TELEGRAM, SEND_EMAIL, SEND_BOTH)


def _load_yaml_file(path: Path, translator: Translator) -> dict[str, Any]:
    """Load a YAML configuration file into a dictionary.

    Args:
        path: Path to the YAML file.
        translator: Active Translator instance.

    Returns:
        Parsed YAML mapping.

    Raises:
        UserFacingError: If the configuration file cannot be found or read.
    """
    if not path.is_file():
        raise UserFacingError(translator.t("errors.config_not_found", path=str(path)))
    with path.open("r", encoding="utf-8") as file_handle:
        return yaml.safe_load(file_handle) or {}


def _parse_iso_date(raw_date: str | None, translator: Translator) -> date | None:
    """Parse an optional YYYY-MM-DD date string.

    Args:
        raw_date: Optional ISO date string from CLI.
        translator: Active Translator instance.

    Returns:
        Parsed date object or None.

    Raises:
        UserFacingError: If the date string is not valid YYYY-MM-DD format.
    """
    if not raw_date:
        return None
    try:
        return date.fromisoformat(raw_date)
    except ValueError as exc:
        raise UserFacingError(translator.t("errors.invalid_date", value=raw_date)) from exc


def build_parser() -> argparse.ArgumentParser:
    """Create the CLI argument parser.

    Returns:
        Configured ArgumentParser instance.
    """
    parser: argparse.ArgumentParser = argparse.ArgumentParser(
        prog="stock_report",
        description="Generate an actionable Excel stock report and PNG summary from ERP exports.",
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=None,
        help="Input directory containing ERP export files (overrides config/settings.yaml).",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=None,
        help="Output directory for generated reports (overrides config/settings.yaml).",
    )
    parser.add_argument(
        "--send",
        choices=SEND_CHOICES,
        default=None,
        help="Optional delivery channel: telegram, email, or both.",
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help="Reference date in YYYY-MM-DD format (default: max date in sales file).",
    )
    parser.add_argument(
        "--locale",
        choices=SUPPORTED_LOCALES,
        default=None,
        help="Override report language (es or en).",
    )
    parser.add_argument(
        "--settings",
        type=Path,
        default=DEFAULT_SETTINGS_PATH,
        help="Path to settings.yaml.",
    )
    parser.add_argument(
        "--mapping",
        type=Path,
        default=DEFAULT_MAPPING_PATH,
        help="Path to mapping.yaml.",
    )
    return parser


def run_pipeline(args: argparse.Namespace) -> None:
    """Execute the complete stock report pipeline.

    Args:
        args: Parsed CLI namespace.
    """
    start_time: float = time.perf_counter()
    load_dotenv()
    
    translator: Translator = Translator(locale=args.locale or DEFAULT_LOCALE)

    settings: dict[str, Any] = _load_yaml_file(args.settings, translator)
    mapping: dict[str, Any] = _load_yaml_file(args.mapping, translator)

    locale: str = args.locale or str(settings.get("locale", DEFAULT_LOCALE))
    if locale != translator.locale:
        translator = Translator(locale=locale)

    paths_cfg: dict[str, Any] = settings.get("paths", {})
    input_dir: Path = args.input or Path(str(paths_cfg.get("input_dir", "data")))
    output_dir: Path = args.out or Path(str(paths_cfg.get("output_dir", "out")))
    as_of_date: date | None = _parse_iso_date(args.date, translator)
    
    quality_log: QualityLog = QualityLog()
    datasets = load_all_datasets(
        input_dir=input_dir,
        mapping=mapping,
        quality_log=quality_log,
        translator=translator,
        as_of_date=as_of_date,
    )
    result = run_analysis(datasets, settings)

    excel_path: Path = build_excel_report(result, quality_log, translator, output_dir)
    png_path: Path = render_summary_png(result, quality_log, translator, output_dir)
    message: str = format_summary_message(result, quality_log, translator)

    if args.send in (SEND_TELEGRAM, SEND_BOTH):
        send_telegram(png_path, message, translator)
        print("Sent summary via Telegram.")
    
    if args.send in (SEND_TELEGRAM, SEND_BOTH):
        send_telegram(png_path, message, translator)
        print(translator.t("cli.sent_telegram"))

    if args.send in (SEND_EMAIL, SEND_BOTH):
        subject: str = translator.t(
            "notifications.title",
            date=result.as_of_date.strftime("%d/%m/%Y"),
        )
        send_email(png_path, excel_path, subject, message, translator)
        print(translator.t("cli.sent_email"))

    elapsed: float = time.perf_counter() - start_time
    print(message)
    print(f"\n{translator.t('cli.excel_output', path=excel_path.resolve())}")
    print(translator.t("cli.png_output", path=png_path.resolve()))
    print(translator.t("cli.completed_in", seconds=elapsed))


def main() -> None:
    """Parse CLI arguments and run the pipeline with friendly error handling."""
    parser: argparse.ArgumentParser = build_parser()
    args: argparse.Namespace = parser.parse_args()
    try:
        run_pipeline(args)
    except UserFacingError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()