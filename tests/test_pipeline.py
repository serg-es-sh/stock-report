"""Tests for notification formatting, Telegram delivery, audit completeness, and reproducibility."""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import pytest
import requests

import openpyxl
from stock_report.excel_builder import build_excel_report

from generate_data import (
    build_sku_catalog,
    generate_sales_csv,
    generate_stock_xlsx,
    generate_suppliers_xlsx,
    load_yaml,
)
from stock_report.analytics import run_analysis
from stock_report.constants import (
    DEFAULT_GENERATOR_CONFIG_PATH,
    DEFAULT_MAPPING_PATH,
    DEFAULT_SETTINGS_PATH,
)
from stock_report.i18n import Translator
from stock_report.loader import load_all_datasets
from stock_report.models import AnalysisResult, ReportKPIs, UserFacingError
from stock_report.notifier import format_summary_message, send_telegram
from stock_report.quality import ACTION_CORRECTED, ACTION_DISCARDED, QualityLog

TEST_SKU_COUNT: int = 60
TEST_SALES_ROWS: int = 1000
EXPECTED_SOURCE_FILES_COUNT: int = 3


class _DummyResponse:
    """Minimal HTTP response stub for mocked Telegram requests."""

    def raise_for_status(self) -> None:
        """Simulate a successful HTTP 200 response."""
        return None


def _build_stub_result() -> AnalysisResult:
    """Create a minimal AnalysisResult for notification formatting tests."""
    empty_df: pd.DataFrame = pd.DataFrame()
    kpis: ReportKPIs = ReportKPIs(
        total_revenue=125000.0,
        gross_margin_pct=32.5,
        dead_stock_value=4870.0,
        dead_stock_count=15,
        reorder_count=12,
        reorder_class_a_count=8,
        overstock_count=23,
    )
    return AnalysisResult(
        sku_detail=empty_df,
        reorder=empty_df,
        liquidate=empty_df,
        matrix_counts=empty_df,
        matrix_revenue_pct=empty_df,
        monthly_revenue=empty_df,
        kpis=kpis,
        as_of_date=date(2026, 12, 20),
    )


def test_format_summary_message_locales() -> None:
    """Verify localized summary formatting and locale-specific thousands separators."""
    result: AnalysisResult = _build_stub_result()
    quality_log: QualityLog = QualityLog()
    quality_log.add("sales.csv", "sku_normalized", ACTION_CORRECTED, 214)
    quality_log.add("sales.csv", "duplicate_sales_removed", ACTION_DISCARDED, 37)

    translator_es: Translator = Translator(locale="es")
    translator_en: Translator = Translator(locale="en")

    msg_es: str = format_summary_message(result, quality_log, translator_es)
    msg_en: str = format_summary_message(result, quality_log, translator_en)

    assert msg_es != msg_en
    assert translator_es.t("notifications.title", date="20/12/2026") in msg_es
    assert translator_en.t("notifications.title", date="20/12/2026") in msg_en
    assert "4.870" in msg_es
    assert "4,870" in msg_en
    assert "214" in msg_es and "37" in msg_es


def test_send_telegram_success_and_token_redaction(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify Telegram payload structure and ensure bot tokens never leak on network errors."""
    secret_token: str = "999999:SUPER_SECRET_TEST_TOKEN"
    chat_id: str = "-100123456"
    monkeypatch.setenv("TELEGRAM_BOT_TOKEN", secret_token)
    monkeypatch.setenv("TELEGRAM_CHAT_ID", chat_id)

    image_path: Path = tmp_path / "summary.png"
    image_path.write_bytes(b"fake-png-content")
    translator: Translator = Translator(locale="en")

    captured: dict[str, Any] = {}

    def fake_post(
        url: str,
        *,
        data: dict[str, Any],
        files: dict[str, Any],
        timeout: int,
    ) -> _DummyResponse:
        captured["url"] = url
        captured["data"] = data
        captured["has_photo"] = "photo" in files
        captured["timeout"] = timeout
        return _DummyResponse()
    """Capture outgoing Telegram request payload."""
    
    monkeypatch.setattr(requests, "post", fake_post)
    send_telegram(image_path, "Test summary caption", translator)

    assert captured["url"].endswith(f"/bot{secret_token}/sendPhoto")
    assert captured["data"]["chat_id"] == chat_id
    assert captured["data"]["caption"] == "Test summary caption"
    assert captured["has_photo"] is True

    # Simulate a network exception containing the token and verify it is redacted
    def fake_failing_post(*args: Any, **kwargs: Any) -> Any:
        """Raise a simulated connection error containing the bot token."""
        raise requests.ConnectionError(f"Connection failed for {secret_token}")
    
    monkeypatch.setattr(requests, "post", fake_failing_post)
    with pytest.raises(UserFacingError) as exc_info:
        send_telegram(image_path, "Test summary caption", translator)

    assert secret_token not in str(exc_info.value)


def test_send_telegram_missing_env_raises_user_error(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify missing Telegram credentials raise a clean UserFacingError."""
    monkeypatch.delenv("TELEGRAM_BOT_TOKEN", raising=False)
    monkeypatch.delenv("TELEGRAM_CHAT_ID", raising=False)

    image_path: Path = tmp_path / "summary.png"
    image_path.write_bytes(b"fake-png-content")
    translator: Translator = Translator(locale="es")

    with pytest.raises(UserFacingError) as exc_info:
        send_telegram(image_path, "Caption", translator)

    assert "TELEGRAM_BOT_TOKEN" in str(exc_info.value)


def _generate_and_analyze(target_dir: Path) -> tuple[AnalysisResult, QualityLog]:
    """Run synthetic generation, loading, and analytics into an isolated directory."""
    target_dir.mkdir(parents=True, exist_ok=True)
    gen_cfg: dict[str, Any] = dict(load_yaml(DEFAULT_GENERATOR_CONFIG_PATH))
    gen_cfg["sku_count"] = TEST_SKU_COUNT
    gen_cfg["target_sales_rows"] = TEST_SALES_ROWS

    mapping: dict[str, Any] = load_yaml(DEFAULT_MAPPING_PATH)
    settings: dict[str, Any] = load_yaml(DEFAULT_SETTINGS_PATH)
    rng: np.random.Generator = np.random.default_rng(int(gen_cfg["seed"]))
    pad_length: int = int(mapping["sku"]["pad_length"])

    catalog: pd.DataFrame = build_sku_catalog(rng, gen_cfg, pad_length)
    daily_demand: dict[str, float] = generate_sales_csv(
        catalog, rng, gen_cfg, mapping, target_dir
    )
    generate_stock_xlsx(catalog, daily_demand, rng, gen_cfg, mapping, target_dir)
    generate_suppliers_xlsx(catalog, rng, gen_cfg, mapping, target_dir)

    quality_log: QualityLog = QualityLog()
    translator: Translator = Translator(locale="es")
    datasets = load_all_datasets(target_dir, mapping, quality_log, translator)
    result: AnalysisResult = run_analysis(datasets, settings)
    return result, quality_log


def test_pipeline_reproducibility_and_audit_log(tmp_path: Path) -> None:
    """Verify identical outputs across runs with the same seed and complete quality audit."""
    res_first, log_first = _generate_and_analyze(tmp_path / "run_1")
    res_second, log_second = _generate_and_analyze(tmp_path / "run_2")

    assert res_first.kpis == res_second.kpis
    assert res_first.as_of_date == res_second.as_of_date
    assert log_first.total_corrected == log_second.total_corrected
    assert log_first.total_discarded == log_second.total_discarded

    rows_read_entries = [rec for rec in log_first.records if rec.issue_key == "rows_read"]
    assert len(rows_read_entries) == EXPECTED_SOURCE_FILES_COUNT

    assert all(rec.details != "" for rec in log_first.records)


def test_excel_print_setup_freeze_panes_and_month_labels(tmp_path: Path) -> None:
    """Verify A4 landscape fit-to-width print setup, B2 freeze on SKU detail, and localized months."""
    result, quality_log = _generate_and_analyze(tmp_path / "data")
    translator: Translator = Translator(locale="es")
    excel_path: Path = build_excel_report(result, quality_log, translator, tmp_path / "out")

    wb: openpyxl.Workbook = openpyxl.load_workbook(excel_path)
    summary_ws = wb[translator.t("sheets.summary")]
    detail_ws = wb[translator.t("sheets.sku_detail")]
    reorder_ws = wb[translator.t("sheets.reorder")]

    assert summary_ws.page_setup.orientation == summary_ws.ORIENTATION_LANDSCAPE
    assert summary_ws.sheet_properties.pageSetUpPr is not None
    assert summary_ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert summary_ws.page_setup.fitToWidth == 1
    assert summary_ws.page_setup.fitToHeight == 1
    assert summary_ws["A14"].value == "ene"

    assert reorder_ws.page_setup.fitToWidth == 1
    assert reorder_ws.page_setup.fitToHeight == 0
    assert detail_ws.freeze_panes == "B2"
    assert detail_ws.page_setup.fitToWidth == 1
    assert detail_ws.page_setup.fitToHeight == 0
