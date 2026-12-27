"""Data quality audit log for tracking every correction and discarded row."""

from __future__ import annotations

import pandas as pd

from stock_report.i18n import Translator
from stock_report.models import QualityRecord

ACTION_CORRECTED: str = "corrected"
# Systematic format conversions applied to every row of a file (numeric SKUs without
# leading zeros, prices stored as "3,45 €"): reported apart so they do not inflate errors
ACTION_CONVERTED: str = "converted"
ACTION_DISCARDED: str = "discarded"
ACTION_INFO: str = "info"


class QualityLog:
    """Collects structured data quality events during ingestion and analysis."""

    def __init__(self) -> None:
        """Initialize an empty quality log."""
        self._records: list[QualityRecord] = []

    def add(
        self,
        file_name: str,
        issue_key: str,
        action: str,
        count: int,
        details: str = "",
    ) -> None:
        """Record a quality event if at least one row was affected.

        Args:
            file_name: Source filename where the issue occurred.
            issue_key: Translation key under 'quality_issues'.
            action: One of 'corrected', 'converted', 'discarded', or 'info'.
            count: Number of affected rows or items.
            details: Optional technical detail or example.
        """
        if count <= 0:
            return
        self._records.append(
            QualityRecord(
                file_name=file_name,
                issue_key=issue_key,
                action=action,
                count=int(count),
                details=details,
            )
        )

    @property
    def records(self) -> list[QualityRecord]:
        """Return all recorded quality events."""
        return list(self._records)

    @property
    def total_corrected(self) -> int:
        """Return total number of corrected rows across all files."""
        return sum(r.count for r in self._records if r.action == ACTION_CORRECTED)

    @property
    def total_converted(self) -> int:
        """Return total number of rows whose format was converted across all files."""
        return sum(r.count for r in self._records if r.action == ACTION_CONVERTED)

    @property
    def total_discarded(self) -> int:
        """Return total number of discarded rows across all files."""
        return sum(r.count for r in self._records if r.action == ACTION_DISCARDED)

    def to_dataframe(self, translator: Translator) -> pd.DataFrame:
        """Convert the quality log into a localized DataFrame for Excel export.

        Args:
            translator: Active Translator instance.

        Returns:
            DataFrame with localized column headers and issue descriptions.
        """
        rows: list[dict[str, object]] = [
            {
                translator.t("columns.file"): rec.file_name,
                translator.t("columns.issue_type"): translator.t(f"quality_issues.{rec.issue_key}"),
                translator.t("columns.action"): translator.t(f"quality_actions.{rec.action}"),
                translator.t("columns.count"): rec.count,
                translator.t("columns.details"): rec.details,
            }
            for rec in self._records
        ]
        if not rows:
            return pd.DataFrame(
                columns=[
                    translator.t("columns.file"),
                    translator.t("columns.issue_type"),
                    translator.t("columns.action"),
                    translator.t("columns.count"),
                    translator.t("columns.details"),
                ]
            )
        return pd.DataFrame(rows)
    