"""Internationalization (i18n) helper for loading localized UI strings."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import yaml

from stock_report.constants import DEFAULT_LOCALE, LOCALES_DIR, SUPPORTED_LOCALES


class Translator:
    """Resolve dot-separated translation keys from YAML locale files."""

    def __init__(self, locale: str = DEFAULT_LOCALE, locales_dir: Path = LOCALES_DIR) -> None:
        """Initialize the translator for a given locale.

        Args:
            locale: Two-letter locale code (e.g., 'es', 'en').
            locales_dir: Directory containing '<locale>.yaml' files.
        """
        resolved_locale: str = locale if locale in SUPPORTED_LOCALES else DEFAULT_LOCALE
        locale_path: Path = locales_dir / f"{resolved_locale}.yaml"
        with locale_path.open("r", encoding="utf-8") as file_handle:
            self._messages: dict[str, Any] = yaml.safe_load(file_handle) or {}
        self.locale: str = resolved_locale

    def t(self, key: str, **kwargs: Any) -> str:
        """Translate a dot-separated key with optional format arguments.

        Args:
            key: Dot-separated key path (e.g., 'errors.file_not_found').
            **kwargs: Optional formatting values for placeholders.

        Returns:
            Localized string, or the raw key if not found.
        """
        node: Any = self._messages
        for part in key.split("."):
            if isinstance(node, dict) and part in node:
                node = node[part]
            else:
                return key
        text: str = str(node)
        return text.format(**kwargs) if kwargs else text