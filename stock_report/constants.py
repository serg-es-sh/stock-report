"""Internal constants used across the stock report application."""

from pathlib import Path

PROJECT_ROOT: Path = Path(__file__).resolve().parent.parent
DEFAULT_SETTINGS_PATH: Path = PROJECT_ROOT / "config" / "settings.yaml"
DEFAULT_MAPPING_PATH: Path = PROJECT_ROOT / "config" / "mapping.yaml"
DEFAULT_GENERATOR_CONFIG_PATH: Path = PROJECT_ROOT / "config" / "generator.yaml"
LOCALES_DIR: Path = PROJECT_ROOT / "locales"

DEFAULT_LOCALE: str = "es"
SUPPORTED_LOCALES: tuple[str, ...] = ("es", "en")

CLASS_A: str = "A"
CLASS_B: str = "B"
CLASS_C: str = "C"
CLASS_X: str = "X"
CLASS_Y: str = "Y"
CLASS_Z: str = "Z"

ABC_CLASSES: tuple[str, ...] = (CLASS_A, CLASS_B, CLASS_C)
XYZ_CLASSES: tuple[str, ...] = (CLASS_X, CLASS_Y, CLASS_Z)

STATUS_REORDER: str = "reorder"
STATUS_LIQUIDATE: str = "liquidate"
STATUS_OVERSTOCK: str = "overstock"
STATUS_OK: str = "ok"

OVERSTOCK_STRICT_ABC: str = CLASS_C
OVERSTOCK_STRICT_XYZ: str = CLASS_Z

MONTHS_IN_YEAR: int = 12
DAYS_IN_YEAR: int = 365

PERCENT_SCALE: float = 100.0
ZERO_FLOAT: float = 0.0
CV_DDOF: int = 0
FLOAT_ROUND_PRECISION: int = 9

# Synthetic data generation constants
RECENT_WINDOW_DAYS: int = 90
DUPLICATE_SALES_RATE: float = 0.01
SKU_WHITESPACE_RATE: float = 0.08
UNITS_TEXT_CORRUPTION_RATE: float = 0.15
MULTI_LOCATION_SKU_RATE: float = 0.20
SUPPLIER_DUPLICATE_SKU_COUNT: int = 10
MISSING_COST_SKU_COUNT: int = 8
FAMILY_TYPO_RATE: float = 0.25

# Minimum number of complete months required to compute XYZ on a reduced window
MIN_XYZ_MONTHS: int = 6
