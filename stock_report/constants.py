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
DAYS_IN_WEEK: int = 7

PERCENT_SCALE: float = 100.0
ZERO_FLOAT: float = 0.0
CV_DDOF: int = 0
FLOAT_ROUND_PRECISION: int = 9

# Synthetic data generation constants
DEMAND_SHARE_STABLE: float = 0.20
DEMAND_SHARE_SEASONAL: float = 0.30
DEAD_STOCK_SKU_COUNT: int = 15
LOW_STOCK_SKU_COUNT: int = 12
TOP_LOW_STOCK_POOL: int = 60
RECENT_WINDOW_DAYS: int = 90
BASE_ORDERS_PER_SKU: int = 12
DEAD_STOCK_MAX_MONTH: int = 7
DEAD_STOCK_MIN_ORDERS: int = 4
DEAD_STOCK_MAX_ORDERS: int = 30
IRREGULAR_MIN_ORDERS: int = 4
IRREGULAR_RETURN_RATE: float = 0.04
MAX_DEFAULT_MONTH_DAY: int = 28
DUPLICATE_SALES_RATE: float = 0.01
SKU_WHITESPACE_RATE: float = 0.08
UNITS_TEXT_CORRUPTION_RATE: float = 0.15
MULTI_LOCATION_SKU_RATE: float = 0.20
SUPPLIER_DUPLICATE_SKU_COUNT: int = 10
MISSING_COST_SKU_COUNT: int = 8
FAMILY_TYPO_RATE: float = 0.25
PARETO_ALPHA: float = 1.55
PARETO_BASE_SHIFT: float = 0.15
