
from pathlib import Path
from typing import Final


# ==========================================================
# 1. APPLICATION INFORMATION
# ==========================================================

APP_NAME: Final[str] = "ERP Data Migration Assistant"

APP_SHORT_NAME: Final[str] = "ERP Matcher"

APP_VERSION: Final[str] = "3.0.0-dev"

APP_DESCRIPTION: Final[str] = (
    "A universal Excel data matching and value migration "
    "platform designed for accurate and reliable ERP migration."
)


# ==========================================================
# 2. PROJECT DIRECTORIES
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent.parent

CORE_DIR = BASE_DIR / "core"
CONFIG_DIR = BASE_DIR / "config"
PAGES_DIR = BASE_DIR / "pages"
ASSETS_DIR = BASE_DIR / "assets"
REPORTS_DIR = BASE_DIR / "reports"
SAMPLE_DATA_DIR = BASE_DIR / "sample_data"
TESTS_DIR = BASE_DIR / "tests"
LOGS_DIR = BASE_DIR / "logs"


# ==========================================================
# 3. EXCEL FILE SETTINGS
# ==========================================================

SUPPORTED_EXCEL_TYPES: Final[tuple[str, ...]] = (
    "xlsx",
    "xlsm",
)

SUPPORTED_EXCEL_EXTENSIONS: Final[tuple[str, ...]] = (
    ".xlsx",
    ".xlsm",
)

MAX_UPLOAD_SIZE_MB: Final[int] = 200

PREVIEW_ROW_COUNT: Final[int] = 20

DEFAULT_HEADER_ROW: Final[int] = 1

MAX_UPLOAD_SIZE_BYTES: Final[int] = (
    MAX_UPLOAD_SIZE_MB * 1024 * 1024
)


# ==========================================================
# 4. MATCHING CONFIGURATION
# ==========================================================

DEFAULT_OVERWRITE: Final[bool] = False

ENABLE_FUZZY_MATCHING: Final[bool] = False

NORMALIZE_CASE: Final[bool] = True

TRIM_WHITESPACE: Final[bool] = True

NORMALIZE_INTERNAL_SPACES: Final[bool] = True

PRESERVE_LEADING_ZEROS: Final[bool] = True

PROTECT_DESTINATION_FORMULAS: Final[bool] = True


# ==========================================================
# 5. MATCHING METHODS
# ==========================================================

METHOD_EXACT: Final[str] = "Exact"

METHOD_MAPPING: Final[str] = "Mapping"

METHOD_NONE: Final[str] = "None"


# ==========================================================
# 6. MATCHING STATUSES
# ==========================================================

STATUS_EXACT_MATCH: Final[str] = "Exact Match"

STATUS_MAPPING_MATCH: Final[str] = "Mapping Match"

STATUS_UNMATCHED: Final[str] = "Unmatched"

STATUS_AMBIGUOUS: Final[str] = "Ambiguous"

STATUS_EXISTING: Final[str] = "Existing Value Preserved"

STATUS_MISSING_SOURCE: Final[str] = "Missing Source Value"

STATUS_MISSING_COMPARISON: Final[str] = (
    "Missing Comparison Value"
)

STATUS_PROTECTED_FORMULA: Final[str] = "Protected Formula"


MATCH_STATUSES: Final[tuple[str, ...]] = (
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_EXISTING,
    STATUS_MISSING_SOURCE,
    STATUS_MISSING_COMPARISON,
    STATUS_PROTECTED_FORMULA,
)


# ==========================================================
# 7. EXPORT SETTINGS
# ==========================================================

UPDATED_FILE_SUFFIX: Final[str] = "_updated"

REPORT_FILE_PREFIX: Final[str] = "matching_report"

REPORT_SHEET_NAME: Final[str] = "Matching Report"

SUMMARY_SHEET_NAME: Final[str] = "Summary"


# ==========================================================
# 8. LOGGING SETTINGS
# ==========================================================

LOG_LEVEL: Final[str] = "INFO"

LOG_FILE_NAME: Final[str] = "erp_matcher.log"

LOG_FILE_PATH = LOGS_DIR / LOG_FILE_NAME

LOG_FORMAT: Final[str] = (
    "%(asctime)s | %(levelname)s | "
    "%(name)s | %(message)s"
)


# ==========================================================
# 9. USER INTERFACE COLORS
# ==========================================================

COLOR_PRIMARY: Final[str] = "#22C55E"

COLOR_BACKGROUND: Final[str] = "#0D1117"

COLOR_SURFACE: Final[str] = "#161B22"

COLOR_TEXT: Final[str] = "#F0F6FC"

COLOR_SUCCESS: Final[str] = "#22C55E"

COLOR_WARNING: Final[str] = "#F59E0B"

COLOR_ERROR: Final[str] = "#EF4444"

COLOR_INFO: Final[str] = "#3B82F6"


# ==========================================================
# 10. DIRECTORY INITIALIZATION
# ==========================================================

def initialize_directories() -> None:
    """Create runtime directories if they do not exist."""

    directories = (
        REPORTS_DIR,
        SAMPLE_DATA_DIR,
        LOGS_DIR,
    )

    for directory in directories:
        directory.mkdir(parents=True, exist_ok=True)


# ==========================================================
# 11. CONFIGURATION TEST
# ==========================================================

if __name__ == "__main__":

    initialize_directories()

    print("=" * 55)
    print("ERP MATCHER - CONFIGURATION TEST")
    print("=" * 55)

    print(f"Application : {APP_NAME}")
    print(f"Version     : {APP_VERSION}")
    print(f"Project     : {BASE_DIR}")
    print(f"File types  : {SUPPORTED_EXCEL_EXTENSIONS}")
    print(f"Upload limit: {MAX_UPLOAD_SIZE_MB} MB")
    print(f"Overwrite   : {DEFAULT_OVERWRITE}")
    print(f"Fuzzy match : {ENABLE_FUZZY_MATCHING}")
    print(f"Reports     : {REPORTS_DIR}")
    print(f"Logs        : {LOGS_DIR}")

    print("=" * 55)
    print("Configuration loaded successfully.")
    print("=" * 55)
