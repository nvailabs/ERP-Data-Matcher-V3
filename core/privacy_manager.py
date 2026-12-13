"""
ERP Matcher - Privacy Manager.

Step 6.1.1 - Logging and Data Privacy.

Responsibilities:
- Disable persistent ERP Matcher application logging.
- Prevent workbook metadata and record values from
  being written through the application logger.
- Remove existing application logging handlers safely.
- Inspect existing local storage locations.
- Identify historical log and database files.
- Provide privacy configuration diagnostics.

This module does not automatically delete existing files.
It does not modify uploaded or downloaded workbooks.
"""

from __future__ import annotations

import logging
import threading

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from config.settings import (
    BASE_DIR,
    LOGS_DIR,
    REPORTS_DIR,
    SAMPLE_DATA_DIR,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

PRIVACY_MANAGER_VERSION = "1.0.0"

APPLICATION_LOGGER_NAME = "erp_matcher"

PROJECT_ROOT = Path(BASE_DIR).resolve()

DATA_DIR = PROJECT_ROOT / "data"

BACKUPS_DIR = PROJECT_ROOT / "backups"

DATABASE_EXTENSIONS = (
    ".db",
    ".sqlite",
    ".sqlite3",
)

WORKBOOK_EXTENSIONS = (
    ".xlsx",
    ".xlsm",
    ".xls",
    ".csv",
)

_LOGGING_LOCK = threading.RLock()


# ==========================================================
# 2. CUSTOM EXCEPTION
# ==========================================================

class PrivacyManagerError(ValueError):
    """Raised when a privacy operation cannot be completed."""


# ==========================================================
# 3. PRIVACY POLICY
# ==========================================================

@dataclass(frozen=True, slots=True)
class PrivacyPolicy:
    """Application data-handling policy."""

    persistent_logging: bool = False

    persistent_history: bool = False

    automatic_workbook_storage: bool = False

    automatic_report_storage: bool = False

    user_controlled_downloads: bool = True

    local_processing: bool = True

    session_only_processing: bool = True

    database_required: bool = False

    def summary(self) -> dict[str, bool]:

        return {
            "persistent_logging":
                self.persistent_logging,

            "persistent_history":
                self.persistent_history,

            "automatic_workbook_storage":
                self.automatic_workbook_storage,

            "automatic_report_storage":
                self.automatic_report_storage,

            "user_controlled_downloads":
                self.user_controlled_downloads,

            "local_processing":
                self.local_processing,

            "session_only_processing":
                self.session_only_processing,

            "database_required":
                self.database_required,
        }


DEFAULT_PRIVACY_POLICY = PrivacyPolicy()


# ==========================================================
# 4. SAFE APPLICATION LOGGER
# ==========================================================

class PrivacyNullHandler(logging.NullHandler):
    """
    Discard application log records.

    No file, console or external logging destination
    is used by this handler.
    """

    pass


# ==========================================================
# 5. APPLICATION LOGGER DISCOVERY
# ==========================================================

def get_application_loggers() -> tuple[logging.Logger, ...]:
    """Retrieve the ERP Matcher logger and its descendants."""

    root_logger = logging.getLogger(
        APPLICATION_LOGGER_NAME
    )

    loggers = [
        root_logger
    ]

    registered = list(
        logging.Logger.manager.loggerDict.items()
    )

    for name, logger in registered:

        if not isinstance(logger, logging.Logger):
            continue

        if name.startswith(
            APPLICATION_LOGGER_NAME + "."
        ):

            loggers.append(logger)

    return tuple(loggers)


# ==========================================================
# 6. REMOVE EXISTING APPLICATION HANDLERS
# ==========================================================

def remove_application_log_handlers() -> int:
    """
    Detach existing ERP Matcher logging handlers.

    Shared handlers belonging to other logging systems
    are not closed.

    Existing log files are not deleted.
    """

    with _LOGGING_LOCK:

        application_loggers = (
            get_application_loggers()
        )

        application_ids = {
            id(logger)
            for logger in application_loggers
        }

        removed_handlers = {}

        for logger in application_loggers:

            for handler in list(logger.handlers):

                logger.removeHandler(handler)

                removed_handlers[id(handler)] = (
                    handler
                )

        # Identify handlers still attached to unrelated
        # application or framework loggers.

        other_loggers = [
            logging.getLogger()
        ]

        other_loggers.extend(
            logger
            for logger in list(
                logging.Logger.manager.loggerDict.values()
            )
            if isinstance(logger, logging.Logger)
            and id(logger) not in application_ids
        )

        shared_handler_ids = {
            id(handler)

            for logger in other_loggers

            for handler in logger.handlers
        }

        for handler_id, handler in (
            removed_handlers.items()
        ):

            if handler_id in shared_handler_ids:
                continue

            try:

                handler.close()

            except Exception as exc:

                raise PrivacyManagerError(
                    "An existing application logging "
                    "handler could not be closed."
                ) from exc

        return len(removed_handlers)


# ==========================================================
# 7. CONFIGURE PRIVATE LOGGING
# ==========================================================

def configure_private_logging() -> logging.Logger:
    """
    Disable ERP Matcher logging to files and consoles.

    Existing application logging handlers are removed.
    A NullHandler is installed on the main application
    logger to prevent accidental fallback logging.

    Unrelated Python and Streamlit loggers are not changed.
    """

    with _LOGGING_LOCK:

        remove_application_log_handlers()

        root_logger = logging.getLogger(
            APPLICATION_LOGGER_NAME
        )

        root_logger.disabled = True

        root_logger.propagate = False

        root_logger.setLevel(
            logging.CRITICAL + 1
        )

        root_logger.addHandler(
            PrivacyNullHandler()
        )

        for logger in get_application_loggers():

            if logger is root_logger:
                continue

            logger.disabled = True

            logger.propagate = True

            logger.setLevel(
                logging.NOTSET
            )

        return root_logger


# ==========================================================
# 8. CHECK APPLICATION LOGGING SAFETY
# ==========================================================

def inspect_logging_configuration() -> dict[str, Any]:
    """Inspect ERP Matcher logging configuration."""

    root_logger = logging.getLogger(
        APPLICATION_LOGGER_NAME
    )

    loggers = get_application_loggers()

    file_handlers = 0

    external_handlers = 0

    null_handlers = 0

    handler_details = []

    unsafe_logger_names = []

    for logger in loggers:

        logger_unsafe = False

        if (
            logger is root_logger
            and logger.propagate
        ):

            logger_unsafe = True

        for handler in logger.handlers:

            handler_type = (
                type(handler).__name__
            )

            handler_details.append({
                "logger":
                    logger.name,

                "handler":
                    handler_type,
            })

            if isinstance(
                handler,
                logging.NullHandler,
            ):

                null_handlers += 1

            else:

                external_handlers += 1

                logger_unsafe = True

                if isinstance(
                    handler,
                    logging.FileHandler,
                ):

                    file_handlers += 1

        if logger_unsafe:

            unsafe_logger_names.append(
                logger.name
            )

    logging_safe = bool(
        root_logger.disabled

        and not root_logger.propagate

        and root_logger.level > logging.CRITICAL

        and file_handlers == 0

        and external_handlers == 0

        and null_handlers >= 1

        and not unsafe_logger_names
    )

    return {
        "logging_safe":
            logging_safe,

        "application_logger":
            APPLICATION_LOGGER_NAME,

        "registered_loggers":
            len(loggers),

        "persistent_file_handlers":
            file_handlers,

        "external_output_handlers":
            external_handlers,

        "null_handlers":
            null_handlers,

        "root_logger_disabled":
            root_logger.disabled,

        "root_propagation_enabled":
            root_logger.propagate,

        "unsafe_loggers":
            tuple(unsafe_logger_names),

        "handlers":
            tuple(handler_details),
    }


# ==========================================================
# 9. VERIFY PRIVATE LOGGING
# ==========================================================

def verify_private_logging() -> bool:
    """Check whether application logging is safely disabled."""

    diagnostics = inspect_logging_configuration()

    return diagnostics["logging_safe"] is True


# ==========================================================
# 10. STORAGE SCAN LOCATIONS
# ==========================================================

def get_storage_locations() -> dict[str, Path]:
    """
    Return known application storage directories.

    The module does not scan the entire computer.
    """

    return {
        "logs":
            Path(LOGS_DIR),

        "reports":
            Path(REPORTS_DIR),

        "sample_data":
            Path(SAMPLE_DATA_DIR),

        "data":
            DATA_DIR,

        "backups":
            BACKUPS_DIR,
    }


# ==========================================================
# 11. FILE CLASSIFICATION
# ==========================================================

def classify_storage_file(
    path: Path,
) -> str:
    """Classify a file using its name and extension."""

    filename = path.name.lower()

    extension = path.suffix.lower()

    if (
        filename.endswith(".log")

        or ".log." in filename
    ):

        return "Application log"

    if extension in DATABASE_EXTENSIONS:

        return "Database"

    if filename.endswith(
        (
            ".db-wal",
            ".db-shm",
            ".db-journal",
            ".sqlite-wal",
            ".sqlite-shm",
            ".sqlite-journal",
            ".sqlite3-wal",
            ".sqlite3-shm",
            ".sqlite3-journal",
        )
    ):

        return "Database companion file"

    if extension in WORKBOOK_EXTENSIONS:

        return "Workbook or report"

    return "Other file"


# ==========================================================
# 12. SAFE DIRECTORY INSPECTION
# ==========================================================

def inspect_storage_directory(
    directory: str | Path,
    category: str,
) -> dict[str, Any]:
    """
    Inspect files without opening their contents.

    Symbolic links and Windows directory junctions are
    skipped to avoid scanning unrelated locations.
    """

    directory = Path(directory)

    result = {
        "category":
            category,

        "directory_exists":
            directory.exists(),

        "file_count":
            0,

        "total_size_bytes":
            0,

        "log_files":
            0,

        "database_files":
            0,

        "database_companion_files":
            0,

        "workbook_files":
            0,

        "other_files":
            0,

        "scan_errors":
            0,
    }

    if not directory.exists():
        return result

    if not directory.is_dir():

        result["scan_errors"] += 1

        return result

    def is_link_or_junction(path: Path) -> bool:

        junction_check = getattr(
            path,
            "is_junction",
            None,
        )

        return (
            path.is_symlink()

            or (
                callable(junction_check)
                and junction_check()
            )
        )

    pending = [
        directory
    ]

    while pending:

        current = pending.pop()

        try:

            if is_link_or_junction(current):
                continue

            entries = list(
                current.iterdir()
            )

        except OSError:

            result["scan_errors"] += 1

            continue

        for path in entries:

            try:

                if is_link_or_junction(path):
                    continue

                if path.is_dir():

                    pending.append(path)

                    continue

                if not path.is_file():
                    continue

                size = path.stat().st_size

                classification = (
                    classify_storage_file(path)
                )

                result["file_count"] += 1

                result["total_size_bytes"] += size

                if classification == "Application log":

                    result["log_files"] += 1

                elif classification == "Database":

                    result["database_files"] += 1

                elif classification == "Database companion file":

                    result["database_companion_files"] += 1

                elif classification == "Workbook or report":

                    result["workbook_files"] += 1

                else:

                    result["other_files"] += 1

            except OSError:

                result["scan_errors"] += 1

    return result


# ==========================================================
# 13. APPLICATION STORAGE AUDIT
# ==========================================================

def inspect_application_storage() -> dict[str, Any]:
    """
    Inspect known application storage directories.

    Only file counts, classifications and sizes are
    collected. Workbook contents are never opened.
    """

    locations = get_storage_locations()

    directories = [
        inspect_storage_directory(
            directory=directory,
            category=category,
        )

        for category, directory in locations.items()
    ]

    total_log_files = sum(
        item["log_files"]
        for item in directories
    )

    total_database_files = sum(
        item["database_files"]
        + item["database_companion_files"]
        for item in directories
    )

    total_workbook_files = sum(
        item["workbook_files"]
        for item in directories
    )

    report_workbook_files = sum(
        item["workbook_files"]

        for item in directories

        if item["category"] == "reports"
    )

    backup_workbook_files = sum(
        item["workbook_files"]

        for item in directories

        if item["category"] == "backups"
    )

    scan_errors = sum(
        item["scan_errors"]
        for item in directories
    )

    return {
        "directories":
            tuple(directories),

        "total_log_files":
            total_log_files,

        "total_database_files":
            total_database_files,

        "total_workbook_files":
            total_workbook_files,

        "stored_report_workbooks":
            report_workbook_files,

        "stored_backup_workbooks":
            backup_workbook_files,

        "scan_errors":
            scan_errors,

        "review_required":
            bool(
                total_log_files

                or total_database_files

                or report_workbook_files

                or backup_workbook_files

                or scan_errors
            ),
    }


# ==========================================================
# 14. PRIVACY REVIEW
# ==========================================================

def get_privacy_status() -> dict[str, Any]:
    """
    Return privacy policy and observed diagnostics.

    Policy requirements are distinguished from actual
    inspected application state.
    """

    logging_status = (
        inspect_logging_configuration()
    )

    storage_status = (
        inspect_application_storage()
    )

    findings = []

    if not logging_status["logging_safe"]:

        findings.append(
            "Private application logging has not "
            "been configured or verified."
        )

    if storage_status["total_log_files"]:

        findings.append(
            "Existing log files require manual review."
        )

    if storage_status["total_database_files"]:

        findings.append(
            "Existing database files require manual review."
        )

    if storage_status["stored_report_workbooks"]:

        findings.append(
            "Stored report workbooks require manual review."
        )

    if storage_status["stored_backup_workbooks"]:

        findings.append(
            "Stored backup workbooks require manual review."
        )

    if storage_status["scan_errors"]:

        findings.append(
            "Some storage locations could not "
            "be completely inspected."
        )

    return {
        "privacy_manager_version":
            PRIVACY_MANAGER_VERSION,

        "policy":
            DEFAULT_PRIVACY_POLICY.summary(),

        "logging":
            logging_status,

        "storage":
            storage_status,

        "findings":
            tuple(findings),

        "review_required":
            bool(findings),

        # These checks require later application
        # integration and runtime verification.

        "session_cleanup_verified":
            False,

        "network_configuration_verified":
            False,

        "automatic_file_writes_verified":
            False,

        "application_integration_verified":
            False,
    }


# ==========================================================
# 15. INITIALIZE PRIVACY MANAGER
# ==========================================================

def initialize_privacy_manager() -> dict[str, Any]:
    """
    Configure private logging and inspect local storage.

    No company files are automatically deleted.
    """

    configure_private_logging()

    return get_privacy_status()


# ==========================================================
# 16. STANDALONE VERIFICATION
# ==========================================================

def run_standalone_verification() -> None:
    """Verify privacy controls without launching Streamlit."""

    status = initialize_privacy_manager()

    print("=" * 65)

    print("ERP MATCHER - DATA PRIVACY VERIFICATION")

    print("=" * 65)

    print("\nPRIVACY POLICY")

    for key, value in status["policy"].items():

        print(f"{key:36}: {value}")

    print("\nAPPLICATION LOGGING")

    logging_status = status["logging"]

    for key, value in logging_status.items():

        print(f"{key:36}: {value}")

    print("\nLOCAL STORAGE INSPECTION")

    for directory in status["storage"]["directories"]:

        print(
            f"\nDirectory category: "
            f"{directory['category']}"
        )

        for key, value in directory.items():

            if key == "category":
                continue

            print(f"  {key:34}: {value}")

    print("\nPRIVACY FINDINGS")

    if status["findings"]:

        for finding in status["findings"]:

            print(" -", finding)

    else:

        print(
            "No issues detected in the inspected "
            "logging and storage locations."
        )

    print("\nINTEGRATION STATUS")

    print(
        "Session cleanup verified:",
        status["session_cleanup_verified"],
    )

    print(
        "Network configuration verified:",
        status["network_configuration_verified"],
    )

    print(
        "Main application integration:",
        status["application_integration_verified"],
    )

    print("\n" + "=" * 65)

    if not verify_private_logging():

        raise PrivacyManagerError(
            "Private logging verification failed."
        )

    print(
        "STANDALONE PRIVATE LOGGING VERIFICATION PASSED"
    )

    print("=" * 65)


# ==========================================================
# 17. STANDALONE ENTRY POINT
# ==========================================================

if __name__ == "__main__":

    run_standalone_verification()