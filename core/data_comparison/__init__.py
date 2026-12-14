
"""
ERP Data Migration Assistant - Data Comparison Module.

An independent module for comparing original ERP
workbooks with migrated or newly exported ERP data.

Supported comparison modes:

1. Sheet Comparison
   - Compare complete datasets.
   - Match transactions and individual items.
   - Compare all mapped fields.
   - Identify missing, extra and mismatched records.
   - No aggregate financial calculations.

2. Voucher Comparison
   - Compare a selected transaction or field value.
   - Match all associated individual records.
   - Compare mapped field values.
   - Calculate explicitly configured aggregate totals.

Core principles:
    - Preserve original workbook contents.
    - Retain all duplicate records.
    - Preserve leading zeros and numeric precision.
    - Match records independently of row order.
    - Report ambiguous relationships without guessing.
    - Perform independent integrity verification.
    - Generate user-controlled Excel reports.
    - Process company data locally.
    - Do not permanently store migration data.
    - Remain independent of existing migration engines.

This package initializer contains metadata only.
Importing this package does not start processing,
create files, initialize storage or access the network.
"""

from __future__ import annotations


# ==========================================================
# MODULE METADATA
# ==========================================================

MODULE_NAME = "Data Comparison"

MODULE_VERSION = "1.0.0-dev"

__version__ = MODULE_VERSION


# ==========================================================
# SUPPORTED COMPARISON MODES
# ==========================================================

SHEET_COMPARISON = "Sheet Comparison"

VOUCHER_COMPARISON = "Voucher Comparison"

SUPPORTED_COMPARISON_MODES = (
    SHEET_COMPARISON,
    VOUCHER_COMPARISON,
)


# ==========================================================
# PUBLIC PACKAGE INTERFACE
# ==========================================================

__all__ = [
    "MODULE_NAME",
    "MODULE_VERSION",
    "__version__",
    "SHEET_COMPARISON",
    "VOUCHER_COMPARISON",
    "SUPPORTED_COMPARISON_MODES",
]
