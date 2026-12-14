
"""
ERP Data Migration Assistant - Data Comparison Tests.

Independent automated test package for the
Data Comparison module.

Test coverage will include:

    1. Data model validation.
    2. Excel workbook reading.
    3. Column mapping validation.
    4. Exact value comparison.
    5. Transaction grouping.
    6. Parent-child record handling.
    7. Individual item matching.
    8. Duplicate record handling.
    9. Voucher-level aggregation.
    10. Sheet Comparison execution.
    11. Voucher Comparison execution.
    12. Independent integrity verification.
    13. Excel comparison report generation.
    14. Report serialization verification.

Testing principles:

    - Use synthetic test data only.
    - Preserve all original input values.
    - Never modify original company workbooks.
    - Never store confidential ERP information.
    - Never depend on production ERP systems.
    - Never require external network access.
    - Keep existing migration tests independent.
    - Use temporary directories when files are needed.
    - Verify exact results without silent rounding.
    - Account for every relevant record.

This initializer contains test package metadata only.

Importing this package does not execute tests,
create files, access workbooks or initialize
application session state.
"""

from __future__ import annotations


# ==========================================================
# TEST PACKAGE METADATA
# ==========================================================

TEST_PACKAGE_NAME = "Data Comparison Tests"

TEST_PACKAGE_VERSION = "1.0.0-dev"


# ==========================================================
# PUBLIC PACKAGE INTERFACE
# ==========================================================

__all__ = [
    "TEST_PACKAGE_NAME",
    "TEST_PACKAGE_VERSION",
]
