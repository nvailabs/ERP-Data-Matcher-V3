
"""
ERP Data Matcher - Static Value Mapping Module.

Purpose:
    Extend General Migration with optional static value
    assignments while preserving the existing standard
    column-to-column migration workflow.

Supported mapping types:
    - Map: Transfer values from an existing source column.
    - Static: Populate a destination column with a
      predefined constant value.

Core principles:
    - Maintain backward compatibility.
    - Preserve source record order and row alignment.
    - Preserve destination template structure.
    - Preserve supported Excel value types.
    - Protect original uploaded workbooks.
    - Require independent integrity verification.
    - Process migration data locally.
    - Avoid permanent storage of confidential data.
    - Preserve existing General Migration functionality.
"""

MODULE_NAME = "Static Value Mapping"

MODULE_VERSION = "0.1.0-dev"
