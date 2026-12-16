
"""
ERP Data Matcher - Static Value Mapping Types.

Responsibilities:
    - Define supported mapping types.
    - Normalize mapping type references.
    - Maintain compatibility with standard mappings.
    - Reject unsupported mapping types.

This module does not:
    - Read or write Excel workbooks.
    - Process migration records.
    - Modify existing General Migration components.
    - Store migration data permanently.
"""

from __future__ import annotations

from enum import Enum


# ==========================================================
# 1. CONSTANTS
# ==========================================================

MAPPING_TYPES_VERSION = "1.0.0"


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class StaticValueMappingError(ValueError):
    """Base exception for Static Value Mapping."""


class MappingTypeError(StaticValueMappingError):
    """Raised when a mapping type is invalid."""


# ==========================================================
# 3. SUPPORTED MAPPING TYPES
# ==========================================================

class MappingType(str, Enum):
    """Supported column assignment types."""

    MAP = "Map"
    STATIC = "Static"


# ==========================================================
# 4. MAPPING TYPE NORMALIZATION
# ==========================================================

def normalize_mapping_type(
    value: object = None,
) -> MappingType:
    """
    Convert a mapping type reference into a supported
    MappingType enumeration.

    Rules:
        - None and blank text default to MAP.
        - Mapping type comparison is case-insensitive.
        - Leading and trailing whitespace is ignored.
        - "Static" and "Statics" are accepted.
        - Unsupported values raise MappingTypeError.

    Only the Type reference is normalized.
    Actual source references and static values must
    remain unchanged.
    """

    if isinstance(value, MappingType):
        return value

    if value is None:
        return MappingType.MAP

    if not isinstance(value, str):
        raise MappingTypeError(
            "Mapping type must contain text."
        )

    normalized = value.strip().casefold()

    if normalized in ("", "map"):
        return MappingType.MAP

    if normalized in ("static", "statics"):
        return MappingType.STATIC

    raise MappingTypeError(
        "Unsupported mapping type. "
        "Use Map or Static."
    )


# ==========================================================
# 5. MAPPING TYPE VALIDATION
# ==========================================================

def is_valid_mapping_type(
    value: object = None,
) -> bool:
    """Return whether a mapping type is supported."""

    try:
        normalize_mapping_type(value)
    except MappingTypeError:
        return False

    return True


# ==========================================================
# 6. MAPPING TYPE CLASSIFICATION
# ==========================================================

def is_static_mapping(
    value: object,
) -> bool:
    """Return whether the mapping uses a static value."""

    return (
        normalize_mapping_type(value)
        == MappingType.STATIC
    )


def is_source_mapping(
    value: object,
) -> bool:
    """Return whether the mapping uses a source column."""

    return (
        normalize_mapping_type(value)
        == MappingType.MAP
    )
