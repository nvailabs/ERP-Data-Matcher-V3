
"""
ERP Data Matcher - Static Value Mapping Data Models.

Responsibilities:
    - Represent enhanced column mapping relationships.
    - Distinguish source references from static values.
    - Preserve original mapping workbook row positions.
    - Preserve supported Excel value types.
    - Define immutable mapping configuration.
    - Maintain separation from existing migration logic.

This module does not:
    - Read or write Excel workbooks.
    - Resolve source or destination columns.
    - Execute migration operations.
    - Authorize final Excel export.
    - Modify existing General Migration components.
    - Store migration data permanently.
"""

from __future__ import annotations

from dataclasses import dataclass

from core.general_migration.models import (
    CellData,
    WorkbookReference,
    WorkbookRole,
    validate_excel_row,
    validate_excel_column,
)

from core.static_value_mapping.mapping_types import (
    MappingType,
    StaticValueMappingError,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

MODEL_VERSION = "1.0.0"


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class StaticMappingModelError(StaticValueMappingError):
    """Raised when an enhanced mapping model is invalid."""


# ==========================================================
# 3. ENHANCED MAPPING CONFIGURATION
# ==========================================================

@dataclass(frozen=True, slots=True)
class EnhancedMappingConfig:
    """
    Physical mapping workbook column configuration.

    All Excel column positions are one-based.

    Example:
        Column A: Source reference or static value.
        Column B: Destination column reference.
        Column C: Mapping type.
    """

    mapping_source_column: int

    mapping_destination_column: int

    mapping_type_column: int

    case_sensitive_headers: bool = True

    trim_header_whitespace: bool = False

    block_missing_source_columns: bool = False

    def __post_init__(self) -> None:

        positions = (
            self.mapping_source_column,
            self.mapping_destination_column,
            self.mapping_type_column,
        )

        for position in positions:

            validate_excel_column(position)

        if len(set(positions)) != 3:

            raise StaticMappingModelError(
                "Source, destination and type mapping "
                "columns must be different."
            )

        flags = (
            self.case_sensitive_headers,
            self.trim_header_whitespace,
            self.block_missing_source_columns,
        )

        for value in flags:

            if type(value) is not bool:

                raise StaticMappingModelError(
                    "Mapping configuration flags "
                    "must be boolean."
                )


# ==========================================================
# 4. ENHANCED COLUMN MAPPING
# ==========================================================

@dataclass(frozen=True, slots=True)
class EnhancedColumnMapping:
    """
    Represents one relationship from the mapping workbook.

    Map:
        source_column_name identifies the source header.
        static_cell must be None.

    Static:
        static_cell contains the authorized constant.
        source_column_name must be empty.

    CellData(value=None) represents an intentional
    blank static value, distinct from the absence of
    a static assignment.
    """

    mapping_excel_row: int

    destination_column_name: str

    mapping_type: MappingType = MappingType.MAP

    source_column_name: str = ""

    static_cell: CellData | None = None

    source_excel_column: int | None = None

    destination_excel_column: int | None = None

    def __post_init__(self) -> None:

        validate_excel_row(
            self.mapping_excel_row
        )

        if not isinstance(
            self.destination_column_name,
            str,
        ):

            raise StaticMappingModelError(
                "Destination column reference "
                "must contain text."
            )

        if not isinstance(
            self.source_column_name,
            str,
        ):

            raise StaticMappingModelError(
                "Source column reference "
                "must contain text."
            )

        if not isinstance(
            self.mapping_type,
            MappingType,
        ):

            raise StaticMappingModelError(
                "Invalid mapping type."
            )

        if self.source_excel_column is not None:

            validate_excel_column(
                self.source_excel_column
            )

        if self.destination_excel_column is not None:

            validate_excel_column(
                self.destination_excel_column
            )

        if self.mapping_type is MappingType.MAP:

            self._validate_source_mapping()

        elif self.mapping_type is MappingType.STATIC:

            self._validate_static_mapping()

    def _validate_source_mapping(self) -> None:

        if self.static_cell is not None:

            raise StaticMappingModelError(
                "Map assignments cannot contain "
                "a static value."
            )

    def _validate_static_mapping(self) -> None:

        if self.source_column_name != "":

            raise StaticMappingModelError(
                "Static assignments cannot contain "
                "a source column reference."
            )

        if self.source_excel_column is not None:

            raise StaticMappingModelError(
                "Static assignments cannot reference "
                "a physical source column."
            )

        if not self.destination_column_name.strip():

            raise StaticMappingModelError(
                "Static assignments require "
                "a destination column."
            )

        if not isinstance(
            self.static_cell,
            CellData,
        ):

            raise StaticMappingModelError(
                "Static assignments require "
                "a valid CellData value."
            )

        if self.static_cell.is_protected:

            raise StaticMappingModelError(
                "Formula and Excel error cells "
                "cannot be used as static values."
            )

    @property
    def is_source_mapping(self) -> bool:

        return self.mapping_type is MappingType.MAP

    @property
    def is_static_mapping(self) -> bool:

        return self.mapping_type is MappingType.STATIC

    @property
    def is_blank_static(self) -> bool:

        return (
            self.is_static_mapping
            and self.static_cell is not None
            and self.static_cell.is_blank
        )


# ==========================================================
# 5. ENHANCED MAPPING WORKBOOK DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class EnhancedMappingData:
    """
    Immutable collection of enhanced mapping relationships.

    Mapping rows retain their original workbook order.

    Duplicate destination assignments remain available
    for later conflict detection by the mapping engine.
    """

    reference: WorkbookReference

    mappings: tuple[EnhancedColumnMapping, ...]

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):

            raise StaticMappingModelError(
                "Invalid mapping workbook reference."
            )

        if self.reference.role is not WorkbookRole.MAPPING:

            raise StaticMappingModelError(
                "Mapping workbook role is required."
            )

        if not isinstance(
            self.mappings,
            tuple,
        ):

            raise StaticMappingModelError(
                "Enhanced mappings must be "
                "an ordered tuple."
            )

        previous_row = (
            self.reference.data_start_row - 1
        )

        for mapping in self.mappings:

            if not isinstance(
                mapping,
                EnhancedColumnMapping,
            ):

                raise StaticMappingModelError(
                    "Invalid enhanced column mapping."
                )

            if mapping.mapping_excel_row <= previous_row:

                raise StaticMappingModelError(
                    "Mapping row positions must be "
                    "unique and in ascending order."
                )

            previous_row = mapping.mapping_excel_row

    @property
    def mapping_count(self) -> int:

        return len(self.mappings)

    @property
    def source_mapping_count(self) -> int:

        return sum(
            mapping.is_source_mapping
            for mapping in self.mappings
        )

    @property
    def static_mapping_count(self) -> int:

        return sum(
            mapping.is_static_mapping
            for mapping in self.mappings
        )

    @property
    def blank_static_count(self) -> int:

        return sum(
            mapping.is_blank_static
            for mapping in self.mappings
        )

    @property
    def has_static_mappings(self) -> bool:

        return self.static_mapping_count > 0

    def summary(self) -> dict[str, object]:

        return {
            "model_version": MODEL_VERSION,

            "total_mappings":
                self.mapping_count,

            "source_mappings":
                self.source_mapping_count,

            "static_mappings":
                self.static_mapping_count,

            "blank_static_mappings":
                self.blank_static_count,

            "has_static_mappings":
                self.has_static_mappings,
        }

