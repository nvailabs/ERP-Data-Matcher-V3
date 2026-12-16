
"""
ERP Data Matcher - Enhanced Mapping Excel Reader.

Responsibilities:
    - Read enhanced mapping workbooks.
    - Support Map and Static mapping assignments.
    - Preserve original Excel mapping row positions.
    - Preserve supported static value types.
    - Validate selected mapping workbook columns.
    - Reuse existing safe workbook reading functions.
    - Reject unsafe static values.

This module does not:
    - Modify existing General Migration readers.
    - Modify original uploaded workbooks.
    - Resolve source or destination headers.
    - Execute migration operations.
    - Generate Excel output files.
    - Store confidential data permanently.
"""

from __future__ import annotations

from core.general_migration.models import (
    WorkbookRole,
    GeneralMigrationError,
)

from core.general_migration.excel_reader import (
    open_input_workbook,
    select_worksheet,
    validate_worksheet_size,
    resolve_data_start_row,
    read_column_definitions,
    validate_data_region_merges,
    read_mapping_reference,
    read_cell_data,
    build_workbook_reference,
)

from core.static_value_mapping.mapping_types import (
    MappingType,
    StaticValueMappingError,
    normalize_mapping_type,
)

from core.static_value_mapping.models import (
    EnhancedMappingConfig,
    EnhancedColumnMapping,
    EnhancedMappingData,
)

from core.static_value_mapping.value_safety import (
    validate_static_assignment,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

MAPPING_READER_VERSION = "1.0.0"


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class EnhancedMappingReaderError(StaticValueMappingError):
    """Raised when an enhanced mapping cannot be read safely."""


# ==========================================================
# 3. CONFIGURATION VALIDATION
# ==========================================================

def validate_reader_config(
    config: EnhancedMappingConfig,
) -> None:

    if not isinstance(
        config,
        EnhancedMappingConfig,
    ):

        raise EnhancedMappingReaderError(
            "Invalid enhanced mapping configuration."
        )


# ==========================================================
# 4. SELECTED COLUMN VALIDATION
# ==========================================================

def validate_selected_mapping_columns(
    worksheet,
    config: EnhancedMappingConfig,
    header_row: int,
) -> None:
    """
    Validate the three selected physical mapping columns.

    Column selections must exist and contain headers.

    Header names are not hardcoded because different
    mapping workbooks may use different labels.
    """

    validate_reader_config(config)

    positions = (
        config.mapping_source_column,
        config.mapping_destination_column,
        config.mapping_type_column,
    )

    width = worksheet.max_column

    if max(positions) > width:

        raise EnhancedMappingReaderError(
            "Selected enhanced mapping column "
            "does not exist."
        )

    columns = read_column_definitions(
        worksheet,
        header_row,
        width,
    )

    selected = tuple(
        columns[position - 1]
        for position in positions
    )

    if not all(
        column.has_header
        for column in selected
    ):

        raise EnhancedMappingReaderError(
            "Source, destination and type mapping "
            "columns must contain headers."
        )


# ==========================================================
# 5. MAPPING TYPE CELL READING
# ==========================================================

def read_mapping_type_cell(
    cell,
) -> MappingType:
    """
    Read the mapping Type cell.

    Blank Type cells default to Map.

    Formulas and Excel error cells are not permitted.
    """

    if cell.data_type in ("f", "e"):

        raise EnhancedMappingReaderError(
            "Mapping type cannot contain "
            "a formula or Excel error."
        )

    return normalize_mapping_type(
        cell.value
    )


# ==========================================================
# 6. EMPTY MAPPING ROW CHECK
# ==========================================================

def is_empty_mapping_row(
    source_cell,
    destination_cell,
    type_cell,
) -> bool:
    """
    Ignore rows containing no meaningful mapping data.

    Numeric zero and Boolean False must never be
    treated as empty values.

    Whitespace in source and destination references
    is retained for subsequent validation.

    A whitespace-only Type cell is equivalent to
    a blank Type cell.
    """

    # Protected cells are never silently discarded.
    if any(
        cell.data_type in ("f", "e")
        for cell in (
            source_cell,
            destination_cell,
            type_cell,
        )
    ):

        return False

    source_empty = (
        source_cell.value is None
        or source_cell.value == ""
    )

    destination_empty = (
        destination_cell.value is None
        or destination_cell.value == ""
    )

    type_value = type_cell.value

    type_empty = (
        type_value is None
        or (
            isinstance(type_value, str)
            and not type_value.strip()
        )
    )

    return (
        source_empty
        and destination_empty
        and type_empty
    )


# ==========================================================
# 7. READ ONE ENHANCED MAPPING ROW
# ==========================================================

def read_enhanced_mapping_row(
    worksheet,
    row_number: int,
    config: EnhancedMappingConfig,
) -> EnhancedColumnMapping | None:
    """
    Read one enhanced mapping workbook row.

    Map assignments use the existing text-only
    column reference reader.

    Static assignments use the existing typed
    Excel cell reader and static safety validation.
    """

    source_cell = worksheet.cell(
        row=row_number,
        column=config.mapping_source_column,
    )

    destination_cell = worksheet.cell(
        row=row_number,
        column=config.mapping_destination_column,
    )

    type_cell = worksheet.cell(
        row=row_number,
        column=config.mapping_type_column,
    )

    if is_empty_mapping_row(
        source_cell,
        destination_cell,
        type_cell,
    ):

        return None

    try:

        mapping_type = read_mapping_type_cell(
            type_cell
        )

        destination_name = read_mapping_reference(
            destination_cell
        )

        if mapping_type is MappingType.MAP:

            source_name = read_mapping_reference(
                source_cell
            )

            # A row containing only an explicit Map
            # type is incomplete, not an empty row.
            if (
                not source_name.strip()
                and not destination_name.strip()
            ):

                raise EnhancedMappingReaderError(
                    "Map assignment contains no "
                    "source or destination reference."
                )

            return EnhancedColumnMapping(
                mapping_excel_row=row_number,
                destination_column_name=destination_name,
                mapping_type=MappingType.MAP,
                source_column_name=source_name,
            )

        if mapping_type is MappingType.STATIC:

            if not destination_name.strip():

                raise EnhancedMappingReaderError(
                    "Static assignment requires "
                    "a destination column."
                )

            static_cell = read_cell_data(
                source_cell
            )

            mapping = EnhancedColumnMapping(
                mapping_excel_row=row_number,
                destination_column_name=destination_name,
                mapping_type=MappingType.STATIC,
                static_cell=static_cell,
            )

            validate_static_assignment(mapping)

            return mapping

        raise EnhancedMappingReaderError(
            "Unsupported enhanced mapping type."
        )

    except (
        GeneralMigrationError,
        StaticValueMappingError,
    ) as exc:

        prefix = (
            f"Mapping workbook row {row_number}: "
        )

        message = str(exc)

        if not message.startswith(prefix):

            message = prefix + message

        raise EnhancedMappingReaderError(
            message
        ) from exc


# ==========================================================
# 8. READ ENHANCED MAPPING WORKBOOK
# ==========================================================

def read_enhanced_mapping_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    config: EnhancedMappingConfig,
    header_row: int = 1,
    data_start_row: int | None = None,
) -> EnhancedMappingData:
    """
    Read an enhanced Map + Static mapping workbook.

    Original workbook bytes are never modified.

    Physical mapping row positions are retained.
    Duplicate assignments are not consolidated here.

    Source and destination resolution belongs to
    the subsequent mapping resolution engine.
    """

    validate_reader_config(config)

    try:

        start_row = resolve_data_start_row(
            header_row,
            data_start_row,
        )

        with open_input_workbook(
            content,
            filename,
        ) as workbook:

            worksheet = select_worksheet(
                workbook,
                sheet_name,
            )

            validate_worksheet_size(
                worksheet
            )

            validate_selected_mapping_columns(
                worksheet,
                config,
                header_row,
            )

            validate_data_region_merges(
                worksheet,
                start_row,
                worksheet.max_column,
            )

            mappings = []

            for row_number in range(
                start_row,
                worksheet.max_row + 1,
            ):

                mapping = read_enhanced_mapping_row(
                    worksheet,
                    row_number,
                    config,
                )

                if mapping is not None:

                    mappings.append(mapping)

            reference = build_workbook_reference(
                content,
                filename,
                sheet_name,
                WorkbookRole.MAPPING,
                header_row,
                start_row,
            )

            return EnhancedMappingData(
                reference=reference,
                mappings=tuple(mappings),
            )

    except EnhancedMappingReaderError:

        raise

    except (
        GeneralMigrationError,
        StaticValueMappingError,
    ) as exc:

        raise EnhancedMappingReaderError(
            str(exc)
        ) from exc
