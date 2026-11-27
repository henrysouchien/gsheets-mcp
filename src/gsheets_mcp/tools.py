"""Synchronous Google Sheets tool implementations behind the MCP boundary."""

from __future__ import annotations

from typing import Callable

from . import sheets_client
from .contracts import (
    AppendRowsInput,
    AppendRowsSuccess,
    ClearRangeInput,
    ClearRangeSuccess,
    CopySpreadsheetInput,
    CopySpreadsheetSuccess,
    CreateSpreadsheetInput,
    CreateSpreadsheetSuccess,
    ListTabsInput,
    ListTabsSuccess,
    ReadRangeInput,
    ReadRangeSuccess,
    RecalculateRangeInput,
    RecalculateRangeSuccess,
    SearchSpreadsheetsInput,
    SearchSpreadsheetsSuccess,
    StrictModel,
    WriteRangeInput,
    WriteRangeSuccess,
)


def _account(arguments: StrictModel) -> str | None:
    """Account a local-mode call named; broker inputs have no such field."""
    return getattr(arguments, "account", None)


def _is_local(arguments: StrictModel) -> bool:
    """Local contract 1.1 inputs carry `account`; broker 1.0 inputs do not."""
    return "account" in type(arguments).model_fields


def _raise_if_range_rejected(
    arguments: StrictModel, service, spreadsheet_id: str, error: Exception, phase: str
) -> None:
    """In local mode, explain a refused range with the spreadsheet's tabs."""
    if _is_local(arguments) and sheets_client.is_range_rejection(error):
        raise sheets_client.invalid_range_error(
            service, spreadsheet_id, phase=phase
        ) from None


def _sheets_service(account: str | None = None):
    try:
        return sheets_client.get_sheets_service(account)
    except sheets_client.SheetsClientError:
        raise
    except Exception:
        raise sheets_client.SheetsClientError(
            "sheets_service_unavailable",
            "The Google Sheets client could not be initialized.",
            outcome_state="not_started",
            phase="initialize_client",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_automatic=False,
            retry_action="retry_after_inspection",
        ) from None


def _resolved_sheets(arguments: StrictModel):
    account = _account(arguments)
    spreadsheet_id = sheets_client.parse_spreadsheet_reference(
        arguments.spreadsheet, local=_is_local(arguments)
    )
    service = _sheets_service(account)
    try:
        spreadsheet_id, title = sheets_client.resolve_spreadsheet(
            service, spreadsheet_id
        )
    except sheets_client.SheetsClientError as error:
        if (
            error.code in {"spreadsheet_not_found", "google_api_forbidden"}
            and not sheets_client.is_broker_mode()
        ):
            sheets_client.raise_if_in_other_account(spreadsheet_id, account)
            if _is_local(arguments):
                raise sheets_client.not_visible_error(error, account) from None
        raise
    return service, spreadsheet_id, title


def list_tabs(arguments: ListTabsInput) -> ListTabsSuccess:
    service, spreadsheet_id, title = _resolved_sheets(arguments)
    return ListTabsSuccess(
        spreadsheet=spreadsheet_id,
        title=title,
        tabs=sheets_client.list_sheet_tabs(service, spreadsheet_id),
    )


def read_range(arguments: ReadRangeInput) -> ReadRangeSuccess:
    service, spreadsheet_id, _title = _resolved_sheets(arguments)
    try:
        values = sheets_client.read_sheet_range(
            service,
            spreadsheet_id,
            arguments.range,
            value_render_option=arguments.value_render_option,
            date_time_render_option=arguments.date_time_render_option,
        )
    except Exception as exc:
        _raise_if_range_rejected(arguments, service, spreadsheet_id, exc, "read_range")
        raise
    return ReadRangeSuccess(
        spreadsheet=spreadsheet_id,
        range=arguments.range,
        value_render_option=arguments.value_render_option,
        date_time_render_option=arguments.date_time_render_option,
        values=values,
    )


def write_range(arguments: WriteRangeInput) -> WriteRangeSuccess:
    service, spreadsheet_id, _title = _resolved_sheets(arguments)
    try:
        result = sheets_client.update_sheet_range(
            service,
            spreadsheet_id,
            arguments.range,
            arguments.values,
            value_input_option="USER_ENTERED",
        )
    except Exception as exc:
        if isinstance(exc, sheets_client.SheetsClientError):
            raise
        _raise_if_range_rejected(arguments, service, spreadsheet_id, exc, "write_range")
        raise sheets_client.mutation_failure(
            exc,
            phase="write_range",
            dispatched=True,
        ) from None
    return WriteRangeSuccess(
        spreadsheet=spreadsheet_id,
        range=result["range"],
        cell_count=result["cell_count"],
    )


def append_rows(arguments: AppendRowsInput) -> AppendRowsSuccess:
    service, spreadsheet_id, _title = _resolved_sheets(arguments)
    try:
        result = sheets_client.append_sheet_rows(
            service,
            spreadsheet_id,
            arguments.range,
            arguments.values,
            value_input_option="USER_ENTERED",
            insert_data_option="INSERT_ROWS",
        )
    except Exception as exc:
        if isinstance(exc, sheets_client.SheetsClientError):
            raise
        _raise_if_range_rejected(arguments, service, spreadsheet_id, exc, "append_rows")
        raise sheets_client.mutation_failure(
            exc,
            phase="append_rows",
            dispatched=True,
        ) from None
    return AppendRowsSuccess(
        spreadsheet=spreadsheet_id,
        range=result["range"],
        cell_count=result["cell_count"],
    )


def create_spreadsheet(arguments: CreateSpreadsheetInput) -> CreateSpreadsheetSuccess:
    service = _sheets_service(_account(arguments))
    try:
        result = sheets_client.create_spreadsheet(service, arguments.title)
    except Exception as exc:
        if isinstance(exc, sheets_client.SheetsClientError):
            raise
        raise sheets_client.mutation_failure(
            exc,
            phase="create_spreadsheet",
            dispatched=True,
        ) from None
    if not result["spreadsheet"]:
        raise sheets_client.SheetsClientError(
            "created_spreadsheet_identity_missing",
            "Google Sheets did not return the created spreadsheet ID.",
            outcome_state="uncertain",
            phase="create_spreadsheet",
            mutation_may_have_occurred=True,
            retry_safe=False,
            retry_automatic=False,
            retry_action="inspect_drive_before_retry",
        )
    return CreateSpreadsheetSuccess(**result)


def copy_spreadsheet(arguments: CopySpreadsheetInput) -> CopySpreadsheetSuccess:
    service, source_spreadsheet_id, _title = _resolved_sheets(arguments)
    result = sheets_client.copy_spreadsheet(
        service,
        source_spreadsheet_id,
        arguments.title,
        tabs=arguments.tabs,
    )
    return CopySpreadsheetSuccess(**result)


def search_spreadsheets(
    arguments: SearchSpreadsheetsInput,
) -> SearchSpreadsheetsSuccess:
    if sheets_client.is_broker_mode():
        raise sheets_client.SheetsClientError(
            "capability_unavailable",
            "Spreadsheet search is not available in broker mode.",
            outcome_state="not_started",
            phase="capability_check",
            mutation_may_have_occurred=False,
            retry_safe=False,
            retry_automatic=False,
            retry_action="use_spreadsheet_id_or_url",
        )
    drive_service = sheets_client.authenticate(_account(arguments))
    results = sheets_client.search_spreadsheets(
        drive_service,
        query=arguments.query,
        limit=arguments.limit,
    )
    return SearchSpreadsheetsSuccess(
        query=arguments.query,
        count=len(results),
        results=results,
    )


def clear_range(arguments: ClearRangeInput) -> ClearRangeSuccess:
    service, spreadsheet_id, _title = _resolved_sheets(arguments)
    try:
        result = sheets_client.clear_sheet_range(
            service,
            spreadsheet_id,
            arguments.range,
        )
    except Exception as exc:
        if isinstance(exc, sheets_client.SheetsClientError):
            raise
        _raise_if_range_rejected(arguments, service, spreadsheet_id, exc, "clear_range")
        raise sheets_client.mutation_failure(
            exc,
            phase="clear_range",
            dispatched=True,
        ) from None
    return ClearRangeSuccess(
        spreadsheet=spreadsheet_id,
        range=result["range"],
    )


def recalculate_range(arguments: RecalculateRangeInput) -> RecalculateRangeSuccess:
    service, spreadsheet_id, _title = _resolved_sheets(arguments)
    result = sheets_client.recalculate_sheet_range(
        service,
        spreadsheet_id,
        arguments.range,
        on_read_error=lambda exc: _raise_if_range_rejected(
            arguments, service, spreadsheet_id, exc, "read_formulas"
        ),
    )
    return RecalculateRangeSuccess(
        spreadsheet=spreadsheet_id,
        **result,
    )


HANDLERS: dict[str, Callable[[StrictModel], StrictModel]] = {
    "gsheets_list_tabs": list_tabs,
    "gsheets_read_range": read_range,
    "gsheets_write_range": write_range,
    "gsheets_append_rows": append_rows,
    "gsheets_create_spreadsheet": create_spreadsheet,
    "gsheets_copy_spreadsheet": copy_spreadsheet,
    "gsheets_search_spreadsheets": search_spreadsheets,
    "gsheets_clear_range": clear_range,
    "gsheets_recalculate_range": recalculate_range,
}
