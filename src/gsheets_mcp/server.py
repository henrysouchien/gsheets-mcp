"""Low-level MCP server with strict, typed Google Sheets contracts."""

from __future__ import annotations

import difflib
import json
import logging
import re
import uuid
from dataclasses import dataclass
from functools import partial
from typing import Any, Callable

import anyio
from mcp import types
from mcp.server.lowlevel import NotificationOptions, Server
from mcp.server.stdio import stdio_server
from pydantic import BaseModel, TypeAdapter, ValidationError

from . import CONTRACT_VERSIONS, __version__, sheets_client
from .contracts import (
    ERROR_MODELS,
    INPUT_MODELS,
    LOCAL_ERROR_MODELS,
    LOCAL_INPUT_MODELS,
    LOCAL_RESULT_ADAPTERS,
    LOCAL_SUCCESS_MODELS,
    RESULT_ADAPTERS,
    ErrorEnvelope,
    OperationOutcome,
    RetryInstruction,
    StrictModel,
    ValidationDetails,
    ValidationIssue,
)
from .tools import HANDLERS

logger = logging.getLogger(__name__)

_SAFE_FIELD_RE = re.compile(r"[^A-Za-z0-9_.\[\]-]+")
_DUMMY_SPREADSHEET = "1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789"
_MAX_VALIDATION_ISSUES = 20
_MAX_VALIDATION_PATH_LENGTH = 256
_LOCAL_ACCOUNT_NOTE = (
    ' Optional "account" is the email of the signed-in Google account to act '
    "on (the default account when omitted); the result names the account used."
)
# Local-only description text. The shared descriptions below are broker 1.0
# wire text and must not change; local mode rewords or extends them here.
_LOCAL_REWORDINGS = {
    "gsheets_write_range": (
        "This is destructive and approval-gated by the gateway; inspect the target first.",
        "This is destructive, and nothing in local mode asks the user to approve it: "
        "confirm with the user before overwriting data, and inspect the target first.",
    ),
    "gsheets_clear_range": (
        "This is destructive and approval-gated; read the target first.",
        "This is destructive, and nothing in local mode asks the user to approve it: "
        "confirm with the user before clearing data, and read the target first.",
    ),
}
_LOCAL_TOOL_NOTES = {
    "gsheets_read_range": (
        ' A range without a tab, such as "A1:Z20", reads the first tab; list tabs '
        "only to read another tab."
    ),
    "gsheets_search_spreadsheets": (
        " Title words match in any order. When fewer than limit titles hold every "
        "word, up to five titles holding most of the words follow. When nothing "
        "matches, other_accounts_with_matches names the signed-in accounts where "
        "the same search finds spreadsheets."
    ),
}
_LOCAL_SPREADSHEET_SOURCE = (
    " Get spreadsheet from gsheets_search_spreadsheets results[n].spreadsheet, "
    "from drive-mcp gdrive_search, or from a pasted docs.google.com or "
    "drive.google.com link."
)
# Plausible tool names whose closest spelling is not the tool meant.
_LOCAL_TOOL_SYNONYMS = {
    "gsheets_search": "gsheets_search_spreadsheets",
    "gsheets_get_values": "gsheets_read_range",
    "gsheets_values": "gsheets_read_range",
}


def _local_description(
    name: str, description: str, input_model: type[StrictModel]
) -> str:
    """A tool's local-mode description: shared text plus local guidance."""
    if name in _LOCAL_REWORDINGS:
        shared, local = _LOCAL_REWORDINGS[name]
        if shared not in description:
            raise ValueError(f"{name}: shared description no longer holds {shared!r}")
        description = description.replace(shared, local)
    description += _LOCAL_TOOL_NOTES.get(name, "")
    if "spreadsheet" in input_model.model_fields:
        description += _LOCAL_SPREADSHEET_SOURCE
    return description + _LOCAL_ACCOUNT_NOTE


@dataclass(frozen=True)
class ToolSpec:
    """Single source of truth for discovery, validation, dispatch, and output."""

    name: str
    title: str
    description: str
    input_model: type[StrictModel]
    result_adapter: TypeAdapter
    error_model: type[ErrorEnvelope]
    handler: Callable[[StrictModel], StrictModel]
    example_arguments: StrictModel
    annotations: types.ToolAnnotations
    mutation_class: str
    contract_version: str
    # Local mode only: the success object that also names the account used.
    success_model: type[StrictModel] | None

    def definition(self) -> types.Tool:
        # Serialization mode requires defaulted discriminator fields that are
        # always present on the wire, such as status and operation.
        output_schema = self.result_adapter.json_schema(mode="serialization")
        variants = output_schema.get(
            "oneOf", output_schema.get("anyOf", [output_schema])
        )
        for variant in variants:
            if "$ref" in variant:
                variant = output_schema["$defs"][
                    variant["$ref"].removeprefix("#/$defs/")
                ]
            if variant.get("type") != "object":
                raise ValueError(f"{self.name} output schema variants must be objects")
        # MCP requires an explicit root type even for a union of object schemas.
        output_schema["type"] = "object"
        return types.Tool(
            name=self.name,
            title=self.title,
            description=self.description,
            inputSchema=self.input_model.model_json_schema(),
            outputSchema=output_schema,
            annotations=self.annotations,
            _meta={
                "gsheets/contractVersion": self.contract_version,
                "gsheets/mutationClass": self.mutation_class,
            },
        )

    @property
    def read_only(self) -> bool:
        return self.annotations.readOnlyHint is True


def _annotations(
    *,
    title: str,
    read_only: bool,
    destructive: bool,
    idempotent: bool,
) -> types.ToolAnnotations:
    return types.ToolAnnotations(
        title=title,
        readOnlyHint=read_only,
        destructiveHint=destructive,
        idempotentHint=idempotent,
        openWorldHint=True,
    )


def _build_spec(
    mode: str,
    name: str,
    *,
    title: str,
    description: str,
    example: dict[str, Any],
    read_only: bool,
    destructive: bool,
    idempotent: bool,
    mutation_class: str,
) -> ToolSpec:
    local = mode == "local"
    input_model = (LOCAL_INPUT_MODELS if local else INPUT_MODELS)[name]
    return ToolSpec(
        name=name,
        title=title,
        description=(
            _local_description(name, description, input_model) if local else description
        ),
        input_model=input_model,
        result_adapter=(LOCAL_RESULT_ADAPTERS if local else RESULT_ADAPTERS)[name],
        error_model=(LOCAL_ERROR_MODELS if local else ERROR_MODELS)[name],
        handler=HANDLERS[name],
        example_arguments=input_model.model_validate(example),
        annotations=_annotations(
            title=title,
            read_only=read_only,
            destructive=destructive,
            idempotent=idempotent,
        ),
        mutation_class=mutation_class,
        contract_version=CONTRACT_VERSIONS[mode],
        success_model=LOCAL_SUCCESS_MODELS[name] if local else None,
    )


def all_tool_specs(mode: str = "local") -> tuple[ToolSpec, ...]:
    """Return every tool of a mode's contract in stable display order.

    Loads no credentials. Broker mode advertises the subset `tool_specs` keeps.
    """
    _spec = partial(_build_spec, mode)
    return (
        _spec(
            "gsheets_list_tabs",
            title="List spreadsheet tabs",
            description=(
                "List tab titles and grid dimensions for a spreadsheet URL or ID; "
                "titles are not valid spreadsheet references. Use this before "
                "gsheets_read_range "
                "when the tab is unknown. The returned spreadsheet value is a normalized "
                "ID reusable by every sibling tool. "
                'Example: {"spreadsheet": "<spreadsheet-id-or-url>"}.'
            ),
            example={"spreadsheet": _DUMMY_SPREADSHEET},
            read_only=True,
            destructive=False,
            idempotent=True,
            mutation_class="read",
        ),
        _spec(
            "gsheets_read_range",
            title="Read a spreadsheet range",
            description=(
                "Read an A1 range from a spreadsheet URL or ID. Use gsheets_list_tabs first "
                "when the tab is unknown; pass the tab inside range, not as sheet_name. "
                "FORMULA returns formula text; formatted and unformatted modes return "
                "rendered values. Use gsheets_write_range or gsheets_append_rows to mutate. Example: "
                '{"spreadsheet": "<spreadsheet-id-or-url>", "range": "Sheet1!A1:D20"}.'
            ),
            example={"spreadsheet": _DUMMY_SPREADSHEET, "range": "Sheet1!A1:D20"},
            read_only=True,
            destructive=False,
            idempotent=True,
            mutation_class="read",
        ),
        _spec(
            "gsheets_write_range",
            title="Write a spreadsheet range",
            description=(
                "Overwrite an A1 range with USER_ENTERED values. This is destructive "
                "and approval-gated by the gateway; inspect the target first. A lost "
                "transport response has an uncertain outcome and must not be retried "
                "blindly. Use gsheets_append_rows to add rows instead; values must be a JSON "
                'matrix, not a string. Example: {"spreadsheet": "<id-or-url>", '
                '"range": "Sheet1!A1:B2", "values": [["Ticker", "PCTY"]]}.'
            ),
            example={
                "spreadsheet": _DUMMY_SPREADSHEET,
                "range": "Sheet1!A1:B2",
                "values": [["Ticker", "PCTY"], ["Revenue", 100.0]],
            },
            read_only=False,
            destructive=True,
            idempotent=False,
            mutation_class="overwrite",
        ),
        _spec(
            "gsheets_append_rows",
            title="Append spreadsheet rows",
            description=(
                "Append row-major values using Google Sheets table detection. This is "
                "non-idempotent: never repeat it after an uncertain response. Use "
                "gsheets_write_range for exact-cell replacement and read the table first. Values "
                'must be a JSON matrix, not a string. Example: {"spreadsheet": '
                '"<id-or-url>", "range": "Sheet1!A:B", "values": [["PCTY", 100]]}.'
            ),
            example={
                "spreadsheet": _DUMMY_SPREADSHEET,
                "range": "Sheet1!A:B",
                "values": [["PCTY", 100.0]],
            },
            read_only=False,
            destructive=False,
            idempotent=False,
            mutation_class="append",
        ),
        _spec(
            "gsheets_create_spreadsheet",
            title="Create a spreadsheet",
            description=(
                "Create a new spreadsheet file, not a tab. This is non-idempotent; "
                "retain the returned spreadsheet ID and never repeat after an uncertain "
                "response without checking Drive. Use gsheets_copy_spreadsheet when starting "
                'from existing tabs. Example: {"title": "[hank] Operating Comps - 2026-07-14"}.'
            ),
            example={"title": "[hank] Operating Comps - 2026-07-14"},
            read_only=False,
            destructive=False,
            idempotent=False,
            mutation_class="create",
        ),
        _spec(
            "gsheets_copy_spreadsheet",
            title="Copy a spreadsheet",
            description=(
                "Copy all or selected source tabs into a new spreadsheet file. The "
                "spreadsheet argument is the source and title names the destination. "
                "This is non-idempotent. Partial errors retain the destination ID and "
                "confirmed progress; inspect that destination instead of rerunning. Use "
                'gsheets_create_spreadsheet for a blank file. Example: {"spreadsheet": '
                '"<source-id-or-url>", "title": "Working Copy", "tabs": ["Comps"]}.'
            ),
            example={
                "spreadsheet": _DUMMY_SPREADSHEET,
                "title": "[hank] Working Copy - 2026-07-14",
                "tabs": ["Assumptions", "Comps"],
            },
            read_only=False,
            destructive=False,
            idempotent=False,
            mutation_class="multi_stage_create",
        ),
        _spec(
            "gsheets_search_spreadsheets",
            title="Search spreadsheets",
            description=(
                "Search local-mode Google Drive spreadsheet titles and return normalized "
                "IDs reusable as spreadsheet arguments. This searches files, not cell "
                "contents. Select results[n].spreadsheet, then use gsheets_list_tabs or "
                "gsheets_read_range; "
                "do not pass the title to sibling tools. It is absent from broker mode. "
                'Example: {"query": "operating comps", "limit": 10}.'
            ),
            example={"query": "operating comps", "limit": 10},
            read_only=True,
            destructive=False,
            idempotent=True,
            mutation_class="read",
        ),
        _spec(
            "gsheets_clear_range",
            title="Clear a spreadsheet range",
            description=(
                "Clear values from an A1 range without deleting cells or formatting. "
                "This is destructive and approval-gated; read the target first. Repeating "
                "a confirmed clear is idempotent, but an uncertain response still requires "
                "inspection. Use gsheets_write_range to replace rather than clear. Example: "
                '{"spreadsheet": "<id-or-url>", "range": "Sheet1!A2:D20"}.'
            ),
            example={"spreadsheet": _DUMMY_SPREADSHEET, "range": "Sheet1!A2:D20"},
            read_only=False,
            destructive=True,
            idempotent=True,
            mutation_class="clear",
        ),
        _spec(
            "gsheets_recalculate_range",
            title="Recalculate a formula range",
            description=(
                "Request custom-function recalculation by restoring a formula-only A1 "
                "range. Blank cells are allowed; any literal value rejects the call "
                "before clearing. The operation verifies formulas and performs at most "
                "one exact compensation write; it does not claim values are fresh. Use "
                "gsheets_read_range with FORMULA to inspect first. It is destructive and "
                'non-idempotent. Example: {"spreadsheet": "<id-or-url>", '
                '"range": "Comps!B2:H20"}.'
            ),
            example={"spreadsheet": _DUMMY_SPREADSHEET, "range": "Comps!B2:H20"},
            read_only=False,
            destructive=True,
            idempotent=False,
            mutation_class="recalculate",
        ),
    )


def tool_specs(mode: str | None = None) -> tuple[ToolSpec, ...]:
    """Return the credential-free, mode-specific registry."""
    selected_mode = sheets_client.token_mode() if mode is None else mode
    if selected_mode not in {"local", "broker"}:
        raise sheets_client.SheetsClientError(
            "invalid_configuration",
            "GSHEETS_TOKEN_MODE must be either 'local' or 'broker'.",
        )
    specs = all_tool_specs(selected_mode)
    if selected_mode == "broker":
        specs = tuple(
            spec for spec in specs if spec.name != "gsheets_search_spreadsheets"
        )
    return specs


def capabilities(mode: str | None = None) -> dict[str, Any]:
    """Return non-secret capability JSON derived from the live registry."""
    selected_mode = sheets_client.token_mode() if mode is None else mode
    specs = tool_specs(selected_mode)
    return {
        "package": "gsheets-mcp",
        "package_version": __version__,
        "contract_version": CONTRACT_VERSIONS[selected_mode],
        "mode": selected_mode,
        "tool_count": len(specs),
        "tools": [
            spec.definition().model_dump(mode="json", by_alias=True) for spec in specs
        ],
        "environment": {
            "GSHEETS_TOKEN_MODE": {
                "required": False,
                "values": ["local", "broker"],
                "default": "local",
            },
            "local": {
                "GOOGLE_ACCOUNTS_DIR": "optional override of the shared sign-in store (~/.config/google-accounts)",
                "GOOGLE_DEFAULT_ACCOUNT": "optional email overriding the store's default account",
            },
            "broker": {
                "GSHEETS_BROKER_URL": "required at call time",
                "GSHEETS_BROKER_SESSION_TOKEN": "required at call time",
            },
        },
    }


def _safe_path(location: tuple[Any, ...]) -> str:
    parts: list[str] = []
    for value in location:
        if isinstance(value, int):
            parts.append(f"[{value}]")
            continue
        cleaned = _SAFE_FIELD_RE.sub("_", str(value))[:64] or "field"
        if parts and not cleaned.startswith("["):
            parts.append(".")
        parts.append(cleaned)
    return ("".join(parts) or "arguments")[:_MAX_VALIDATION_PATH_LENGTH]


def _account_choice_message() -> str:
    """How to name an account, with the signed-in choices (no aliases)."""
    message = (
        "Use the email of a signed-in Google account, or omit account for the "
        "default account."
    )
    try:
        choices = sheets_client.account_choices()
    except Exception:
        choices = ""
    if choices:
        message += f" Signed-in accounts: {choices}."
    return message + " Names such as personal, work or all are not accepted."


def _local_issue_message(error: dict[str, Any], path: str, code: str) -> str | None:
    """Local mode names the allowed values or bounds; it never repeats the input."""
    error_type = str(error.get("type") or "")
    context = error.get("ctx") or {}
    if path == "account" and code in {"invalid_value", "invalid_type"}:
        return _account_choice_message()
    if error_type == "literal_error":
        return f"Use one of {context['expected']}."
    bounds = {
        "greater_than_equal": ("ge", "at least"),
        "less_than_equal": ("le", "at most"),
        "greater_than": ("gt", "greater than"),
        "less_than": ("lt", "less than"),
    }
    if error_type in bounds:
        key, words = bounds[error_type]
        return f"Use a number {words} {context[key]}."
    if error_type == "string_too_short":
        return "Use a non-empty value." if context.get("min_length") == 1 else (
            f"Use at least {context['min_length']} characters."
        )
    if error_type == "string_too_long":
        return f"Use at most {context['max_length']} characters."
    if error_type in {"too_short", "too_long"}:
        limit = context.get("min_length" if error_type == "too_short" else "max_length")
        items = "item" if limit == 1 else "items"
        words = "at least" if error_type == "too_short" else "at most"
        return f"Provide {words} {limit} {items}."
    if error_type == "string_pattern_mismatch":
        return "Use a value that is not blank."
    if error_type == "value_error" and context.get("error") is not None:
        reason = str(context["error"])
        return reason[:1].upper() + reason[1:] + "."
    return None


def _validation_issue(error: dict[str, Any], *, local: bool = False) -> ValidationIssue:
    error_type = str(error.get("type") or "")
    if error_type == "extra_forbidden":
        code = "unknown_field"
        message = "Remove this field."
    elif error_type == "missing":
        code = "required_field"
        message = "Add this required field."
    elif "type" in error_type or error_type.endswith("_parsing"):
        code = "invalid_type"
        message = "Use the type declared by the tool schema."
    else:
        code = "invalid_value"
        message = "Use a value allowed by the tool schema."
    path = _safe_path(tuple(error.get("loc") or ()))
    if local:
        message = _local_issue_message(error, path, code) or message
    return ValidationIssue(path=path, code=code, message=message)


def _validation_error(spec: ToolSpec, error: ValidationError) -> ErrorEnvelope:
    local = spec.success_model is not None
    issues = [
        _validation_issue(item, local=local)
        for item in error.errors(
            include_input=False,
            include_url=False,
            include_context=local,
        )[:_MAX_VALIDATION_ISSUES]
    ]
    allowed_fields = list(spec.input_model.model_fields)
    required_fields = [
        name
        for name, field in spec.input_model.model_fields.items()
        if field.is_required()
    ]
    return spec.error_model(
        operation=spec.name,
        error={
            "code": "invalid_arguments",
            "message": "Arguments do not match the tool contract.",
            "outcome": OperationOutcome(
                state="not_started",
                phase="validation",
                mutation_may_have_occurred=False,
            ),
            "retry": RetryInstruction(
                safe=True,
                automatic=False,
                action="correct_arguments",
            ),
            "validation": ValidationDetails[spec.input_model](
                issues=issues,
                allowed_fields=allowed_fields,
                required_fields=required_fields,
                example_arguments=spec.example_arguments,
            ),
        },
    )


def _safe_http_error(error: Exception) -> tuple[str, str, str]:
    status = getattr(getattr(error, "resp", None), "status", None)
    if status == 401:
        return (
            "google_api_unauthorized",
            "Google Sheets authorization failed after the bounded credential refresh.",
            "reconnect_google_sheets",
        )
    if status == 403:
        return (
            "google_api_forbidden",
            "Google Sheets rejected the request because access is not permitted.",
            "verify_permissions",
        )
    if status == 404:
        return (
            "spreadsheet_not_found",
            "The requested spreadsheet or range was not found.",
            "verify_spreadsheet_and_range",
        )
    if status == 429:
        return (
            "google_rate_limited",
            "Google Sheets rate limited the request.",
            "retry_later",
        )
    return (
        "google_api_error",
        "Google Sheets could not complete the request.",
        "retry_after_inspection",
    )


def _application_error(spec: ToolSpec, error: Exception) -> ErrorEnvelope:
    incident_id: str | None = None
    recovery = None
    retry_after = None

    if isinstance(error, sheets_client.SheetsClientError):
        details = error.details
        code = error.code
        message = str(error)
        state = details.get("outcome_state", "not_started")
        phase = details.get("phase", "prepare_request")
        mutation_may_have_occurred = bool(
            details.get("mutation_may_have_occurred", False)
        )
        retry_safe = bool(
            details.get("retry_safe", state in {"not_started", "unchanged"})
        )
        retry_automatic = bool(
            details.get(
                "retry_automatic",
                spec.read_only
                and code == "broker_session_expired"
                and state == "not_started",
            )
        )
        retry_action = str(details.get("retry_action") or "inspect_error")
        retry_after = details.get("retry_after_s")
        recovery = details.get("recovery")
    elif isinstance(error, sheets_client.HttpError):
        code, message, retry_action = _safe_http_error(error)
        state = "unchanged"
        phase = "google_request"
        mutation_may_have_occurred = False
        retry_safe = spec.read_only
        retry_automatic = False
    else:
        incident_id = uuid.uuid4().hex
        logger.error(
            "Unexpected Sheets tool failure; operation=%s incident_id=%s exception_type=%s",
            spec.name,
            incident_id,
            type(error).__name__,
        )
        code = "internal_error"
        message = "The tool encountered an unexpected internal error."
        state = "not_started" if spec.read_only else "uncertain"
        phase = "execute"
        mutation_may_have_occurred = not spec.read_only
        retry_safe = spec.read_only
        retry_automatic = False
        retry_action = "report_incident"

    return spec.error_model(
        operation=spec.name,
        error={
            "code": code,
            "message": message,
            "outcome": {
                "state": state,
                "phase": phase,
                "mutation_may_have_occurred": mutation_may_have_occurred,
            },
            "retry": {
                "safe": retry_safe,
                "automatic": retry_automatic,
                "action": retry_action,
                "retry_after_seconds": retry_after,
            },
            "recovery": recovery,
            "incident_id": incident_id,
        },
    )


def _call_result(
    spec: ToolSpec, payload: BaseModel, *, is_error: bool
) -> types.CallToolResult:
    validated = spec.result_adapter.validate_python(payload)
    structured = validated.model_dump(mode="json")
    return types.CallToolResult(
        content=[
            types.TextContent(
                type="text",
                text=json.dumps(structured, sort_keys=True, separators=(",", ":")),
            )
        ],
        structuredContent=structured,
        isError=is_error,
    )


def _unknown_tool_result(
    name: str,
    available: tuple[str, ...],
    unavailable: tuple[str, ...] = (),
    *,
    local: bool = False,
) -> types.CallToolResult:
    safe_name = _SAFE_FIELD_RE.sub("_", name)[:80] or "unknown"
    # The v1 cutover deliberately does not recognize retired namespaces. Only
    # help callers that have already selected the canonical ``gsheets_``
    # vocabulary and made a typo within it.
    match = (
        difflib.get_close_matches(
            safe_name,
            (*available, *unavailable),
            n=1,
            cutoff=0.55,
        )
        if safe_name.startswith("gsheets_")
        else []
    )
    if local and safe_name in _LOCAL_TOOL_SYNONYMS:
        match = [_LOCAL_TOOL_SYNONYMS[safe_name]]
    message = "Unknown Google Sheets tool."
    retry_action = "choose_advertised_tool"
    if local and safe_name.startswith("gsheets_") and "account" in safe_name:
        message += (
            " There is no account tool: pass account=<email> to any gsheets_* "
            "tool, or omit it for the default account."
        )
        try:
            choices = sheets_client.account_choices()
        except Exception:
            choices = ""
        if choices:
            message += f" Signed-in accounts: {choices}."
        retry_action = "use_account_argument"
    elif match:
        if match[0] in unavailable:
            message += (
                f" The closest canonical tool, {match[0]}, is unavailable in this mode."
            )
        else:
            message += f" Did you mean {match[0]}?"
    structured = {
        "status": "error",
        "operation": safe_name,
        "error": {
            "code": "unknown_tool",
            "message": message,
            "outcome": {
                "state": "not_started",
                "phase": "dispatch",
                "mutation_may_have_occurred": False,
            },
            "retry": {
                "safe": True,
                "automatic": False,
                "action": retry_action,
                "retry_after_seconds": None,
            },
            "validation": None,
            "recovery": None,
            "incident_id": None,
        },
    }
    return types.CallToolResult(
        content=[
            types.TextContent(type="text", text=json.dumps(structured, sort_keys=True))
        ],
        structuredContent=structured,
        isError=True,
    )


def _local_success(
    spec: ToolSpec, arguments: StrictModel, payload: BaseModel
) -> BaseModel:
    """Name the account a local-mode call acted on in its success object."""
    account = sheets_client.resolve_account(getattr(arguments, "account", None))
    extra: dict[str, Any] = {"account": account}
    fields = spec.success_model.model_fields
    if "other_accounts" in fields:
        extra["other_accounts"] = sheets_client.other_accounts(account)
    if "other_accounts_with_matches" in fields:
        # Only an empty search looks elsewhere, and only for whether it matches.
        extra["other_accounts_with_matches"] = (
            sheets_client.accounts_with_matches(payload.query, extra["other_accounts"])
            if payload.count == 0
            else []
        )
    return spec.success_model(**payload.model_dump(), **extra)


def create_server(mode: str | None = None) -> Server:
    """Create one immutable mode-specific MCP server."""
    selected_mode = sheets_client.token_mode() if mode is None else mode
    specs = tool_specs(selected_mode)
    by_name = {spec.name: spec for spec in specs}
    unavailable_by_name = {
        spec.name: spec
        for spec in all_tool_specs(selected_mode)
        if spec.name not in by_name
    }
    instructions = (
        "Strict Google Sheets tools. Pass spreadsheet IDs or docs.google.com URLs; "
        "use range for A1 notation. Results and errors are direct typed objects."
    )
    if selected_mode == "local":
        if sheets_client.signed_in_accounts():
            signed_in = (
                " Signed-in Google accounts: " + sheets_client.account_choices() + "."
            )
        else:
            signed_in = " No Google account is signed in yet. " + (
                sheets_client.LOGIN_HINT.format(email="<email>")
            )
        instructions += (
            " Use these gsheets_* tools when a task needs the user's Google "
            "Sheets; other Sheets connectors may reach only one account."
            + signed_in
            + " Every tool takes an optional account email and uses the default "
            "otherwise; a spreadsheet that is in another signed-in account is "
            "reported with the account to use."
        )
    server = Server("gsheets-mcp", version=__version__, instructions=instructions)

    @server.list_tools()
    async def list_tools() -> list[types.Tool]:
        return [spec.definition() for spec in specs]

    @server.call_tool(validate_input=False)
    async def call_tool(name: str, arguments: dict[str, Any]) -> types.CallToolResult:
        spec = by_name.get(name)
        if spec is None:
            unavailable_spec = unavailable_by_name.get(name)
            if unavailable_spec is not None:
                error = sheets_client.SheetsClientError(
                    "capability_unavailable",
                    "Spreadsheet title search is unavailable in broker mode; use a spreadsheet ID or URL.",
                    outcome_state="not_started",
                    phase="capability_check",
                    mutation_may_have_occurred=False,
                    retry_safe=False,
                    retry_automatic=False,
                    retry_action="use_spreadsheet_id_or_url",
                )
                return _call_result(
                    unavailable_spec,
                    _application_error(unavailable_spec, error),
                    is_error=True,
                )
            return _unknown_tool_result(
                name,
                tuple(by_name),
                tuple(unavailable_by_name),
                local=selected_mode == "local",
            )
        try:
            validated_arguments = spec.input_model.model_validate(arguments)
        except ValidationError as exc:
            return _call_result(spec, _validation_error(spec, exc), is_error=True)
        try:
            payload = await anyio.to_thread.run_sync(spec.handler, validated_arguments)
            if spec.success_model is not None:
                payload = await anyio.to_thread.run_sync(
                    _local_success, spec, validated_arguments, payload
                )
        except Exception as exc:
            return _call_result(spec, _application_error(spec, exc), is_error=True)
        try:
            return _call_result(spec, payload, is_error=False)
        except Exception as exc:
            return _call_result(spec, _application_error(spec, exc), is_error=True)

    return server


async def run_stdio(mode: str | None = None) -> None:
    """Run the strict server over stdio."""
    selected_mode = sheets_client.token_mode() if mode is None else mode
    server = create_server(selected_mode)
    async with stdio_server() as (read_stream, write_stream):
        await server.run(
            read_stream,
            write_stream,
            server.create_initialization_options(
                notification_options=NotificationOptions(),
                experimental_capabilities={
                    "gsheets": {"contract_version": CONTRACT_VERSIONS[selected_mode]},
                },
            ),
        )
