"""Broker mode speaks wire contract 1.0 byte-for-byte.

Local mode (contract 1.1) gains account-aware wording, range errors, forgiving
links and search tiers. None of that may reach the Excel add-in's broker
sessions, so this pins what a broker client sees: instructions, every tool
definition, and the success and error payloads of representative calls,
against `fixtures/broker_contract_1_0.json`.

The fixture was captured from the 1.0 broker surface before the local-mode
ergonomics changes. Regenerate it only for a deliberate broker contract change:
    venv/bin/python tests/test_broker_contract_snapshot.py --write
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any
from unittest import mock
from unittest.mock import MagicMock

import anyio
import httplib2
from googleapiclient.errors import HttpError
from mcp import types

FIXTURE = Path(__file__).parent / "fixtures" / "broker_contract_1_0.json"
SPREADSHEET_ID = "1ZyXwVuTsRqPoNmLkJiHgFeDcBa9876543210"
URL = f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/edit"


def _http_error(status: int, message: str) -> HttpError:
    body = json.dumps({"error": {"code": status, "message": message}}).encode()
    return HttpError(httplib2.Response({"status": str(status)}), body)


def _service() -> MagicMock:
    """Sheets service: metadata resolves, value reads and writes reject the range."""
    service = MagicMock()
    service.spreadsheets.return_value.get.return_value.execute.return_value = {
        "spreadsheetId": SPREADSHEET_ID,
        "properties": {"title": "Operating Comps"},
        "sheets": [
            {
                "properties": {
                    "sheetId": 7,
                    "title": "Comps",
                    "index": 0,
                    "gridProperties": {"rowCount": 20, "columnCount": 8},
                }
            }
        ],
    }
    values = service.spreadsheets.return_value.values.return_value
    rejected = _http_error(400, "Unable to parse range: Data!A1")
    values.get.return_value.execute.side_effect = rejected
    values.update.return_value.execute.side_effect = rejected
    values.append.return_value.execute.side_effect = rejected
    values.clear.return_value.execute.side_effect = rejected
    return service


def _missing_service() -> MagicMock:
    service = MagicMock()
    service.spreadsheets.return_value.get.return_value.execute.side_effect = (
        _http_error(404, "Requested entity was not found.")
    )
    return service


CALLS: list[tuple[str, str, dict[str, Any], str]] = [
    ("success_list_tabs", "gsheets_list_tabs", {"spreadsheet": URL}, "ok"),
    ("unknown_field", "gsheets_list_tabs", {"spreadsheet_id": SPREADSHEET_ID}, "ok"),
    ("account_field", "gsheets_list_tabs", {"spreadsheet": SPREADSHEET_ID, "account": "personal"}, "ok"),
    ("enum_value", "gsheets_read_range", {"spreadsheet": SPREADSHEET_ID, "range": "A1", "value_render_option": "formula"}, "ok"),
    ("limit_bound", "gsheets_search_spreadsheets", {"query": "comps", "limit": 500}, "ok"),
    ("search_unavailable", "gsheets_search_spreadsheets", {"query": "comps"}, "ok"),
    ("blank_title", "gsheets_create_spreadsheet", {"title": " "}, "ok"),
    ("duplicate_tabs", "gsheets_copy_spreadsheet", {"spreadsheet": SPREADSHEET_ID, "title": "Copy", "tabs": ["A", "A"]}, "ok"),
    ("dry_run", "gsheets_write_range", {"spreadsheet": SPREADSHEET_ID, "range": "A1", "values": [["x"]], "dry_run": True}, "ok"),
    ("drive_link", "gsheets_list_tabs", {"spreadsheet": f"https://drive.google.com/file/d/{SPREADSHEET_ID}/view"}, "ok"),
    ("docs_link", "gsheets_list_tabs", {"spreadsheet": f"https://docs.google.com/document/d/{SPREADSHEET_ID}/edit"}, "ok"),
    ("bare_link", "gsheets_list_tabs", {"spreadsheet": f"docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/edit"}, "ok"),
    ("not_found", "gsheets_list_tabs", {"spreadsheet": SPREADSHEET_ID}, "missing"),
    ("bad_range_read", "gsheets_read_range", {"spreadsheet": SPREADSHEET_ID, "range": "Data!A1"}, "ok"),
    ("bad_range_write", "gsheets_write_range", {"spreadsheet": SPREADSHEET_ID, "range": "Data!A1", "values": [["x"]]}, "ok"),
    ("bad_range_recalculate", "gsheets_recalculate_range", {"spreadsheet": SPREADSHEET_ID, "range": "Data!A1"}, "ok"),
    ("unknown_tool_accounts", "gsheets_list_accounts", {}, "ok"),
    ("unknown_tool_search", "gsheets_search", {"query": "comps"}, "ok"),
    ("unknown_tool_values", "gsheets_get_values", {}, "ok"),
]


def broker_observations() -> dict[str, Any]:
    """What a broker-mode client sees, in a JSON-comparable form."""
    from gsheets_mcp import server as server_module
    from gsheets_mcp import sheets_client

    services = {"ok": _service, "missing": _missing_service}
    with mock.patch.dict(os.environ, {"GSHEETS_TOKEN_MODE": "broker"}):
        server = server_module.create_server("broker")

        async def list_tools():
            response = await server.request_handlers[types.ListToolsRequest](
                types.ListToolsRequest()
            )
            return response.root.tools

        tools = anyio.run(list_tools)
        calls = {}
        for label, name, arguments, service_kind in CALLS:
            factory = services[service_kind]
            with mock.patch.object(
                sheets_client, "get_sheets_service", lambda *_a, **_k: factory()
            ):

                async def call(name=name, arguments=arguments):
                    response = await server.request_handlers[types.CallToolRequest](
                        types.CallToolRequest(
                            params=types.CallToolRequestParams(
                                name=name, arguments=arguments
                            )
                        )
                    )
                    return response.root

                result = anyio.run(call)
            calls[label] = {
                "is_error": result.isError,
                "structured": result.structuredContent,
                "text": [item.text for item in result.content],
            }
    return {
        "instructions": server.instructions,
        "tools": [tool.model_dump(mode="json", by_alias=True) for tool in tools],
        "calls": calls,
    }


def test_broker_surface_matches_the_pinned_1_0_contract() -> None:
    expected = json.loads(FIXTURE.read_text(encoding="utf-8"))
    actual = json.loads(json.dumps(broker_observations()))

    assert actual["instructions"] == expected["instructions"]
    assert actual["tools"] == expected["tools"]
    assert actual["calls"].keys() == expected["calls"].keys()
    for label, observed in actual["calls"].items():
        assert observed == expected["calls"][label], label


if __name__ == "__main__":
    if sys.argv[1:] != ["--write"]:
        raise SystemExit("usage: tests/test_broker_contract_snapshot.py --write")
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
    FIXTURE.parent.mkdir(exist_ok=True)
    FIXTURE.write_text(
        json.dumps(broker_observations(), indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
    )
    print(f"wrote {FIXTURE}")
