Global working rules live in `~/.claude/CLAUDE.md` and load automatically in every session.

This file is intentionally minimal — add only gsheets-mcp-specific guidance here.

- Broker mode (wire contract 1.0, used by the Excel add-in) must not change.
  `tests/test_broker_contract_snapshot.py` pins it against
  `tests/fixtures/broker_contract_1_0.json`; regenerate the fixture only for a
  deliberate broker contract change.
- Tool descriptions in `server.all_tool_specs` are shared with broker. Put
  local-only wording in `server._LOCAL_REWORDINGS`, `_LOCAL_TOOL_NOTES` or
  `_LOCAL_SPREADSHEET_SOURCE`, and gate local-only behaviour on local inputs
  (`tools._is_local`) or `spec.success_model`.
