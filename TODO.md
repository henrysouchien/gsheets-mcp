# TODO — gsheets-mcp

## Housekeeping — iCloud sync duplicates / cruft (filed 2026-06-04)

- **Clean ~4 macOS ` N` sync duplicates** caused by iCloud "Desktop & Documents" syncing `~/Documents`. Safe to delete: regenerable dirs (`node_modules`/`.venv`/`.next`/`cache`/`logs`/`build`) and inert git cruft (`.git/index 2`…`9`, `tmp_obj_*` — git never reads these). Verify any authored ` 2.md`/` 2.py` dupes with `diff` against the original before deleting. Root cause + reusable exclusion plan: `risk_module/docs/planning/ICLOUD_NOSYNC_EXCLUSION_PLAN.md`.

## Implicit state machines (filed 2026-11-29)

From the cross-repo audit run from `ai-excel-addin`
(`docs/qa/implicit-state-machine-audit-2026-11-29/sm-audit-satellites.md`, findings F2 and F4). Static audit; nothing reproduced.

- **A running server never picks up a Google re-login (F2, live).** `_local_creds` is written once at `src/gsheets_mcp/sheets_client.py:335` and never invalidated when `gsheets login` rewrites the token file, so a revoked or scope-short grant keeps answering "re-authorize" until the server restarts. Fix: re-read the token file when its mtime changes or when refresh fails. The same rule exists as a different implementation in `drive-mcp`, `gmail-mcp` and `gcal-mcp` (`src/google_accounts.py`); see `drive-mcp/TODO.md`.
- **Mutation outcome set by hand at about 23 sites (F4, no live defect).** `mutation_failure` (`sheets_client.py:793-801`, `:847-848`) derives `outcome.state` and both booleans, but about 23 callers pass literal `outcome_state=...` keyword sets, and `server.py:611-617` holds a second rule that maps any raw `HttpError` to `unchanged`. Mutating tools cannot reach that branch today. Fix: route every site through `mutation_failure` and delete the server-side rule.
