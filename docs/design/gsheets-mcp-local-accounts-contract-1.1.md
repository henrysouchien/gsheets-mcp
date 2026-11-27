# Google Sheets MCP: local accounts, wire contract 1.1

Date: 2026-11-27

Parent design: `~/Jupyter/mcp/GOOGLE_ACCESS_DESIGN.md` (D1, D2). Builds on the
1.0 cutover in `gsheets-mcp-agent-ergonomics-full-cutover-plan.md`; every gate
in section 2 of that plan still holds.

## 1. Outcome

Agents can read, edit and create spreadsheets in either of Henry's two Google
accounts through this server, choosing the account by email. Broker mode, the
only mode the Excel add-in uses, is unchanged on the wire.

## 2. Why two contract versions

| Mode | Contract | Change |
|---|---|---|
| broker | `1.0` | None. Same tools, schemas, results, errors and metadata. |
| local | `1.1` | Optional `account` input on every tool; `account` on every success; `other_accounts` and `other_accounts_with_matches` on search; new error codes `spreadsheet_in_other_account`, `account_not_signed_in` and `invalid_range`; local-only description and error wording (section 3.1). |

A broker session already is one user's account. Advertising `account` there
would overstate what the mode can do, which the 1.0 plan forbids (gate 6,
truthful mode capabilities). So the 1.0 models are left byte-for-byte and the
local models are derived from them. Consumers pinned to broker `1.0` need no
change. Every tracked add-in launch config uses broker mode
(`deploy/mcp.local.template.json`, `deploy/mcp.production.json`).

## 3. Local contract 1.1

- **Input.** `account`: optional, an email address, on all nine tools. Omitted
  means the default account. Anything else unknown is still rejected.
- **Success.** Every success object adds `account`, the email acted on.
  `gsheets_search_spreadsheets` also adds `other_accounts`, the signed-in
  accounts the search did not cover.
- **Never cross accounts silently.** A spreadsheet that the chosen account
  cannot see is looked up, metadata only, in the other signed-in accounts. If
  one has it, the call fails with `spreadsheet_in_other_account`, outcome
  `not_started`, retry action `retry_with_other_account`, and a message naming
  the account to repeat the call with. Nothing is read from or written to the
  other account.
- **Unknown account.** `account_not_signed_in`, listing the signed-in accounts.
  The submitted value is not echoed (gate 3).
- **No aliases.** Accounts are named by email only.

### 3.1 Local replies that say what to do next

Added after the pass-3 agent-ergonomics audit
(`agent_ergonomics_audit/audit/pass_3_local_1.1/`), before 1.1 was released.
All of it is local only; `tests/test_broker_contract_snapshot.py` pins the
broker surface against `tests/fixtures/broker_contract_1_0.json`.

- **Search** matches title words in any order, newest first. When fewer than
  `limit` titles hold every word, up to five titles holding most of the words
  follow (the `drive-mcp` rule). `other_accounts_with_matches` (always
  present) lists the other signed-in accounts where the same search finds
  spreadsheets. It is checked only when this search found nothing, and no
  result from those accounts is returned.
- **`invalid_range`**: Google refused the range, either because it is not A1
  notation or because it names a missing tab. The message lists the tab titles
  and an example range. Outcome `unchanged`, retry action `correct_arguments`.
  The submitted range is not repeated back.
- **Not found anywhere**: `spreadsheet_not_found` and `google_api_forbidden`
  name the accounts that were checked, and say that titles and Docs or Drive
  file IDs are not spreadsheet IDs.
- **Argument errors** name the allowed values and bounds. A malformed
  `account` lists the signed-in emails. No alias is mapped.
- **Unknown tools**: a `gsheets_*` name about accounts is told that `account`
  is an argument, and given the signed-in accounts. `gsheets_search`,
  `gsheets_get_values` and `gsheets_values` are pointed at the tool meant.
- **Links**: `drive.google.com/file/d/<id>` and `drive.google.com/open?id=<id>`
  links, and links pasted without `https://`, are accepted. A Docs, Slides or
  Forms link is refused with a pointer to `drive-mcp`.
- **Sign-in errors** name the account, and end with the login command the
  user runs.
- **Descriptions**: write and clear no longer claim a gateway approval, which
  only broker mode has. Read explains that a range without a tab reads the
  first tab. Every tool that takes `spreadsheet` says where to get one.

## 4. Sign-in

Local mode now reads the shared store `~/.config/google-accounts`
(`GOOGLE_ACCOUNTS_DIR`, `GOOGLE_DEFAULT_ACCOUNT`) that `drive-mcp`, `gmail-mcp`
and `gcal-mcp` use. This server only reads it.

Removed from local mode: the repository-local `token.pickle` and
`drive_credentials.json`, `GOOGLE_TOKEN_FILE`, `GOOGLE_CREDENTIALS_FILE`,
`GSHEETS_HEADLESS`, the interactive consent flow, and deleting a token whose
scopes are short. A missing sign-in, missing permission or failed refresh now
fails closed with `local_credentials_missing`, `local_consent_incomplete` or
`local_credentials_expired`. Broker credential handling is untouched.

## 5. Implementation shape

- `contracts.py`: `LOCAL_INPUT_MODELS`, `LOCAL_SUCCESS_MODELS`,
  `LOCAL_ERROR_MODELS` and `LOCAL_RESULT_ADAPTERS`, derived from the 1.0 models.
- `server.py`: the registry is built per mode; `ToolSpec` carries its contract
  version; a local success is completed with the account after the handler.
- `sheets_client.py`: account resolution, per-account credentials, and the
  other-account lookup.
- `tools.py`: handlers pass the call's account to the service.
- `scripts/mcp_lint.py`: R-002/R-015 pin `1.1.0` and both contract versions;
  R-017 checks that only local mode advertises `account`. R-008 and R-016 were
  already failing at the previous HEAD against stale pins and are corrected.

## 6. Verification

- `venv/bin/python scripts/mcp_lint.py`: exit 0.
- `pytest`: 84 passed (79 before; five added for accounts and for the
  unchanged broker contract).
- Live, local mode over stdio: read in each account; create and write in the
  non-default account; the created spreadsheet read without `account` returns
  `spreadsheet_in_other_account`; unknown account lists the signed-in ones;
  `spreadsheet_id` is rejected as an unknown field.

## 7. Not done

- No deploy, restart, or change to any add-in config.
- `agent_ergonomics_audit/` has not been re-scored for 1.1.
