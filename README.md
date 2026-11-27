# gsheets-mcp

A strict, agent-friendly MCP server for Google Sheets. Version `1.1.0` exposes
one explicit CLI and direct structured results. Broker mode speaks wire contract
`1.0`, unchanged; local mode speaks `1.1`, which adds account selection.

## Tool contract

| Tool | Inputs | Broker | Local |
|---|---|---:|---:|
| `gsheets_list_tabs` | `spreadsheet` | yes | yes |
| `gsheets_read_range` | `spreadsheet`, `range`, optional render options | yes | yes |
| `gsheets_write_range` | `spreadsheet`, `range`, `values` | yes | yes |
| `gsheets_append_rows` | `spreadsheet`, `range`, `values` | yes | yes |
| `gsheets_create_spreadsheet` | `title` | yes | yes |
| `gsheets_copy_spreadsheet` | source `spreadsheet`, destination `title`, optional `tabs` | yes | yes |
| `gsheets_search_spreadsheets` | `query`, optional `limit` | no | yes |
| `gsheets_clear_range` | `spreadsheet`, `range` | yes | yes |
| `gsheets_recalculate_range` | `spreadsheet`, `range` | yes | yes |

`spreadsheet` accepts only a spreadsheet ID or a strict
`https://docs.google.com/spreadsheets/...` URL. Common tools never treat a title
as an identifier. In local mode, search by title first and pass the selected
`results[n].spreadsheet` ID to the next tool. `range` is A1 notation, preferably
including the tab (for example, `Comps!A1:H20`).

Inputs are closed-world, strictly typed JSON. Unknown fields—including plausible
fields such as `dry_run` and `idempotency_key`—are rejected. `values` must be a
non-empty two-dimensional JSON array, not a JSON-encoded string.

### Accounts (local mode, contract 1.1)

A local server can hold several signed-in Google accounts. Every local tool
takes an optional `account`, the account's email address; omit it for the
default account. Every success includes the `account` it acted on. Search also
lists `other_accounts` it did not cover and, when it found nothing,
`other_accounts_with_matches`: the other accounts where the same search finds
spreadsheets.

A call never crosses accounts on its own. When a spreadsheet is not in the
chosen account but is in another signed-in one, the call fails with
`spreadsheet_in_other_account` and a message naming the account to repeat it
with. An unknown account fails with `account_not_signed_in`, and an `account`
that is not an email address fails validation. Both list the signed-in
accounts; names such as `personal` or `all` are not accepted.

Local mode is more forgiving than broker mode in what it accepts and more
specific in what it reports:

- Search matches title words in any order, newest first. Up to five titles
  holding most of the words follow the full matches.
- `spreadsheet` also accepts `drive.google.com/file/d/<id>` links and links
  pasted without `https://`.
- A range that names a missing tab fails with `invalid_range`, which lists
  the tabs.
- A spreadsheet that no signed-in account can see is reported with the
  accounts that were checked.
- Argument errors name the allowed values.

Broker mode has no `account`: a broker session already is one user's account,
and its tools reject the field like any other unknown one.

## Results and failures

Successful calls return a direct object rather than JSON inside a string:

```json
{
  "status": "ok",
  "operation": "gsheets_read_range",
  "spreadsheet": "1AbCdEf...",
  "range": "Comps!A1:B2",
  "value_render_option": "FORMATTED_VALUE",
  "date_time_render_option": "FORMATTED_STRING",
  "values": [["Ticker", "PCTY"], ["Revenue", 100]]
}
```

Operational and validation failures set MCP `isError=true`. The structured
content carries a stable code plus explicit outcome and retry guidance:

```json
{
  "status": "error",
  "operation": "gsheets_write_range",
  "error": {
    "code": "operation_outcome_uncertain",
    "message": "The operation may have changed external state, but confirmation was lost.",
    "outcome": {
      "state": "uncertain",
      "phase": "write_range",
      "mutation_may_have_occurred": true
    },
    "retry": {
      "safe": false,
      "automatic": false,
      "action": "inspect_before_retry",
      "retry_after_seconds": null
    },
    "validation": null,
    "recovery": null,
    "incident_id": null
  }
}
```

Never blindly repeat append, create, copy, write, or recalculate after an
uncertain result. Copy failures can include destination progress. Recalculation
accepts only formulas plus blank cells, restores the exact formula matrix, and
verifies formulas; it does not claim that custom-function values are fresh.

## Install and inspect

Prerequisites are Python 3.10+ and a Google Cloud OAuth desktop client with the
Sheets and Drive APIs enabled.

```bash
"$(uv python find --system --managed-python 3.13.15)" -m venv --copies venv
venv/bin/python -m pip install -e .

venv/bin/gsheets-mcp --help
venv/bin/gsheets-mcp --version
venv/bin/gsheets-mcp capabilities --json
```

The bare command prints help and exits. Only `gsheets-mcp serve` starts the stdio
protocol server, and stdout is reserved for MCP frames while it runs. Discovery
and capabilities inspection do not load credentials.

## Local mode

Local mode is the default. It reads the shared Google sign-in store that the
other Google MCP servers on this machine use: `~/.config/google-accounts`
(override with `GOOGLE_ACCOUNTS_DIR`), holding one `<email>.json` token per
account and the default account's email in `default`
(`GOOGLE_DEFAULT_ACCOUNT` overrides it for one process).

This server only reads that store. It never opens a browser and never writes a
token. Sign an account in, or widen its permissions, with the login command
that ships with `drive-mcp` and `gmail-mcp`, from either checkout:

```bash
venv/bin/python -m src.google_accounts login you@example.com
```

A missing sign-in, a missing permission or an expired one fails closed with
`local_credentials_missing`, `local_consent_incomplete` or
`local_credentials_expired`. A local MCP configuration uses the installed
console script explicitly:

```json
{
  "mcpServers": {
    "gsheets-mcp": {
      "type": "stdio",
      "command": "/absolute/path/to/gsheets-mcp/venv/bin/gsheets-mcp",
      "args": ["serve"]
    }
  }
}
```

## Broker mode

Set `GSHEETS_TOKEN_MODE=broker` when a trusted token broker supplies per-user,
in-memory credentials. Calls then require `GSHEETS_BROKER_URL` and
`GSHEETS_BROKER_SESSION_TOKEN`. Broker discovery exposes exactly eight tools;
Drive title search is intentionally absent. Do not put broker tokens in tracked
configuration or command arguments.

```bash
GSHEETS_TOKEN_MODE=broker venv/bin/gsheets-mcp capabilities --json
GSHEETS_TOKEN_MODE=broker venv/bin/gsheets-mcp serve
```

An invalid mode fails closed. Broker credentials refresh proactively near expiry,
and Google 401 handling is bounded to one exact-request credential refresh.

## Development

```bash
venv/bin/python -m pip install -e '.[dev]'
venv/bin/python -m pytest -q
venv/bin/python scripts/mcp_lint.py
```

The lint command imports the live registry without credentials and verifies the
mode-specific tool sets, strict schemas, annotations, versions, dependency pins,
and absence of retired runtime paths.

## License

MIT
