"""Google Sheets and Drive helpers for gsheets-mcp."""

import json
import math
import os
import re
import time
from collections.abc import Callable
from datetime import datetime, timezone
from pathlib import Path
from urllib import error as urllib_error
from urllib import request as urllib_request
from urllib.parse import parse_qs, urljoin, urlparse

import google_auth_httplib2
from google.auth.credentials import Credentials as GoogleAuthCredentials
from google.auth.transport.requests import Request as GoogleAuthRequest
from google.oauth2.credentials import Credentials as OAuthCredentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError as HttpError
from googleapiclient.http import build_http

SHEETS_SCOPE = "https://www.googleapis.com/auth/spreadsheets"
# Either Drive scope lets local-mode search list spreadsheets.
DRIVE_SCOPES = (
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/drive.readonly",
)

GOOGLE_SHEET_MIME = "application/vnd.google-apps.spreadsheet"
SPREADSHEET_ID_PATTERN = re.compile(r"^[A-Za-z0-9_-]{20,}$")
# Real Sheets URLs may carry an account-qualifier segment (/u/<n>/) between
# /spreadsheets/ and /d/ when the browser session has multiple Google accounts.
# The suffix after the ID is anchored to the known UI endpoints so
# traversal-shaped paths (/d/<id>/../d/<other>) cannot pass validation.
SPREADSHEET_URL_PATH_PATTERN = re.compile(
    r"^/spreadsheets/(?:u/\d+/)?d/([A-Za-z0-9_-]+)"
    r"(?:/(?:edit|view|preview|copy|htmlview))?/?$"
)
BROKER_REFRESH_MARGIN_SECONDS = 60

VALID_VALUE_RENDER_OPTIONS = {
    "FORMATTED_VALUE",
    "UNFORMATTED_VALUE",
    "FORMULA",
}
VALID_DATETIME_RENDER_OPTIONS = {
    "SERIAL_NUMBER",
    "FORMATTED_STRING",
}

# Local mode reads the shared Google sign-in store: one <email>.json token per
# signed-in account, with the default account's email in the `default` file.
# The login command that ships with drive-mcp and gmail-mcp writes the store;
# this server only reads it and never opens a browser.
ACCOUNTS_DIR = Path(
    os.environ.get("GOOGLE_ACCOUNTS_DIR") or Path.home() / ".config" / "google-accounts"
).expanduser()

_cached_creds = None
_cached_broker_expires_at = 0
_local_creds: dict[str, OAuthCredentials] = {}


class SheetsClientError(RuntimeError):
    """Typed, user-safe error surfaced by MCP tools."""

    def __init__(self, code: str, message: str, **details) -> None:
        super().__init__(message)
        self.code = code
        self.details = details


def token_mode() -> str:
    """Return the validated immutable credential mode for this process."""
    raw_mode = os.environ.get("GSHEETS_TOKEN_MODE", "").strip().lower()
    if raw_mode in {"", "local"}:
        return "local"
    if raw_mode == "broker":
        return "broker"
    raise SheetsClientError(
        "invalid_configuration",
        "GSHEETS_TOKEN_MODE must be either 'local' or 'broker'.",
        outcome_state="not_started",
        phase="configuration",
        mutation_may_have_occurred=False,
        retry_safe=False,
        retry_action="correct_configuration",
    )


def is_broker_mode() -> bool:
    return token_mode() == "broker"


def invalidate_broker_credentials() -> None:
    """Discard only in-memory broker credentials after a Google 401."""
    global _cached_creds, _cached_broker_expires_at
    _cached_creds = None
    _cached_broker_expires_at = 0


def _broker_error(code: str, payload: dict | None = None) -> SheetsClientError:
    payload = payload or {}
    if code == "sheets_not_connected":
        return SheetsClientError(
            code,
            "Google Sheets is not connected; connect Google Sheets in Hank settings.",
            outcome_state="not_started",
            phase="broker_credentials",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_automatic=False,
            retry_action="connect_google_sheets",
        )
    if code == "broker_rate_limited":
        raw_retry_after = payload.get("retry_after_s")
        retry_after = (
            raw_retry_after
            if not isinstance(raw_retry_after, bool)
            and isinstance(raw_retry_after, (int, float))
            and math.isfinite(raw_retry_after)
            and raw_retry_after >= 0
            else None
        )
        return SheetsClientError(
            code,
            "The Google Sheets token broker rate limited this call.",
            retry_after_s=retry_after,
            outcome_state="not_started",
            phase="broker_credentials",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_automatic=False,
            retry_action="retry_later",
        )
    if code in {"auth_failed", "broker_session_expired"}:
        return SheetsClientError(
            "broker_session_expired",
            "The Google Sheets broker session expired and the child process must be replaced.",
            outcome_state="not_started",
            phase="broker_credentials",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_action="replace_child_process",
        )
    return SheetsClientError(
        "sheets_unavailable",
        "Google Sheets is temporarily unavailable.",
        outcome_state="not_started",
        phase="broker_credentials",
        mutation_may_have_occurred=False,
        retry_safe=True,
        retry_automatic=False,
        retry_action="retry_later",
    )


def _fetch_broker_token() -> tuple[str, int]:
    base_url = os.environ.get("GSHEETS_BROKER_URL", "").strip()
    session_token = os.environ.get("GSHEETS_BROKER_SESSION_TOKEN", "").strip()
    if not base_url or not session_token:
        raise SheetsClientError(
            "sheets_unavailable",
            "Google Sheets broker configuration is unavailable.",
            outcome_state="not_started",
            phase="broker_configuration",
            mutation_may_have_occurred=False,
            retry_safe=False,
            retry_automatic=False,
            retry_action="correct_configuration",
        )
    endpoint = urljoin(
        base_url.rstrip("/") + "/", "api/internal/google/sheets-access-token"
    )
    req = urllib_request.Request(
        endpoint,
        data=b"{}",
        headers={
            "Authorization": f"Bearer {session_token}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib_request.urlopen(req, timeout=10) as response:
            payload = json.loads(response.read())
    except urllib_error.HTTPError as exc:
        try:
            payload = json.loads(exc.read())
        except (ValueError, TypeError):
            payload = {}
        if not isinstance(payload, dict):
            payload = {}
        raise _broker_error(
            str(payload.get("error") or "sheets_unavailable"), payload
        ) from None
    except (urllib_error.URLError, TimeoutError, OSError, ValueError):
        raise _broker_error("sheets_unavailable") from None

    token = payload.get("access_token") if isinstance(payload, dict) else None
    expires_at = payload.get("expires_at") if isinstance(payload, dict) else None
    if (
        not isinstance(token, str)
        or not token
        or isinstance(expires_at, bool)
        or not isinstance(expires_at, (int, float))
        or not math.isfinite(expires_at)
    ):
        raise _broker_error("sheets_unavailable")
    return token, int(expires_at)


class BrokerCredentials(GoogleAuthCredentials):
    """In-memory credentials refreshed exclusively through the token broker."""

    def __init__(self) -> None:
        super().__init__()
        self.expiry = None

    def refresh(self, request) -> None:
        del request  # The broker uses its own bounded HTTP request.
        global _cached_broker_expires_at
        token, expires_at = _fetch_broker_token()
        self.token = token
        # google-auth compares expiry with a naive UTC datetime.
        self.expiry = datetime.fromtimestamp(expires_at, tz=timezone.utc).replace(
            tzinfo=None
        )
        _cached_broker_expires_at = expires_at


def _local_account_error(
    code: str, message: str, *, action: str = "sign_in_google_account"
) -> SheetsClientError:
    return SheetsClientError(
        code,
        message,
        outcome_state="not_started",
        phase="local_credentials",
        mutation_may_have_occurred=False,
        retry_safe=action == "use_signed_in_account",
        retry_automatic=False,
        retry_action=action,
    )


# How the user signs an account in or widens its permissions. This server only
# reads the shared store, so every sign-in error ends with this.
LOGIN_HINT = (
    "To sign an account in, the user runs the login command that ships with "
    "drive-mcp and gmail-mcp, from either checkout: "
    "venv/bin/python -m src.google_accounts login {email}. "
    "This server never opens a browser."
)
_DEFAULT_SOURCE = "GOOGLE_DEFAULT_ACCOUNT or the sign-in store's default file"


def signed_in_accounts() -> list[str]:
    """Emails with a token in the shared sign-in store."""
    return sorted(path.stem for path in ACCOUNTS_DIR.glob("*@*.json"))


def account_choices() -> str:
    """The signed-in accounts as text, the default one marked."""
    try:
        default = resolve_account(None)
    except SheetsClientError:
        default = None
    return ", ".join(
        f"{email} (default)" if email == default else email
        for email in signed_in_accounts()
    )


def resolve_account(account: str | None = None) -> str:
    """Return the signed-in account for a request; the default when omitted."""
    known = signed_in_accounts()
    requested = (account or "").strip()
    wanted = requested or (os.environ.get("GOOGLE_DEFAULT_ACCOUNT") or "").strip()
    if not wanted:
        default_file = ACCOUNTS_DIR / "default"
        if default_file.exists():
            wanted = default_file.read_text(encoding="utf-8").strip()
    for email in known:
        if email.lower() == wanted.lower():
            return email
    if not known:
        raise _local_account_error(
            "local_credentials_missing",
            "No Google account is signed in for local mode. "
            + LOGIN_HINT.format(email="<email>"),
        )
    listed = ", ".join(known)
    # Name the valid choices, never the submitted value.
    if requested:
        message = (
            f"The requested Google account is not signed in. Signed-in accounts: {listed}."
        )
    elif wanted:
        message = (
            f"The default Google account ({_DEFAULT_SOURCE}) is not signed in. "
            f"Pass account as one of the signed-in accounts: {listed}."
        )
    else:
        message = (
            f"No default Google account is set ({_DEFAULT_SOURCE}). "
            f"Pass account as one of the signed-in accounts: {listed}."
        )
    raise _local_account_error(
        "account_not_signed_in", message, action="use_signed_in_account"
    )


def other_accounts(account: str | None = None) -> list[str]:
    """Signed-in accounts other than the requested one."""
    chosen = resolve_account(account)
    return [email for email in signed_in_accounts() if email != chosen]


def _local_credentials(account: str | None, *, drive: bool) -> OAuthCredentials:
    email = resolve_account(account)
    hint = LOGIN_HINT.format(email=email)
    creds = _local_creds.get(email)
    if creds is None:
        try:
            creds = OAuthCredentials.from_authorized_user_file(
                str(ACCOUNTS_DIR / f"{email}.json")
            )
        except Exception:
            raise _local_account_error(
                "local_credentials_missing",
                f"The stored sign-in for {email} could not be read. {hint}",
            ) from None
        _local_creds[email] = creds
    granted = set(creds.scopes or [])
    if SHEETS_SCOPE not in granted or (drive and not granted.intersection(DRIVE_SCOPES)):
        raise _local_account_error(
            "local_consent_incomplete",
            f"{email} has not granted the permissions this tool needs; signing it "
            f"in again grants them. {hint}",
        )
    if not creds.valid:
        try:
            creds.refresh(GoogleAuthRequest())
        except Exception:
            raise _local_account_error(
                "local_credentials_expired",
                f"The sign-in for {email} has expired and could not be refreshed; "
                f"it needs to be signed in again. {hint}",
            ) from None
    return creds


def _get_credentials(account: str | None = None, *, drive: bool = False):
    """Return broker credentials, or the signed-in account's in local mode."""
    global _cached_creds, _cached_broker_expires_at

    if is_broker_mode():
        if _cached_creds is None:
            _cached_creds = BrokerCredentials()
        if (
            _cached_broker_expires_at - int(time.time())
            <= BROKER_REFRESH_MARGIN_SECONDS
        ):
            _cached_creds.refresh(None)
        return _cached_creds

    return _local_credentials(account, drive=drive)


def authenticate(account: str | None = None):
    """Return a Google Drive service for local-mode spreadsheet search."""
    creds = _get_credentials(account, drive=True)
    return build("drive", "v3", credentials=creds)


def get_sheets_service(account: str | None = None):
    """Return a Google Sheets service for the session or signed-in account."""
    creds = _get_credentials(account)
    if is_broker_mode():
        authed_http = google_auth_httplib2.AuthorizedHttp(
            creds,
            http=build_http(),
            max_refresh_attempts=1,
        )
        return build("sheets", "v4", http=authed_http)
    return build("sheets", "v4", credentials=creds)


def raise_if_in_other_account(spreadsheet_id: str, account: str | None) -> None:
    """Point at the signed-in account that holds a spreadsheet the chosen one lacks.

    Local mode never crosses accounts on its own; a miss in the chosen account
    becomes an error naming the account to repeat the call with.
    """
    chosen = resolve_account(account)
    for other in other_accounts(chosen):
        try:
            get_sheets_service(other).spreadsheets().get(
                spreadsheetId=spreadsheet_id, fields="spreadsheetId"
            ).execute()
        except Exception:
            continue
        raise SheetsClientError(
            "spreadsheet_in_other_account",
            f"The spreadsheet is not in {chosen}; it is in {other}. "
            f"Repeat the call with account set to {other}.",
            outcome_state="not_started",
            phase="verify_spreadsheet",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_automatic=False,
            retry_action="retry_with_other_account",
        )


def not_visible_error(error: SheetsClientError, account: str | None) -> SheetsClientError:
    """Restate a miss that no signed-in account can see, naming the accounts checked."""
    chosen = resolve_account(account)
    others = other_accounts(chosen)
    checked = chosen + (" or to " + ", ".join(others) if others else "")
    if error.code == "google_api_forbidden":
        message = (
            f"This spreadsheet is not shared with {checked}. Ask its owner to share "
            "it with one of these accounts, or check the ID."
        )
    else:
        message = (
            f"No spreadsheet with this ID is visible to {checked}. Titles and Google "
            "Docs or Drive file IDs are not spreadsheet IDs; find the spreadsheet "
            "with gsheets_search_spreadsheets."
        )
    return SheetsClientError(error.code, message, **error.details)


# Local mode also takes Drive file links and links pasted without https://.
DRIVE_FILE_PATH_PATTERN = re.compile(r"^/file/d/([A-Za-z0-9_-]+)(?:/(?:view|edit))?/?$")
OTHER_EDITOR_PATH_PATTERN = re.compile(r"^/(?:document|presentation|forms)/")


def _reference_error(message: str) -> SheetsClientError:
    return SheetsClientError(
        "invalid_spreadsheet_reference",
        message,
        outcome_state="not_started",
        phase="reference_validation",
        mutation_may_have_occurred=False,
        retry_safe=True,
        retry_action="correct_arguments",
    )


def _plain_https(parsed) -> bool:
    """An https URL with no user, password or port."""
    try:
        port = parsed.port
    except ValueError:
        return False
    return (
        parsed.scheme == "https"
        and parsed.username is None
        and parsed.password is None
        and port is None
    )


def _local_reference(value: str) -> str:
    """Reduce a Drive file link to its ID and add a missing https://."""
    if value.lower().startswith(("docs.google.com/", "drive.google.com/")):
        value = "https://" + value
    parsed = urlparse(value)
    if not _plain_https(parsed):
        return value
    if parsed.hostname == "docs.google.com" and OTHER_EDITOR_PATH_PATTERN.match(
        parsed.path
    ):
        raise _reference_error(
            "This is a Google Docs, Slides or Forms link, not a spreadsheet; read it "
            "with drive-mcp's gdrive_read_file."
        )
    if parsed.hostname == "drive.google.com":
        file_match = DRIVE_FILE_PATH_PATTERN.fullmatch(parsed.path)
        if file_match:
            return file_match.group(1)
        ids = parse_qs(parsed.query).get("id", [])
        if parsed.path.rstrip("/") == "/open" and len(ids) == 1:
            return ids[0]
    return value


_LOCAL_REFERENCE_FORMS = (
    "Provide a spreadsheet ID, an https://docs.google.com/spreadsheets/d/<id> link, "
    "or a drive.google.com/file/d/<id> link"
)


def parse_spreadsheet_reference(spreadsheet: str, *, local: bool = False) -> str:
    """Parse a strict Sheets URL or ID without loading credentials.

    Local mode also accepts drive.google.com file links and links without
    https://, and names the accepted forms when it refuses one.
    """
    value = spreadsheet.strip()
    if local:
        value = _local_reference(value)
    parsed = urlparse(value)
    if parsed.scheme or parsed.netloc:
        path_match = SPREADSHEET_URL_PATH_PATTERN.fullmatch(parsed.path)
        if (
            not _plain_https(parsed)
            or parsed.hostname != "docs.google.com"
            or path_match is None
        ):
            raise _reference_error(
                f"{_LOCAL_REFERENCE_FORMS}."
                if local
                else "Provide a Google Sheets spreadsheet ID or a strict docs.google.com Sheets URL."
            )
        value = path_match.group(1)

    if not SPREADSHEET_ID_PATTERN.fullmatch(value):
        raise _reference_error(
            f"{_LOCAL_REFERENCE_FORMS}; titles are not accepted. Find a spreadsheet "
            "by title with gsheets_search_spreadsheets."
            if local
            else "Provide a Google Sheets spreadsheet ID or a strict docs.google.com Sheets URL; titles are not accepted."
        )
    return value


def resolve_spreadsheet(sheets_service, spreadsheet: str) -> tuple[str, str]:
    """Verify a Sheets URL/ID and return its normalized ID and title."""
    spreadsheet_id = parse_spreadsheet_reference(spreadsheet)
    try:
        metadata = (
            sheets_service.spreadsheets()
            .get(
                spreadsheetId=spreadsheet_id,
                fields="spreadsheetId,properties(title)",
            )
            .execute()
        )
    except Exception as exc:
        if isinstance(exc, SheetsClientError):
            raise
        raise mutation_failure(
            exc,
            phase="verify_spreadsheet",
            dispatched=False,
        ) from None
    return (
        metadata.get("spreadsheetId", spreadsheet_id),
        metadata.get("properties", {}).get("title", ""),
    )


SHEET_PROPERTIES_FIELDS = (
    "sheets(properties(sheetId,title,index,gridProperties(rowCount,columnCount)))"
)


def _list_sheet_properties(sheets_service, spreadsheet_id: str) -> list[dict]:
    """List tab properties in a spreadsheet, including sheet IDs."""
    spreadsheet = (
        sheets_service.spreadsheets()
        .get(
            spreadsheetId=spreadsheet_id,
            fields=SHEET_PROPERTIES_FIELDS,
        )
        .execute()
    )
    return _parse_sheet_properties(spreadsheet)


def _parse_sheet_properties(spreadsheet: dict) -> list[dict]:
    tabs = []
    for sheet in spreadsheet.get("sheets", []):
        props = sheet.get("properties", {})
        grid = props.get("gridProperties", {})
        tabs.append(
            {
                "sheet_id": props.get("sheetId", 0),
                "title": props.get("title", ""),
                "index": props.get("index", 0),
                "row_count": grid.get("rowCount", 0),
                "column_count": grid.get("columnCount", 0),
            }
        )
    return tabs


def list_sheet_tabs(sheets_service, spreadsheet_id: str) -> list[dict]:
    """List tabs in a spreadsheet."""
    tabs = []
    for tab in _list_sheet_properties(sheets_service, spreadsheet_id):
        tabs.append(
            {
                "sheet_id": tab["sheet_id"],
                "title": tab["title"],
                "index": tab["index"],
                "row_count": tab["row_count"],
                "column_count": tab["column_count"],
            }
        )
    return tabs


def read_sheet_range(
    sheets_service,
    spreadsheet_id: str,
    range_a1: str,
    value_render_option: str = "FORMATTED_VALUE",
    date_time_render_option: str = "FORMATTED_STRING",
) -> list[list]:
    """Read values from a spreadsheet range with render option controls."""
    if value_render_option not in VALID_VALUE_RENDER_OPTIONS:
        raise ValueError(
            f"Invalid value_render_option '{value_render_option}'. "
            f"Must be one of: {sorted(VALID_VALUE_RENDER_OPTIONS)}"
        )
    if date_time_render_option not in VALID_DATETIME_RENDER_OPTIONS:
        raise ValueError(
            f"Invalid date_time_render_option '{date_time_render_option}'. "
            f"Must be one of: {sorted(VALID_DATETIME_RENDER_OPTIONS)}"
        )

    result = (
        sheets_service.spreadsheets()
        .values()
        .get(
            spreadsheetId=spreadsheet_id,
            range=range_a1,
            valueRenderOption=value_render_option,
            dateTimeRenderOption=date_time_render_option,
        )
        .execute()
    )
    return result.get("values", [])


def update_sheet_range(
    sheets_service,
    spreadsheet_id: str,
    range_a1: str,
    values: list[list],
    value_input_option: str = "USER_ENTERED",
) -> dict:
    """Update a spreadsheet range with values."""
    if (
        not isinstance(values, list)
        or not values
        or any(not isinstance(row, list) for row in values)
    ):
        raise ValueError("values must be a non-empty list of lists")

    result = (
        sheets_service.spreadsheets()
        .values()
        .update(
            spreadsheetId=spreadsheet_id,
            range=range_a1,
            valueInputOption=value_input_option,
            body={"values": values},
        )
        .execute()
    )
    return {
        "cell_count": result.get("updatedCells", 0),
        "range": result.get("updatedRange", range_a1),
    }


def append_sheet_rows(
    sheets_service,
    spreadsheet_id: str,
    range_a1: str,
    values: list[list],
    value_input_option: str = "USER_ENTERED",
    insert_data_option: str = "INSERT_ROWS",
) -> dict:
    """Append rows to a spreadsheet range."""
    if (
        not isinstance(values, list)
        or not values
        or any(not isinstance(row, list) for row in values)
    ):
        raise ValueError("values must be a non-empty list of lists")

    result = (
        sheets_service.spreadsheets()
        .values()
        .append(
            spreadsheetId=spreadsheet_id,
            range=range_a1,
            valueInputOption=value_input_option,
            insertDataOption=insert_data_option,
            body={"values": values},
        )
        .execute()
    )
    updates = result.get("updates", {})
    return {
        "cell_count": updates.get("updatedCells", 0),
        "range": updates.get("updatedRange", range_a1),
    }


def create_spreadsheet(sheets_service, title: str) -> dict:
    """Create a new spreadsheet and return normalized metadata."""
    result = (
        sheets_service.spreadsheets()
        .create(
            body={"properties": {"title": title}},
            fields="spreadsheetId,spreadsheetUrl",
        )
        .execute()
    )
    return {
        "spreadsheet": result.get("spreadsheetId", ""),
        "title": title,
        "url": result.get("spreadsheetUrl", ""),
    }


def _http_status(error: Exception) -> int | None:
    status = getattr(getattr(error, "resp", None), "status", None)
    return status if isinstance(status, int) else None


def is_range_rejection(error: Exception) -> bool:
    """Whether Google refused a range that is not A1 notation or names no tab."""
    if _http_status(error) != 400:
        return False
    content = getattr(error, "content", b"")
    if isinstance(content, bytes):
        content = content.decode("utf-8", errors="ignore")
    detail = f"{getattr(error, 'reason', '')} {content}"
    return "Unable to parse range" in detail


def _a1_tab(title: str) -> str:
    """A tab title as written in A1 notation."""
    plain = re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", title) and not re.fullmatch(
        r"[A-Za-z]{1,3}[0-9]+", title
    )
    return title if plain else "'" + title.replace("'", "''") + "'"


# A range error lists at most this many tab titles.
MAX_LISTED_TABS = 30


def invalid_range_error(
    sheets_service, spreadsheet_id: str, *, phase: str
) -> SheetsClientError:
    """A range Google refused, explained with the spreadsheet's tab titles.

    Google applied nothing, so the call is safe to repeat with a corrected range.
    The submitted range is not repeated back.
    """
    try:
        titles = [tab["title"] for tab in list_sheet_tabs(sheets_service, spreadsheet_id)]
    except Exception:
        titles = []
    message = "The range is not A1 notation or names a tab this spreadsheet does not have."
    if titles:
        listed = ", ".join(titles[:MAX_LISTED_TABS])
        if len(titles) > MAX_LISTED_TABS:
            listed += f" and {len(titles) - MAX_LISTED_TABS} more"
        message += f" Tabs: {listed}. Example range: {_a1_tab(titles[0])}!A1:Z20."
    return SheetsClientError(
        "invalid_range",
        message,
        outcome_state="unchanged",
        phase=phase,
        mutation_may_have_occurred=False,
        retry_safe=True,
        retry_automatic=False,
        retry_action="correct_arguments",
    )


def mutation_failure(
    error: Exception,
    *,
    phase: str,
    dispatched: bool,
    partial: bool = False,
    recovery: dict | None = None,
) -> SheetsClientError:
    """Convert a mutation exception to a safe phase-aware error."""
    status = _http_status(error)
    if partial:
        state = "partial"
    elif not dispatched:
        state = "not_started"
    elif status is not None and 400 <= status < 500:
        state = "unchanged"
    else:
        state = "uncertain"

    if status == 401:
        code = "google_api_unauthorized"
        message = (
            "Google Sheets authorization failed after the bounded credential refresh."
        )
        action = "reconnect_google_sheets"
    elif status == 403:
        code = "google_api_forbidden"
        message = (
            "Google Sheets rejected the operation because access is not permitted."
        )
        action = "verify_permissions"
    elif status == 404:
        code = "spreadsheet_not_found"
        message = "The requested spreadsheet or range was not found."
        action = "verify_spreadsheet_and_range"
    elif status == 429:
        code = "google_rate_limited"
        message = "Google Sheets rate limited the operation."
        action = "retry_later_after_inspection"
    elif status is not None and 400 <= status < 500:
        code = "google_request_rejected"
        message = "Google Sheets rejected the operation without applying it."
        action = "correct_request"
    elif state == "not_started":
        code = "google_request_not_started"
        message = "The Google Sheets request failed before the requested operation was dispatched."
        action = "retry_after_inspection"
    elif state == "partial":
        code = "operation_partial"
        message = "The operation changed external state but did not finish."
        action = "inspect_partial_state"
    else:
        code = "operation_outcome_uncertain"
        message = (
            "The operation may have changed external state, but confirmation was lost."
        )
        action = "inspect_before_retry"

    return SheetsClientError(
        code,
        message,
        outcome_state=state,
        phase=phase,
        mutation_may_have_occurred=state in {"uncertain", "partial"},
        retry_safe=state in {"not_started", "unchanged"},
        retry_automatic=False,
        retry_action=action,
        recovery=recovery,
    )


def _copy_progress(
    *,
    spreadsheet: str,
    url: str,
    selected_tabs: list[dict],
    confirmed_tabs: list[str],
    active_tab: str | None,
    active_tab_state: str,
    finalization_state: str,
) -> dict:
    remaining = [
        tab["title"] for tab in selected_tabs if tab["title"] not in set(confirmed_tabs)
    ]
    return {
        "kind": "copy_progress",
        "destination_spreadsheet": spreadsheet,
        "destination_url": url,
        "confirmed_tabs": list(confirmed_tabs),
        "active_tab": active_tab,
        "active_tab_state": active_tab_state,
        "remaining_tabs": remaining,
        "finalization_state": finalization_state,
    }


def copy_spreadsheet(
    sheets_service,
    source_spreadsheet_id: str,
    title: str,
    tabs: list[str] | None = None,
) -> dict:
    """Copy tabs while retaining destination progress after creation."""
    requested_tabs = set(tabs) if tabs is not None else None
    try:
        source_meta = (
            sheets_service.spreadsheets()
            .get(
                spreadsheetId=source_spreadsheet_id,
                fields=f"properties(locale,timeZone),namedRanges(name),{SHEET_PROPERTIES_FIELDS}",
            )
            .execute()
        )
    except Exception as exc:
        raise mutation_failure(
            exc,
            phase="read_source_metadata",
            dispatched=False,
        ) from None

    source_tabs = _parse_sheet_properties(source_meta)
    if not source_tabs:
        raise SheetsClientError(
            "source_has_no_tabs",
            "The source spreadsheet has no tabs to copy.",
            outcome_state="not_started",
            phase="validate_source_tabs",
            mutation_may_have_occurred=False,
            retry_safe=False,
            retry_automatic=False,
            retry_action="choose_another_source",
        )

    if requested_tabs is None:
        selected_tabs = source_tabs
    else:
        selected_tabs = [tab for tab in source_tabs if tab["title"] in requested_tabs]
        selected_titles = {tab["title"] for tab in selected_tabs}
        missing_tabs = [tab for tab in tabs or [] if tab not in selected_titles]
        if missing_tabs:
            raise SheetsClientError(
                "tabs_not_found",
                "One or more requested tabs do not exist in the source spreadsheet.",
                outcome_state="not_started",
                phase="validate_source_tabs",
                mutation_may_have_occurred=False,
                retry_safe=True,
                retry_automatic=False,
                retry_action="use_listed_tab_titles",
            )

    try:
        create_result = (
            sheets_service.spreadsheets()
            .create(
                body={"properties": {"title": title}},
                fields="spreadsheetId,spreadsheetUrl,properties(locale,timeZone),sheets(properties(sheetId,title,index))",
            )
            .execute()
        )
    except Exception as exc:
        raise mutation_failure(
            exc,
            phase="create_destination",
            dispatched=True,
        ) from None

    new_spreadsheet_id = create_result.get("spreadsheetId", "")
    spreadsheet_url = create_result.get("spreadsheetUrl", "")
    if not new_spreadsheet_id:
        raise SheetsClientError(
            "destination_identity_missing",
            "Google Sheets created an unconfirmed destination without returning its ID.",
            outcome_state="uncertain",
            phase="create_destination",
            mutation_may_have_occurred=True,
            retry_safe=False,
            retry_automatic=False,
            retry_action="inspect_drive_before_retry",
        )

    created_sheets = create_result.get("sheets", [])
    default_sheet_id = None
    if len(created_sheets) == 1:
        default_sheet_id = created_sheets[0].get("properties", {}).get("sheetId")
    for sheet in created_sheets:
        props = sheet.get("properties", {})
        if props.get("title") == "Sheet1":
            default_sheet_id = props.get("sheetId")
            break
    if default_sheet_id is None:
        recovery = _copy_progress(
            spreadsheet=new_spreadsheet_id,
            url=spreadsheet_url,
            selected_tabs=selected_tabs,
            confirmed_tabs=[],
            active_tab=None,
            active_tab_state="not_started",
            finalization_state="not_started",
        )
        raise SheetsClientError(
            "copy_partial",
            "The destination was created but its default tab could not be identified.",
            outcome_state="partial",
            phase="inspect_destination",
            mutation_may_have_occurred=True,
            retry_safe=False,
            retry_automatic=False,
            retry_action="inspect_destination",
            recovery=recovery,
        )

    copied_tabs: list[dict] = []
    confirmed_titles: list[str] = []
    for source_tab in selected_tabs:
        active_title = source_tab["title"]
        try:
            copied_props = (
                sheets_service.spreadsheets()
                .sheets()
                .copyTo(
                    spreadsheetId=source_spreadsheet_id,
                    sheetId=source_tab["sheet_id"],
                    body={"destinationSpreadsheetId": new_spreadsheet_id},
                )
                .execute()
            )
        except Exception as exc:
            recovery = _copy_progress(
                spreadsheet=new_spreadsheet_id,
                url=spreadsheet_url,
                selected_tabs=selected_tabs,
                confirmed_tabs=confirmed_titles,
                active_tab=active_title,
                active_tab_state="uncertain",
                finalization_state="not_started",
            )
            raise mutation_failure(
                exc,
                phase="copy_tabs",
                dispatched=True,
                partial=True,
                recovery=recovery,
            ) from None
        copied_sheet_id = copied_props.get("sheetId")
        if copied_sheet_id is None:
            recovery = _copy_progress(
                spreadsheet=new_spreadsheet_id,
                url=spreadsheet_url,
                selected_tabs=selected_tabs,
                confirmed_tabs=confirmed_titles,
                active_tab=active_title,
                active_tab_state="uncertain",
                finalization_state="not_started",
            )
            raise SheetsClientError(
                "copy_partial",
                "A tab copy was not confirmed after the destination was created.",
                outcome_state="partial",
                phase="copy_tabs",
                mutation_may_have_occurred=True,
                retry_safe=False,
                retry_automatic=False,
                retry_action="inspect_destination",
                recovery=recovery,
            )
        copied_tabs.append(
            {
                "source_title": source_tab["title"],
                "copied_sheet_id": copied_sheet_id,
            }
        )
        confirmed_titles.append(active_title)

    batch_requests = [{"deleteSheet": {"sheetId": default_sheet_id}}]
    for index, copied_tab in enumerate(copied_tabs):
        batch_requests.append(
            {
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": copied_tab["copied_sheet_id"],
                        "title": copied_tab["source_title"],
                        "index": index,
                    },
                    "fields": "title,index",
                }
            }
        )

    try:
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=new_spreadsheet_id,
            body={"requests": batch_requests},
        ).execute()
    except Exception as exc:
        recovery = _copy_progress(
            spreadsheet=new_spreadsheet_id,
            url=spreadsheet_url,
            selected_tabs=selected_tabs,
            confirmed_tabs=confirmed_titles,
            active_tab=None,
            active_tab_state="not_started",
            finalization_state="uncertain",
        )
        raise mutation_failure(
            exc,
            phase="finalize_destination",
            dispatched=True,
            partial=True,
            recovery=recovery,
        ) from None

    warnings: list[dict] = []
    named_ranges = sorted(
        named_range.get("name", "")
        for named_range in source_meta.get("namedRanges", [])
    )
    if named_ranges:
        warnings.append(
            {
                "code": "named_ranges_not_copied",
                "message": (
                    f"{len(named_ranges)} spreadsheet-level named range(s) were not copied; "
                    "tab-level copy cannot carry them."
                ),
            }
        )
    source_props = source_meta.get("properties", {})
    copy_props = create_result.get("properties", {})
    for prop_key, label in (("locale", "locale"), ("timeZone", "time zone")):
        source_value = source_props.get(prop_key)
        copy_value = copy_props.get(prop_key)
        if source_value and copy_value and source_value != copy_value:
            warnings.append(
                {
                    "code": "locale_not_preserved"
                    if prop_key == "locale"
                    else "time_zone_not_preserved",
                    "message": (
                        f"The destination {label} differs from the source; "
                        "tab-level copy cannot preserve spreadsheet-level settings."
                    ),
                }
            )

    return {
        "spreadsheet": new_spreadsheet_id,
        "title": title,
        "url": spreadsheet_url,
        "tabs": [copied_tab["source_title"] for copied_tab in copied_tabs],
        "warnings": warnings,
    }


# A search adds at most this many titles that hold only most of the words.
MAX_PARTIAL_TITLE_HITS = 5


def _search_words(query: str) -> list[str]:
    """Words of a search phrase; punctuation-only tokens are dropped."""
    words = [word for word in query.split() if any(char.isalnum() for char in word)]
    return words or [query.strip()]


def _list_spreadsheets(
    drive_service, words: list[str], page_size: int, *, every_word: bool = True
) -> list[dict]:
    """Non-trashed spreadsheets whose titles hold every (or any) word, newest first."""
    clauses = [
        "name contains '{}'".format(word.replace("\\", "\\\\").replace("'", "\\'"))
        for word in words
    ]
    matching = " and ".join(clauses) if every_word else f"({' or '.join(clauses)})"
    results = (
        drive_service.files()
        .list(
            q=f"{matching} and mimeType = '{GOOGLE_SHEET_MIME}' and trashed = false",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
            fields="files(id, name, modifiedTime, webViewLink)",
            orderBy="modifiedTime desc",
            pageSize=page_size,
        )
        .execute()
    )
    return results.get("files", [])


def _partial_title_hits(drive_service, words: list[str], seen: set[str]) -> list[dict]:
    """Spreadsheets whose titles hold most of the words: best match, then newest."""
    needed = max(2, (len(words) + 1) // 2)
    if needed >= len(words):
        return []
    lowered = [word.lower() for word in words]
    scored = []
    for item in _list_spreadsheets(drive_service, words, 100, every_word=False):
        title = item.get("name", "").lower()
        count = sum(word in title for word in lowered)
        if count >= needed and item.get("id") not in seen:
            scored.append((count, item))
    # Stable sort keeps Drive's newest-first order among equal counts.
    scored.sort(key=lambda pair: -pair[0])
    return [item for _count, item in scored[:MAX_PARTIAL_TITLE_HITS]]


def search_spreadsheets(
    drive_service,
    query: str,
    limit: int = 10,
) -> list[dict]:
    """Search spreadsheet titles for the words of `query`, in any order.

    Titles holding every word come first, newest first. When there are fewer
    than `limit`, up to five titles holding most of the words follow.
    """
    words = _search_words(query)
    hits = list(_list_spreadsheets(drive_service, words, limit))
    if len(hits) < limit:
        seen = {item.get("id") for item in hits}
        hits += _partial_title_hits(drive_service, words, seen)[: limit - len(hits)]
    return [
        {
            "spreadsheet": item.get("id", ""),
            "title": item.get("name", ""),
            "url": item.get("webViewLink", ""),
            "modified_at": item.get("modifiedTime"),
        }
        for item in hits
    ]


def accounts_with_matches(query: str, accounts: list[str]) -> list[str]:
    """Accounts where the same search finds at least one spreadsheet.

    Only whether something matches is used; no result from another account is
    returned. An account that cannot be searched is left out.
    """
    found = []
    for email in accounts:
        try:
            if search_spreadsheets(authenticate(email), query, limit=1):
                found.append(email)
        except Exception:
            continue
    return found


def clear_sheet_range(sheets_service, spreadsheet_id: str, range_a1: str) -> dict:
    """Clear all values in a spreadsheet range."""
    result = (
        sheets_service.spreadsheets()
        .values()
        .clear(
            spreadsheetId=spreadsheet_id,
            range=range_a1,
            body={},
        )
        .execute()
    )
    return {
        "range": result.get("clearedRange", range_a1),
    }


def _formula_counts(values: list[list]) -> tuple[int, int]:
    formula_count = 0
    literal_count = 0
    for row in values:
        for value in row:
            if value is None or value == "":
                continue
            if isinstance(value, str) and value.startswith("="):
                formula_count += 1
            else:
                literal_count += 1
    return formula_count, literal_count


def _formula_snapshot_matches(expected: list[list], actual: list[list]) -> bool:
    return actual == expected


def _range_recovery(
    spreadsheet_id: str,
    range_a1: str,
    formula_count: int,
    *,
    attempted: bool,
    verified: bool,
) -> dict:
    return {
        "kind": "range_state",
        "spreadsheet": spreadsheet_id,
        "range": range_a1,
        "formula_cell_count": formula_count,
        "compensation_attempted": attempted,
        "compensation_verified": verified,
    }


def recalculate_sheet_range(
    sheets_service,
    spreadsheet_id: str,
    range_a1: str,
    *,
    on_read_error: Callable[[Exception], None] | None = None,
) -> dict:
    """Request recalculation while preserving and verifying formula cells.

    `on_read_error` may raise a more specific error for a failed formula read.
    """
    try:
        snapshot = read_sheet_range(
            sheets_service,
            spreadsheet_id,
            range_a1,
            value_render_option="FORMULA",
        )
    except Exception as exc:
        if isinstance(exc, SheetsClientError):
            raise
        if on_read_error is not None:
            on_read_error(exc)
        raise SheetsClientError(
            "recalculation_read_failed",
            "The formula range could not be read before recalculation.",
            outcome_state="not_started",
            phase="read_formulas",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_automatic=False,
            retry_action="retry_read",
        ) from None

    formula_count, literal_count = _formula_counts(snapshot)
    if literal_count:
        raise SheetsClientError(
            "formula_range_required",
            "Recalculation requires a range containing only formulas and blank cells.",
            outcome_state="unchanged",
            phase="validate_formula_range",
            mutation_may_have_occurred=False,
            retry_safe=True,
            retry_automatic=False,
            retry_action="choose_formula_only_range",
        )
    if formula_count == 0:
        return {
            "range": range_a1,
            "cell_count": 0,
            "recovery_performed": False,
            "formulas_verified": True,
        }

    clear_may_have_occurred = False
    compensation_path = False
    try:
        clear_sheet_range(sheets_service, spreadsheet_id, range_a1)
        clear_may_have_occurred = True
    except Exception as exc:
        status = _http_status(exc)
        if status is not None and 400 <= status < 500:
            raise mutation_failure(
                exc,
                phase="clear_formula_range",
                dispatched=True,
            ) from None
        clear_may_have_occurred = True
        compensation_path = True

    primary_error: Exception | None = None
    if clear_may_have_occurred:
        try:
            updated = update_sheet_range(
                sheets_service,
                spreadsheet_id,
                range_a1,
                snapshot,
                value_input_option="USER_ENTERED",
            )
            verified = read_sheet_range(
                sheets_service,
                spreadsheet_id,
                range_a1,
                value_render_option="FORMULA",
            )
            if _formula_snapshot_matches(snapshot, verified):
                return {
                    "range": updated.get("range", range_a1),
                    "cell_count": formula_count,
                    "recovery_performed": compensation_path,
                    "formulas_verified": True,
                }
            primary_error = RuntimeError("formula verification mismatch")
        except Exception as exc:
            primary_error = exc

    if compensation_path:
        # An uncertain clear makes the first exact restore the sole bounded
        # compensation attempt. A second write would risk replaying a mutation
        # whose first outcome is itself unknown.
        recovery = _range_recovery(
            spreadsheet_id,
            range_a1,
            formula_count,
            attempted=True,
            verified=False,
        )
        raise SheetsClientError(
            "recalculation_recovery_failed",
            "The formula range may be partially changed and automatic recovery could not be verified.",
            outcome_state="partial",
            phase="restore_and_verify",
            mutation_may_have_occurred=True,
            retry_safe=False,
            retry_automatic=False,
            retry_action="inspect_formula_range",
            recovery=recovery,
        ) from primary_error

    try:
        restored = update_sheet_range(
            sheets_service,
            spreadsheet_id,
            range_a1,
            snapshot,
            value_input_option="USER_ENTERED",
        )
        verified = read_sheet_range(
            sheets_service,
            spreadsheet_id,
            range_a1,
            value_render_option="FORMULA",
        )
        if _formula_snapshot_matches(snapshot, verified):
            return {
                "range": restored.get("range", range_a1),
                "cell_count": formula_count,
                "recovery_performed": True,
                "formulas_verified": True,
            }
    except Exception:
        pass

    recovery = _range_recovery(
        spreadsheet_id,
        range_a1,
        formula_count,
        attempted=True,
        verified=False,
    )
    raise SheetsClientError(
        "recalculation_recovery_failed",
        "The formula range may be partially changed and automatic recovery could not be verified.",
        outcome_state="partial" if clear_may_have_occurred else "uncertain",
        phase="restore_and_verify",
        mutation_may_have_occurred=True,
        retry_safe=False,
        retry_automatic=False,
        retry_action="inspect_formula_range",
        recovery=recovery,
    ) from primary_error
