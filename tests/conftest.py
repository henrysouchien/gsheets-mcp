from __future__ import annotations

import json
import sys
from pathlib import Path

import pytest

PACKAGE_ROOT = Path(__file__).resolve().parents[1]
SRC = PACKAGE_ROOT / "src"
sys.path.insert(0, str(SRC))


@pytest.fixture(autouse=True)
def sign_in_store(monkeypatch: pytest.MonkeyPatch, tmp_path_factory) -> Path:
    """Local mode reads a temp sign-in store, never the developer's real one."""
    from gsheets_mcp import sheets_client

    store = tmp_path_factory.mktemp("google-accounts")
    token = {
        "type": "authorized_user",
        "client_id": "client",
        "client_secret": "placeholder",
        "refresh_token": "placeholder",
        "scopes": [sheets_client.SHEETS_SCOPE, sheets_client.DRIVE_SCOPES[0]],
    }
    for email in ("main@example.com", "second@example.com"):
        (store / f"{email}.json").write_text(json.dumps(token), encoding="utf-8")
    (store / "default").write_text("main@example.com\n", encoding="utf-8")
    monkeypatch.setattr(sheets_client, "ACCOUNTS_DIR", store)
    monkeypatch.setattr(sheets_client, "_local_creds", {})
    monkeypatch.delenv("GOOGLE_DEFAULT_ACCOUNT", raising=False)
    return store
