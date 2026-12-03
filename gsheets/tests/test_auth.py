"""login refuses to save the agent profile with the same account as main/grader (no network, no browser)."""

import json
import sys
import types
from pathlib import Path

import pytest

from gsheets import auth


class _Creds:
    token = "access"

    def to_json(self):
        return json.dumps({"refresh_token": "r", "client_id": "c", "client_secret": "s", "scopes": []})


@pytest.fixture
def fake_login(tmp_path, monkeypatch):
    monkeypatch.setattr(auth, "SECRETS", tmp_path)
    monkeypatch.delenv("SSB_GOOGLE_CLIENT_SECRET", raising=False)
    for p in auth.PROFILES:
        monkeypatch.delenv(f"SSB_GOOGLE_{p.upper()}_EMAIL", raising=False)
    (tmp_path / "client_secret.json").write_text("{}", encoding="utf-8")
    flow = types.SimpleNamespace(run_local_server=lambda **kw: _Creds())
    used = []
    module = types.ModuleType("google_auth_oauthlib.flow")
    module.InstalledAppFlow = types.SimpleNamespace(
        from_client_secrets_file=lambda path, *a, **kw: used.append(path) or flow)
    monkeypatch.setitem(sys.modules, "google_auth_oauthlib.flow", module)

    def login_as(profile, email):
        monkeypatch.setattr(auth, "tokeninfo", lambda token: {"email": email, "scope": " ".join(auth.scopes(profile))})
        return auth.login(profile, open_browser=False)
    login_as.clients = used
    return login_as


def test_agent_uses_its_own_client_when_present(fake_login, tmp_path):
    fake_login("main", "me@example.com")
    (tmp_path / "client_secret_agent.json").write_text("{}", encoding="utf-8")
    fake_login("agent", "ssb-agent@gmail.com")
    assert [Path(p).name for p in fake_login.clients] == [
        "client_secret.json", "client_secret_agent.json"]


def test_agent_must_be_another_account(fake_login):
    fake_login("main", "me@example.com")
    with pytest.raises(SystemExit, match="separate account"):
        fake_login("agent", "Me@example.com")
    assert not auth.token_path("agent").exists()


def test_main_cannot_take_the_agent_account(fake_login):
    fake_login("agent", "ssb-agent@example.com")
    with pytest.raises(SystemExit, match="separate account"):
        fake_login("grader", "ssb-agent@example.com")
    assert not auth.token_path("grader").exists()


def test_separate_accounts_are_saved(fake_login):
    fake_login("main", "me@example.com")
    fake_login("grader", "me@example.com")
    fake_login("agent", "ssb-agent@example.com")
    assert json.loads(auth.token_path("agent").read_text(encoding="utf-8"))["account"] == "ssb-agent@example.com"


def test_same_account_only_with_the_opt_in(fake_login, monkeypatch):
    fake_login("main", "me@example.com")
    monkeypatch.setattr(auth, "tokeninfo", lambda token: {"email": "me@example.com", "scope": ""})
    auth.login("agent", open_browser=False, allow_same_account=True)
    assert json.loads(auth.token_path("agent").read_text(encoding="utf-8"))["same_account_allowed"] is True
    fake_login("grader", "me@example.com")  # main/grader logins still work afterwards
    with pytest.raises(SystemExit, match="separate account"):
        fake_login("agent", "me@example.com")  # a plain login drops the opt-in
