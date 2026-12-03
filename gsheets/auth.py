"""The project's own Google login: OAuth for an installed (desktop) app, tokens kept in the repo's .secrets/.

No gcloud and nothing outside the repo. Add the OAuth client once (see Running Code in the root README):

    .secrets/client_secret.json          the "Desktop app" OAuth client you download from Google Cloud
    .secrets/client_secret_agent.json    optional: the agent's own client, for an agent account outside the workspace
    .secrets/token_<profile>.json        written by `python -m gsheets login --profile <profile>`, refreshed in place

Profiles are separate sign-ins with their own scopes, so a token can only do what its job needs:

    main    you        drive + spreadsheets   convert, Drive copies and sharing, host-side grading (the default)
    grader  you        spreadsheets.readonly  the Harbor verifier sandbox reads input, golden and output Sheets
    agent   the agent  spreadsheets           the Harbor agent sandbox edits its trial Sheet; sign in as the
            account                           separate agent account, which only sees Sheets shared with it

Inside a sandbox there is no token file: credentials come from SSB_GOOGLE_<PROFILE>_{CLIENT_ID,CLIENT_SECRET,
REFRESH_TOKEN} (`python -m gsheets export-env` writes them into .env). Every refresh asks only for the profile's
scopes. SSB_GOOGLE_USE_ADC=1 falls back to Application Default Credentials (gcloud) instead.
"""

from __future__ import annotations

import json
import os
import sys
import urllib.parse
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SECRETS = Path(os.environ.get("SSB_GOOGLE_SECRETS_DIR") or ROOT / ".secrets")
TOKEN_URI = "https://oauth2.googleapis.com/token"
TOKENINFO_URI = "https://oauth2.googleapis.com/tokeninfo"
REVOKE_URI = "https://oauth2.googleapis.com/revoke"

_G = "https://www.googleapis.com/auth/"
IDENTITY = ["openid", _G + "userinfo.email"]
DRIVE = _G + "drive"
SHEETS = _G + "spreadsheets"
SHEETS_RO = _G + "spreadsheets.readonly"
APPS_SCRIPT = _G + "script.projects"
PROFILES: dict[str, list[str]] = {
    "main": [DRIVE, SHEETS],
    "grader": [SHEETS_RO],
    "agent": [SHEETS],
}


class LoginRequired(RuntimeError):
    pass


def client_secret_path(profile: str | None = None) -> Path:
    """The OAuth client a profile logs in with: .secrets/client_secret_<profile>.json if there is one (the agent's,
    when the agent account is outside the workspace and needs its own External client), else the shared one
    (SSB_GOOGLE_CLIENT_SECRET or .secrets/client_secret.json)."""
    if profile and (SECRETS / f"client_secret_{profile}.json").exists():
        return SECRETS / f"client_secret_{profile}.json"
    return Path(os.environ.get("SSB_GOOGLE_CLIENT_SECRET") or SECRETS / "client_secret.json")


def token_path(profile: str) -> Path:
    return SECRETS / f"token_{profile}.json"


def scopes(profile: str, apps_script: bool = False) -> list[str]:
    if profile not in PROFILES:
        raise SystemExit(f"unknown profile {profile!r}; one of {', '.join(PROFILES)}")
    return [*PROFILES[profile], *([APPS_SCRIPT] if apps_script else []), *IDENTITY]


def _env_prefix(profile: str) -> str:
    return f"SSB_GOOGLE_{profile.upper()}_"


def _hint(profile: str) -> str:
    flag = "" if profile == "main" else f" --profile {profile}"
    return f"run `uv run python -m gsheets login{flag}` (see Running Code in the root README)"


def credentials(profile: str = "main"):
    """google.oauth2.credentials.Credentials for the profile, refreshed and ready to use."""
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials

    prefix = _env_prefix(profile)
    path = token_path(profile)
    if os.environ.get(prefix + "REFRESH_TOKEN"):
        creds = Credentials(None, refresh_token=os.environ[prefix + "REFRESH_TOKEN"], token_uri=TOKEN_URI,
                            client_id=os.environ.get(prefix + "CLIENT_ID"),
                            client_secret=os.environ.get(prefix + "CLIENT_SECRET"), scopes=scopes(profile))
        creds.refresh(Request())
        return creds
    if path.exists():
        info = json.loads(path.read_text(encoding="utf-8"))
        granted = info.get("scopes") or scopes(profile)
        creds = Credentials.from_authorized_user_info(info, granted)
        if not creds.valid:
            creds.refresh(Request())
            _save(path, creds, info.get("account"))
        return creds
    if os.environ.get("SSB_GOOGLE_USE_ADC") == "1":
        import google.auth
        creds, _ = google.auth.default(scopes=PROFILES.get(profile, PROFILES["main"]))
        return creds
    raise LoginRequired(f"no Google login for profile {profile!r} ({path} not found, {prefix}REFRESH_TOKEN unset): "
                        + _hint(profile))


def _save(path: Path, creds, account: str | None, extra: dict | None = None) -> None:
    old = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    info = json.loads(creds.to_json())
    if account:
        info["account"] = account
    # A refresh keeps what login recorded (the same-account opt-in); a new login replaces it.
    if extra is not None:
        info.update(extra)
    elif old.get("account") == account and old.get("same_account_allowed"):
        info["same_account_allowed"] = True
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(info, indent=1), encoding="utf-8")
    try:
        path.chmod(0o600)
    except OSError:
        pass


def tokeninfo(access_token: str) -> dict:
    url = TOKENINFO_URI + "?" + urllib.parse.urlencode({"access_token": access_token})
    with urllib.request.urlopen(url, timeout=30) as resp:
        return json.load(resp)


def login(profile: str = "main", open_browser: bool = True, apps_script: bool = False, port: int = 0,
          allow_same_account: bool = False) -> dict:
    """Browser consent for the profile's scopes; writes .secrets/token_<profile>.json. Returns the tokeninfo."""
    from google_auth_oauthlib.flow import InstalledAppFlow

    secret = client_secret_path(profile)
    if not secret.exists():
        raise SystemExit(f"{secret} not found. Download the OAuth client (type: Desktop app) and save it there; "
                         "See Running Code in the root README.")
    wanted = scopes(profile, apps_script)
    flow = InstalledAppFlow.from_client_secrets_file(str(secret), wanted)
    who = {"main": "your own account", "grader": "your own account",
           "agent": "the separate AGENT account (not your own)"}[profile]
    print(f"Profile {profile!r}: sign in with {who}. Scopes: {', '.join(s.removeprefix(_G) for s in wanted)}. "
          f"OAuth client: {secret.name}", file=sys.stderr)
    creds = flow.run_local_server(
        port=port, open_browser=open_browser, access_type="offline", prompt="consent select_account",
        authorization_prompt_message="Open this URL in a browser to sign in:\n{url}\n",
        success_message="Signed in. You can close this tab and return to the terminal.")
    info = tokeninfo(creds.token)
    same = profile == "agent" and allow_same_account
    if same:
        print("warning: --allow-same-account: the agent profile may be your own account. For testing only: the "
              "agent sandbox then holds a token that can edit every Sheet this account can, and trial Sheets are "
              "not shared or unshared.", file=sys.stderr)
    else:
        _check_separate_agent(profile, info.get("email"))
    _save(token_path(profile), creds, info.get("email"), {"same_account_allowed": True} if same else {})
    # tokeninfo also lists short aliases of the identity scopes ("email", "profile").
    extra = set(info.get("scope", "").split()) - set(wanted) - {"email", "profile", _G + "userinfo.profile"}
    if extra:
        print(f"warning: the grant also carries {sorted(extra)}; this token can do more than profile {profile!r} "
              "needs (Google merged an earlier consent). `logout --revoke` and log in again to narrow it.",
              file=sys.stderr)
    return info


def _saved_account(profile: str) -> str | None:
    """The account recorded for the profile (SSB_GOOGLE_<PROFILE>_EMAIL or its token file), without network."""
    env = os.environ.get(_env_prefix(profile) + "EMAIL")
    if env:
        return env
    path = token_path(profile)
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8")).get("account")
        except (OSError, ValueError):
            return None
    return None


def _same_account_allowed() -> bool:
    """The agent profile was logged in with --allow-same-account (testing without a separate agent account)."""
    if os.environ.get("SSB_GOOGLE_AGENT_SAME_ACCOUNT") == "1":
        return True
    path = token_path("agent")
    try:
        return path.exists() and bool(json.loads(path.read_text(encoding="utf-8")).get("same_account_allowed"))
    except (OSError, ValueError):
        return False


def _check_separate_agent(profile: str, email: str | None) -> None:
    """The agent profile must be a different account from main and grader: a trial's sandbox holds the agent token,
    and with your own account it could open every Sheet you can (the goldens included). The new token is not saved
    and not revoked (revoking would also sign out the other profiles of that account)."""
    if not email:
        return
    email = email.lower()
    if profile != "agent" and _same_account_allowed():
        return
    others = ["main", "grader"] if profile == "agent" else ["agent"]
    clash = [p for p in others if (_saved_account(p) or "").lower() == email]
    if clash:
        raise SystemExit(f"{email} is already the account of profile {' and '.join(clash)}; the agent profile must be "
                         "a separate account. Nothing was saved. Log in again "
                         "and pick the other account (a private browser window with --no-browser helps).")


def whoami(profile: str = "main") -> dict:
    creds = credentials(profile)
    info = tokeninfo(creds.token)
    return {"profile": profile, "account": info.get("email"), "scopes": sorted(info.get("scope", "").split()),
            "expires_in": info.get("expires_in"),
            "source": "env" if os.environ.get(_env_prefix(profile) + "REFRESH_TOKEN")
            else str(token_path(profile))}


def logout(profile: str = "main", revoke: bool = False) -> None:
    path = token_path(profile)
    if revoke and path.exists():
        info = json.loads(path.read_text(encoding="utf-8"))
        data = urllib.parse.urlencode({"token": info.get("refresh_token") or info.get("token")}).encode()
        try:
            urllib.request.urlopen(urllib.request.Request(REVOKE_URI, data=data), timeout=30)
        except OSError as exc:
            print(f"revoke failed ({exc}); deleting the token file anyway", file=sys.stderr)
    path.unlink(missing_ok=True)


def account(profile: str) -> str:
    """The signed-in account's email for the profile, from its token file or SSB_GOOGLE_<PROFILE>_EMAIL."""
    acct = _saved_account(profile) or whoami(profile)["account"]
    if not acct:
        raise LoginRequired(f"cannot tell the account of profile {profile!r}: " + _hint(profile))
    return acct


def export_env(profile: str) -> dict[str, str]:
    """The SSB_GOOGLE_<PROFILE>_* variables that let a sandbox (or CI) use this profile without a token file."""
    path = token_path(profile)
    if not path.exists():
        raise LoginRequired(f"{path} not found: " + _hint(profile))
    info = json.loads(path.read_text(encoding="utf-8"))
    prefix = _env_prefix(profile)
    return {prefix + "CLIENT_ID": info["client_id"], prefix + "CLIENT_SECRET": info["client_secret"],
            prefix + "REFRESH_TOKEN": info["refresh_token"], prefix + "EMAIL": info.get("account", "")}


def write_env_file(values: dict[str, str], env_file: Path) -> None:
    """Set the variables in env_file (KEY=value lines), replacing earlier values of the same keys."""
    lines = env_file.read_text(encoding="utf-8").splitlines() if env_file.exists() else []
    keep = [ln for ln in lines if ln.split("=", 1)[0].strip() not in values]
    keep += [f"{k}={v}" for k, v in values.items()]
    env_file.write_text("\n".join(keep) + "\n", encoding="utf-8", newline="\n")  # LF: also read from WSL/Linux
    try:
        env_file.chmod(0o600)
    except OSError:
        pass
