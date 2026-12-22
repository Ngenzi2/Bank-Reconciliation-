"""
Writes the .env file the Docker app reads (docker-compose.yml), from the setup of the normal app on this computer:

    python reconciliation_app/docker_env.py

Sign in with Google in the normal app first. The .env then holds the folders (drive_settings.toml), the Google
sign-in, the robot's key and the Slack webhook, so the container needs no secret file and no settings file. The
values are never shown. .env is in .gitignore and .dockerignore: it never goes to Git or into the image.

Signing out in the normal app also ends the sign-in copied here: run this again after signing in.
"""
from __future__ import annotations

import base64
import json
import os
import sys
from pathlib import Path

import config
from integrations import slack

ENV_FILE = config.PROJECT_DIR / ".env"
KEEP = ("RECON_PORT", "RECON_DATA_DIR")          # the settings of docker-compose.yml itself, kept as they are


def values(settings=None) -> dict:
    """{name: value} for the .env file; raises ValueError with a plain message when something is missing."""
    s = settings or config.load()
    try:
        token = json.loads(s.token_file.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        raise ValueError("No Google sign-in on this computer: sign in with Google in the normal app first.") from None
    try:
        client = json.loads(s.oauth_client_file.read_text(encoding="utf-8"))
        client = client.get("installed") or client.get("web") or {}
    except (OSError, ValueError):
        raise ValueError(f"The OAuth client file cannot be read ({s.oauth_client_file}).") from None
    if not token.get("refresh_token") or not client.get("client_id") or not client.get("client_secret"):
        raise ValueError("The Google sign-in or the OAuth client is incomplete: sign in again in the normal app.")
    out = {"BANK_RECON_AUTH": "oauth",
           "BANK_RECON_GOOGLE_REFRESH_TOKEN": token["refresh_token"],
           "BANK_RECON_OAUTH_CLIENT_ID": client["client_id"],
           "BANK_RECON_OAUTH_CLIENT_SECRET": client["client_secret"]}
    for key, name in config.ENV.items():
        value = getattr(s, key, "")
        if key.endswith("_folder_id") and value:
            out[name] = value
    if s.sorter_credentials_file and Path(s.sorter_credentials_file).is_file():
        out["BANK_RECON_SORTER_KEY"] = base64.b64encode(Path(s.sorter_credentials_file).read_bytes()).decode()
    hook = slack.load_webhook()
    if hook:
        out["BANK_RECON_SLACK_WEBHOOK"] = hook
    admins = config.load_admins()
    if admins:
        out["BANK_RECON_ADMINS"] = ",".join(sorted(admins))
    return out


def text(new: dict, old: str = "") -> str:
    kept = [line for line in old.splitlines() if line.split("=", 1)[0].strip() in KEEP]
    lines = ["# Written by reconciliation_app/docker_env.py. Holds secrets: never commit or share this file."]
    lines += kept or ['RECON_PORT=8501', 'RECON_DATA_DIR="../data"']
    lines += [f"{name}='{value}'" for name, value in new.items()]
    return "\n".join(lines) + "\n"


def main() -> int:
    try:
        new = values()
    except ValueError as err:
        print(err)
        return 1
    old = ENV_FILE.read_text(encoding="utf-8") if ENV_FILE.exists() else ""
    if old and input(f"Replace {ENV_FILE.name}? Its port and data folder are kept. (y/n) ").strip().lower() != "y":
        print("Nothing was changed.")
        return 1
    fd = os.open(ENV_FILE, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text(new, old))
    print(f"{ENV_FILE.name} written: " + ", ".join(new) + ".")
    print("Start the Docker app again to use it: docker compose up -d")
    return 0


if __name__ == "__main__":
    sys.exit(main())
