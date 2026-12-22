"""18/12/2026: the settings and secrets given as environment variables (Docker's .env), with made-up values."""
import base64
import datetime
import json

import pytest

import config
import docker_env
from integrations import google_drive as gd
from integrations import slack

ENV = {"BANK_RECON_GOOGLE_REFRESH_TOKEN": "1//made-up-refresh", "BANK_RECON_OAUTH_CLIENT_ID": "made-up.apps",
       "BANK_RECON_OAUTH_CLIENT_SECRET": "made-up-secret", "BANK_RECON_REPORTS_FOLDER_ID": "reports123"}


def test_the_secrets_come_from_the_environment_only(tmp_path):
    toml = tmp_path / "s.toml"
    toml.write_text('[google_drive]\nreports_root_folder_id = "x"\ngoogle_refresh_token = "from-the-file"\n')
    s = config.load(toml, env={})
    assert not s.google_refresh_token and not s.sign_in_from_env
    s = config.load(tmp_path / "none.toml", env=ENV)
    assert s.sign_in_from_env and s.reports_root_folder_id == "reports123"
    assert "made-up" not in repr(s)                                  # never printed with the settings
    assert not any("OAuth client" in p for p in s.problems())         # no client file needed


def test_a_sign_in_from_the_environment_writes_nothing(tmp_path, monkeypatch):
    from google.oauth2.credentials import Credentials

    def refresh(self, request):
        self.token, self.expiry = "made-up-access", datetime.datetime.now(datetime.UTC).replace(tzinfo=None) + datetime.timedelta(hours=1)
        self._granted_scopes = gd.OAUTH_SCOPES
    monkeypatch.setattr(Credentials, "refresh", refresh)
    gd._ENV_CREDS.clear()
    s = config.load(tmp_path / "none.toml", env={**ENV, "BANK_RECON_TOKEN": str(tmp_path / "token.json")})
    creds = gd.load_oauth_credentials(s)
    assert creds.token == "made-up-access" and gd.load_oauth_credentials(s) is creds     # renewed once, in memory
    assert not (tmp_path / "token.json").exists()


def test_a_sign_in_missing_a_permission_is_refused(tmp_path, monkeypatch):
    from google.oauth2.credentials import Credentials

    def refresh(self, request):
        self.token, self._granted_scopes = "made-up-access", gd.OAUTH_SCOPES[:1]
    monkeypatch.setattr(Credentials, "refresh", refresh)
    gd._ENV_CREDS.clear()
    with pytest.raises(gd.NotSignedIn, match="permissions"):
        gd.load_oauth_credentials(config.load(tmp_path / "none.toml", env=ENV))


def test_a_wrong_robot_key_is_never_shown(tmp_path):
    s = config.load(tmp_path / "none.toml", env={"BANK_RECON_SORTER_KEY": base64.b64encode(b"made-up-key").decode()})
    assert s.has_robot
    with pytest.raises(gd.DriveError) as err:
        gd.DriveClient.connect_robot(s)
    assert "made-up-key" not in str(err.value)


def test_the_slack_webhook_from_the_environment(monkeypatch, tmp_path):
    monkeypatch.setenv("BANK_RECON_SLACK_WEBHOOK_FILE", str(tmp_path / "none.txt"))
    monkeypatch.setenv("BANK_RECON_SLACK_WEBHOOK", "https://hooks.slack.com/services/T0/B0/madeup")
    assert slack.from_env() and slack.load_webhook().endswith("madeup")
    monkeypatch.setenv("BANK_RECON_SLACK_WEBHOOK", "not a webhook")
    assert slack.load_webhook() is None


def test_docker_env_is_written_from_the_normal_setup(tmp_path, monkeypatch):
    (tmp_path / "token.json").write_text(json.dumps({"refresh_token": "1//made-up", "token": "x"}))
    (tmp_path / "client.json").write_text(json.dumps({"installed": {"client_id": "id.apps", "client_secret": "sec"}}))
    (tmp_path / "robot.json").write_text('{"type": "service_account"}')
    monkeypatch.setenv("BANK_RECON_SLACK_WEBHOOK_FILE", str(tmp_path / "none.txt"))
    monkeypatch.delenv("BANK_RECON_SLACK_WEBHOOK", raising=False)
    monkeypatch.setattr(config, "load_admins", lambda: {"b@x.com", "a@x.com"})
    s = config.load(tmp_path / "none.toml", env={"BANK_RECON_TOKEN": str(tmp_path / "token.json"),
                                                 "BANK_RECON_OAUTH_CLIENT": str(tmp_path / "client.json"),
                                                 "BANK_RECON_SORTER_CREDENTIALS": str(tmp_path / "robot.json"),
                                                 "BANK_RECON_BPR_FOLDER_ID": "bpr1"})
    new = docker_env.values(s)
    assert new["BANK_RECON_GOOGLE_REFRESH_TOKEN"] == "1//made-up" and new["BANK_RECON_BPR_FOLDER_ID"] == "bpr1"
    assert base64.b64decode(new["BANK_RECON_SORTER_KEY"]) == b'{"type": "service_account"}'
    assert new["BANK_RECON_ADMINS"] == "a@x.com,b@x.com" and "BANK_RECON_SLACK_WEBHOOK" not in new
    written = docker_env.text(new, "RECON_PORT=8502\nRECON_SECRETS_DIR=old\n")
    assert "RECON_PORT=8502" in written and "RECON_SECRETS_DIR" not in written
    assert "BANK_RECON_OAUTH_CLIENT_SECRET='sec'" in written


def test_docker_env_needs_a_sign_in(tmp_path):
    s = config.load(tmp_path / "none.toml", env={"BANK_RECON_TOKEN": str(tmp_path / "missing.json")})
    with pytest.raises(ValueError, match="sign in"):
        docker_env.values(s)
