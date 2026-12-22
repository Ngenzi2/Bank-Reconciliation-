"""
GOOGLE DRIVE SETTINGS
=====================
Where the app finds its Google Drive settings. Nothing secret is written in the code or read into it here: the
OAuth client, the sign-in token and the service-account key stay in their own files, outside the project folder;
this file only knows their paths.

How the app signs in to Google Drive (auth):
    oauth            (default) as you, with your Google account: reports are created in your My Drive
    service_account  as a service account (fallback): it can read shared folders, but it cannot create files in
                     a My Drive folder (it has no storage of its own)

Each setting is taken from (first found):
    1. an environment variable
    2. drive_settings.toml in the project folder (ignored by Git; drive_settings.example.toml shows the format)
    3. the default

    setting                   environment variable             default
    auth                      BANK_RECON_AUTH                  oauth
    oauth_client_file         BANK_RECON_OAUTH_CLIENT          ~/.config/bank-reconciliation/oauth-client.json
    token_file                BANK_RECON_TOKEN                 ~/.config/bank-reconciliation/token.json
    credentials_file          BANK_RECON_CREDENTIALS           ~/.config/bank-reconciliation/service-account.json
    reports_root_folder_id    BANK_RECON_REPORTS_FOLDER_ID     (none) the "Reconciliation Reports" folder
    irembopay_folder_id       BANK_RECON_IREMBOPAY_FOLDER_ID   (none) the folder of the IremboPay payment files
    ecobank_statements_folder_id  BANK_RECON_ECOBANK_FOLDER_ID (none) the Ecobank "Statements" folder (IREMBO PAY files)
    bpr_statements_folder_id  BANK_RECON_BPR_FOLDER_ID         (none) the BPR statements folder (one folder per month)
    bk_statements_folder_id   BANK_RECON_BK_FOLDER_ID          (none) the BK statements folder (one folder per month)
    im_statements_folder_id   BANK_RECON_IM_FOLDER_ID          (none) the I&M statements folder (currency / month)
    gt_statements_folder_id   BANK_RECON_GT_FOLDER_ID          (none) the GT Bank statements folder (one folder per month)
    sorter_credentials_file   BANK_RECON_SORTER_CREDENTIALS    (none) key of the service account that files new BPR / BK / GT
                                                               statements by month (shared on those folders only)

18/12/2026: the secrets can also be given as environment variables, never in drive_settings.toml (Docker: in the
.env file, written by docker_env.py). When they are set, no secret file is needed.
    BANK_RECON_GOOGLE_REFRESH_TOKEN   your Google sign-in (with the two below; "Sign in with Google" is then hidden)
    BANK_RECON_OAUTH_CLIENT_ID        the OAuth client's ID
    BANK_RECON_OAUTH_CLIENT_SECRET    the OAuth client's secret
    BANK_RECON_SORTER_KEY             the robot's key, the JSON file in base64 (in place of sorter_credentials_file)
"""
from __future__ import annotations

import os
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent.parent
SETTINGS_FILE = PROJECT_DIR / "drive_settings.toml"
SECRETS_DIR = Path.home() / ".config" / "bank-reconciliation"
DEFAULT_CREDENTIALS = SECRETS_DIR / "service-account.json"
DEFAULT_OAUTH_CLIENT = SECRETS_DIR / "oauth-client.json"
DEFAULT_TOKEN = SECRETS_DIR / "token.json"
AUTH_MODES = ("oauth", "service_account")
ENV = {"auth": "BANK_RECON_AUTH",
       "oauth_client_file": "BANK_RECON_OAUTH_CLIENT",
       "token_file": "BANK_RECON_TOKEN",
       "credentials_file": "BANK_RECON_CREDENTIALS",
       "reports_root_folder_id": "BANK_RECON_REPORTS_FOLDER_ID",
       "irembopay_folder_id": "BANK_RECON_IREMBOPAY_FOLDER_ID",
       "ecobank_statements_folder_id": "BANK_RECON_ECOBANK_FOLDER_ID",
       "bpr_statements_folder_id": "BANK_RECON_BPR_FOLDER_ID",
       "bk_statements_folder_id": "BANK_RECON_BK_FOLDER_ID",
       "im_statements_folder_id": "BANK_RECON_IM_FOLDER_ID",
       "gt_statements_folder_id": "BANK_RECON_GT_FOLDER_ID",
       "sorter_credentials_file": "BANK_RECON_SORTER_CREDENTIALS"}
SECRET_ENV = {"google_refresh_token": "BANK_RECON_GOOGLE_REFRESH_TOKEN",     # 18/12/2026: read from the environment only
              "oauth_client_id": "BANK_RECON_OAUTH_CLIENT_ID",
              "oauth_client_secret": "BANK_RECON_OAUTH_CLIENT_SECRET",
              "sorter_key": "BANK_RECON_SORTER_KEY"}


@dataclass(frozen=True)
class DriveSettings:
    credentials_file: Path                           # the service-account key (auth = service_account)
    reports_root_folder_id: str = ""
    irembopay_folder_id: str = ""
    ecobank_statements_folder_id: str = ""           # step 2: the Ecobank statements are read from there
    bpr_statements_folder_id: str = ""               # 03/12/2026: the same for BPR and BK
    bk_statements_folder_id: str = ""
    im_statements_folder_id: str = ""                # 04/12/2026: I&M (already filed as RWF / 2026-11 / ...)
    gt_statements_folder_id: str = ""                # 16/12/2026: GT Bank (like BPR and BK)
    sorter_credentials_file: str = ""                # 03/12/2026: empty = new statements are not filed by month
    error: str = ""                                  # drive_settings.toml could not be read
    auth: str = "oauth"
    oauth_client_file: Path = DEFAULT_OAUTH_CLIENT   # the OAuth "Desktop app" client (auth = oauth)
    token_file: Path = DEFAULT_TOKEN                 # your sign-in, written by "Sign in with Google"
    # 18/12/2026: the secrets given as environment variables (repr=False: never printed with the settings)
    google_refresh_token: str = field(default="", repr=False)
    oauth_client_id: str = field(default="", repr=False)
    oauth_client_secret: str = field(default="", repr=False)
    sorter_key: str = field(default="", repr=False)

    @property
    def is_oauth(self) -> bool:
        return self.auth == "oauth"

    @property
    def sign_in_from_env(self) -> bool:
        """The Google sign-in comes from the environment (Docker's .env), not from token_file."""
        return bool(self.google_refresh_token and self.oauth_client_id and self.oauth_client_secret)

    @property
    def has_robot(self) -> bool:
        return bool(self.sorter_key or self.sorter_credentials_file)

    def problems(self) -> list:
        """What is missing in the settings, in plain words (empty = ready). Not being signed in yet is not a
        settings problem (see integrations/google_drive.py). The secret files are never opened here."""
        out = [self.error] if self.error else []
        if self.auth not in AUTH_MODES:
            out.append(f"Unknown auth '{self.auth}' (use 'oauth' or 'service_account').")
        elif self.is_oauth and not self.sign_in_from_env and not self.oauth_client_file.is_file():
            out.append(f"No OAuth client file at {self.oauth_client_file}.")
        elif not self.is_oauth and not self.credentials_file.is_file():
            out.append(f"No credentials file at {self.credentials_file}.")
        if not self.reports_root_folder_id and not self.irembopay_folder_id:
            out.append("No Drive folder set (reports_root_folder_id / irembopay_folder_id).")
        return out


def load(settings_file: Path = SETTINGS_FILE, env=None) -> DriveSettings:
    """The Drive settings (environment variables first, then drive_settings.toml, then the defaults)."""
    env = os.environ if env is None else env
    values, error = {}, ""
    if Path(settings_file).is_file():
        try:
            values = tomllib.loads(Path(settings_file).read_text()).get("google_drive", {})
        except (tomllib.TOMLDecodeError, OSError) as err:
            error = f"{Path(settings_file).name} could not be read ({err})."

    def get(key, default=""):
        return str(env.get(ENV[key]) or values.get(key) or default).strip()

    def path(key, default):
        return Path(get(key, default)).expanduser()

    return DriveSettings(credentials_file=path("credentials_file", DEFAULT_CREDENTIALS),
                         reports_root_folder_id=get("reports_root_folder_id"),
                         irembopay_folder_id=get("irembopay_folder_id"),
                         ecobank_statements_folder_id=get("ecobank_statements_folder_id"),
                         bpr_statements_folder_id=get("bpr_statements_folder_id"),
                         bk_statements_folder_id=get("bk_statements_folder_id"),
                         im_statements_folder_id=get("im_statements_folder_id"),
                         gt_statements_folder_id=get("gt_statements_folder_id"),
                         sorter_credentials_file=get("sorter_credentials_file"), error=error,
                         auth=get("auth", "oauth").lower(),
                         oauth_client_file=path("oauth_client_file", DEFAULT_OAUTH_CLIENT),
                         token_file=path("token_file", DEFAULT_TOKEN),
                         **{key: str(env.get(name) or "").strip() for key, name in SECRET_ENV.items()})


def load_admins(settings_file: Path = SETTINGS_FILE, env=None) -> set:
    """The administrators of the app's settings (lower-case e-mail addresses): drive_settings.toml, section [access],
    admins = ["name@irembo.com", ...], and BANK_RECON_ADMINS (comma-separated). Set up by a developer on this
    computer; nothing else can make someone an administrator."""
    env = os.environ if env is None else env
    found = set()
    if Path(settings_file).is_file():
        try:
            found |= {str(a) for a in tomllib.loads(Path(settings_file).read_text()).get("access", {}).get("admins", [])}
        except (tomllib.TOMLDecodeError, OSError):
            pass
    found |= {a for a in str(env.get("BANK_RECON_ADMINS", "")).split(",")}
    return {a.strip().lower() for a in found if a.strip()}
