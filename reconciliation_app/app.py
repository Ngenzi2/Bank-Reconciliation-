"""
BANK RECONCILIATION APP (IremboPay)
===================================
The screens of the app: a side panel + 6 steps. It contains no reconciliation rules: those are in engine.py
(common rules) and banks/<bank>.py (what is specific to one bank).

Start it with "Start Reconciliation.command" (double-click). The uploaded files are read in memory and never kept;
only the reports, the review decisions and the run log are saved (see engine.py).

How Streamlit works (to read this file): the whole file runs again from top to bottom after every click. What must
be remembered between clicks is kept in `state` (st.session_state, section 4). The page is drawn in the order of
the code: side panel, banner, then the screen of the current step.

The page
    ┌ side panel ──────────┐ ┌ banner: iremboPay | <Bank> Reconciliation ───────────────────────────┐
    │ Reports              │ │ 1. Period 2. Upload 3. Check 4. Reconcile 5. Exception Resolution 6. Report & Export │
    │ Exception decisions  │ │                                                                       │
    │ Recent runs          │ │ the screen of the current step (or a saved report, read only)        │
    │ Settings             │ │                                                                       │
    └──────────────────────┘ └───────────────────────────────────────────────────────────────────────┘

CONTENTS
    1.  Loading the engine and the banks
    2.  Settings
    3.  Page setup and style
    4.  Memory between clicks (session state)
    5.  Shared helpers (navigation, downloads, files, key figures, summary tables)
    6.  Side panel
    7.  Banner and step bar
    8.  A saved report (read only, opened from the side panel)
    9.  Step 1 - Period
    10. Step 2 - Upload
    11. Step 3 - Check
    12. Step 4 - Reconcile
    13. Step 5 - Exception Resolution
    14. Step 6 - Report & Export (quick export + custom report)
"""
import base64
import hashlib
import importlib
import os
import io
import re
import subprocess
import sys
import time
from types import SimpleNamespace
from pathlib import Path

import pandas as pd
import streamlit as st

APP_DIR = Path(__file__).resolve().parent


# =====================================================================================================================
# 1. LOADING THE ENGINE AND THE BANKS
#    A running app keeps the code it started with; when engine.py or a bank file has changed, it is loaded again.
# =====================================================================================================================
# the app's own code besides app.py; reloaded in this order (each one only uses the ones before it).
# integrations/ and config.py are not reloaded: a connected Drive client and its error class must stay the same.
RELOADED = ["services.app_settings", "pdf_report", "integrations.irembopay_checkout", "integrations.slack", "services.session_files",
            "services.report_history", "services.dashboard", "services.dashboard_view", "services.pay_files", "services.slack_message",
            "services.facts_cache", "services.report_summary", "services.followup", "services.read_cache"]


def _code_mtime():
    """Last change time of engine.py, the bank files, pdf_report.py, services/ and the IremboPay check."""
    return max(p.stat().st_mtime for p in [APP_DIR / "engine.py", APP_DIR / "pdf_report.py",
                                           APP_DIR / "integrations" / "irembopay_checkout.py",
                                           APP_DIR / "integrations" / "slack.py",
                                           *APP_DIR.glob("banks/*.py"), *APP_DIR.glob("services/*.py")])


try:
    try:
        import engine
    except AttributeError:                     # 09/11/2026: Streamlit dropped engine from memory while it was loading
        sys.modules.pop("engine", None)        # (a code file changed during a run): load it once more
        import engine
    # reload the code when it has changed (otherwise a running app keeps the old version until it is restarted)
    if getattr(engine, "_loaded_mtime", None) != _code_mtime():
        for _name in [n for n in sys.modules if n.startswith("banks.")] + ["banks"]:
            if _name in sys.modules:           # not there yet when the app was started before banks/ existed
                importlib.reload(sys.modules[_name])
        engine = importlib.reload(engine)
        for _name in RELOADED:
            if _name in sys.modules:           # loaded below on the first run
                importlib.reload(sys.modules[_name])
        engine._loaded_mtime = _code_mtime()
except ValueError as _err:                     # a bank file is incomplete
    st.error(str(_err), icon="⛔")
    st.stop()

import pdf_report                              # the PDF layout of a saved report (presentation only)
import config                                  # Google Drive settings (no secrets: only the path to the credentials)
from integrations import google_drive
from integrations.google_drive import DriveClient, DriveError
from integrations import irembopay_checkout, slack
from services import (app_settings, cards, dashboard, dashboard_view, drive_statements, facts_cache, folder_picker,
                      friendly, followup, pay_files, read_cache, report_history, report_summary, slack_message,
                      sort_statements)
from services.session_files import SessionFolder


# =====================================================================================================================
# 2. SETTINGS
# =====================================================================================================================
# the "Bank Reconciliation" folder (output/ is created inside it); IM_RECON_BASE is only used for testing
BASE_DIR = Path(os.environ.get("IM_RECON_BASE", Path(__file__).resolve().parent.parent))
DASH_CACHE = BASE_DIR / "output" / ".dashboard_facts.pkl"     # the dashboard's figures, kept on this computer
FILE_DAYS = BASE_DIR / "output" / ".file_days.pkl"            # the days each file covers (services/read_cache.py)
FOLLOWUP_CACHE = BASE_DIR / "output" / ".followup_items.pkl"   # the follow-up items of each report, the same way
BRAND = "#123239"          # IremboPay dark teal
ACCENT = "#99E378"         # IremboPay green
# the side menu background: the two curves of the Irembo mark, in a faint green on the dark teal (like the brand
# slides, where they are a shade of the background colour); and the green menu sign next to "Payment Operations"
SIDE_BG = "url(data:image/svg+xml;base64," + base64.b64encode(b"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 380 1100">
<defs><radialGradient id="g" cx="50%" cy="0%" r="70%"><stop offset="0" stop-color="#2F6B5A" stop-opacity=".55"/>
<stop offset="1" stop-color="#133A3B" stop-opacity="0"/></radialGradient></defs>
<rect width="380" height="1100" fill="url(#g)"/>
<g fill="none" stroke="#99E378" stroke-opacity=".07" stroke-linecap="round" stroke-width="78" transform="translate(0 420)">
<path d="M150 210 C 40 250 -30 380 30 520"/>
<path d="M230 200 C 380 240 470 420 450 640 C 440 760 400 860 360 960"/>
</g></svg>""").decode() + ")"
SIDE_MENU = "url(data:image/svg+xml;base64," + base64.b64encode(b"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 30">
<g stroke="#99E378" stroke-width="3.4" stroke-linecap="round"><path d="M4 5h32"/><path d="M4 15h22"/><path d="M4 25h32"/></g>
</svg>""").decode() + ")"
STEPS = ["Period & Upload", "Check", "Reconcile & Exception Resolution", "Report & Export"]   # 27/10/2026: 1 + 2 on one
# page (the period, then the files under it), 4 + 5 on one page
PREVIEW_TEAL = "#2B8A99"   # charts of the custom report preview: 4.0:1 on the light theme, 4.7:1 on the dark one
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
# 27/10/2026: the loader - the two curves of the Irembo mark in IremboPay green, turning (one turn = 1.1 s)
IREMBO_MARK = ('<img class="rc-load-mark" alt="" src="data:image/svg+xml;base64,' + base64.b64encode(
    b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 200" fill="' + ACCENT.encode() + b'">'
    b'<path d="M43.1,73.5 L44.4,69.8 L46.0,66.3 L47.9,62.8 L50.0,59.5 L52.3,56.3 L54.8,53.2 L57.6,50.4 L60.5,47.6 L63.7,45.1 L66.9,42.7 L70.4,40.6 L74.0,38.6 L77.7,36.9 L81.5,35.4 L85.4,34.2 L89.4,33.2 L93.5,32.4 L97.6,31.9 L101.8,31.6 L106.0,31.6 L110.2,31.9 L114.4,32.4 L118.5,33.2 L122.6,34.2 L126.7,35.5 L130.7,37.1 L134.6,38.9 L138.4,40.9 L142.0,43.2 L145.6,45.7 L148.9,48.4 L152.2,51.4 L155.2,54.5 L158.0,57.8 L160.7,61.3 L163.1,65.0 L165.3,68.8 L167.3,72.8 L169.0,76.9 L170.5,81.1 A11.0,11.0 0 0 1 149.3,86.8 L149.3,86.8 L148.6,83.8 L147.7,80.7 L146.6,77.8 L145.3,74.9 L143.9,72.0 L142.3,69.3 L140.5,66.6 L138.5,64.1 L136.4,61.6 L134.1,59.3 L131.7,57.1 L129.2,55.1 L126.5,53.2 L123.7,51.5 L120.7,49.9 L117.7,48.5 L114.6,47.3 L111.4,46.3 L108.1,45.5 L104.8,44.8 L101.5,44.4 L98.1,44.2 L94.6,44.2 L91.2,44.4 L87.8,44.8 L84.3,45.4 L80.9,46.2 L77.6,47.2 L74.3,48.5 L71.1,49.9 L67.9,51.5 L64.8,53.3 L61.9,55.4 L59.0,57.6 L56.3,59.9 L53.7,62.5 L51.2,65.2 L48.8,68.0 L46.6,71.0 L44.5,74.1 Z"/>'
    b'<path d="M156.9,126.5 L155.6,130.2 L154.0,133.7 L152.1,137.2 L150.0,140.5 L147.7,143.7 L145.2,146.8 L142.4,149.6 L139.5,152.4 L136.3,154.9 L133.1,157.3 L129.6,159.4 L126.0,161.4 L122.3,163.1 L118.5,164.6 L114.6,165.8 L110.6,166.8 L106.5,167.6 L102.4,168.1 L98.2,168.4 L94.0,168.4 L89.8,168.1 L85.6,167.6 L81.5,166.8 L77.4,165.8 L73.3,164.5 L69.3,162.9 L65.4,161.1 L61.6,159.1 L58.0,156.8 L54.4,154.3 L51.1,151.6 L47.8,148.6 L44.8,145.5 L42.0,142.2 L39.3,138.7 L36.9,135.0 L34.7,131.2 L32.7,127.2 L31.0,123.1 L29.5,118.9 A11.0,11.0 0 0 1 50.7,113.2 L50.7,113.2 L51.4,116.2 L52.3,119.3 L53.4,122.2 L54.7,125.1 L56.1,128.0 L57.7,130.7 L59.5,133.4 L61.5,135.9 L63.6,138.4 L65.9,140.7 L68.3,142.9 L70.8,144.9 L73.5,146.8 L76.3,148.5 L79.3,150.1 L82.3,151.5 L85.4,152.7 L88.6,153.7 L91.9,154.5 L95.2,155.2 L98.5,155.6 L101.9,155.8 L105.4,155.8 L108.8,155.6 L112.2,155.2 L115.7,154.6 L119.1,153.8 L122.4,152.8 L125.7,151.5 L128.9,150.1 L132.1,148.5 L135.2,146.7 L138.1,144.6 L141.0,142.4 L143.7,140.1 L146.3,137.5 L148.8,134.8 L151.2,132.0 L153.4,129.0 L155.5,125.9 Z"/></svg>').decode() + '">')   # an image: st.html keeps it (it drops <svg>)


_m = re.search(r'base64,([^"]+)"', IREMBO_MARK)
IREMBO_MARK_DARK = ('<img class="rc-load-mark" alt="" src="data:image/svg+xml;base64,' + base64.b64encode(
    base64.b64decode(_m.group(1)).replace(ACCENT.encode(), b"#2E7D4F")).decode() + '">')   # darker green, on white


def keep_choice(key: str):
    """on_change of a 2-choice switch: clicking the chosen one again keeps it chosen (27/10/2026)."""
    last = f"_{key}_last"
    if state.get(key) is None:
        state[key] = state.get(last) or "Google Drive"     # never chosen before: the default
    else:
        state[last] = state[key]


def loader_html(title: str, sub: str = "") -> str:
    """The IremboPay loader with what is happening (title) and how far it is (sub)."""
    return (f'<div class="rc-load">{IREMBO_MARK}<div><div class="rc-load-t">{_esc(title)}</div>'
            + (f'<div class="rc-load-s">{_esc(sub)}</div>' if sub else "") + "</div></div>")


class irembo_loading:
    """with irembo_loading("Reading …") as ld: the IremboPay loader (not Streamlit's grey spinner) while the block
    runs; ld.update("280 of 15,372") writes how far it is under the title. A step inside it (e.g. the checkout during
    the reconciliation) writes on the same loader instead of drawing a second one (irembo_loading.current)."""
    current = None

    def __init__(self, title: str, sub: str = ""):
        self.title, self.sub, self.outer = title, sub, None

    def _big(self) -> bool:                    # the page loader is showing (a page or a step is loading)
        return bool(globals().get("PAGE_LOADER", {}).get("on"))

    def update(self, sub: str):
        self.sub = sub
        if self.on_big:
            show_page_loader(self.title, sub)
        else:
            self.ph.html(loader_html(self.title, sub))

    def __enter__(self):
        self.outer = irembo_loading.current
        self.on_big = self._big()
        if not self.on_big and _page_run():
            # 19/11/2026: reading Google Drive on the page (a refresh, a filter, a new report): the big loader, and
            # the page drawn before stays hidden until this page is drawn again (never half old, half new)
            show_page_loader(self.title, self.sub)
            self.on_big = True
        self.ph = st.empty()
        if self.on_big:                          # its text goes on the big loader in the middle
            show_page_loader(self.title, self.sub)
        else:
            self.ph.html(loader_html(self.title, self.sub))
        irembo_loading.current = self
        return self

    def __exit__(self, *exc):
        self.ph.empty()
        irembo_loading.current = self.outer
        return False


def _page_run() -> bool:
    """The whole page is being drawn (not a fragment refreshing itself, and the page loader exists already)."""
    if "page_loader" not in globals():
        return False
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return not getattr(get_script_run_ctx(), "current_fragment_id", None)
    except Exception:
        return False


# the ⓘ of an explanation shown on hover (the same circled question mark as Streamlit's help icon)
HELP_SVG = ('<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round">'
            '<circle cx="12" cy="12" r="9.5"/><path d="M9.6 9.3a2.5 2.5 0 0 1 4.8.9c0 1.7-2.4 2.2-2.4 3.6"/>'
            '<circle cx="12" cy="17" r=".6" fill="currentColor"/></svg>')

# icons of the side panel titles (simple line drawings, coloured by the CSS of section 3)
ICON_REPORTS = ('<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" '
                'stroke-linejoin="round"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/>'
                '<path d="M14 3v5h5"/><path d="M9 13h6M9 17h4"/></svg>')
ICON_REVIEW = ('<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" '
               'stroke-linejoin="round"><path d="M9 3h6v3H9z"/><path d="M15 4.5h2a2 2 0 0 1 2 2V19a2 2 0 0 1-2 2H7a2 2 0 0 1'
               '-2-2V6.5a2 2 0 0 1 2-2h2"/><path d="m9 14 2 2 4-4"/></svg>')


# =====================================================================================================================
# 3. PAGE SETUP AND STYLE
#    The bank chosen in step 1 is needed first: its name is the page title. Then the CSS (IremboPay colours).
#    The Nunito font is set for the whole app in .streamlit/config.toml.
# =====================================================================================================================
state = st.session_state
if state.get("bank_code") not in engine.BANKS:
    state.bank_code = engine.DEFAULT_BANK
bank = engine.get_bank(state.bank_code)
MANY_BANKS = len(engine.BANKS) > 1

st.set_page_config(page_title=f"Bank Reconciliation", page_icon=str(APP_DIR / "assets" / "irembopay_icon.png"), layout="wide",
                   initial_sidebar_state="expanded")
st.markdown(f"""
<style>
  /* colours of text that change with the theme (light / dark, chosen in the menu > Settings) */
  .stApp {{--rc-green: light-dark(#2E7D4F, #7FD18F); --rc-muted: light-dark(#5B6B70, #A9BABE);
          --rc-red: light-dark(#C2413D, #F08A85); --rc-teal: light-dark(#2B8A99, #6CC3CF);
          --rc-ink: light-dark({BRAND}, #E6EEF0);}}
  /* page width, and room at the top for the banner */
  .block-container {{max-width: 1180px; padding-top: 3.6rem; padding-bottom: 3rem;}}
  header[data-testid="stHeader"] {{background: transparent; height: 3rem;}}
  /* banner of the steps: logo | <Bank> Reconciliation */
  .app-banner {{background: {BRAND}; border-left: 6px solid {ACCENT}; color: #fff;
               padding: 1.1rem 1.4rem; border-radius: 14px; margin-bottom: .8rem;}}
  .app-banner .brand {{display: flex; align-items: center; gap: .9rem;}}
  .app-banner .brand img {{height: 1.5rem; padding-right: .9rem; border-right: 1px solid rgba(214,228,230,.35);}}
  .app-banner h1 {{color: {ACCENT}; font-size: 1.55rem; margin: 0; padding: 0; line-height: 1.3;}}
  .app-banner p {{color: #D6E4E6; margin: .25rem 0 0 0; font-size: .95rem;}}
  /* banner of a saved report (green, so it looks different from the steps) */
  .view-banner {{background: {ACCENT}; color: {BRAND}; padding: 1rem 1.4rem; border-radius: 14px;
                margin-bottom: .8rem; border: 2px solid {BRAND};}}
  .view-banner .tag {{display: inline-block; background: {BRAND}; color: {ACCENT}; font-size: .78rem;
                     font-weight: 700; letter-spacing: .06em; padding: .15rem .6rem; border-radius: 999px;}}
  .view-banner h2 {{color: {BRAND}; font-size: 1.45rem; margin: .35rem 0 0 0; padding: 0;}}
  .view-banner p {{color: {BRAND}; margin: .2rem 0 0 0; font-size: .93rem; opacity: .85;}}
  /* step bar: done = light green, current = teal */
  .steps {{display: flex; gap: .4rem; flex-wrap: wrap; margin: .2rem 0 1rem 0;}}
  .step {{padding: .3rem .8rem; border-radius: 999px; font-size: .88rem;
          border: 1px solid rgba(128,128,128,.35); opacity: .6;}}
  .step.done {{background: rgba(46,160,67,.15); border-color: rgba(46,160,67,.6); opacity: 1;}}
  .step.now {{background: {BRAND}; border-color: light-dark({BRAND}, {ACCENT}); color: {ACCENT}; opacity: 1; font-weight: 650;}}
  /* card titles and small grey text */
  .card-title {{font-weight: 650; font-size: 1.12rem; margin-bottom: .3rem;}}
  .muted {{opacity: .7; font-size: .9rem;}}
  /* No-Transaction Report preview: the Excel sheet as it will be (white paper, the report's own colours) */
  .ntx-paper {{background: #fff; color: #1D2B2F; border: 1px solid #9AA8AD; border-radius: 10px;
              padding: 1.3rem 1.4rem; overflow-x: auto; box-shadow: 0 2px 10px rgba(0,0,0,.12);}}
  .ntx-paper h3 {{color: #1D2B2F; font-size: 1.2rem; margin: 0; padding: 0;}}
  .ntx-paper .meta {{display: flex; justify-content: space-between; flex-wrap: wrap; gap: .4rem 1.5rem;
                    font-style: italic; color: #5B6B70; font-size: .88rem; margin: .2rem 0 1rem 0;}}
  .ntx-paper table {{border-collapse: collapse; width: 100%; min-width: 560px; font-size: .9rem; color: #1D2B2F;}}
  .ntx-paper th, .ntx-paper td {{border: 1px solid #000; padding: .3rem .55rem; text-align: left;}}
  .ntx-paper .band {{background: #D0DEE3; text-align: center; font-size: 1.15rem; font-weight: 400;}}
  .ntx-paper .num {{text-align: right;}}
  .ntx-paper .gap td {{border: none; padding: .45rem;}}
  .ntx-paper .status-head td {{background: #D0DEE3; font-weight: 700;}}
  .ntx-paper .status td {{background: #FFF3D6; color: #7A4E00;}}
  .ntx-paper .status .title {{font-weight: 700; font-size: 1rem;}}
  div[data-testid="stMetricValue"] {{font-size: 1.5rem;}}
  /* the app is smaller as at 85 % zoom (23/10/2026) through the base font size (.streamlit/config.toml,
     baseFontSize = 14): no browser zoom - the charts' hover needs the page at its real scale */
  /* side panel: IremboPay colours (the Nunito font is set for the whole app in .streamlit/config.toml) */
  .side-head {{display: flex; align-items: center; gap: .55rem; margin: .1rem 0 .55rem 0;
               font-family: "Nunito", sans-serif; font-weight: 800; font-size: 1.08rem; color: var(--rc-ink);}}
  .side-icon {{display: inline-flex; align-items: center; justify-content: center; width: 1.75rem; height: 1.75rem;
               border-radius: .5rem; background: {BRAND}; color: {ACCENT}; flex: none;}}
  .side-icon svg {{width: 1rem; height: 1rem;}}
  .side-count {{margin-left: auto; background: {ACCENT}; color: {BRAND}; font-weight: 800; font-size: .74rem;
                padding: .12rem .6rem; border-radius: 999px; white-space: nowrap;}}
  .side-empty {{font-family: "Nunito", sans-serif; color: var(--rc-muted); font-size: .9rem; margin: 0 0 .4rem .2rem;}}
  section[data-testid="stSidebar"] [data-testid="stExpander"] summary p {{
      font-family: "Nunito", sans-serif; font-weight: 800; color: var(--rc-ink);}}
  section[data-testid="stSidebar"] [data-testid="stExpander"] summary [data-testid="stIconMaterial"] {{color: var(--rc-ink);}}
  /* dropdown lists: exactly 2 choices shown (40px each); more than 2 -> scroll to see the rest */
  [data-testid="stSelectboxVirtualDropdown"] > div {{max-height: 80px !important; overflow-y: auto !important;}}
  section[data-testid="stSidebar"] [data-testid="stSelectbox"] input {{cursor: pointer; caret-color: transparent;}}
  /* a wider side panel with a larger page menu (Dashboard, Reconciliation, Reports, Bank Management, Settings) */
   section[data-testid="stSidebar"] {{width: 300px !important; min-width: 300px !important;}}
  /* closed: Streamlit slides the panel only by its own width (300px), so the wider panel is hidden entirely */
  section[data-testid="stSidebar"][data-collapsed="true"],
  section[data-testid="stSidebar"][aria-expanded="false"] {{width: 0 !important; min-width: 0 !important;
      overflow: hidden !important;}}
  /* the side menu: dark teal with the Irembo curves in the background (green tint), "Payment Operations" on top,
     then Workspace / Configuration; the page open has a green bar and a green dot */
  section[data-testid="stSidebar"] > div {{background-color: #133A3B; background-image: {SIDE_BG};
      background-repeat: no-repeat; background-size: 100% auto; background-position: center top;}}
  [data-testid="stSidebarHeader"] {{background: transparent; margin: 0 0 .4rem 0; padding: 1.4rem .4rem .6rem .4rem;
      position: relative; height: auto; align-items: center;}}
  [data-testid="stSidebarHeader"]::before {{content: "Payment Operations"; display: flex; align-items: center; flex: 1;
      padding-left: 2.9rem; min-height: 2rem; color: #fff; font-size: 1.15rem; font-weight: 800;
      background: {SIDE_MENU} no-repeat left center / 1.9rem auto;}}
  [data-testid="stSidebarHeader"] [data-testid="stSidebarCollapseButton"] button,
  [data-testid="stSidebarHeader"] [data-testid="stSidebarCollapseButton"] [data-testid="stIconMaterial"] {{color: #D6E4E6;}}
  [data-testid="stSidebarHeader"] [data-testid="stSidebarCollapseButton"] {{display: block !important;}}
  [data-testid="stNavSectionHeader"] {{text-transform: uppercase; letter-spacing: .08em; font-size: .8rem !important;
      color: #9FBFC3 !important; font-weight: 700; padding: .3rem .8rem .3rem .8rem; margin-top: .3rem;}}
  [data-testid="stSidebarNavItems"] > div + div {{border-top: 1px solid rgba(255,255,255,.16); padding-top: .8rem;
      margin-top: 1rem;}}
  [data-testid="stSidebarNav"] a {{padding: .75rem .9rem; border-radius: 12px; margin: .2rem 0; position: relative;
      border-left: 4px solid transparent;}}
  [data-testid="stSidebarNav"] a:hover {{background: rgba(255,255,255,.06);}}
  [data-testid="stSidebarNav"] a span {{font-size: 1.1rem !important; font-weight: 600; color: #F2F7F8;}}
  [data-testid="stSidebarNav"] a [data-testid="stIconMaterial"] {{font-size: 1.45rem !important; color: #F2F7F8;
      margin-right: .6rem;}}
  [data-testid="stSidebarNav"] a[aria-current="page"] {{background: rgba(153,227,120,.13); border-left-color: {ACCENT};}}
  [data-testid="stSidebarNav"] a[aria-current="page"]::after {{content: ""; position: absolute; right: 1rem; top: 50%;
      width: 9px; height: 9px; margin-top: -4.5px; border-radius: 50%; background: {ACCENT};}}
  /* the side panel's own tools (Reconciliation page) on the dark background */
  section[data-testid="stSidebar"] .side-head {{color: #fff;}}
  section[data-testid="stSidebar"] .side-empty, section[data-testid="stSidebar"] .side-note,
  section[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
  section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {{color: #A9C4C8 !important;}}
  section[data-testid="stSidebar"] [data-testid="stExpander"] details {{border-color: rgba(255,255,255,.18);
      background: rgba(255,255,255,.04);}}
  section[data-testid="stSidebar"] [data-testid="stExpander"] summary p,
  section[data-testid="stSidebar"] [data-testid="stExpander"] summary [data-testid="stIconMaterial"] {{color: #fff !important;}}
  section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] {{background: rgba(255,255,255,.07);
      border-color: rgba(255,255,255,.22); color: #fff;}}
  section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] p {{color: #fff;}}
  section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] > p {{color: #E6F0F1;}}
  section[data-testid="stSidebar"] hr {{border-color: rgba(255,255,255,.16);}}
  .side-note {{font-size: .82rem; color: var(--rc-muted); margin: -.35rem 0 .45rem .2rem;}}
  /* Report History: header, folder map, folder groups, report cards */
  .rh-head {{background: {BRAND}; border-left: 6px solid {ACCENT}; border-radius: 14px; padding: .95rem 1.3rem;
             margin: .2rem 0 .9rem 0; color: #fff;}}
  .rh-crumb {{font-size: .8rem; color: #D6E4E6; letter-spacing: .02em;}}
  .rh-crumb b {{color: {ACCENT};}}
  .rh-title {{font-size: 1.3rem; font-weight: 800; color: {ACCENT}; margin: .15rem 0 .55rem 0;}}
  /* Step 2 Upload: two cards (bank statement / IremboPay file) */
  .up-head {{display: flex; gap: .9rem; align-items: flex-start; margin-bottom: .35rem;}}
  .up-tile {{flex: none; width: 3.1rem; height: 3.1rem; border-radius: 12px; display: flex; align-items: center;
             justify-content: center; background: rgba(46,125,79,.13); color: var(--rc-green);}}
  .up-tile svg {{width: 1.55rem; height: 1.55rem;}}
  .up-title {{font-weight: 800; font-size: 1.2rem; line-height: 1.3;}}
  .up-sub {{font-size: .92rem; opacity: .65; margin-top: .15rem;}}
  .up-drop {{text-align: center; padding: 1.1rem .8rem 1rem; border: 1px solid rgba(128,128,128,.28);
             border-radius: 12px; background: rgba(128,128,128,.05); margin: .2rem 0 .2rem 0;}}
  .up-drop svg {{width: 1.7rem; height: 1.7rem; color: var(--rc-green);}}
  .up-drop-title {{font-weight: 650; font-size: 1.12rem; margin-top: .45rem;}}
  .up-drop-sub {{font-size: .86rem; opacity: .65; margin-top: .3rem;}}
  .up-file {{padding: .8rem 1rem; border: 1px solid rgba(128,128,128,.28); border-radius: 12px; margin: .1rem 0 .2rem 0;}}
  .up-file-label {{font-size: .85rem; opacity: .65;}}
  .up-file-name {{font-weight: 650; font-size: 1.12rem; margin: .2rem 0 .15rem 0; word-break: break-all;}}
  .up-file-path {{font-size: .88rem; opacity: .65;}}
  .up-help {{font-size: .86rem; opacity: .7; line-height: 1.55; margin-top: .35rem;}}
  .chk-lines {{display: flex; flex-direction: column; gap: .3rem; margin: .1rem 0 .2rem;}}
  .chk-line {{line-height: 1.45;}}
  /* the "Fill" bar above an exceptions table (27/10/2026) */
  [class*="_fillbar"] {{background: #F4F9F6; border: 1px solid #CFE6D7; border-radius: 12px; padding: .55rem .8rem;
      flex-wrap: nowrap !important; align-items: center !important;}}
  [class*="_fillbar"] > div {{margin: 0 !important;}}                 /* every item on the same centre line */
  [class*="_fillbar"] [data-testid="stMarkdownContainer"] p {{margin: 0; white-space: nowrap; font-weight: 700;}}
  [class*="_fillbar"] [data-testid="stMarkdown"], [class*="_fillbar"] [data-testid="stMarkdown"] > div,
  [class*="_fillbar"] [data-testid="stMarkdownContainer"] {{display: flex; align-items: center; height: 100%;
      margin: 0 !important;}}
  [class*="_fillbar"] [data-testid="stButton"] button {{white-space: nowrap; min-height: 2.5rem;}}
  [class*="_fillbar"] [data-testid="stSelectbox"] [role="group"], [class*="_fillbar"] [data-testid="stTextInput"] input,
  [class*="_fillbar"] [data-baseweb="input"] {{background: #fff !important;}}
  .fill-msg {{font-size: .85rem; color: var(--rc-green); font-weight: 700; margin: 0 0 0 .1rem; line-height: 1.5;}}
  [data-testid="stMarkdownContainer"]:has(> .fill-msg) {{margin-bottom: 0 !important;}}   /* else half of it is cut */
  [data-testid="stElementContainer"]:has(.fill-msg) {{overflow: hidden; max-height: 3rem;
      animation: rc-note-out .5s ease 4s forwards;}}       /* the message goes away after 4 s */
  /* step 4, the Matched card: the match rate bold under the number (27/10/2026) */
  .mt-l {{font-size: .875rem; color: var(--rc-ink);}}
  .mt-v {{font-size: 1.5rem; line-height: 1.6; color: var(--rc-ink);}}
  .mt-pv {{font-size: 1.35rem; font-weight: 800; color: var(--rc-ink); margin-top: .35rem;}}
  .mt-ps {{font-size: .82rem; font-weight: 400; color: var(--rc-muted);}}
  /* the page loader (27/10/2026): a dark teal card with the Irembo mark turning; the old page is hidden meanwhile */
  /* 27/10/2026: the darker green mark and its text, in the middle of the page (across and down) */
  .rc-page-wrap {{min-height: calc(100vh - 13rem); display: flex; align-items: center; justify-content: center;}}
  .rc-page {{display: flex; flex-direction: column; align-items: center; justify-content: center; gap: .5rem;
      padding: 1rem;}}                    /* no card: on the page itself (27/10/2026) */
  .rc-page .rc-load-mark {{width: 6.5rem !important; height: 6.5rem !important; max-width: none !important;}}
  .rc-page-t {{color: {BRAND}; font-weight: 800; font-size: 1.2rem; margin-top: 1rem;}}
  .rc-page-s {{color: #5B6B70; font-size: .92rem;}}
  [data-testid="stMain"]:has(.rc-page) [data-stale="true"] {{display: none !important;}}
  /* 27/10/2026: while one part of the page is working (e.g. reading the statements on Drive), the rest of the page
     stays as it is - not faded: only the part that works shows its loader */
  [data-stale="true"], [data-stale="true"] *, [data-testid="stExpander"] details, [data-testid="stExpander"] summary,
  [data-testid="stExpander"] summary * {{opacity: 1 !important; filter: none !important; transition: none !important;}}
  [data-testid="stMain"]:has(.rc-page) [data-stale="true"] {{display: none !important;}}
  [data-testid="stElementContainer"]:has(.rc-page) ~ * {{display: none !important;}}   /* the new page, until drawn */
  /* the IremboPay loader (27/10/2026) */
  .rc-load {{display: flex; align-items: center; gap: 1rem; padding: .9rem 1rem; border: 1px solid #E1EEF0;
      border-radius: 12px; background: #fff;}}
  .rc-load-mark {{width: 2.9rem; height: 2.9rem; flex: none; animation: rc-spin 1.1s linear infinite;}}
  @keyframes rc-spin {{to {{transform: rotate(360deg);}}}}
  .rc-load-t {{font-weight: 800; color: var(--rc-ink); font-size: 1rem;}}
  .rc-load-s {{font-size: .86rem; color: var(--rc-muted); margin-top: .1rem;}}
  /* the ⓘ explanation of a check line (27/10/2026): like Streamlit's own help icon, the text shows on hover */
  .chk-i {{position: relative; display: inline-flex; vertical-align: middle; margin-left: .35rem; color: #8A9BA0;
      cursor: help; outline: none;}}
  .chk-i svg {{width: 1.05rem; height: 1.05rem;}}
  .chk-i:hover, .chk-i:focus {{color: var(--rc-ink);}}
  .chk-tip {{display: none; position: absolute; left: 50%; bottom: calc(100% + 8px); transform: translateX(-50%);
      width: max-content; max-width: 26rem; background: #fff; color: #1D2B2F; border: 1px solid #E1EEF0;
      border-radius: 8px; padding: .6rem .8rem; font-size: .88rem; line-height: 1.5; z-index: 50;
      box-shadow: 0 4px 14px rgba(18,50,57,.15); white-space: normal;}}
  .chk-i:hover .chk-tip, .chk-i:focus .chk-tip {{display: block;}}
  .cov-note {{background: rgba(212,167,44,.12); border-radius: 8px; padding: .6rem .9rem; color: light-dark(#7A4E00, #F2C14E);
      font-size: .95rem; margin: .2rem 0 .4rem;}}
  /* Google Drive: "Select IremboPay file", one card per file (a radio list drawn as cards) */
  .pay-pick-title {{font-weight: 800; font-size: 1.08rem; margin: .35rem 0 .1rem 0;}}
  .pay-pick-sub {{font-size: .9rem; opacity: .7; margin-bottom: .2rem;}}
  .st-key-drive_pay_pick, .st-key-drive_pay_pick [data-testid="stRadio"] {{width: 100% !important;}}
  .st-key-drive_pay_pick [role="radiogroup"] {{width: 100%; gap: .7rem; flex-wrap: nowrap;}}
  /* more than one file: exactly one card is shown; scrolling moves one card at a time (snaps) */
  .st-key-drive_pay_pick [role="radiogroup"] > div {{flex: none; height: 8.6rem; display: flex;
      flex-direction: column; justify-content: center; scroll-snap-align: start; scroll-snap-stop: always;}}
  .st-key-drive_pay_pick [role="radiogroup"]:has(> div:nth-child(2)) {{height: 8.6rem; overflow-y: auto;
      scroll-snap-type: y mandatory; overscroll-behavior: contain; padding-right: .45rem; scrollbar-width: thin;
      scrollbar-color: rgba(46,125,79,.45) transparent;}}
  .pay-missing {{background: rgba(212,167,44,.12); border: 1px solid rgba(212,167,44,.45); border-radius: 10px;
      padding: .65rem .9rem; font-size: .9rem; color: light-dark(#7A4E00, #F2C14E); margin: .1rem 0 .35rem 0;}}
  .pay-pick-more {{font-size: .82rem; color: var(--rc-green); font-weight: 650; margin: -.2rem 0 .1rem 0;}}
  .st-key-drive_pay_pick [role="radiogroup"] > div {{position: relative; width: 100%; box-sizing: border-box;
      padding: .85rem 3.2rem .85rem 3.3rem; border: 1px solid rgba(128,128,128,.38); border-radius: 12px;
      cursor: pointer; transition: border-color .15s, background .15s;}}
  .st-key-drive_pay_pick [role="radiogroup"] > div:hover {{border-color: rgba(46,125,79,.6);}}
  .st-key-drive_pay_pick [role="radiogroup"] > div[data-selected="true"] {{border-color: var(--rc-green);
      background: rgba(46,125,79,.07);}}
  .st-key-drive_pay_pick [role="radiogroup"] > div::before {{content: ""; position: absolute; left: 1rem; top: 50%;
      transform: translateY(-50%); width: 1.35rem; height: 1.35rem; background: no-repeat center / contain
      url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%232E7D4F' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Crect x='3.5' y='3.5' width='17' height='17' rx='2'/%3E%3Cpath d='M3.5 9.5h17M9.5 9.5v11'/%3E%3C/svg%3E");}}
  .st-key-drive_pay_pick [role="radiogroup"] > div[data-selected="true"]::after {{content: ""; position: absolute;
      right: 1.05rem; top: 50%; transform: translateY(-50%); width: 1.35rem; height: 1.35rem; background: no-repeat
      center / contain url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%232E7D4F' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='12' cy='12' r='9.5'/%3E%3Cpath d='m8 12.3 2.7 2.7L16.2 9.5'/%3E%3C/svg%3E");}}
  .st-key-drive_pay_pick [data-testid="stRadioOption"]::before {{content: ""; position: absolute; inset: 0;}}
  .st-key-drive_pay_pick [data-testid="stRadioOption"] > div > div:first-child {{position: absolute; right: 1rem;
      top: 50%; transform: translateY(-50%); margin: 0;}}
  .st-key-drive_pay_pick [role="radiogroup"] > div[data-selected="true"] [data-testid="stRadioOption"] > div > div:first-child
      {{visibility: hidden;}}
  .st-key-drive_pay_pick [data-testid="stRadioOption"] p {{font-size: 1.05rem;}}
  .st-key-drive_pay_pick [data-testid="stRadioCaption"] {{padding-left: 0; margin-top: .2rem; pointer-events: none;}}
  .st-key-drive_pay_pick [data-testid="stRadioCaption"] p {{font-size: .88rem; line-height: 1.6; opacity: .85;}}
  .st-key-drive_pay_pick [role="radiogroup"] > div[data-selected="true"] [data-testid="stRadioCaption"]::after {{
      content: "Selected"; display: block; color: var(--rc-green); font-size: .85rem; font-weight: 650; margin-top: .3rem;}}
  /* the bank files added: cards in the upload area (scroll inside it) */
  .st-key-up_bank_files, .st-key-up_pay_files {{background: #F7FAFA; border: 1.5px solid #CFE3E6; border-radius: 18px;
      padding: .9rem 1rem;}}
  .st-key-up_bank_files [class*="st-key-upf_"], .st-key-up_pay_files [class*="st-key-upf_"] {{background: #fff;
      border-radius: 12px !important; border-color: #E1EEF0 !important; padding: .55rem .7rem !important;}}
  .st-key-up_bank_files [class*="st-key-upf_"], .st-key-up_pay_files [class*="st-key-upf_"] {{position: relative; gap: 0;}}
  .st-key-up_bank_files [class*="st-key-upf_x_"], .st-key-up_pay_files [class*="st-key-upf_x_"] {{position: absolute;
      right: .5rem; top: 50%; transform: translateY(-50%); width: auto !important;}}
  .upf {{padding-right: 1.6rem;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"] > span > button,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] > span > button {{min-height: 2.9rem !important; height: 2.9rem;}}
  /* the files area takes the free height of the card, so "Choose bank file" lines up with "Add selected file" */
  /* 26/10/2026: no empty space - the files area is as tall as its files (it scrolls past 520px) */
  /* 27/10/2026: the two cards are as tall as each other; the shorter one fills the room with its main area (the
     upload area or the files added) - never with an empty band */
  [data-testid="stLayoutWrapper"]:has(> .st-key-up_bank_card),
  [data-testid="stLayoutWrapper"]:has(> .st-key-up_pay_card) {{flex: 1 1 auto;}}
  .st-key-up_bank_card, .st-key-up_pay_card {{display: flex; flex-direction: column; height: 100%;}}
  .st-key-up_bank_card [data-testid="stLayoutWrapper"]:has(> .st-key-up_bank_files),
  .st-key-up_pay_card [data-testid="stLayoutWrapper"]:has(> .st-key-up_pay_files) {{flex: 1 1 auto; display: flex;
      flex-direction: column;}}
  .st-key-up_bank_files, .st-key-up_pay_files {{flex: 1 1 auto; min-height: 0;}}
  .st-key-up_pay_card > [data-testid="stLayoutWrapper"]:has(> .st-key-drive_pay_buttons) {{margin-top: auto;}}

  .upf {{display: flex; align-items: center; gap: .7rem; min-width: 0;}}
  .upf-ic {{width: 2.1rem; height: 2.4rem; border-radius: 7px; color: #fff; font-size: .68rem; font-weight: 800; flex: none;
      display: flex; align-items: flex-end; justify-content: center; padding-bottom: .3rem; box-sizing: border-box;}}
  .upf-ic.rwf {{background: {BRAND};}} .upf-ic.usd {{background: #2B8A99;}}
  .upf-t {{min-width: 0;}}
  .upf-d {{font-weight: 800; font-size: 1rem; color: {BRAND}; display: flex; align-items: center; gap: .45rem;
      white-space: nowrap;}}
  .upf-c {{font-size: .7rem; font-weight: 800; padding: .05rem .5rem; border-radius: 999px; background: #EAF4F5;}}
  .upf-c.usd {{background: #DCEFF2; color: #1F6E7A;}}
  .upf-n {{font-size: .8rem; color: var(--rc-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
      margin-top: .15rem;}}
  .st-key-up_bank_files [class*="st-key-upf_x_"] button, .st-key-up_pay_files [class*="st-key-upf_x_"] button {{
      color: #9AA8AD; min-height: 0; padding: 0;}}
  .st-key-up_bank_files [class*="st-key-upf_x_"] button:hover,
  .st-key-up_pay_files [class*="st-key-upf_x_"] button:hover {{color: #C2413D;}}
  .upf-ic.pay {{background: #2E7D4F;}} .upf-c.pay {{background: #E3F2E9; color: #2E7D4F;}}
  .upf-foot {{text-align: center; font-size: .85rem; color: var(--rc-green); font-weight: 700; margin: -.3rem 0 .2rem 0;}}
  /* both cards as tall as the taller one */

  /* the bank card: its upload area grows to fill the card (no empty space under the text when the IremboPay card
     is taller), its icon and text stay centred */
  .st-key-up_bank_card > [data-testid="stElementContainer"]:has(.up-drop-fill),
  .st-key-up_pay_card > [data-testid="stElementContainer"]:has(.up-drop-fill) {{flex: 1 1 auto; display: flex;}}
  .st-key-up_bank_card [data-testid="stElementContainer"]:has(.up-drop-fill) > div,
  .st-key-up_bank_card [data-testid="stElementContainer"]:has(.up-drop-fill) [data-testid="stMarkdown"],
  .st-key-up_bank_card [data-testid="stElementContainer"]:has(.up-drop-fill) [data-testid="stMarkdown"] > div,
  .st-key-up_bank_card [data-testid="stMarkdownContainer"]:has(> .up-drop-fill),
  .st-key-up_pay_card [data-testid="stElementContainer"]:has(.up-drop-fill) > div,
  .st-key-up_pay_card [data-testid="stElementContainer"]:has(.up-drop-fill) [data-testid="stMarkdown"],
  .st-key-up_pay_card [data-testid="stElementContainer"]:has(.up-drop-fill) [data-testid="stMarkdown"] > div,
  .st-key-up_pay_card [data-testid="stMarkdownContainer"]:has(> .up-drop-fill) {{height: 100%; width: 100%;
      margin-bottom: 0;}}
  .up-drop-fill {{height: 100%; box-sizing: border-box; margin: 0; display: flex; flex-direction: column;
      align-items: center; justify-content: center;}}
  /* under the two main buttons ("Choose bank file", "Add selected file" / "Choose IremboPay file") the same room:
     the bank card's note, the IremboPay card's "Refresh files" or note; so the two buttons stay on one line */
  .st-key-up_bank_card .up-help, .st-key-up_pay_card .up-help {{margin-top: 0;}}
  .st-key-up_bank_card [data-testid="stElementContainer"]:has(.up-help:empty),
  .st-key-up_pay_card [data-testid="stElementContainer"]:has(.up-help:empty) {{display: none;}}
  /* the upload widget becomes one big button ("Choose … file"); a file can still be dropped on it */
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"],
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] {{padding: 0; border: none; background: transparent;
      min-height: 0 !important; height: auto;}}
  .st-key-drive_pay_refresh button, .st-key-drive_pay_add button {{min-height: 2.9rem; border-radius: 10px;}}
  .st-key-drive_pay_add button p, .st-key-drive_pay_refresh button p {{font-size: 1.02rem;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzoneInstructions"],
  .st-key-up_pay_card [data-testid="stFileUploaderDropzoneInstructions"] {{display: none;}}
  .st-key-up_bank_card [data-testid="stFileUploader"],
  .st-key-up_pay_card [data-testid="stFileUploader"] {{width: 100%;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"] > span,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] > span {{display: block; width: 100%;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"] > span > button,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] > span > button {{
      width: 100%; min-height: 3.1rem; border-radius: 10px; background: {BRAND}; border-color: {BRAND}; color: #fff;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"] > span > button > div,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] > span > button > div {{display: none;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"] > span > button:hover,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] > span > button:hover {{background: #1b4750; color: #fff;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"] > span > button::after {{
      content: "Choose bank file"; font-size: 1.05rem; font-weight: 600;}}
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"] > span > button::after {{
      content: "Choose IremboPay file"; font-size: 1.05rem; font-weight: 600;}}
  /* while files upload: no list of file chips popping in and out; a steady bar the size of the button instead */
  .st-key-up_bank_card [data-testid="stFileChips"], .st-key-up_pay_card [data-testid="stFileChips"],
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileChips"]) > span,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileChips"]) > span {{display: none;}}
  .st-key-up_bank_card [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileChips"])::after,
  .st-key-up_pay_card [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileChips"])::after {{
      content: "Reading your files…"; display: flex; align-items: center; justify-content: center; width: 100%;
      min-height: 3.1rem; border-radius: 10px; background: rgba(46,125,79,.12); color: var(--rc-green); font-weight: 650;
      font-size: 1.02rem;}}
  /* the source switch fills the card's width: two equal halves, the chosen one in teal */
  .st-key-up_pay_card .st-key-pay_source {{width: 100% !important;}}
  .st-key-up_pay_card [data-testid="stButtonGroup"],
  .st-key-up_bank_card [data-testid="stButtonGroup"] {{width: 100%;}}
  .st-key-up_pay_card [data-testid="stButtonGroup"] [role="radiogroup"],
  .st-key-up_bank_card [data-testid="stButtonGroup"] [role="radiogroup"] {{width: 100%; max-width: 100% !important;
      display: flex; gap: .5rem;}}
  .st-key-up_pay_card [data-testid="stButtonGroup"] button,
  .st-key-up_bank_card [data-testid="stButtonGroup"] button {{flex: 1 1 0; min-height: 2.9rem; border-radius: 10px;
      background: rgba(128,128,128,.10); border: 1px solid transparent;}}
  .st-key-up_pay_card [data-testid="stButtonGroup"] button p,
  .st-key-up_bank_card [data-testid="stButtonGroup"] button p {{font-size: 1.02rem;}}
  .st-key-up_pay_card [data-testid="stButtonGroup"] button[aria-checked="true"],
  .st-key-up_bank_card [data-testid="stButtonGroup"] button[aria-checked="true"],
  .st-key-up_pay_card [data-testid="stButtonGroup"] button[aria-checked="true"]:hover,
  .st-key-up_bank_card [data-testid="stButtonGroup"] button[aria-checked="true"]:hover,
  .st-key-up_pay_card [data-testid="stButtonGroup"] button[aria-checked="true"]:focus,
  .st-key-up_bank_card [data-testid="stButtonGroup"] button[aria-checked="true"]:focus {{background: {BRAND} !important;
      border-color: {BRAND};}}
  .st-key-up_pay_card [data-testid="stButtonGroup"] button[aria-checked="true"] p,
  .st-key-up_bank_card [data-testid="stButtonGroup"] button[aria-checked="true"] p {{color: #fff;}}
  /* the bank card: the switch takes the line, the retry icon stays at its side */
  .st-key-bank_src_row {{flex-wrap: nowrap;}}
  .st-key-bank_src_row > [data-testid="stElementContainer"]:has([data-testid="stButtonGroup"]) {{flex: 1 1 auto;}}
  .rh-empty {{text-align: center; padding: 1.6rem 1rem; opacity: .75; border: 1px dashed rgba(128,128,128,.45);
              border-radius: 12px; font-size: .92rem;}}
  .rh-sub {{font-size: .9rem; color: #D6E4E6; margin-top: -.25rem;}}
  /* stat cards, section titles, report rows (Report History) */
  .rh-k-label {{font-size: .88rem; opacity: .7;}}
  .rh-k-value {{font-size: 1.9rem; font-weight: 800; line-height: 1.25; margin: .35rem 0 .2rem 0;}}
  .rh-k-value.small {{font-size: 1.45rem; padding: .2rem 0 .15rem 0;}}
  .rh-k-sub {{font-size: .88rem; opacity: .65;}}
  .rh-sec {{display: flex; align-items: baseline; justify-content: space-between; gap: 1rem;}}
  .rh-sec-title {{font-weight: 800; font-size: 1.15rem;}}
  .rh-count {{font-size: .95rem; opacity: .65; white-space: nowrap;}}
  .rh-item {{display: flex; gap: 1rem; align-items: flex-start; padding: .2rem 0 .1rem 0;}}
  .rh-tile {{flex: none; width: 3.2rem; height: 3.2rem; border-radius: 12px; display: flex; align-items: center;
             justify-content: center; background: rgba(46,125,79,.13); color: var(--rc-green);}}
  .rh-tile.pdf {{background: rgba(194,65,61,.13); color: var(--rc-red);}}
  .rh-tile svg {{width: 1.6rem; height: 1.6rem;}}
  .rh-name {{font-weight: 800; font-size: 1.12rem; line-height: 1.3;}}
  .rh-period {{font-size: 1rem; opacity: .85; margin: .15rem 0 .35rem 0;}}
  .rh-badges {{display: flex; align-items: center; gap: .55rem; flex-wrap: wrap;}}
  .rh-badge {{font-size: .82rem; font-weight: 650; padding: .12rem .65rem; border-radius: 999px;
              background: rgba(46,125,79,.14); color: var(--rc-green);}}
  .rh-badge.pdf {{background: rgba(194,65,61,.13); color: var(--rc-red);}}
  .rh-badge.ver {{background: rgba(43,138,153,.15); color: var(--rc-teal);}}
  .rh-size {{font-size: .85rem; opacity: .65;}}
  .rh-saved {{font-size: .85rem; opacity: .65; margin-top: .3rem;}}
  /* step 1, "Compare": the previous report was found - a short note that fades out and folds away after 4 s */
  .prev-found {{background: rgba(46,125,79,.09); border: 1px solid rgba(46,125,79,.22); border-radius: 10px;
      padding: .7rem 1rem; color: var(--rc-green); font-size: .95rem;}}
  .prev-found span {{opacity: .85;}}
  [data-testid="stMarkdownContainer"]:has(> .prev-found) {{margin-bottom: 0;}}    /* else its bottom is cut off */
  [data-testid="stElementContainer"]:has(.prev-found) {{overflow: hidden; max-height: 6rem;
      animation: rc-note-out .5s ease 4s forwards;}}
  @keyframes rc-note-out {{to {{opacity: 0; max-height: 0; margin-top: -1rem;}}}}
  [data-testid="stElementContainer"]:has(.prev-found.save-note) {{animation-delay: 6s;}}   /* saved on Drive: 6 s */
  /* Reports Dashboard header: a light card (not the dark teal band of the IremboPay banner above it) */
  .dash-head {{display: flex; align-items: center; gap: 1rem; padding: 1rem 1.3rem; margin: .2rem 0 .9rem 0;
      border-radius: 14px; border: 1px solid rgba(46,125,79,.25);
      background: linear-gradient(120deg, rgba(153,227,120,.22), rgba(43,138,153,.08) 70%);}}
  .dash-head-icon {{flex: none; width: 3rem; height: 3rem; border-radius: 12px; background: {BRAND};
      color: {ACCENT}; display: flex; align-items: center; justify-content: center;}}
  .dash-head-icon svg {{width: 1.6rem; height: 1.6rem;}}
  .dash-head-title {{font-size: 1.25rem; font-weight: 800; color: var(--rc-ink); line-height: 1.3;}}
  .dash-head-sub {{font-size: .9rem; color: var(--rc-muted);}}
  .dash-head-src {{margin-left: auto; flex: none; font-size: .8rem; color: var(--rc-muted); white-space: nowrap;
      padding: .35rem .8rem; border-radius: 999px; border: 1px solid rgba(128,128,128,.25);
      background: light-dark(rgba(255,255,255,.75), rgba(255,255,255,.05));}}
  .dash-head-src b {{color: var(--rc-green);}}
  /* Reports Dashboard: key figure cards, card titles, status table, reports table, highlights */
  .dash-used {{font-size: 1.45rem; font-weight: 800; color: var(--rc-ink); line-height: 1.3;}}
  .dash-kpis {{display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: .8rem; margin: .2rem 0 1rem 0;}}
  .dash-kpi {{border: 1px solid rgba(128,128,128,.28); border-left: 4px solid {ACCENT}; border-radius: 12px;
      padding: .8rem .95rem;}}
  .dash-kpi.warn {{border-left-color: #D4A72C; background: rgba(212,167,44,.10);}}
  .dash-k-label {{font-size: .72rem; font-weight: 800; letter-spacing: .04em; text-transform: uppercase;
      color: var(--rc-muted);}}
  .dash-k-value {{font-size: 1.65rem; font-weight: 800; color: var(--rc-ink); line-height: 1.35;}}
  .dash-kpi.warn .dash-k-value {{color: light-dark(#7A4E00, #F2C14E);}}
  .dash-k-value.multi {{font-size: 1.05rem; line-height: 1.45; padding: .2rem 0;}}
  .dash-k-sub {{font-size: .8rem; color: var(--rc-muted);}}
  /* Reports Dashboard (manager view): key-figure tiles, coloured by their target, and the one-line findings */
  .dt-caption {{font-size: .82rem; color: var(--rc-muted); margin: .1rem 0 .45rem 0;}}
  .dt-groups {{display: grid; gap: .8rem; margin: 0 0 1rem 0; grid-template-columns: 1.45fr 1fr 1fr;}}
  .dt-group {{border: 1px solid rgba(128,128,128,.28); border-top: 4px solid {BRAND}; border-radius: 12px;
             padding: .55rem .5rem .6rem .5rem; min-width: 0;}}
  .dt-group.good {{border-top-color: #2E7D4F;}} .dt-group.warn {{border-top-color: #D4A72C;}}
  .dt-group.bad {{border-top-color: #C2413D;}}
  .dt-gt {{font-size: .82rem; font-weight: 800; color: var(--rc-ink); padding: 0 .35rem .35rem .35rem;
          border-bottom: 1px solid rgba(128,128,128,.18); margin-bottom: .4rem;}}
  .dt-gt span {{font-weight: 600; color: var(--rc-muted); margin-left: .4rem;}}
  .dt-gi {{display: grid;}}
  .dt-gi .dt-tile {{border: none; border-radius: 0; padding: .2rem .45rem; background: none;}}
  .dt-gi .dt-tile + .dt-tile {{border-left: 1px solid rgba(128,128,128,.18);}}
  @media (max-width: 1100px) {{ .dt-groups {{grid-template-columns: 1fr;}} }}
  .dt-tile {{border: 1px solid rgba(128,128,128,.28); border-top: 4px solid {BRAND}; border-radius: 11px;
            padding: .65rem .8rem; min-width: 0;}}
  .dt-tile.good {{border-top-color: #2E7D4F;}} .dt-tile.warn {{border-top-color: #D4A72C;}}
  .dt-tile.bad {{border-top-color: #C2413D; background: rgba(194,65,61,.05);}}
  .dt-l {{font-size: .66rem; font-weight: 800; letter-spacing: .06em; color: var(--rc-muted);}}
  .dt-v {{font-size: 1.2rem; font-weight: 800; color: var(--rc-ink); line-height: 1.25; overflow-wrap: anywhere;}}
  .dt-tile.good .dt-v {{color: var(--rc-green);}} .dt-tile.bad .dt-v {{color: var(--rc-red); font-size: 1.1rem;
          white-space: normal; padding-top: .15rem;}} .dt-tile.warn .dt-v {{color: light-dark(#8A5B00, #F2C14E);}}
  .dt-s {{font-size: .74rem; color: var(--rc-muted); line-height: 1.35;}}
  .dt-targets {{font-size: .86rem; color: var(--rc-ink); border: 1px solid rgba(128,128,128,.28); border-radius: 10px;
               padding: .5rem .75rem; margin: -.3rem 0 .9rem 0; line-height: 1.6;}}
  /* the dashboard's bar (23/10/2026): one white card; Year | Quarter | Month | Week as tabs on the left (the one
     chosen white and raised on a grey track), the drop-downs on the right, light with a thin border */
  .st-key-dash_tools {{background: #fff; border: 1px solid #E1EEF0; border-radius: 14px; padding: .5rem .55rem;
      box-shadow: 0 1px 3px rgba(18,50,57,.06);}}
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] [role="radiogroup"], .st-key-dash_bank_tabs [data-testid="stButtonGroup"] [role="radiogroup"] {{background: #F1F5F6; border-radius: 10px;
      padding: 4px; gap: 2px; width: fit-content;}}
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] button, .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button {{border: none !important; background: transparent;
      border-radius: 8px !important; min-height: 2.3rem; padding: 0 .5rem; color: #5E7378; box-shadow: none;}}
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] [role="radiogroup"], .st-key-dash_bank_tabs [data-testid="stButtonGroup"] [role="radiogroup"] {{flex-wrap: nowrap;}}
  /* 09/11/2026: the Year tab is hidden to save room in the bar (the year view and its code stay) */
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] button:first-of-type {{display: none;}}
  .st-key-dash_gear {{margin-bottom: -.35rem;}}
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] button p, .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button p {{font-size: .92rem; font-weight: 600;}}
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] button[aria-checked="true"], .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button[aria-checked="true"] {{background: #fff !important;
      color: #123239 !important; box-shadow: 0 1px 3px rgba(18,50,57,.14);}}
  .st-key-dash_kind_tabs [data-testid="stButtonGroup"] button[aria-checked="true"] p, .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button[aria-checked="true"] p {{color: #123239;}}
  /* 28/10/2026: the banks are ticked (several at once): the same grey track and white raised tabs; a tick box
     before each bank, filled with the bank's colour when ticked (--tick, set next to the tabs) */
  .st-key-dash_bank_tabs [data-testid="stButtonGroup"] [role="toolbar"] {{background: #F1F5F6; border-radius: 10px;
      padding: 4px; gap: 2px; width: fit-content; flex-wrap: nowrap;}}
  .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button[aria-pressed="true"] {{background: #fff !important;
      color: #123239 !important; box-shadow: 0 1px 3px rgba(18,50,57,.14);}}
  .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button[aria-pressed="true"] p {{color: #123239;}}
  .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button:not(:first-of-type) p::before {{content: "";
      display: inline-block; width: 13px; height: 13px; border-radius: 3px; border: 1.5px solid #9FB3B7;
      box-sizing: border-box; margin-right: 7px; vertical-align: -2px;}}
  .st-key-dash_bank_tabs [data-testid="stButtonGroup"] button[aria-pressed="true"]:not(:first-of-type) p::before {{
      border-color: var(--tick); background: var(--tick) url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 12'%3E%3Cpath d='M2.5 6.2l2.4 2.4 4.6-5' fill='none' stroke='white' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E") center / 10px no-repeat;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"] , .st-key-dash_gear button[data-testid="stPopoverButton"] {{border-radius: 9px; border: 1px solid #DCE3E5;
      background: #fff; color: #123239; min-height: 2.5rem; width: 100%; padding: 0 .5rem; box-shadow: none;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"]:hover , .st-key-dash_gear button[data-testid="stPopoverButton"]:hover {{border-color: #2B8A99;}}
  .st-key-dash_tools [data-testid="stSelectbox"] [role="group"] {{background: #fff !important;
      border: 1px solid #DCE3E5 !important; border-radius: 9px !important; min-height: 2.5rem;}}
  .st-key-dash_tools [data-testid="stSelectbox"] [role="group"]:hover {{border-color: #2B8A99 !important;}}
  .st-key-dash_tools [data-testid="stSelectbox"] input {{font-weight: 600; color: #123239;}}
  .dash-vs {{font-weight: 700; color: #5E7378; font-size: .9rem; padding: 0 .1rem; height: 2.5rem; display: flex;
      align-items: center;}}
  .st-key-dash_drops [data-testid="stElementContainer"]:has(.dash-vs),
  .st-key-dash_drops [data-testid="stElementContainer"]:has(.dash-vs) [data-testid="stMarkdownContainer"],
  .st-key-dash_drops [data-testid="stElementContainer"]:has(.dash-vs) [data-testid="stMarkdown"] {{margin: 0 !important;
      padding: 0 !important; display: flex; align-items: center;}}
  /* 30/11/2026: the two drop-downs fill the rest of the line, never narrower than both readable (then they wrap) */
  .st-key-dash_tools > .st-key-dash_drops {{flex: 1 1 340px; min-width: 340px !important; margin-left: 14px;}}
  .st-key-dash_drops [data-testid="stSelectbox"] {{flex: 1 1 0; min-width: 145px;}}
  .st-key-dash_tools > div, .st-key-dash_tools [data-testid="stPopover"],
  .st-key-dash_tools button[data-testid="stPopoverButton"] , .st-key-dash_gear button[data-testid="stPopoverButton"] {{flex-shrink: 0; min-width: max-content;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"] , .st-key-dash_gear button[data-testid="stPopoverButton"] {{padding: 0 .65rem; width: auto !important;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"] div, .st-key-dash_gear button[data-testid="stPopoverButton"] div, .st-key-dash_tools button[data-testid="stPopoverButton"] span, .st-key-dash_gear button[data-testid="stPopoverButton"] span,
  .st-key-dash_tools button[data-testid="stPopoverButton"] [data-testid="stMarkdownContainer"] , .st-key-dash_gear button[data-testid="stPopoverButton"] [data-testid="stMarkdownContainer"] {{max-width: none !important;
      width: auto !important; overflow: visible !important;}}
  /* every one opens a menu: the ▾ arrow says so (a drop-down, not a button) */
  .st-key-dash_tools button[data-testid="stPopoverButton"] div[aria-hidden="true"] , .st-key-dash_gear button[data-testid="stPopoverButton"] div[aria-hidden="true"] {{display: flex; margin-left: auto;
      opacity: .75; flex: none;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"] div[aria-hidden="true"] [data-testid="stIconMaterial"] , .st-key-dash_gear button[data-testid="stPopoverButton"] div[aria-hidden="true"] [data-testid="stIconMaterial"] {{
      font-size: 1.15rem;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"] > div , .st-key-dash_gear button[data-testid="stPopoverButton"] > div {{gap: .35rem; width: 100%;}}
  .st-key-dash_tools button[data-testid="stPopoverButton"] p , .st-key-dash_gear button[data-testid="stPopoverButton"] p {{white-space: nowrap; font-weight: 600; font-size: .95rem;}}
  .st-key-dash_tools [data-testid="stTooltipHoverTarget"] {{justify-content: stretch !important;}}
  /* the dashboard's chart cards (22/10/2026): white cards, a title and its line, Chart | Table and ⬇ PDF */
  [class*="st-key-dcard_"] {{background: #fff; border-radius: 14px !important; border-color: #E1EEF0 !important;
      box-shadow: 0 1px 3px rgba(18,50,57,.06); padding: 1rem 1.2rem !important;}}
  .dc-t {{font-size: 1.02rem; font-weight: 800; color: #123239;}}
  .dc-s {{font-size: .82rem; color: var(--rc-muted); margin-top: .1rem;}}
  [class*="st-key-dcard_"] [data-testid="stButtonGroup"] button {{min-height: 2rem; padding: 0 .7rem;}}
  [class*="st-key-dcard_"] [data-testid="stButtonGroup"] button p {{font-size: .85rem;}}
  [class*="st-key-dash_pdf_"] button, [class*="st-key-dash_xlsx_"] button {{min-height: 2rem; height: 2rem;
      border-radius: 9px; padding: 0 .7rem;}}
  [class*="st-key-dash_pdf_"] button p, [class*="st-key-dash_xlsx_"] button p {{font-size: .85rem;}}
  /* 01/12/2026: Transactions | Amount ▾ | Rate: the same height and text as Chart | Table and ⬇ PDF above them */
  .st-key-dash_bank_tools button {{min-height: 2rem; height: 2rem; padding: 0 .9rem; border-radius: 9px;}}
  .st-key-dash_bank_tools button p {{font-size: .85rem;}}
  .st-key-dash_bank_tools [data-baseweb="select"] > div {{min-height: 2rem; height: 2rem; border-radius: 9px;}}
  .st-key-dash_bank_tools [data-baseweb="select"] div, .st-key-dash_bank_tools [data-baseweb="select"] input {{font-size: .85rem;}}
  .st-key-dash_bank_tools [data-testid="stSelectbox"] {{margin: 0;}}
  .dash-sub {{font-size: .95rem; color: var(--rc-muted); padding-top: .55rem;}} .dash-sub b {{color: #123239;}}
  .dash-sub2 {{display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap;}}
  .bank-chip {{white-space: nowrap;}}
  .bank-stack {{display: inline-flex; align-items: center;}}
  .bank-stack .bank-logo {{width: 28px; height: 28px; margin: 0 0 0 -8px; border: 2px solid #fff; vertical-align: middle;}}
  .bank-stack .bank-logo:first-child {{margin-left: 0;}}
  .bank-names {{margin-left: 12px;}}
  .bank-stack-dash {{padding: 3px 0 3px 3px;}} .bank-stack-dash .bank-logo {{width: 26px; height: 26px; border-width: 1px;}}
  .bank-stack.bank-stack-dash .bank-logo.on {{transform: none; box-shadow: 0 0 0 2px #2B8A99;}}
  .bank-lbl {{display: flex; align-items: center; gap: 12px; font-size: 14px; color: #31333F; margin-bottom: -6px;}}
  .bank-stack-lg .bank-logo {{width: 26px; height: 26px; margin-left: -7px; box-shadow: 0 0 0 1px #DCE6E4;}}
  .bank-stack-lg .bank-logo:first-child {{margin-left: 0;}}
  .bank-stack-lg .bank-logo[data-i] {{cursor: pointer;}} .bank-stack-lg .bank-logo[data-i]:hover {{opacity: 1; filter: none;}}
  .bank-stack-lg:has(.on) .bank-logo {{opacity: .7; filter: grayscale(.2); transition: all .15s;}}
  .bank-stack-lg .bank-logo.on {{opacity: 1; filter: none; transform: scale(1.25); position: relative; z-index: 2;
      box-shadow: 0 0 0 2px #2B8A99;}}
  .bank-logo {{width: 22px; height: 22px; border-radius: 50%; object-fit: cover; border: 1px solid #E1EAE8;
               background: #fff; vertical-align: -6px; margin-right: 6px;}}
  .bank-plus {{color: var(--rc-muted); margin: 0 6px;}}
  .dash-miss {{font-size: .82rem; color: #8A5B00; margin-top: .3rem;}}
  .dk-red {{color: #C2413D;}}
  [class*="st-key-dcard_"] [data-testid="stElementToolbar"] {{display: none;}}   /* our Table / ⬇ PDF instead */
  [class*="st-key-dash_cur_"] [data-baseweb="select"] {{min-width: 5.8rem;}}   /* the currency in full (USD, RWF) */
  .dc-note {{font-size: .76rem; color: var(--rc-muted); text-align: center; margin-top: .2rem;}}
  /* the two cards of a row: the same height */
  [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [class*="st-key-dcard_"]) > [data-testid="stColumn"] >
      [data-testid="stVerticalBlock"] {{height: 100%;}}
  [data-testid="stLayoutWrapper"]:has(> [class*="st-key-dcard_"]) {{height: 100%;}}
  [class*="st-key-dcard_"] {{height: 100%;}}
  [class*="st-key-dash_pdf_"] button p, .st-key-dash_xlsx_notif button p {{white-space: nowrap;}}
  .dt-cover {{font-size: .84rem; color: var(--rc-muted); border: 1px solid rgba(128,128,128,.22);
              border-radius: 10px; padding: .45rem .75rem; margin: 0 0 .9rem 0;}}
  .dt-path {{font-size: .85rem; font-weight: 800; color: var(--rc-muted);}}
  .dt-find {{font-size: .86rem; color: var(--rc-ink); background: rgba(43,138,153,.08); border-left: 3px solid #2B8A99;
            border-radius: 6px; padding: .35rem .6rem; margin: .1rem 0 .4rem 0;}}
  .dash-cur {{font-size: .78rem; font-weight: 800; letter-spacing: .05em; color: var(--rc-muted); margin-top: .2rem;}}
  .dash-up {{color: var(--rc-green); font-weight: 700;}}  .dash-down {{color: var(--rc-red); font-weight: 700;}}
  .dash-flat {{font-weight: 700;}}
  .dash-card-title {{font-weight: 800; font-size: 1rem; color: var(--rc-ink); display: flex;
      justify-content: space-between; align-items: baseline; gap: .6rem; margin-bottom: .2rem;}}
  .dash-card-title span {{font-size: .78rem; font-weight: 600; color: var(--rc-muted);}}
  .dash-dot {{display: inline-block; width: .55rem; height: .55rem; border-radius: 50%; margin-right: .5rem;
      flex: none; background: var(--rc-teal);}}
  .dash-dot.good {{background: var(--rc-green);}} .dash-dot.warn {{background: #D4A72C;}}
  .dash-dot.bad {{background: var(--rc-red);}} .dash-dot.info {{background: var(--rc-teal);}}
  .dash-status, .dash-table {{width: 100%; border-collapse: collapse; font-size: .9rem;}}
  .dash-status td, .dash-table td {{padding: .45rem .4rem; border-bottom: 1px solid rgba(128,128,128,.2);}}
  .dash-status td:first-child {{white-space: nowrap;}}
  .dash-status td + td, .dash-table td + td, .dash-table th + th {{text-align: right;}}
  .dash-table th {{font-size: .75rem; font-weight: 800; color: var(--rc-muted); text-align: left;
      padding: .35rem .4rem; border-bottom: 1.5px solid var(--rc-ink);}}
  .dash-table tr.hi td {{background: rgba(212,167,44,.12); font-weight: 700;}}
  .dash-th {{font-size: .75rem; font-weight: 800; color: var(--rc-muted); border-bottom: 1.5px solid var(--rc-ink);
      padding-bottom: .3rem;}}
  .dash-th.r, .dash-td.r {{text-align: right;}}
  .dash-td {{font-size: .9rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;}}
  .dash-notes > div {{display: flex; align-items: baseline; padding: .45rem 0; font-size: .9rem;
      border-bottom: 1px solid rgba(128,128,128,.2);}}
  .dash-notes > div:last-child {{border-bottom: none;}}
  /* more than 2 saved reports: the list scrolls inside the card (room on the right for the scroll bar) */
  .st-key-rh_scroll {{padding-right: .7rem; overscroll-behavior: contain; scrollbar-width: thin;
      scrollbar-color: rgba(46,125,79,.45) transparent; scroll-snap-type: y proximity; scroll-padding-top: 1.4rem;
      padding-bottom: 4.5rem;}}             /* room so the last two reports also line up at the top */
  .st-key-rh_scroll [data-testid="stElementContainer"]:has(.rh-item) {{scroll-snap-align: start;}}
  /* the invisible frame below (light theme by default) takes no room on the page */
  [data-testid="stLayoutWrapper"]:has(> .st-key-theme_default), .st-key-theme_default {{position: absolute;
      width: 0; height: 0; overflow: hidden;}}
</style>""", unsafe_allow_html=True)

# Light theme by default: Streamlit starts on "System" (which follows the computer) and keeps the theme chosen in the
# menu (top right) in the browser. On the first visit of a browser, "Light" is stored there once (marked with
# "rc-theme-default") and the page is loaded again; a choice made later in the menu is never changed.
# The frame is drawn on every run (it does nothing after the first visit): if it were drawn only once, every element
# under it would move up one place on the next click and Streamlit would briefly show the old step card twice.
with st.container(key="theme_default"):
    st.iframe("""<script>
      try {
        const page = window.parent, store = page.localStorage;
        if (!store.getItem("rc-theme-default")) {
          store.setItem("rc-theme-default", "light");
          store.setItem("stActiveTheme-" + page.location.pathname + "-v2", JSON.stringify("Light"));
          page.location.reload();
        }
      } catch (e) {}
    </script>""", height=1)


# =====================================================================================================================
# 4. MEMORY BETWEEN CLICKS (session state)
#    step            current step (1 to 6)
#    bank_code       bank chosen in step 1           report_label / picked / compare   the other step-1 choices
#    files           uploaded files, read in memory  read_errors                        files that could not be read
#    uploader_round  changed to empty the upload boxes after each upload
#    result          the last engine.RunResult       run_error                          last error, shown in red
#    view_report     path of the saved report open from the side panel (None = the steps are shown)
#    confirm         which delete is waiting for "Yes, delete"
#    pending         values set by a button, applied here before the widgets are drawn
#    toast           a short message shown once after the next reload
# =====================================================================================================================
# keep the step-1 choices when other steps are shown (Streamlit forgets widget values that are not on screen)
for _k in ("report_label", "picked", "compare", "bank_code", "card_gateway"):
    if _k in state:
        state[_k] = state[_k]
if "pending" in state:                     # changes asked by a button (applied before the widgets are drawn)
    for _k, _v in state.pop("pending").items():
        state[_k] = _v
state.setdefault("step", 1)
if state.step > len(STEPS):            # 27/10/2026: steps were combined (a session still on an old later step)
    state.step = len(STEPS)
state.setdefault("files", {})            # digest -> engine.UploadedFile (in memory only)
state.setdefault("unopened", {})         # digest -> (name, content, kind): known to be outside the period, not opened
state.setdefault("read_errors", [])      # files that could not be read
state.setdefault("uploader_round", 0)
state.setdefault("result", None)
state.setdefault("run_error", None)
state.setdefault("compare", False)
state.setdefault("prev_reports", {})     # (bank, period key) -> the previous report for "Compare" (in memory)
# this session's own temporary folder (see services/session_files.py); one made by an older version of the app
# (still open in the browser when the app was updated) is replaced
if not isinstance(state.get("session_folder"), SessionFolder) or not hasattr(state.session_folder, "private"):
    if state.get("session_folder") is not None:
        state.session_folder.clear()
    state.session_folder = SessionFolder()
if "report_label" not in state:
    state.report_label = "Month"
if "picked" not in state:                # default: last month
    state.picked = (pd.Timestamp.today().normalize().replace(day=1) - pd.offsets.MonthBegin(1)).date()


if state.get("toast"):
    st.toast(state.pop("toast"), icon="📄")


# =====================================================================================================================
# 5. SHARED HELPERS (used by several steps and by the side panel)
# =====================================================================================================================
# ---- navigation
def go(step):
    """Show another step."""
    state.step = step
    state.no_tx_preview = False                 # the No-Transaction preview page closes when the step changes
    state._step_changed = True                  # 27/10/2026: the page loader shows until the new step is drawn
    st.rerun()


# ---- download as Excel or PDF
@st.cache_data(show_spinner=False, max_entries=20)
def pdf_bytes(path: str, mtime: float) -> bytes:          # mtime: a new PDF is made when the report changes
    """The PDF of a report (made once, then kept in memory)."""
    return pdf_report.report_pdf(Path(path))


def download_control(path: Path, key: str, label="⬇ Download", primary=False, fmt_label="collapsed"):
    """Format choice (Excel / PDF) + one download button."""
    fmt = st.segmented_control("Format", ["Excel", "PDF"], default="Excel", key=f"fmt_{key}",
                               label_visibility=fmt_label) or "Excel"
    if fmt == "PDF":
        try:
            data, name, mime = pdf_bytes(str(path), path.stat().st_mtime), path.with_suffix(".pdf").name, "application/pdf"
        except Exception as err:
            st.error(f"The PDF could not be made: {err}", icon="⚠️")
            return
    else:
        data, name, mime = path.read_bytes(), path.name, XLSX_MIME
    st.download_button(f"{label} ({fmt})", data=data, file_name=name, mime=mime, width="stretch",
                       type="primary" if primary else "secondary", key=f"dl_{key}")


# ---- 02/11/2026: any error said in a few plain words (never a traceback on the page): services/friendly.py
friendly_error = friendly.message


def left_out_icon(errors: list):
    """30/10/2026: the reports that could not be read, as a small ⚠️ icon; the list (file and why) on a click."""
    if errors:
        with st.popover(f"{len(errors)}", icon="⚠️", type="tertiary",
                        help=f"{len(errors)} report(s) left out: they could not be read. Click to see which."):
            for e in errors:
                st.caption(f"⚠️ {e}")


def irembopay_checker():
    """The IremboPay checkout checker of this session (one made by an older version of the app is replaced)."""
    checker = state.get("checkout")
    if not isinstance(checker, irembopay_checkout.Checker):
        checker = state.checkout = irembopay_checkout.Checker()
    return checker


# ---- Google Drive: one connection per browser session, made when first needed
def drive_client():
    """(DriveClient or None, problem in plain words). The settings are read again on each call (cheap), so a
    change in drive_settings.toml is seen without restarting the app."""
    settings = config.load()
    problems = settings.problems()
    if problems:
        return None, " ".join(problems)
    if settings.is_oauth and settings.sign_in_from_env:      # 18/12/2026: the sign-in of Docker's .env
        if not isinstance(state.get("drive"), DriveClient) or state.get("drive_key") != "env":
            try:
                state.drive, state.drive_key = DriveClient.connect(settings), "env"
            except DriveError as err:
                state.drive, state.drive_key = None, None
                return None, str(err)
        return state.drive, None
    # OAuth: the saved sign-in (token); service account: its key. A new file = connect again.
    secret = settings.token_file if settings.is_oauth else settings.credentials_file
    if not secret.is_file():
        state.drive, state.drive_key = None, None
        if settings.is_oauth:
            return None, "Not signed in to Google Drive (side panel → Google Drive → Sign in with Google)."
        return None, f"No credentials file at {secret}."
    key = (settings.auth, str(secret), secret.stat().st_mtime)
    # a connection made by an older version of the app (still open when it was updated) is made again
    if state.get("drive_key") != key or not isinstance(state.get("drive"), DriveClient):
        try:
            state.drive = DriveClient.connect(settings)
            state.drive_key = (settings.auth, str(secret), secret.stat().st_mtime)   # a renewal rewrites the token
            state.drive_email = None
        except DriveError as err:
            state.drive, state.drive_key = None, None
            return None, str(err)
    return state.drive, ""


def local_time(value):
    """A Drive time ('2026-10-09T08:15:00.000Z', UTC) or a Timestamp, in this computer's time, without zone."""
    t = pd.to_datetime(value, errors="coerce", utc=True)
    if pd.isna(t):
        return pd.NaT
    from datetime import datetime
    return t.tz_convert(datetime.now().astimezone().tzinfo).tz_localize(None)


# ---- the Drive listings (17/11/2026): kept 10 minutes for every session, so opening the app again, or another tab,
#      does not list Drive again; Refresh, and saving a report, list it again at once
@st.cache_data(ttl=600, show_spinner=False, max_entries=8)
def _listed_reports(root: str, _client):
    return report_history.drive_index(_client, root)


@st.cache_data(ttl=600, show_spinner=False, max_entries=8)
def _listed_files(folder: str, types: tuple, _client):
    return _client.list_files(folder, list(types))


def list_reports(client, root):
    """The reports in Reconciliation Reports on Drive (report_history.drive_index), listed at most every 10 minutes."""
    return _listed_reports(root, client)


def forget_listings():
    """Drive is listed again the next time (after a save, or Refresh)."""
    state.history_index = None
    _listed_reports.clear()
    _listed_files.clear()


# ---- the run: the report is made in the session's temporary folder, kept in memory, and the file deleted at once
def drive_index_cached(client, root, fresh=False):
    """The list of Reconciliation Reports on Drive, made once and reused (Report History and "Compare" share it),
    so changing the bank or the month does not list Drive again. Saving a report clears it."""
    cached = state.get("history_index")
    if fresh:
        _listed_reports.clear()
    if fresh or not cached or cached[0] != root:
        state.history_index = (root, list_reports(client, root))
        state.history_index_at = pd.Timestamp.now()
    return state.history_index[1]


def drive_index_age() -> float:
    """Seconds since Drive was listed (a large number when it never was)."""
    at = state.get("history_index_at")
    return (pd.Timestamp.now() - at).total_seconds() if at is not None else 1e9


def find_previous(prev):
    """The report of the previous period for "Compare": (info or None, problem). Looked for on Google Drive first,
    then among the older reports in output/; an uploaded one is kept in memory. Nothing is downloaded here."""
    key = (bank.CODE, prev.store_key)
    if key in state.prev_reports:
        return state.prev_reports[key], ""
    problem = ""
    client, _ = drive_client()
    root = config.load().reports_root_folder_id
    missing = state.setdefault("prev_missing", {})          # "not on Drive": asked again after a minute
    if client is not None and root and pd.Timestamp.now() - missing.get(key, pd.Timestamp(0)) > pd.Timedelta(minutes=1):
        try:
            f = report_history.find_previous(client, root, bank, prev, index=drive_index_cached(client, root))
            if f is None and drive_index_age() > 60:  # not in a list older than a minute: list Drive again
                f = report_history.find_previous(client, root, bank, prev,
                                                 index=drive_index_cached(client, root, fresh=True))
            if f is not None:
                state.prev_reports[key] = {"where": "on Google Drive", "name": f.name, "file_id": f.id}
                return state.prev_reports[key], ""
            missing[key] = pd.Timestamp.now()
        except DriveError as err:
            problem = f"Google Drive: {err}"
    path, _ = engine.find_previous_report(BASE_DIR, prev, bank)
    if path is not None:
        return {"where": "on this computer", "name": path.name, "path": path}, ""
    return None, problem


def previous_file(prev, prev_info, session) -> Path:
    """The previous report (find_previous) written in the session's temporary folder, for one run only."""
    if "bytes" in prev_info:
        data = prev_info["bytes"]
    elif "file_id" in prev_info:
        client, problem = drive_client()
        if client is None:
            raise engine.ReconError(f"Google Drive: {problem}")
        try:
            data = client.download(prev_info["file_id"])
        except DriveError as err:
            raise engine.ReconError(f"The previous report could not be downloaded: {err}") from None
    else:
        data = Path(prev_info["path"]).read_bytes()
    path = engine.report_path(BASE_DIR, prev, bank, root=session.private())   # its own sub-folder
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return path


def previous_counts():
    """(counts, where, problem) of the previous period's report, for the "Previous week" column of the
    No-Transaction Report: counts = {table: {currency: n, "Total": n}}, None when no report was found."""
    session = state.session_folder
    prev = period.previous()
    prev_info, problem = find_previous(prev)
    if prev_info is None:
        return None, "", problem
    path = None
    try:
        path = previous_file(prev, prev_info, session)
        return engine.read_previous_counts(path, period, bank), f"{prev.name} (report {prev_info['where']})", ""
    except engine.ReconError as err:
        return None, "", str(err)
    finally:
        session.remove(path)


def checkout_all(invoices: list) -> dict:
    """{invoice: answer} of IremboPay's checkout for every invoice of the statements (Ecobank, BPR: 26/10/2026),
    before the run; a progress bar meanwhile (about 50 invoices a second). The answers stay for the session, so
    Exception Resolution shows them at once."""
    checker = irembopay_checker()
    checker.add(invoices)
    with irembo_loading(f"Checking {len(invoices):,} invoices on IremboPay's checkout…") as own:
        ld = own.outer or own                    # inside "Reconciling …": its loader shows the count
        if ld is not own:
            own.ph.empty()
        while True:
            done, total, _ = checker.progress(invoices)
            ld.update(f"Checking invoices on IremboPay's checkout · {done:,} of {total:,}")
            if done >= total:
                break
            time.sleep(.4)
    return {i: checker.answer(i) for i in invoices}


def one_gateway() -> str:
    """30/11/2026: Cards with one gateway chosen in step 1 ("CyberSource" / "MPGS"); "" for all gateways or a bank."""
    g = state.get("card_gateway") or "All"
    return g if bank.CODE == "CARD" and g != "All" else ""


def card_gateway_files(acc):
    """The files of the check and of the run: for Cards with one gateway chosen, its gateway exports keep that
    gateway's rows only (marked "only_gateway": step 3 then lists that gateway's accounts only), and the IremboPay
    file keeps the payments made through it (MPGS: a SESSION... reference, CyberSource: 22 digits) and the other
    rows of the invoices that gateway tried (30/11/2026)."""
    g = one_gateway()
    if not g:
        return acc
    import dataclasses
    out, tried = [], set()
    for f in acc:
        if f.kind == "bank":
            data = f.data[f.data["Gateway"].eq(g)]
            if data.empty:
                continue
            tried |= set(data["Invoice"].dropna().astype(str))
            f = dataclasses.replace(f, data=data.reset_index(drop=True), rows=len(data),
                                    balances={**(f.balances or {}), "only_gateway": g})
        out.append(f)
    for n, f in enumerate(out):
        if f.kind == "payments" and "provider_reference" in f.data:
            ref = f.data["provider_reference"].fillna("").astype(str).str.strip()
            route = ref.map(lambda r: "MPGS" if r.startswith("SESSION") else "CyberSource"
                            if r.isdigit() and len(r) == 22 else "")
            keep = route.eq(g) | (route.eq("") & f.data["invoice_number"].astype(str).isin(tried))
            out[n] = dataclasses.replace(f, data=f.data[keep].reset_index(drop=True), rows=int(keep.sum()))
    return out


def followup_for_run():
    """02/12/2026: the Follow-up page's decisions and invoices found for this bank, used by the report
    (engine.run followup); (data or None, why not used or "")."""
    client, problem = drive_client()
    root = config.load().reports_root_folder_id
    if client is None or not root:
        return None, problem or "no reports folder is set"
    try:
        everyone = followup.load_all(client, root)
    except Exception as err:
        return None, friendly_error(err, "Reading the follow-up decisions")
    names = everyone.get("names") or {}
    mine = bank.CODE + "|Pending|"
    decisions = {k: {**d, "by": names.get(d.get("by"), d.get("by", "")),
                     "moved": d.get("decision") == "Received later"
                     and (followup.bank_of_comment(d.get("comment", "")) or bank.CODE) != bank.CODE}
                 for k, d in everyone["decisions"].items() if k.startswith(mine)}
    invoices = {k: f["invoice"] for k, f in (everyone.get("invoices") or {}).items()
                if k.startswith(mine) and f.get("invoice")}
    return {"decisions": decisions, "invoices": invoices}, ""


def run_reconciliation(acc):
    """engine.run for the current period, with the report written in the session's temporary folder. When a report
    is made, its Excel and PDF are read into memory (state.report_mem) and the file is deleted; the previous report
    (Compare) is written there only for the run. Errors are raised like engine.run."""
    session = state.session_folder
    res, prev_file, prev_info = None, None, None
    try:
        if compare:
            prev = period.previous()
            prev_info, problem = find_previous(prev)
            if prev_info is None:
                raise engine.ReconError(f"No {bank.NAME} report found for {prev.name}. " + (problem or ""))
            prev_file = previous_file(prev, prev_info, session)
        checkout = None
        if engine.option(bank, "CHECKOUT_ALL", False):     # Ecobank, BPR: every invoice through the checkout first
            checkout = checkout_all(engine.statement_invoices(acc, bank, period))
        # 13/11/2026: the currency the checkout gave (open invoices); used by Ecobank and BPR (CURRENCY_FROM_CHECKOUT)
        currencies = irembopay_checker().currencies()
        acc = card_gateway_files(acc)            # 30/11/2026: Cards, one gateway alone: only its charges
        fu, fu_problem = followup_for_run()      # 02/12/2026: what was decided in Follow-up counts in the report
        res = engine.run(BASE_DIR, period, acc, sla_days=sla_days, compare=compare, bank=bank,
                         report_dir=session.private(), previous_report=prev_file, checkout=checkout,
                         checkout_currency=currencies, followup=fu)
        if fu is None:
            res.add("warning", f"The Follow-up decisions were not used ({fu_problem}): payments already followed up "
                               "may show as Pending.")
        if prev_info is not None:
            kind = "No-Transaction Report" if "No-Transaction" in (res.compared_with or "") else "report"
            res.compared_with = f"{period.previous().name} ({kind} {prev_info['where']})"
        # days with no statement that did not block Run (e.g. Bank of Africa: maybe no transaction): shown in the
        # Report step only - a short line, its explanation behind the ⓘ (27/10/2026: never in the Slack message,
        # the readers of the report do not need a "maybe")
        res.coverage_note = (engine.check_period(period, acc, bank).missing     # I&M (26/10/2026): not said
                             if engine.option(bank, "MISSING_DAYS_NOTE", True) else [])
        if res.report_file is not None:
            state.report_mem = {"name": res.report_file.name, "xlsx": res.report_file.read_bytes(),
                                "pdf": pdf_report.report_pdf(res.report_file)}
            state.drive_save = None                     # a new report: not saved on Drive yet
        return res
    finally:
        if res is not None:
            session.remove(res.report_file)
        session.remove(prev_file)


# ---- Report History (section 8b): the folder map and the report cards
def _esc(text) -> str:
    import html
    return html.escape(str(text))



def _history_file_button(col, rec, client):
    """Download Excel / PDF: a Drive file is fetched only when clicked, then "Save … file" saves it from memory."""
    label = "Excel" if rec.ext == "xlsx" else "PDF"
    key = rec.file_id or str(rec.path)
    if rec.source != "Google Drive":
        col.download_button(f"Download {label}", data=rec.path.read_bytes(), file_name=rec.name,
                            mime=report_history.MIME[rec.ext], width="stretch", key=f"rh_dl_{key}",
                            icon=":material/download:")
        return
    got = state.get("history_file")
    if got and got[0] == rec.file_id:
        col.download_button(f"Save {label} file", data=got[2], file_name=got[1], mime=report_history.MIME[rec.ext],
                            type="primary", width="stretch", key=f"rh_save_{key}", on_click="ignore",
                            icon=":material/save:")
    elif col.button(f"Download {label}", width="stretch", key=f"rh_get_{key}", icon=":material/download:",
                    help="Fetch it from Google Drive, then click 'Save' to keep it"):
        try:
            with irembo_loading(f"Downloading {rec.name}…"):
                state.history_file = (rec.file_id, rec.name, client.download(rec.file_id))
            st.rerun()
        except Exception as err:
            st.error(friendly_error(err, f"Downloading {rec.name}"), icon="⚠️")


def _open_history_report(rec, client):
    """👁 View: a Drive report is read back into memory (no file kept); an older local one is opened from output/."""
    try:
        if rec.source == "Google Drive":
            with irembo_loading(f"Opening {rec.name}…"):
                state.view_mem = {**report_history.read_drive_report(client, rec.file_id, rec.name,
                                                                      state.session_folder),
                                  "name": rec.name, "saved": local_time(rec.modified)}
        else:
            state.view_report = str(rec.path)
        st.rerun()
    except Exception as err:                     # 02/11/2026: e.g. a report whose PDF cannot be made: said, not a crash
        st.error(friendly_error(err, f"Opening {rec.name}"), icon="⚠️")


_SVG =('<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" '
        'stroke-linejoin="round">{}</svg>')
UP_SVG = {     # step 2 cards: a bank, a cloud, a file with an upward arrow
    "bank": _SVG.format('<path d="M3 9.5 12 4l9 5.5zM5 10v7M9.7 10v7M14.3 10v7M19 10v7M3.5 20h17"/>'),
    "cloud": _SVG.format('<path d="M7 18.5h10.5a4 4 0 0 0 .4-7.98A6 6 0 0 0 6.3 9.6 4.5 4.5 0 0 0 7 18.5z"/>'),
    "file": _SVG.format('<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/>'
                        '<path d="M14 3v5h5M12 17.5v-6M9.5 14 12 11.5l2.5 2.5"/>')}

TILE_SVG = {   # the icon tile of a report row: a sheet (Excel) or a page (PDF)
    "xlsx": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" '
            'stroke-linejoin="round"><rect x="3.5" y="3.5" width="17" height="17" rx="2"/><path d="M3.5 9.5h17M9.5 '
            '9.5v11"/></svg>',
    "pdf": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" '
           'stroke-linejoin="round"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/>'
           '<path d="M14 3v5h5M9 13h6M9 17h4"/></svg>'}


def _period_text(rec) -> str:
    """'September 2026', 'Week 28/09 – 04/10/2026', 'Tuesday 15 September 2026'."""
    p = engine.make_period(rec.kind, rec.start)
    return {"day": f"{p.start:%A %d %B %Y}", "week": f"Week {p.start:%d/%m} – {p.last_day:%d/%m/%Y}",
            "month": f"{p.start:%B %Y}"}[rec.kind]


def history_list(records, client, on_drive: bool):
    """The saved reports, one row per report (its Excel and PDF together): an icon tile, the bank and period,
    badges, when it was saved and where it is, then full-width buttons (View report / Download Excel / PDF)."""
    items = {}
    for r in records:                                   # newest period first (records are sorted)
        items.setdefault((r.folder, r.stem), {})[r.ext] = r
    for i, ((folder, stem), files) in enumerate(items.items()):
        if i:
            st.divider()
        first = files.get("xlsx") or next(iter(files.values()))
        when = max((local_time(f.modified) if f.source == "Google Drive" else f.modified) for f in files.values())
        bank_name = engine.BANKS[first.bank].FULL_NAME if first.bank in engine.BANKS else first.bank
        badges = "".join(f'<span class="rh-badge{"" if ext == "xlsx" else " pdf"}">{"Excel" if ext == "xlsx" else "PDF"}'
                         f'</span><span class="rh-size">{(files[ext].size or 0) / 1024:,.0f} KB</span>'
                         for ext in ("xlsx", "pdf") if ext in files)
        if first.version > 1:
            badges += f'<span class="rh-badge ver">Version {first.version}</span>'
        saved = f"Saved {when:%d %b %Y} at {when:%H:%M}" if pd.notna(when) else ""
        st.markdown(f'<div class="rh-item"><div class="rh-tile{"" if "xlsx" in files else " pdf"}">'
                    f'{TILE_SVG["xlsx" if "xlsx" in files else "pdf"]}</div><div>'
                    f'<div class="rh-name">{_esc(bank_name)} Reconciliation</div>'
                    f'<div class="rh-period">{_esc(_period_text(first))}</div>'
                    f'<div class="rh-badges">{badges}</div><div class="rh-saved">{saved}</div></div></div>',
                    unsafe_allow_html=True)
        cols = st.columns(1 + len(files))
        if "xlsx" in files and cols[0].button("View report", type="primary", width="stretch",
                                              icon=":material/visibility:",
                                              key=f"rh_view_{first.file_id or first.path}"):
            _open_history_report(files["xlsx"], client)
        for col, ext in zip(cols[1:], [e for e in ("xlsx", "pdf") if e in files]):
            _history_file_button(col, files[ext], client)
        if not on_drive:                                    # older local reports: Delete stays available
            target = str(files.get("xlsx", first).path)
            if st.button("Delete from this computer", type="tertiary", icon=":material/delete:",
                         key=f"rh_ask_{target}"):
                state.confirm = ("report", target)
            if state.get("confirm") == ("report", target):
                st.warning(f"Delete {Path(target).name} from output/? Its exception decisions are kept; "
                           "copies on Google Drive are not touched.", icon="🗑️")
                y, n_ = st.columns(2)
                if y.button("Yes, delete", type="primary", width="stretch", key=f"rh_del_{target}"):
                    try:
                        engine.delete_report(BASE_DIR, Path(target))
                        st.toast(f"Report deleted: {Path(target).name}", icon="🗑️")
                    except engine.ReconError as err:
                        st.toast(str(err), icon="⚠️")
                    state.confirm = None
                    st.rerun()
                if n_.button("Cancel", width="stretch", key=f"rh_cancel_{target}"):
                    state.confirm = None
                    st.rerun()


def drive_link(skey="drive_save"):
    """The Google Drive link of the Excel saved from this page (state[skey]), or None when it is not saved yet."""
    saved = [r for r in (state.get(skey) or {}).get("results", [])
             if r.ok and r.name.lower().endswith(".xlsx") and getattr(r.file, "id", None)]
    return f"https://drive.google.com/file/d/{saved[0].file.id}/view" if saved else None


def auto_delivery(res, mem):
    """Step 6, automatic: the report is saved on Google Drive (a report of the same period already there is replaced:
    Drive keeps its earlier content in the file's version history) and, once Drive has confirmed every file, the
    team message (services/slack_message.build_blocks, with the report's link) is sent to Slack. Each happens once
    per report; what happened is shown, with Retry when something failed and "Send again" for a manual resend."""
    if one_gateway():                            # 30/11/2026: a report of one card gateway alone
        g = one_gateway()
        gkey = (mem["name"], g, hashlib.md5(mem["xlsx"]).hexdigest())
        gdone = state.setdefault("gw_done", {}).setdefault(gkey, {})
        st.info(f"Report of **{g} alone**: saved and sent only when you click, under its own name "
                f"(\"… - {g} only\"). The dashboard keeps the report of all gateways.", icon=":material/info:")
        stem = mem["name"].rsplit(".", 1)[0] + f" - {g} only"
        d1, d2, d3, d4 = st.columns([1, 1, 1.6, 1.6])
        d1.download_button("Excel", mem["xlsx"], file_name=f"{stem}.xlsx", icon=":material/download:",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="gw_xlsx")
        if mem.get("pdf"):
            d2.download_button("PDF", mem["pdf"], file_name=f"{stem}.pdf", icon=":material/download:",
                               mime="application/pdf", key="gw_pdf")
        client, problem = drive_client()
        root = config.load().reports_root_folder_id
        saved = [r for r in gdone.get("saved", []) if r.ok]
        if d3.button("☁ Save to Google Drive", key="gw_save", type="primary" if not saved else "secondary",
                     width="stretch", disabled=client is None or not root,
                     help=f"Saves the Excel and the PDF as \"{stem}\" in "
                          f"{report_history.drive_location(bank, period)}/" if client is not None and root
                     else "Google Drive is not set up (Settings → Google Drive)"):
            with irembo_loading("Saving the report to Google Drive…"):
                gdone["saved"] = report_history.save_part_report(
                    client, root, bank, period, {e: mem[e] for e in ("xlsx", "pdf") if mem.get(e)}, g)
            st.rerun()
        url = slack.load_webhook()
        if d4.button("💬 Send to Slack", key="gw_send", width="stretch", disabled=not saved or not url,
                     help="Posts the summary with the links of the files saved on Drive" if url
                     else "No Slack webhook is set (Settings → Slack)"):
            class _Part:                             # the title names the gateway: "Card payments – MPGS"
                def __getattr__(self, name):
                    return getattr(bank, name)
                FULL_NAME = f"{bank.FULL_NAME} – {g}"
            links = {("xlsx" if r.name.lower().endswith(".xlsx") else "pdf"):
                     f"https://drive.google.com/file/d/{r.file.id}/view" for r in saved if r.file is not None}
            with irembo_loading("Sending the message to Slack…"):
                for native in (True, False):
                    payload = slack_message.build_blocks(_Part(), period, res.blocks, res.merchants, links, res.ran_at,
                                                         native, notes=[])
                    try:
                        slack.send_payload(payload, url)
                        gdone.update(sent_at=pd.Timestamp.now(), error=None)
                        break
                    except slack.SlackError as err:
                        gdone.update(error=str(err))
                        if "invalid_blocks" not in str(err) and "400" not in str(err):
                            break
            st.rerun()
        for r in gdone.get("saved", []):
            if r.ok:
                st.markdown(f"✅ Saved **{r.name}** · [open](https://drive.google.com/file/d/{r.file.id}/view)"
                            + (" · replaced the earlier one" if r.replaced else ""))
            else:
                st.error(f"Not saved: {r.name}. {r.error}", icon="⚠️")
        if gdone.get("sent_at") is not None:
            st.markdown(f"✅ Sent to Slack at **{gdone['sent_at']:%H:%M}**")
        elif gdone.get("error"):
            st.error(f"Not sent: {gdone['error']}", icon="⚠️")
        return
    key = (mem["name"], hashlib.md5(mem["xlsx"]).hexdigest())        # this very report (a new run = a new report)
    done = state.setdefault("auto_done", {}).setdefault(key, {})
    client, problem = drive_client()
    root = config.load().reports_root_folder_id
    location = report_history.drive_location(bank, period)
    files = {ext: mem[ext] for ext in ("xlsx", "pdf") if mem.get(ext)}

    # ---- 1. Google Drive
    st.markdown("**☁ Google Drive**")
    if client is None or not root:
        st.warning("Not saved: Google Drive is not set up (" + (problem or "no reports folder, reports_root_folder_id")
                   + "). Set it up in Settings → Google Drive, then make the report again.", icon="⚠️")
        return

    def save(only=None):
        try:
            existing = report_history.existing_reports(client, root, bank, period)
            results = report_history.save_report(client, root, bank, period, files,
                                                 "replace" if existing else "new", existing, only,
                                                 session=state.session_folder)
        except DriveError as err:
            results = [report_history.SaveResult(f"{report_history.report_stem(bank, period)}.{ext}", False,
                                                 error=str(err)) for ext in files]
        old = {r.name: r for r in (state.get("drive_save") or {}).get("results", [])} if only else {}
        old.update({r.name: r for r in results})
        state.drive_save = {"results": list(old.values())}
        forget_listings()                               # Reports and the Dashboard list Drive again

    if not done.get("save_tried"):
        with irembo_loading("Saving the report to Google Drive…"):
            save()
        done["save_tried"] = True
    results = (state.get("drive_save") or {}).get("results", [])
    ok = [r for r in results if r.ok]
    failed = [r for r in results if not r.ok]
    if ok:
        links = " · ".join(f"[{'Excel' if r.name.lower().endswith('.xlsx') else 'PDF'}]"
                           f"(https://drive.google.com/file/d/{r.file.id}/view)" for r in ok if r.file is not None)
        st.markdown(f"✅ Saved in **{location}/** · {links}"
                    + (" · replaced the earlier report" if any(r.replaced for r in ok) else ""))
    for r in failed:
        st.error(f"Not saved: {r.name}. {r.error}", icon="⚠️")
    if failed:
        st.caption("The report is kept in this session: nothing is lost. The Slack message is sent once the report "
                   "is saved.")
        if st.button(f"↻ Retry saving ({len(failed)} file{'s' if len(failed) > 1 else ''})", type="primary",
                     key="auto_save_retry"):
            with irembo_loading("Saving the report to Google Drive…"):
                save(only={r.name for r in failed})
            st.rerun()
        return

    # ---- 2. Slack: only once Drive has confirmed every file, so the message has the report's link
    st.markdown("**💬 Slack**")
    url = slack.load_webhook()
    if not url:
        st.info("Not sent: no Slack webhook is set. Add it in Settings → Slack.", icon=":material/settings:")
        return
    links = {("xlsx" if r.name.lower().endswith(".xlsx") else "pdf"): f"https://drive.google.com/file/d/{r.file.id}/view"
             for r in ok if r.file is not None}             # the Excel and the PDF saved on Drive

    def send():
        for native in (True, False):                    # Slack's table; else the same table as text
            payload = slack_message.build_blocks(bank, period, res.blocks, res.merchants, links, res.ran_at, native,
                                                 notes=[])     # 27/10/2026: no "no statement" note in Slack
            try:
                slack.send_payload(payload, url)
                done.update(sent_at=pd.Timestamp.now(), payload=payload, error=None)
                return
            except slack.SlackError as err:
                done.update(error=str(err), payload=payload)
                if "invalid_blocks" not in str(err) and "400" not in str(err):
                    return                              # not a format problem: the text table would fail too

    if not done.get("send_tried"):
        with irembo_loading("Sending the message to Slack…"):
            send()
        done["send_tried"] = True
    if done.get("sent_at") is not None:
        st.markdown(f"✅ Sent at **{done['sent_at']:%H:%M}** to {slack.masked(url)}")
    elif done.get("error"):
        st.error(f"Not sent: {done['error']}", icon="⚠️")
    if done.get("payload"):
        with st.expander("👁 See the message", expanded=False):     # 27/10/2026: closed (click to open)
            st.code(slack_message.preview_text(done["payload"]), language=None, wrap_lines=True)
    label = "💬 Send again to Slack" if done.get("sent_at") is not None else "↻ Retry sending"
    if st.button(label, key="auto_send_again", help="Posts the message to the Slack channel again"):
        with irembo_loading("Sending the message to Slack…"):
            send()
        st.rerun()


def slack_send_card(text: str, report_name: str, link, note: str = "", key: str = "slack", drive_hint: bool = True,
                    label: str = "💬 Send to Slack"):
    """The message shown first, then sent to the channel of the saved webhook on click (the webhook is set in the
    side panel, Slack). `report_name` tells whether this very message was already sent ("Send again")."""
    url = slack.load_webhook()
    if not url:
        st.info("No Slack webhook is set yet. Add it in the side panel: **Slack** (under Settings).",
                icon=":material/settings:")
        return
    st.caption(" · ".join(x for x in (note, f"posts to {slack.masked(url)}") if x))
    if not link and drive_hint:
        st.caption("Save the report to Google Drive first to add its link (\"Here\") to the message.")
    with st.expander("👁 See message"):              # hidden until asked for; it is exactly what is sent
        st.code(text, language=None, wrap_lines=True)
    if state.pop("slack_just_sent", False):          # a short note, gone after 6 s (like "Report saved")
        st.markdown('<div class="prev-found save-note"><b>Message sent to Slack</b> <span>the channel of the saved '
                    'webhook</span></div>', unsafe_allow_html=True)
    already = state.get("slack_sent") == (report_name, text)
    if st.button("💬 Send again to Slack" if already else label, type="primary", key=f"{key}_send",
                 help="Posts the message above to the Slack channel"):
        try:
            with irembo_loading("Sending to Slack…"):
                slack.send(text, url)
            state.slack_sent, state.slack_just_sent = (report_name, text), True
            st.rerun()
        except slack.SlackError as err:
            st.error(str(err), icon="⚠️")


# 01/12/2026: the banks' logos (assets/), shown before their names on the Dashboard ("Ecobank + BK + Cards")
BANK_LOGOS = {"BK": "Bk.png", "ECO": "Ecobank.jpeg", "BPR": "bpr.jpeg", "BOA": "BOF.png", "IM": "I&M.jpeg",
              "CARD": "Card.jpg", "GT": "gt.png"}


@st.cache_resource(show_spinner=False)
def bank_logo_uri(code: str) -> str:
    """The bank's logo as a small round-ready picture (64 px, embedded in the page); "" when there is none."""
    name = BANK_LOGOS.get(code)
    path = APP_DIR / "assets" / name if name else None
    if not path or not path.exists():
        return ""
    try:
        from PIL import Image
        img = Image.open(path).convert("RGB")
        side = min(img.size)                               # the middle square, then 64 x 64
        left, top = (img.width - side) // 2, (img.height - side) // 2
        img = img.crop((left, top, left + side, top + side)).resize((64, 64), Image.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
    except Exception:                                      # a picture that cannot be read: the name alone
        return ""


def bank_chip(code: str, name: str) -> str:
    """'<logo> Name' for the Dashboard's summary line (the name alone when the bank has no logo)."""
    uri = bank_logo_uri(code)
    logo = f'<img class="bank-logo" alt="" src="{uri}">' if uri else ""
    return f'<span class="bank-chip">{logo}{_esc(name)}</span>'


def dash_slack_card(make_payload, report_name: str, key: str = "dash_slack"):
    """01/12/2026: the Dashboard's "Share on Slack" (in the ⚙ menu): the message with Slack's own tables (lines, like
    the report message; fewer tables, then text tables, when Slack refuses them). While it is sent, a small spinner
    shows in the menu itself - the page stays as it is (the full-page loader sat on the other side of the screen)."""
    url = slack.load_webhook()
    if not url:
        st.info("No Slack webhook is set yet. Add it in the side panel: **Slack** (under Settings).",
                icon=":material/settings:")
        return
    st.caption(f"posts to {slack.masked(url)}")
    payload = make_payload(2)
    with st.expander("👁 See message"):
        st.code(slack_message.preview_text(payload), language=None, wrap_lines=True)
    sent = state.get(f"{key}_sent")
    if sent and sent[0] == report_name:
        st.success(f"Sent to Slack at {sent[1]:%H:%M}", icon="✅")
    already = bool(sent) and sent[0] == report_name
    if st.button("💬 Send again to Slack" if already else "💬 Send to Slack", type="primary", key=f"{key}_send",
                 help="Posts the message above to the Slack channel"):
        error = None
        with st.spinner("Sending to Slack…"):
            for tables in (2, 1, 0):                    # Slack's tables; else fewer of them; else text tables
                try:
                    slack.send_payload(make_payload(tables), url)
                    error = None
                    break
                except slack.SlackError as err:
                    error = str(err)
                    if "invalid_blocks" not in error and "400" not in error:
                        break                           # not a format problem: a text table would fail too
        if error:
            st.error(error, icon="⚠️")
        else:
            state[f"{key}_sent"] = (report_name, pd.Timestamp.now())
            st.success(f"Sent to Slack at {state[f'{key}_sent'][1]:%H:%M}", icon="✅")


def save_to_drive_card(mem, skey="drive_save"):
    """Save the report on Google Drive: the standard Excel + PDF (step 6), or the Excel alone of a No-Transaction
    Report (skey "no_tx_drive"). state[skey] remembers where it stands:
    {"ask": True, "existing": [...]}       the report is already on Drive: replace it or save a new version?
    {"mode", "existing", "results": [...]}  what Drive confirmed for each file (failed ones can be retried)
    A file is called saved only when Drive confirmed it (report_history.SaveResult.ok)."""
    client, problem = drive_client()
    root = config.load().reports_root_folder_id
    if client is None or not root:
        st.caption("Google Drive is not set up: " + (problem or "no reports folder (reports_root_folder_id)."))
        return
    location = report_history.drive_location(bank, period)
    status = state.get(skey) or {}
    files = {ext: mem[ext] for ext in ("xlsx", "pdf") if mem.get(ext)}
    kinds = " and ".join("Excel" if ext == "xlsx" else "PDF" for ext in files)

    def upload(mode, existing, only=None):
        with irembo_loading("Saving to Google Drive…"):
            new = report_history.save_report(client, root, bank, period, files, mode, existing, only,
                                             session=state.session_folder)
        results = {r.name: r for r in status.get("results", [])}
        results.update({r.name: r for r in new})
        forget_listings()                               # Report History lists Drive again
        state[skey] = {"mode": mode, "existing": existing, "results": list(results.values())}
        state.drive_just_saved = True                   # the saved note is shown once, then fades out
        if len(results) == len(files) and all(r.ok for r in results.values()):   # every file confirmed
            state.drive_toast = f"Report saved to Google Drive · {location}/"
        st.rerun()

    if state.get("drive_toast"):                     # shown once, after the rerun; it closes by itself
        st.toast(state.pop("drive_toast"), icon="✅", duration="short")
    results = status.get("results")
    just_saved = state.pop("drive_just_saved", False)
    if results:                                      # after an upload: only what Drive confirmed is called saved
        saved = [r for r in results if r.ok]
        if saved and just_saved:                     # one short note, gone after 6 s (CSS of section 3)
            kinds = " and ".join("Excel" if r.name.lower().endswith(".xlsx") else "PDF" for r in saved)
            st.markdown(f'<div class="prev-found save-note"><b>Report saved to Google Drive</b> '
                        f'<span>{_esc(kinds)} · {_esc(location)}/'
                        + (" · replaced the earlier files" if any(r.replaced for r in saved) else "")
                        + '</span></div>', unsafe_allow_html=True)
        failed = [r for r in results if not r.ok]
        for r in failed:
            st.error(f"Not saved: {r.name}. {r.error}", icon="⚠️")
        if failed:
            st.caption("The report is kept in this session: nothing is lost. Try again when the problem is fixed.")
            if st.button(f"↻ Retry ({len(failed)} file{'s' if len(failed) > 1 else ''})", type="primary",
                         key="drive_retry"):
                upload(status["mode"], status.get("existing", []), only={r.name for r in failed})
        return
    if status.get("ask"):                            # the same report is already on Drive: never overwrite silently
        existing = status["existing"]
        when = max((local_time(f.modified) for f in existing), default=pd.NaT)
        st.warning(f"This report is already on Google Drive ({location}/): "
                   + ", ".join(sorted(f.name for f in existing))
                   + (f". Last saved {when:%d/%m/%Y %H:%M}." if pd.notna(when) else "."), icon="⚠️")
        if status.get("confirm_replace"):            # "Replace" was clicked: say what will change, then ask
            stem = report_history.report_stem(bank, period)
            replaced = sorted(f.name for f in existing if f.name in {f"{stem}.{ext}" for ext in files}) \
                or [f"{stem}.{ext}" for ext in files]
            st.markdown(f'<div class="pay-missing"><b>Replace the report on Google Drive?</b><br>'
                        f'{"<br>".join("• " + _esc(n) for n in replaced)}<br>'
                        f'will get the content of this new run (same names, same folder: {_esc(location)}/). '
                        'Google Drive keeps the earlier content in the file\'s version history.</div>',
                        unsafe_allow_html=True)
            y, n = st.columns(2)
            if y.button("Yes, replace it", type="primary", key="drive_replace_yes", width="stretch"):
                upload("replace", existing)
            if n.button("No, go back", key="drive_replace_no", width="stretch"):
                state[skey] = {**status, "confirm_replace": False}
                st.rerun()
            return
        b1, b2, b3 = st.columns(3)
        if b1.button("Replace the existing report", key="drive_replace", width="stretch"):
            state[skey] = {**status, "confirm_replace": True}    # nothing is replaced before "Yes"
            st.rerun()
        if b2.button(f"Save as a new version (v{report_history.next_version(existing)})", type="primary",
                     key="drive_version", width="stretch"):
            upload("version", existing)
        if b3.button("Cancel", key="drive_cancel", width="stretch"):
            state[skey] = None
            st.rerun()
        return
    st.caption(f"{kinds} {'are' if len(files) > 1 else 'is'} saved in {location}/")
    if st.button("☁ Save to Google Drive", type="primary", key="drive_save_btn"):
        try:
            with irembo_loading("Checking Google Drive…"):
                existing = report_history.existing_reports(client, root, bank, period)
        except DriveError as err:
            st.error(f"Google Drive could not be checked: {err}", icon="⚠️")
            return
        if existing:
            state[skey] = {"ask": True, "existing": existing}
            st.rerun()
        upload("new", [])


def pay_file_month(f):
    """(year, month) of an IremboPay file, read from its folder ('I&M / 09/2026') or its name ('…_2026-08.csv',
    'September 2026 …'); None when neither says it."""
    import calendar
    import re
    names = {m.lower(): i for i, m in enumerate(calendar.month_name) if m}
    names.update({m.lower(): i for i, m in enumerate(calendar.month_abbr) if m})
    for text in (f.folder, f.name):
        m = re.search(r"(?<!\d)(0?[1-9]|1[0-2])[/_.-](20\d\d)(?!\d)", text)
        if m:
            return int(m[2]), int(m[1])
        m = re.search(r"(?<!\d)(20\d\d)[/_.-](0?[1-9]|1[0-2])(?!\d)", text)
        if m:
            return int(m[1]), int(m[2])
        m = re.search(r"([A-Za-z]{3,9})[\s_-]*(20\d\d)", text)
        if m and m[1].lower() in names:
            return int(m[2]), names[m[1].lower()]
    return None


def pay_file_title(f) -> str:
    """'September 2026 payments' (or the file name when no month can be read)."""
    import calendar
    ym = pay_file_month(f)
    return f"{calendar.month_name[ym[1]]} {ym[0]} payments" if ym else Path(f.name).stem


def irembopay_from_drive(pay_types):
    """Step 2: pick an IremboPay file in the Drive folder (and its month subfolders). Returns (name, content,
    "payments") when "Add from Drive" is clicked and the download worked, else None. The file is then read and
    checked exactly like an uploaded one; it is kept in memory only."""
    client, problem = drive_client()
    folder = config.load().irembopay_folder_id

    def panel(label, name, path="", note=""):
        st.markdown(f'<div class="up-file"><div class="up-file-label">{_esc(label)}</div>'
                    f'<div class="up-file-name">{_esc(name)}</div>'
                    + (f'<div class="up-file-path">{_esc(path)}</div>' if path else "")
                    + (f'<div class="up-help">{_esc(note)}</div>' if note else "") + "</div>", unsafe_allow_html=True)

    if client is None or not folder:
        panel("Google Drive", "Not available",
              note=problem or "No IremboPay folder is set (irembopay_folder_id in drive_settings.toml).")
        return None
    if state.get("drive_pay_folder") != folder or state.get("drive_pay_list") is None:
        try:
            with irembo_loading("Listing the IremboPay files on Google Drive…"):
                state.drive_pay_list = _listed_files(folder, tuple(pay_types), client)
            state.drive_pay_folder = folder
        except DriveError as err:
            state.drive_pay_list = None
            panel("Google Drive", "Could not list the files", note=str(err))
            return None
    # only the files of the bank being reconciled (its folder: "I&M", "Eco Bank", ...), the period's month first;
    # files in no bank folder come last; "Show all files" lists everything (services/pay_files.py)
    all_key = f"drive_pay_all_{bank.CODE}"
    mine, loose, has_folder = pay_files.files_for_bank(state.drive_pay_list, bank, engine.BANKS)
    loose_ids = {f.id for f in loose}
    ym = (period.start.year, period.start.month)

    def order(f):
        m = pay_file_month(f)
        return (m != ym, -(m[0] * 12 + m[1]) if m else 0, f.name.lower())

    if state.get(all_key):
        files = sorted(state.drive_pay_list, key=order)
    else:
        files = sorted(mine, key=order) + sorted(loose, key=order)
        if not mine:
            st.markdown(f'<div class="up-help">No IremboPay file in a <b>{_esc(bank.NAME)}</b> folder of IremboPay '
                        f'File on Google Drive.</div>', unsafe_allow_html=True)
    if len(files) > 6:                                       # many files: a search box first
        search = st.text_input("Search", key="drive_pay_search", placeholder="Search by file name or folder",
                               icon=":material/search:", label_visibility="collapsed").strip().lower()
        files = [f for f in files if search in f"{f.name} {f.folder}".lower()]

    picked = None
    if not files:
        panel("Available file", "No IremboPay file found",
              note=f"Put the export ({', '.join(pay_types)}) in the {bank.NAME} folder of IremboPay File "
                   "(or use \"Show all files\"), then refresh.")
    else:
        # one card per file (a radio list styled as cards); the file of the period being reconciled comes selected
        st.markdown('<div class="pay-pick-title">Select IremboPay file</div><div class="pay-pick-sub">Choose the '
                    'payment report that matches your bank statement period.</div>', unsafe_allow_html=True)
        ids = [f.id for f in files]
        match = [f.id for f in files if pay_file_month(f) == ym]
        if not match:                                        # no file of the period's month: say so, keep the others
            st.markdown(f'<div class="pay-missing"><b>No {_esc(bank.NAME)} IremboPay file for {_esc(period.name)} on '
                        f'Google Drive.</b> The other months are below: choose one only if it covers this period, or '
                        f'add the file to the {_esc(bank.NAME)} folder and refresh, or upload it from this computer.'
                        f'</div>', unsafe_allow_html=True)
        if state.get("drive_pay_pick") not in ids:          # the period's file comes selected; none if there is none
            state.drive_pay_pick = match[0] if match else None
        by_id = {f.id: f for f in files}
        chosen = st.radio("IremboPay file", ids, key="drive_pay_pick", label_visibility="collapsed",
                          format_func=lambda i: f"**{pay_file_title(by_id[i])}**",
                          captions=[f"Folder: {f.folder or 'IremboPay File'}"
                                    + (" (no bank folder)" if f.id in loose_ids else "")
                                    + f"  \nFilename: {f.name}" for f in files])
        picked = by_id.get(chosen)
        if len(files) > 1:                                   # one card is shown at a time
            st.markdown(f'<div class="pay-pick-more">{len(files)} files · scroll to see the next one</div>',
                        unsafe_allow_html=True)
    if state.get(all_key):
        if st.button(f"Only {bank.NAME} files", key="drive_pay_only", icon=":material/filter_list:", width="stretch"):
            state[all_key] = False
            st.rerun()
    elif not mine and st.button("Show all files", key="drive_pay_all", icon=":material/folder_open:", width="stretch",
                                help="Every file of IremboPay File, of every bank"):
        state[all_key] = True
        st.rerun()
    # 26/10/2026: "Add selected file" and "Refresh files" on one line (less space)
    with st.container(horizontal=True, gap="small", key="drive_pay_buttons"):
        add = st.button("Add selected file", type="primary", key="drive_pay_add", width="stretch",
                        disabled=picked is None)
        refresh = st.button("Refresh files", key="drive_pay_refresh", icon=":material/refresh:", width="stretch",
                            help="List the files in IremboPay File again")
    if refresh:
        state.drive_pay_list = None
        _listed_files.clear()
        st.rerun()
    if add:
        try:
            with irembo_loading(f"Downloading {picked.name}…"):
                return picked.name, client.download(picked.id, picked.mime), "payments"
        except DriveError as err:
            st.error(str(err), icon="⚠️")
    return None


def statements_from_drive(end):
    """Step 2, bank statements from Google Drive (Ecobank, 26/10/2026; BPR and BK, 03/12/2026): no list - the app
    reads the statements of the bank's Drive folder itself and adds those whose days (read inside each file) fall from the period's first
    day to `end`. Done once per period; "Read again" does it again. Returns [(name, content, "bank")] of the files not
    added yet; they are then read and checked exactly like uploaded ones (in memory only)."""
    client, problem = drive_client()
    folder = getattr(config.load(), engine.option(bank, "DRIVE_STATEMENTS", ""), "")

    def panel(name, note=""):
        st.markdown(f'<div class="up-file"><div class="up-file-label">Google Drive</div>'
                    f'<div class="up-file-name">{_esc(name)}</div>'
                    + (f'<div class="up-help">{note}</div>' if note else "") + "</div>", unsafe_allow_html=True)

    if client is None or not folder:
        panel("Not available", _esc(problem or f"No {bank.NAME} statements folder is set "
                                    f"({engine.option(bank, 'DRIVE_STATEMENTS', '')} in drive_settings.toml)."))
        return []
    key = (bank.CODE, period.label, f"{end:%Y-%m-%d}", folder)
    new = []
    if state.get("drive_stmt_key") != key:
        # 03/12/2026: BPR / BK - the new files of the folder are first filed by month (services/sort_statements.py),
        # by the service account the team shared on those folders only; no key set = nothing is moved
        settings = config.load()
        before = None
        if engine.option(bank, "DRIVE_SORT", False) and settings.has_robot:
            before = lambda client: sort_statements.sort(DriveClient.connect_robot(settings), client, folder, bank)
        # 27/10/2026: read in the background - the page is drawn at once and stays usable (e.g. another bank can be
        # chosen straight away); this card shows the loader, the files come when the reading is done
        job = drive_statements.start_job(key, lambda: DriveClient.connect(config.load()), folder, bank, period.start,
                                         end, BASE_DIR / "output" / ".drive_statements.pkl",
                                         fresh=bool(state.pop("drive_stmt_fresh", False)), before=before)
        if not job["done"]:
            title = f"Reading the {bank.NAME} statements on Google Drive…"

            @st.fragment(run_every=0.5)
            def reading():                                # only this part of the page is redrawn meanwhile
                if job["done"]:
                    st.rerun()                            # done: the whole page again, with the files
                st.html(loader_html(title, f"{job['i']} of {job['n']} files read" if job["n"] else "Looking in the folder"))
            reading()
            return []
        drive_statements.JOBS.pop(key, None)
        if job["error"]:
            panel("Could not read the folder", _esc(job["error"]))
            return []
        got = job["result"]
        state.drive_stmt_key, state.drive_stmt_info = key, got
        state.drive_stmt_sorted = (job["before"], job["before_error"])
        new = [(name, content, "bank") for name, content in got.files
               if engine.file_digest(content) not in state.files and engine.file_digest(content) not in state.unopened]
    got = state.drive_stmt_info
    filed, filing_error = state.get("drive_stmt_sorted") or (None, None)
    if filed and filed.moved:
        panel(f"{len(filed.moved)} new statement{'s' if len(filed.moved) != 1 else ''} filed by month",
              "<br>".join(f"{_esc(old)} → {_esc(new_path)}" for old, new_path in filed.moved[:10]))
    if filed and filed.replaced:
        panel("Newer version of a statement used",
              "<br>".join(f"{_esc(new_path)} (from {_esc(old)}); the old one is in Replaced"
                          for old, new_path in filed.replaced[:10]))
    if filed and filed.left:
        panel("Left in the folder (not filed)",
              "<br>".join(f"{_esc(n)}: {_esc(why)}" for n, why in filed.left[:10]))
    if filing_error:
        panel("New statements were not filed by month", _esc(filing_error))
    # 26/10/2026: no block with the number of statements (the files added are listed below); only a problem shows
    if got.errors:
        panel("Some files could not be downloaded", _esc("; ".join(got.errors[:3])))
    elif not got.files:
        what = f"{engine.option(bank, 'DRIVE_PREFIX', '')} files" if engine.option(bank, "DRIVE_PREFIX", "") \
            else "statements"
        panel("No statement for this period",
              f"None of the {got.considered} {what} of the folder has a day from {period.start:%d/%m} to "
              f"{end:%d/%m/%Y}.")
    return new


# ---- side panel titles
def side_head(icon, title, count=None):
    """Side panel section title in the IremboPay colours, with an optional count badge."""
    badge = f'<span class="side-count">{count}</span>' if count else ""
    st.markdown(f'<div class="side-head"><span class="side-icon">{icon}</span><span>{title}</span>{badge}</div>',
                unsafe_allow_html=True)


# ---- uploaded files
def read_file(name, content, kind):
    """One file read for this bank (services/read_cache.py: a file read before is not read again)."""
    reader = engine.read_bank_file if kind == "bank" else engine.read_payment_file
    return read_cache.read(name, content, kind, bank, reader, FILE_DAYS)


def accepted_files():
    """Files accepted for the current period (duplicates and files outside the period are left out). 17/11/2026: a
    file already known to be outside the period is not opened (services/read_cache.py); it is opened as soon as a
    period needs it."""
    rej = []
    for digest, (name, content, kind) in list(state.unopened.items()):
        reason = read_cache.outside(name, content, kind, bank, period, FILE_DAYS, digest)
        if reason:
            rej.append(reason)
            continue
        del state.unopened[digest]
        try:
            state.files[digest] = read_file(name, content, kind)
        except engine.ReconError as err:
            state.read_errors.append(str(err))
    acc = []
    for f in state.files.values():
        reason = engine.accept_file(period, f, acc, bank)
        if reason:
            rej.append(reason)
        else:
            acc.append(f)
    return acc, rej


def folder_field(label: str, key: str, extensions) -> list:
    """A folder path (typed, or chosen with Browse) + its contents (folder_picker.contents: the folder itself and
    every folder under it) - "This computer", picked once for this run, nothing kept on disk, nothing saved as a
    setting. Returns [(name, content bytes), ...]: the whole folder when the path changes, then (02/12/2026) only the
    files added or changed in it since, so a file copied in later is found and a file removed with ✕ stays removed."""
    scanned_key, pending_key = f"{key}_scanned", f"{key}_pending"
    if pending_key in state:          # a widget's session-state key cannot be set after it is created this run
        state[key] = state.pop(pending_key)       # (Browse stages its result here; applied just before, next run)
    st.text_input(label, key=key, label_visibility="collapsed", placeholder="Paste the folder path, or Browse…")
    if st.button("📂 Browse…", key=f"{key}_browse"):
        with st.spinner("Waiting for the folder window…"):
            path, error = folder_picker.browse_folder(f"Choose the {label}", state.get(key, ""))
        if path:
            state[pending_key] = path
            st.rerun()
        elif error:
            st.error(error + " Type or paste the path above instead.", icon="⚠️")
    folder = state.get(key, "").strip()
    if not folder:
        return []
    path = Path(folder).expanduser()
    if not path.is_dir():
        st.error(f"{folder}: this folder was not found.", icon="⚠️")
        return []
    before_folder, before = state.get(scanned_key) or (None, {})
    now = folder_picker.listing(path, extensions)
    state[scanned_key] = (folder, now)
    if before_folder != folder:
        return folder_picker.contents(path, extensions)
    changed = {p for p, stamp in now.items() if before.get(p) != stamp}
    return folder_picker.contents(path, extensions, only=changed) if changed else []


# ---- key figures + summary tables (step 5 and a saved report)
def _count(tables, title, cur=None):
    """(transactions, amount, %) of one table: the total row, or the row of one currency."""
    t = tables[title]
    row = t[t["Currency"].isna()] if cur is None else t[t["Currency"].eq(cur)]
    return int(row["Number of Transactions"].iloc[0]), row["Total Amount"].iloc[0], (row["%"].iloc[0] if "%" in t else None)


def render_kpis(tables):
    """The 5 key figures at the top: processed, received %, SLA violated, pending, duplicate (the rows reviewed in
    Exception Resolution are already in the table their decision chose: they are not counted again)."""
    processed, _, _ = _count(tables, "Overall processed payments")
    rec_n, _, rec_pct = _count(tables, "Overall notifications received by Irembo")
    sla_n, _, sla_pct = _count(tables, "SLA Violated")
    t = tables["Overall processed payments"]
    per_currency = " · ".join(f"{cur} {int(n):,} ({0 if pd.isna(amt) else amt:,.0f})"
                              for cur, n, amt in zip(t["Currency"], t["Number of Transactions"], t["Total Amount"])
                              if pd.notna(cur))
    k = st.columns(5, border=True)
    k[0].metric("Processed transaction", f"{processed:,}", help=per_currency)
    k[1].metric("Received notification", f"{rec_n:,}", help=f"{rec_pct:.2%} of the processed transactions")
    k[2].metric("SLA violated", f"{sla_n:,}", help=f"{sla_pct:.2%} of processed")
    k[3].metric("Pending (NEW)", f"{_count(tables, 'Pending notifications')[0]:,}")
    k[4].metric("Duplicate", f"{_count(tables, 'Duplicate Payment')[0]:,}", help="Paid with another channel")


def _show_tables(tbls):
    """The 5 summary tables of one block, two by two."""
    for pair in [["Overall processed payments", "Overall notifications received by Irembo"],
                 ["SLA Violated", "Pending notifications"], ["Duplicate Payment"]]:
        cols = st.columns(2)
        for title, col in zip(pair, cols):
            t = tbls[title].copy()
            t["Currency"] = t["Currency"].fillna("Total")
            t["Total Amount"] = ["" if pd.isna(v) else f"{v:,.0f}" for v in t["Total Amount"]]   # Total row: blank
            config = {"Number of Transactions": st.column_config.NumberColumn("Transactions", format="localized"),
                      "Total Amount": st.column_config.TextColumn("Total amount", alignment="right")}
            if "%" in t:
                t["%"] = t["%"] * 100
                config["%"] = st.column_config.ProgressColumn("% of processed", format="%.2f%%", min_value=0, max_value=100)
            with col.container(border=True):
                st.markdown(f"**{title}**")
                st.dataframe(t, hide_index=True, width="stretch", column_config=config)


def _show_merchants(table):
    """Payment per merchant under a block's tables (reports made before 12/10/2026 have none: nothing is shown)."""
    if table is None or not len(table):
        return
    t = table.copy()
    t["%"] = t["%"] * 100
    st.markdown("**Payment per merchant**")
    config = {"Merchant name": st.column_config.TextColumn("Merchant"),
              "Number of Transactions": st.column_config.NumberColumn("Transactions", format="localized"),
              "Total Amount": st.column_config.NumberColumn("Total amount", format="localized"),
              "%": st.column_config.NumberColumn("% of received", format="%.2f%%")}
    st.dataframe(t, hide_index=True, width="stretch", column_config=config,
                 height=min(38 + 35 * len(t), 420))


def render_summary(blocks, report_type, merchants=None):
    """The summary: one tab for the month + one per week (a day or a week: a single summary); under each, the
    Payment per merchant table."""
    merchants = merchants or {}
    main = next((b for b in blocks if b[0] in ("Summary-Monthly", "Summary-Daily")), blocks[0])
    week_blocks = [b for b in blocks if b[0] == "Summary-Weekly"]
    st.markdown("#### Summary")
    if report_type == "month" and week_blocks:
        month_name = main[1].split(":")[1].split("(")[0].strip().split(" ")[0] if ":" in main[1] else "Month"
        tabs = st.tabs([f"📅 {month_name}"] + [h.split(":")[0] for _, h, _ in week_blocks])
        with tabs[0]:
            _show_tables(main[2])
            _show_merchants(merchants.get(main[1]))
        for tab, (_, heading, tbls) in zip(tabs[1:], week_blocks):
            with tab:
                st.caption(heading)
                _show_tables(tbls)
                _show_merchants(merchants.get(heading))
    else:
        st.caption(main[1])
        _show_tables(main[2])
        _show_merchants(merchants.get(main[1]))


# ---- short figures (step 4) and the result of the exception resolution (steps 5 and 6)
def short_amount(value):
    """68,166,357 -> '68.2M', 470,064 -> '470K', 950 -> '950'."""
    if abs(value) >= 1e9:
        return f"{value / 1e9:.1f}B"
    if abs(value) >= 1e6:
        return f"{value / 1e6:.1f}M"
    if abs(value) >= 1e3:
        return f"{value / 1e3:.0f}K"
    return f"{value:,.0f}"


def result_line(counts: dict) -> str:
    """{'Pending notification': 6, 'Paid with other channel': 9} -> '9 Paid with other channel · 6 Pending
    notification' (largest first)."""
    return " · ".join(f"{n:,} {what}" for what, n in sorted(counts.items(), key=lambda x: -x[1]) if n)


# ---- custom report (step 6): the choices are widgets with keys "cr_..."; a report type fills them in
def apply_report_type():
    """A report type was chosen: tick its sections and set how each one is shown."""
    preset = engine.REPORT_TYPES[state.get("cr_type") or "Full Report"][1]
    for key, (_, _, views) in engine.CUSTOM_SECTIONS.items():
        state[f"cr_sec_{key}"] = key in preset
        state[f"cr_as_{key}"] = preset.get(key, views[0])


def tick_all_sections(value: bool):
    """Select all / Clear all."""
    for key in engine.CUSTOM_SECTIONS:
        state[f"cr_sec_{key}"] = value


def custom_options(groups: list) -> dict:
    """The choices made on screen, in the form engine.custom_content() reads."""
    sections = [k for k in engine.CUSTOM_SECTIONS if state.get(f"cr_sec_{k}")]
    views = {k: {"as": state.get(f"cr_as_{k}") or engine.CUSTOM_SECTIONS[k][2][0],
                 "group": state.get(f"cr_by_{k}") or groups[0], "currency": state.get(f"cr_cur_{k}") or "All"}
             for k in sections}
    return {"type": state.get("cr_type") or "Full Report", "sections": sections, "views": views,
            "orientation": state.get("cr_orient") or "Landscape", "density": state.get("cr_density") or "Standard",
            "include": {k: state.get(f"cr_inc_{k}", True) for k in engine.CUSTOM_INCLUDE}}


def _chart(series: list, group: str, kind: str):
    """One-series bar or line chart of the preview (no legend: the section title names it; hover shows the value)."""
    import altair as alt
    df = pd.DataFrame(series, columns=[group, "Transactions"])
    base = alt.Chart(df).encode(
        x=alt.X(f"{group}:N", sort=None, title=None, axis=alt.Axis(labelAngle=0 if len(df) <= 12 else -90)),
        y=alt.Y("Transactions:Q", title=None, axis=alt.Axis(format=",d", tickMinStep=1)),
        tooltip=[alt.Tooltip(f"{group}:N"), alt.Tooltip("Transactions:Q", format=",")])
    if kind == engine.BAR:
        mark = base.mark_bar(color=PREVIEW_TEAL, cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
    else:
        mark = base.mark_line(color=PREVIEW_TEAL, strokeWidth=2,
                              point=alt.OverlayMarkDef(color=PREVIEW_TEAL, size=64, filled=True))
    return mark.properties(height=230)


def _as_text(df: pd.DataFrame) -> pd.DataFrame:
    """A table with every value written as in the PDF (amounts, %, dates)."""
    return pd.DataFrame({c: [engine.cell_text(c, v) for v in df[c]] for c in df.columns})


def render_custom_preview(content: dict):
    """The preview of a custom report: the same content the PDF and Excel files are made from."""
    with st.container(border=True):
        st.caption("REPORT PREVIEW")
        st.markdown(f"#### {content['title']}")
        st.caption(" · ".join(x for x in (content["period"], content["type"], content["stamp"],
                                          f"{content['orientation']}, {content['density'].lower()}") if x))
        if content["kpis"]:
            for col, (label, value) in zip(st.columns(len(content["kpis"]), border=True), content["kpis"]):
                col.metric(label, value)
        lines = content["currency_lines"] + ([content["exceptions_line"]] if content["exceptions_line"] else [])
        if lines:
            st.markdown("  \n".join(lines))
        if not content["sections"] and not content["kpis"]:
            st.caption("No section selected.")
        def invoice_list(sec, named=False):
            if sec["list"] is not None:
                st.caption((f"{sec['title']} · " if named else "") + f"{sec['list_title']} ({len(sec['list']):,})")
                if len(sec["list"]):
                    st.dataframe(_as_text(sec["list"]), hide_index=True, width="stretch",
                                 height=min(38 + 35 * len(sec["list"]), 320))

        # charts side by side, two per row, each in its own card; tables and lists take the whole width
        for kind, item in engine.layout_rows(content["sections"]):
            if kind == "section":
                st.divider()
                st.markdown(f"**{item['title'].upper()}**")
                if item["table"] is not None:
                    st.dataframe(_as_text(item["table"]), hide_index=True)
                invoice_list(item)
                continue
            for col, sec in zip(st.columns(2) if len(item) == 2 else [st], item):
                with col.container(border=True):
                    icon = ":material/bar_chart:" if sec["as"] == engine.BAR else ":material/show_chart:"
                    st.markdown(f"{icon} **{sec['title']}**")
                    st.caption(engine.series_label(sec))
                    st.altair_chart(_chart(sec["series"], sec["group"], sec["as"]), width="stretch")
            for sec in item:
                invoice_list(sec, named=True)


# =====================================================================================================================
# 5b. PAGES (the menu at the top of the side panel): Dashboard first, then the reconciliation, the saved reports,
#     the banks' settings and the app's settings. Settings changed in the app are kept in app_settings.json.
# =====================================================================================================================
SETTINGS = app_settings.load()
engine.set_holidays(SETTINGS["holidays"])      # weekends + these days: payments are posted on the next working day
# the targets set in Settings: the Dashboard's colours and findings, and the 🟢 / 🔴 of the Slack message
dashboard.TARGET_RECEIPT = slack_message.SUCCESS_OK = SETTINGS["targets"]["receipt"]
dashboard.TARGET_ONTIME = slack_message.SLA_OK = SETTINGS["targets"]["ontime"]
sla_days = app_settings.sla_days(SETTINGS, bank)       # the SLA days of the bank chosen (Bank Management)


def _page_dashboard(): pass
def _page_reconciliation(): pass
def _page_reports(): pass
def _page_followup(): pass
def _page_cards(): pass
def _page_banks(): pass
def _page_settings(): pass


PAGES = {"dashboard": st.Page(_page_dashboard, title="Dashboard", icon=":material/grid_view:", url_path="dashboard"),
         "reconciliation": st.Page(_page_reconciliation, title="Reconciliation", icon=":material/assignment_turned_in:",
                                   url_path="reconciliation", default=True),       # the page that opens first
         "reports": st.Page(_page_reports, title="Reports", icon=":material/filter_none:", url_path="reports"),
         "followup": st.Page(_page_followup, title="Follow-up", icon=":material/fact_check:", url_path="follow-up"),
         "cards": st.Page(_page_cards, title="Card payments", icon=":material/credit_card:", url_path="card-payments"),
         "banks": st.Page(_page_banks, title="Bank Management", icon=":material/account_balance:",
                          url_path="bank-management"),
         "settings": st.Page(_page_settings, title="Settings", icon=":material/settings:", url_path="settings")}
# the side menu in two parts: the daily work, and the settings
_current = st.navigation({"Workspace": [PAGES["reconciliation"], PAGES["dashboard"], PAGES["reports"],
                                        PAGES["followup"]],          # 30/11/2026: Cards is on Reconciliation
                          "Configuration": [PAGES["banks"], PAGES["settings"]]})
PAGE = next(k for k, pg in PAGES.items() if pg.title == _current.title)
if state.get("goto") in PAGES and state.goto != PAGE:    # a page asked for (e.g. a test, or a link in the app)
    st.switch_page(PAGES[state.pop("goto")])
state.pop("goto", None)
# 27/10/2026: the page loader shows while it loads; 19/11/2026: until the page has been drawn to the end once (a run
# cut short, e.g. by a click while loading, shows the loader again instead of the new page over the old one)
PAGE_CHANGED = state.get("page_drawn") != PAGE
if state.get("on_page") != PAGE:                        # another page: a saved report open on the last one closes
    state.on_page, state.view_mem, state.view_report = PAGE, None, None


def current_user() -> str:
    """The Google account signed in to Drive in the app ('' = not signed in): it decides who may change settings."""
    client, _ = drive_client()
    if client is not None and not state.get("drive_email"):
        try:
            state.drive_email = client.account_email()
        except DriveError:
            return ""
    return (state.get("drive_email") or "") if client is not None else ""


def current_user_name() -> str:
    """27/11/2026: the name of the Google account signed in ("" when unknown): shown in the follow-up's "Decided by"."""
    client, _ = drive_client()
    if client is None:
        return ""
    if "drive_name" not in state:
        try:
            state.drive_name = client.account_name() if hasattr(client, "account_name") else ""
        except DriveError:
            return ""
    return state.drive_name


# =====================================================================================================================
# 6. SIDE PANEL (only the bank chosen in step 1)
#    Reports: view, download (Excel or PDF), delete   ·   Exception decisions: delete   ·   Recent runs   ·   Settings
# =====================================================================================================================
# side panel dropdowns: choose only, no typing (the box is made read-only; clicking it still opens the list)
st.html("""<script>
(function () {
  const lock = () => document.querySelectorAll('section[data-testid="stSidebar"] [data-testid="stSelectbox"] input')
    .forEach(i => { if (!i.readOnly) i.readOnly = true; });
  lock();
  if (!window.__sideLock) {
    window.__sideLock = new MutationObserver(lock);
    window.__sideLock.observe(document.body, {childList: true, subtree: true});
  }
})();
</script>""", unsafe_allow_javascript=True)

# 01/12/2026: a click on a bank's logo (next to "Bank" in step 1, on the Dashboard) clicks that bank's button
st.html("""<script>
(function () {
  // the newest handler replaces the one loaded before (a page that stays open keeps the old one otherwise)
  if (window.__bankLogoFn) document.removeEventListener('click', window.__bankLogoFn, true);
  window.__bankLogoFn = e => {
    const img = e.target.closest && e.target.closest('.bank-stack-lg .bank-logo[data-i]');
    if (!img) return;
    const key = img.dataset.k || 'bank_code';
    const btns = document.querySelectorAll('.st-key-' + key + ' [data-testid="stButtonGroup"] button');
    const b = btns[Number(img.dataset.i)];
    if (!b) return;
    // step 1 (one bank): the chosen bank's logo does nothing (a click would untick it); the Dashboard: tick / untick
    if (key === 'bank_code' && (img.classList.contains('on') || b.getAttribute('aria-checked') === 'true')) return;
    e.preventDefault();
    b.click();
  };
  document.addEventListener('click', window.__bankLogoFn, true);
})();
</script>""", unsafe_allow_javascript=True)

with st.sidebar:
  if PAGE == "reconciliation":
    # ---- 6b. exception decisions (the review store): pick a period, then delete ----
    reviews = engine.review_list(BASE_DIR, bank)
    side_head(ICON_REVIEW, "Exception decisions", f"{len(reviews)} saved" if reviews else None)
    if not reviews:
        st.markdown('<div class="side-empty">No exception decisions yet.</div>', unsafe_allow_html=True)
    else:
        labels = {title: (title, code, key, n) for title, code, key, n, _ in reviews}
        chosen_r = st.selectbox("Review", list(labels), key="side_review", label_visibility="collapsed",
                                filter_mode=None)
        title_r, code_r, key_r, n_r = labels[chosen_r]
        st.markdown(f'<div class="side-note">{n_r} invoice(s) decided</div>', unsafe_allow_html=True)
        if st.button("🗑 Delete these decisions", width="stretch", key="side_ask_review"):
            state.confirm = ("review", code_r, key_r)
        if state.get("confirm") == ("review", code_r, key_r):
            with st.container(border=True):
                st.markdown(f"**Delete these decisions?**  \n{title_r}")
                st.caption("These invoices will need to be resolved again. Reports are not changed.")
                y, n = st.columns(2)
                if y.button("Yes, delete", type="primary", width="stretch", key="side_del_review"):
                    try:
                        engine.delete_review(BASE_DIR, key_r, code_r)
                        if (state.result is not None and state.result.bank == code_r
                                and state.result.period.store_key == key_r):
                            state.result = None
                            state.step = min(state.step, 2)     # Check
                        st.toast(f"Exception decisions deleted: {title_r}", icon="🗑️")
                    except engine.ReconError as err:
                        st.toast(str(err), icon="⚠️")
                    state.confirm = None
                    st.rerun()
                if n.button("Cancel", width="stretch", key="side_cancel_review"):
                    state.confirm = None
                    st.rerun()

    st.divider()

    # ---- 6c. recent runs (short lines) + 6d. settings ----
    with st.expander("Recent runs", icon=":material/history:"):
        runs = engine.recent_runs(BASE_DIR, n=6, bank=bank)
        if runs.empty:
            st.caption("No runs yet.")
        for _, r in runs.iterrows():
            when = pd.to_datetime(r["run_at"], errors="coerce")
            icon = "✅" if r["result"] == "report made" else "⏸️"
            label = r["period"].replace("/", "-").replace(" - ", "_to_")
            st.caption(f"{icon} {when:%d/%m %H:%M} · {engine.period_title(r['report_type'], label)}")
    _unit = app_settings.sla_unit(bank)
    st.caption(f"SLA ({bank.NAME}): "
               + (f"{sla_days} {_unit[:-1] if sla_days == 1 else _unit} allowed between the bank "
                  f"{bank.COLUMNS['payment_date']} and paid_at" if engine.option(bank, "SLA_DAYS_SETTING", True)
                  else f"the bank {bank.COLUMNS['payment_date']} and paid_at must be in the same minute")
               + " · set in Bank Management")

# =====================================================================================================================
# 7. BANNER AND STEP BAR (hidden while a saved report or Report History is open)
# =====================================================================================================================
viewing = bool(state.get("view_report") or state.get("view_mem"))
if not viewing:
    _h = lambda s: s.replace("&", "&amp;")
    _logo = base64.b64encode((APP_DIR / "assets" / "irembopay_wordmark.png").read_bytes()).decode()
    st.markdown(f"""<div class="app-banner"><div class="brand"><img src="data:image/png;base64,{_logo}" alt="IremboPay">
<h1>{ {'dashboard': 'Reports Dashboard', 'reports': 'Reports', 'followup': 'Follow-up', 'banks': 'Bank Management',
        'settings': 'Settings', 'cards': 'Card Payments'}.get(PAGE, _h(bank.FULL_NAME) + ' Reconciliation')}</h1></div></div>""",
                unsafe_allow_html=True)
if not viewing and PAGE == "reconciliation":
    st.markdown('<div class="steps">' + "".join(
        f'<span class="step {"done" if i + 1 < state.step else "now" if i + 1 == state.step else ""}">'
        f'{"✓ " if i + 1 < state.step else ""}{i + 1}. {name}</span>' for i, name in enumerate(STEPS)) + "</div>",
                unsafe_allow_html=True)

# 27/10/2026: another page was chosen - the old page is hidden and the IremboPay loader shows until the new one is
# drawn (page_loader.empty() at the end of each page)
# 18/11/2026: every page (the old page is hidden while the loader shows: never two pages mixed)
PAGE_LOADING = {"dashboard": ("Loading the dashboard…", "Reading the saved reports"),
                "reports": ("Loading the reports…", "Listing the reports on Google Drive"),
                "followup": ("Loading the follow-up…", "Reading the reports and the decisions"),
                "cards": ("Loading the card payments…", ""),
                "reconciliation": ("Loading the reconciliation…", ""),
                "banks": ("Loading the bank management…", ""),
                "settings": ("Loading the settings…", "")}
page_loader = st.empty()
PAGE_LOADER = {"on": False}


def page_done():
    """The page is drawn to the end: the loader goes away (and the next run of this page is no page change)."""
    page_loader.empty()
    PAGE_LOADER["on"] = False
    state.page_drawn = PAGE


def show_page_loader(title: str, sub: str = ""):
    """The big loader in the middle of the page (the darker green mark); while it shows, the old page is hidden."""
    PAGE_LOADER["on"] = True
    page_loader.html(f'<div class="rc-page-wrap"><div class="rc-page">{IREMBO_MARK_DARK}'
                     f'<div class="rc-page-t">{_esc(title)}</div>'
                     + (f'<div class="rc-page-s">{_esc(sub)}</div>' if sub else "") + "</div></div>")


STEP_CHANGED = bool(state.pop("_step_changed", False))
if PAGE_CHANGED and not viewing and PAGE in PAGE_LOADING:
    show_page_loader(*PAGE_LOADING[PAGE])
elif STEP_CHANGED and not viewing and PAGE == "reconciliation":     # 27/10/2026: from one step to another too
    show_page_loader(f"Loading {STEPS[min(state.step, len(STEPS)) - 1]}…")

# the period chosen in step 1 (used by every step)
period = engine.make_period((state.report_label or "Month").lower(), state.picked)
compare = state.compare


# =====================================================================================================================
# 8. A SAVED REPORT (read only, opened from Report History; the steps are hidden meanwhile)
#    view_mem    a report read back from Google Drive: kept in memory only (no file on this computer)
#    view_report the path of an older report still in output/
# =====================================================================================================================
if viewing:
    if state.get("view_mem"):
        vm = state.view_mem
        rep, where, made = vm["report"], "Google Drive", vm.get("saved")
    else:
        vpath = Path(state.view_report)
        try:
            if not vpath.exists():
                raise engine.ReconError("This report no longer exists.")
            rep = engine.read_report(vpath, count_reviewed=False)
        except engine.ReconError as err:
            state.view_report = None
            st.error(str(err), icon="⚠️")
            st.stop()
        where, made = "this computer", pd.Timestamp(vpath.stat().st_mtime, unit="s")
    vmain = next((b for b in rep["blocks"] if b[0] in ("Summary-Monthly", "Summary-Daily")), rep["blocks"][0])
    when = (f"Reconciled on {rep['reconciled_on']}" if rep["reconciled_on"]          # older reports: the file time
            else f"Made on {made:%d/%m/%Y at %H:%M}" if made is not None and pd.notna(made) else "")
    st.markdown(f"""<div class="view-banner"><span class="tag">SAVED REPORT · READ ONLY · {where.upper()}</span>
<h2>📄 {rep["bank"].replace("&", "&amp;")} · {rep["title"]}</h2><p>{when}</p></div>""",
                unsafe_allow_html=True)

    def close_view():
        state.view_report = state.view_mem = None              # the report read from Drive leaves memory
        state.toast = f"Closed {rep['title']}"
        st.rerun()

    if st.button("←  Back", type="primary", key="view_back"):
        close_view()
    with st.container(border=True):
        render_kpis(vmain[2])
        v1, v2 = st.columns([3, 1], vertical_alignment="bottom")
        with v1:
            if state.get("view_mem"):
                fmt = st.segmented_control("Format", ["Excel", "PDF"], default="Excel", key="fmt_view_mem",
                                           label_visibility="collapsed") or "Excel"
                ext = "xlsx" if fmt == "Excel" else "pdf"
                st.download_button(f"⬇ Download report ({fmt})", data=vm[ext], file_name=f"{Path(vm['name']).stem}.{ext}",
                                   mime=report_history.MIME[ext], type="primary", width="stretch", key="dl_view_mem")
            else:
                download_control(vpath, "view", label="⬇ Download report", primary=True)
        if v2.button("✖  Close", width="stretch", key="view_close"):
            close_view()
    render_summary(rep["blocks"], rep["report_type"], rep.get("merchants"))
    st.stop()                                   # nothing else is drawn while a saved report is open


# =====================================================================================================================
# 8c. REPORTS DASHBOARD (side panel "Dashboard"): the monthly reports saved on Google Drive, side by side
#     Only the numbers saved in the reports are read (services/dashboard.py); nothing is reconciled again. The
#     reports are downloaded once per session (then "Refresh"); the "Compare" option of step 1 is not changed.
# =====================================================================================================================

BANK_COLORS = {"IM": BRAND, "ECO": "#5FAF3C", "BOA": "#2B8A99",       # I&M dark teal, Ecobank green, BOA light teal,
               "BPR": "#C77D2E", "BK": "#2F6DB5", "GT": "#7A5BA6"}     # BPR orange (28/10/2026), BK blue, GT Bank purple


def bank_color(code):
    """The colour of a bank in the dashboard charts (I&M is lightened on the dark theme, where dark teal vanishes)."""
    if code == "IM" and st.context.theme.type == "dark":
        return "#A9D6DC"
    return BANK_COLORS.get(code, "#8A9A9F")


def _short(v: float) -> str:
    """12,345,678 -> '12.3M' (the key figure cards); the full number is in the tooltip."""
    for size, unit in ((1e9, "B"), (1e6, "M"), (1e3, "K")):
        if abs(v) >= size:
            return f"{v / size:,.1f}{unit}"
    return f"{v:,.0f}"


def _delta(ch, *, pct=True, lower_is_better=False, points=False):
    """'▲ 4.1%' in green or red (red when the change is bad), or '' when there is nothing to compare with."""
    if ch is None:
        return ""
    diff, rel = ch
    if diff == 0:
        return '<span class="dash-flat">no change</span>'
    up = diff > 0
    good = up != lower_is_better
    if points:
        text = f"{abs(diff) * 100:.2f} pt"
    elif pct and rel is not None:
        text = f"{abs(rel):.1%}"
    else:
        text = f"{abs(diff):,.0f}"
    return f'<span class="{"dash-up" if good else "dash-down"}">{"▲" if up else "▼"} {text}</span>'


SUMMARY_LOG = BASE_DIR / "output" / "summary_tidy.log"     # what the dashboard moved to the Drive bin (18/11/2026)


def tidy_summaries(client, bank_files: list, records: list, known: dict):
    """18/11/2026, once per session (with the banks' files): a bank with several copies of its summary file is tidied
    (report_summary.update_bank: its keeper's app merges them into its own; anyone else's app moves its own copies to
    the Drive bin), and this account's old per-report summaries (<report>.summary.json) go to the bin. Only those
    two kinds of files are touched, and only the ones this account made; each move is noted in
    output/summary_tidy.log. Never an error: what Drive refuses is tried again next time. known: {file ID: content}
    of the banks' files just downloaded (not downloaded again); the files are moved 4 at a time."""
    copies = {}
    for f in bank_files:
        copies.setdefault((f.parent, f.name), []).append(f)
    old = [f for f in state.history_index[1].others if f.name.endswith(report_summary.OLD_SUFFIX)
           and not f.name.endswith(report_summary.BANK_SUFFIX) and f.mine]
    # 19/11/2026: only what this account can do: someone else's leftovers are left to their own app (no "Tidying"
    # screen, nothing written, when everything left is theirs and its figures are already in this account's file)
    keys = lambda f: set(report_summary.bank_from_bytes(known.get(f.id))) if isinstance(known.get(f.id), bytes) else None

    def to_do(files):
        ours, others = [f for f in files if f.mine], [f for f in files if not f.mine]
        code = files[0].name[:-len(report_summary.BANK_SUFFIX)]
        if not report_summary.keeps(client, code):
            return bool(ours and others)                         # the keeper's file is there: ours to the bin
        if len(ours) != 1:
            return True                                          # several of ours to merge, or none of ours yet
        mine, now = keys(ours[0]), {facts_cache.key(r) for r in records if r.bank == code}
        return mine is None or any(keys(f) is None or (keys(f) & now) - mine for f in others)   # a report ours lacks
                                                                 # (an older version of a report does not count)
    several = {k: v for k, v in copies.items() if len(v) > 1 and k[0] and to_do(v)}
    if not several and not old:
        return
    done = []
    with irembo_loading("Tidying the summaries on Google Drive…"):
        for (parent, name), files in several.items():           # the keeper merges; the others bin their own
            code = name[:-len(report_summary.BANK_SUFFIX)]
            moved = []
            report_summary.update_bank(client, parent, code, {}, known=known, moved=moved,
                                       keep=[facts_cache.key(r) for r in records if r.bank == code])
            if moved:
                done += [f"{name} ({files[0].folder}): {len(moved)} cop{'y' if len(moved) == 1 else 'ies'} to the bin, "
                         f"{len(files) - len(moved)} left"]
        done += [f"to the bin: {n}" for n in report_summary.trash_old(client, old)]
    if done:
        try:
            SUMMARY_LOG.parent.mkdir(parents=True, exist_ok=True)
            with open(SUMMARY_LOG, "a", encoding="utf-8") as fh:
                fh.writelines(f"{pd.Timestamp.now():%Y-%m-%d %H:%M} {current_user() or 'unknown'}: {d}\n" for d in done)
        except OSError:
            pass


def dashboard_facts(client, root):
    """The facts of every monthly report on Drive (first version) -> (facts to use, [problems]). Each report's facts
    are kept for the session and on this computer (services/facts_cache.py, output/.dashboard_facts.pkl, keyed by the
    report's Drive ID and last-modified date): only a new or replaced report is downloaded and read again; several
    are downloaded at the same time. 18/11/2026: the banks' summary files (services/report_summary.py, one per bank,
    every report of the bank) are read once per session; a report not in them is read from its Excel and added to
    its bank's file (no summary file per report any more)."""
    cached = state.get("history_index")
    if not cached or cached[0] != root:
        with irembo_loading("Reading the reports on Google Drive…", "Reconciliation Reports"):
            state.history_index = (root, list_reports(client, root))
            state.history_index_at = pd.Timestamp.now()
    # the monthly and the weekly reports (27/10/2026: a week with a weekly report uses it; a month with no monthly
    # report yet, e.g. October, shows its weeks)
    records = dashboard.report_records(state.history_index[1].records)
    cache = state.setdefault("dash_facts", {})
    key = facts_cache.key                                # a replaced report (same file, new content) is read again
    todo = [r for r in records if key(r) not in cache]
    if todo:                                             # 1. the figures already kept on this computer
        stored = facts_cache.load(DASH_CACHE)
        for r in todo:
            if key(r) in stored:
                cache[key(r)] = facts_cache.attach(stored[key(r)], r)
        todo = [r for r in todo if key(r) not in cache]
    fresh = {}
    # 2. the banks' summary files on Drive (one per bank), read once per session: what they hold, and which reports
    #    are not in them yet (added below)
    shared = state.get("bank_shared") if state.get("bank_shared_root") == root else None
    if shared is None:
        bank_files = sorted((f for f in state.history_index[1].others if f.name.endswith(report_summary.BANK_SUFFIX)),
                            key=lambda f: f.modified)
        shared = {}
        if bank_files:
            with irembo_loading("Reading the banks' summaries from Google Drive…"):
                got = report_history.download_many(client, [SimpleNamespace(file_id=f.id) for f in bank_files])
            for f in bank_files:                         # the newest copy of a bank last
                shared.update(report_summary.bank_from_bytes(got.get(f.id)))
        state.bank_shared, state.bank_shared_root = shared, root
        tidy_summaries(client, bank_files, records, got if bank_files else {})
    for r in todo:
        facts = report_summary.facts_of(shared[key(r)], r) if shared.get(key(r)) else None
        if facts is not None:
            cache[key(r)] = fresh[key(r)] = facts
    todo = [r for r in todo if key(r) not in cache]
    if todo:                                             # 3. the others: downloaded together, then read
        n = len(todo)
        ld = irembo_loading(f"Reading {n} report{'s' if n > 1 else ''} from Google Drive…").__enter__()
        data = report_history.download_many(client, todo, done=lambda i: ld.update(f"Downloading · {i} of {n}"))
        for i, r in enumerate(todo, 1):
            try:
                if isinstance(data.get(r.file_id), Exception):
                    raise data[r.file_id]
                cache[key(r)] = fresh[key(r)] = report_history.read_drive_facts(client, r, state.session_folder,
                                                                                data.get(r.file_id))
            except Exception as err:                    # 02/11/2026: any bad report is left out, never a crash
                msg = friendly_error(err, "Reading this report")
                cache[key(r)] = msg if msg.startswith(r.name) else f"{r.name}: {msg}"
                if not isinstance(err, DriveError):     # 17/11/2026: the report itself: not read again until it
                    fresh[key(r)] = cache[key(r)]       # changes (a download problem is tried again next time)
            ld.update(f"Reading · {i} of {n}")
        ld.__exit__(None, None, None)
    # 4. into its bank's file: every report not in it yet (read from its Excel, or kept on this computer); 18/11/2026:
    #    the only summary (no file per report). Tried once per session: a failed write is tried again next session
    for code in sorted({r.bank for r in records}):
        add = {key(r): cache[key(r)] for r in records
               if r.bank == code and isinstance(cache.get(key(r)), list) and key(r) not in shared}
        if add:
            with irembo_loading(f"Saving the {engine.bank_name(code)} summary on Google Drive…"):
                report_summary.update_bank(client, report_history.bank_summary_folder(client, root, code), code, add,
                                           keep=[key(r) for r in records if r.bank == code])
            shared.update(dict.fromkeys(add))            # known now (None: its figures are in this session's cache)
    if fresh:
        facts_cache.save(DASH_CACHE, fresh, keep=[key(r) for r in records])
    facts = [f for r in records if isinstance(cache.get(key(r)), list) for f in cache[key(r)]]
    return dashboard.combine(facts), [cache[key(r)] for r in records if isinstance(cache.get(key(r)), str)]


STATUS_COLOR = {"good": "#2E7D4F", "warn": "#D4A72C", "bad": "#C2413D", "none": "#9AA8AD", "": BRAND}
STATUS_ICON = {"Off target": "🔴", "Watch": "🟠", "On target": "🟢", "No report": "⚪"}


def _seg(label, options, key, default=None, fmt=None, help=None, wrap=False, hide_label=False):
    """A segmented control that always has a value (the default when nothing is chosen); wrap=True: pills, which
    go on a second line when the card is narrow."""
    default = options[0] if default is None else default
    if state.get(key) not in options:
        state[key] = default
    if wrap:
        return st.pills(label, options, key=key, format_func=fmt, help=help) or default
    return st.segmented_control(label, options, key=key, format_func=fmt, help=help,
                                label_visibility="collapsed" if hide_label else "visible") or default


def _bank_ticks(all_codes):
    """28/10/2026: the Dashboard's bank tick boxes. "All" ticks every bank (it cannot be unticked by itself);
    unticking a bank unticks "All"; ticking every bank ticks "All"; the last bank cannot be unticked."""
    new, old = list(state.get("dash_banks") or []), list(state.get("_dash_banks_last") or ["All"] + all_codes)
    codes = [c for c in all_codes if c in new]
    if ("All" in new and "All" not in old) or ("All" in old and "All" not in new and codes == all_codes):
        codes = all_codes
    elif not codes:
        codes = [c for c in all_codes if c in old]
    state.dash_banks = state._dash_banks_last = (["All"] if codes == all_codes else []) + codes


def tile_groups(tiles) -> str:
    """The key figures in three groups: what happened (payments, amounts), against the targets (receipt rate,
    on time), to follow up (money at risk, needs attention). A group's top line takes its worst colour."""
    groups = [("📦", "Activity", "what happened", [t for t in tiles if t[0].startswith(("PAYMENTS", "AMOUNT"))]),
              ("🎯", "Against the targets", "how well", [t for t in tiles if t[0] in ("RECEIPT RATE", "ON TIME (SLA)")]),
              ("🔎", "To follow up", "what needs action", [t for t in tiles if t[0] in ("MONEY AT RISK",
                                                                                         "NEEDS ATTENTION")])]
    rank = {"bad": 3, "warn": 2, "good": 1, "": 0}
    html = '<div class="dt-groups">'
    for icon, title, sub, items in groups:
        worst = max((t[3] for t in items), key=lambda k: rank.get(k, 0), default="")
        html += (f'<div class="dt-group {worst}"><div class="dt-gt">{icon} {title}<span>{sub}</span></div>'
                 f'<div class="dt-gi" style="grid-template-columns: repeat({max(len(items), 1)}, minmax(0, 1fr))">'
                 + "".join(f'<div class="dt-tile {k}"><div class="dt-l">{_esc(a)}</div><div class="dt-v">{_esc(b)}</div>'
                           f'<div class="dt-s">{_esc(c)}</div></div>' for a, b, c, k in items) + "</div></div>")
    return html + "</div>"


def bank_measure_tools(measure: str, curs: list, cur: str):
    """19/11/2026, Processed by bank: Transactions | Amount (<currency>) ▾ | Rate - the amount is a drop-down of the
    currencies with money (this card's own currency); the one chosen is highlighted."""
    def go(m, c=None):
        state.dash_bank_measure = m
        if c:
            state.dash_c_banks = c
    with st.container(horizontal=True, gap="small", key="dash_bank_tools", vertical_alignment="center"):
        st.button("Transactions", key="dash_bm_tx", type="primary" if measure == "Transactions" else "secondary",
                  on_click=go, args=("Transactions",))
        with st.container(key="dash_bm_on" if measure == "Amount" else "dash_bm_off", width=190):
            k = f"dash_bm_amt_{measure}_{cur}"                # drawn anew when the measure or the currency changes
            st.selectbox("Amount", [f"Amount ({c})" for c in curs],
                         index=curs.index(cur) if measure == "Amount" and cur in curs else None,
                         placeholder="Amount", key=k, label_visibility="collapsed",
                         on_change=lambda: state[k] and go("Amount", state[k][len("Amount ("):-1]))
        st.button("Rate", key="dash_bm_rate", type="primary" if measure == "Rate" else "secondary",
                  on_click=go, args=("Rate",))
    st.html(f"<style>.st-key-dash_bm_on [data-baseweb='select'] > div {{border: 2px solid {BRAND}; "
            f"background: #EAF4F5; font-weight: 800;}}</style>")


def dashboard_page():
    st.markdown("<style>.block-container {max-width: 1600px;}</style>", unsafe_allow_html=True)   # this page is wide
    client, problem = drive_client()
    root = config.load().reports_root_folder_id
    if client is None or not root:
        problem = problem or "No reports folder is set (reports_root_folder_id in drive_settings.toml)."
    if problem:
        st.markdown(f'<div class="rh-empty">☁️ {_esc(problem)}</div>', unsafe_allow_html=True)
        return
    try:
        facts, errors = dashboard_facts(client, root)
    except Exception as err:                     # 02/11/2026: every error in plain words, never a crash
        st.markdown(f'<div class="rh-empty">☁️ {_esc(friendly_error(err, "Reading the reports"))}</div>',
                    unsafe_allow_html=True)
        return
    left_out_icon(errors)
    if not facts:
        st.markdown('<div class="rh-empty">📊 No monthly or weekly report on Google Drive yet.<br>Reports saved with '
                    '<b>☁ Save to Google Drive</b> appear here.</div>', unsafe_allow_html=True)
        return
    # ---- the follow-up after the report (Follow-up page). 24/11/2026: ⚙ Figures "As reported" (the default) = the
    #      reports' own figures; "Latest" = plus the items received later as of the last "Update the dashboard"
    fu_items, fu_dec = [], {}
    try:
        fu_items, fu_dec = followup_data(client, root)
    except Exception:                            # the FOLLOW-UP card is then empty; the Follow-up page says why
        pass
    pub = state.get("fu_published") or {}
    # 02/12/2026: + the bank a received-later item was paid through (its Comment), to move it there
    pub_dec = {k: {"decision": "Received later", "moved_to": (pub.get("moved") or {}).get(k)}
               for k in pub.get("keys") or []}
    pub_dec.update({k: {"decision": followup.FAILED_BOTH} for k in pub.get("failed") or []})   # 30/11/2026
    latest = state.get("dash_figures") == "latest"
    n_moved = 0
    if latest:
        n_moved = len(dashboard.moved_items(facts, fu_items, pub_dec))
        facts = dashboard.with_followup(facts, fu_items, pub_dec)

    # ---- the filters (pills at the top right): they apply to every figure, chart and table of the page.
    # Their labels show the current choice, so the choice is read from the session before the widgets are drawn.
    all_codes = list(engine.BANKS)
    if "dash_pick" in state:                       # a bar clicked in "by bank": the bank filter follows it
        state.dash_banks = state._dash_banks_last = [state.pop("dash_pick")]
    if "dash_goto" in state:                       # a level chosen in the breakdown or the path: (level, period)
        level, key = state.pop("dash_goto")
        state.dash_kind = level
        state.setdefault("dash_chosen", {})[level] = key
    # the hierarchy, all from the monthly reports: a year = its quarters = its months; a month holds its weeks and days
    kinds = {"year": "Year", "quarter": "Quarter", "month": "Month", "week": "Week"}   # no day view (22/10/2026)
    # 28/10/2026: the banks are ticked (any of them, "All" = every bank); pick: "All", one bank's code, or "Some"
    ticked = [c for c in all_codes if c in (state.get("dash_banks") or [])]
    if not ticked:
        ticked = all_codes
    state.dash_banks = state._dash_banks_last = (["All"] if ticked == all_codes else []) + ticked
    if state.get("dash_kind") not in kinds:
        state.dash_kind = "month"
    kind = state.dash_kind
    pick = "All" if ticked == all_codes else ticked[0] if len(ticked) == 1 else "Some"
    with_partial = bool(state.get("dash_partial", False))
    pick_banks = ticked
    options = (dashboard.period_options([f for f in facts if f.bank in pick_banks], kind) if with_partial
               else dashboard.complete_options(facts, kind, pick_banks))
    # 19/11/2026: the period chosen for each type is kept apart from its drop-down: a drop-down that comes back (Week,
    # then Month, then Week again) is drawn anew on that period, so it never shows one week while the page uses another
    chosen = state.setdefault("dash_chosen", {})
    if options and chosen.get(kind) not in options:
        chosen[kind] = options[0]
    first = chosen.get(kind) if options else None
    if state.get("dash_shown_kind") != kind:                 # another period type: its drop-down is a new one
        state.dash_shown_kind, state.dash_drop_n = kind, state.get("dash_drop_n", 0) + 1
    drop_key = f"dash_period_{kind}_{state.dash_drop_n}"
    last = None
    # compared with (24/10/2026): "No comparison" or any other saved period of the same type, chosen in the bar
    vs_options = [o for o in options if o != first]
    vs_key = f"dash_vs_{kind}"
    if state.get(vs_key) not in ["none"] + vs_options:
        state[vs_key] = "none"                             # by default: this period only
    mode = "pick" if state[vs_key] in vs_options else "none"
    before_span = (state[vs_key], None) if options and mode == "pick" else None
    label = lambda k: dashboard.period_label(k, kind) + (
        "" if dashboard.is_complete(facts, kind, k, pick_banks) else " · partial")
    found = sorted({c for f in facts for m in f.counts.values() for c in m}, key=lambda c: (c != "RWF", c))

    # 09/11/2026: ⚙ on its own above the bar, on the right; the bar on one line from the left (period tabs, bank
    # tabs, drop-downs); on a narrow screen the drop-downs go to the next line, still from the left
    gear_row = st.container(key="dash_gear", horizontal=True, horizontal_alignment="right")
    with st.container(key="dash_tools", horizontal=True, vertical_alignment="center", gap="small"):
        with st.container(key="dash_kind_tabs", width="content"):     # Quarter | Month | Week (Year hidden, below)
            _seg("Period type", list(kinds), "dash_kind", default="month", fmt=kinds.get, hide_label=True)
        with st.container(key="dash_bank_tabs", width="content"):     # All | ☑ I&M | ☑ Ecobank | ☑ Bank of Africa | ...
            st.segmented_control("Bank", ["All"] + all_codes, selection_mode="multi", key="dash_banks",
                                 on_change=_bank_ticks, args=(all_codes,), label_visibility="collapsed",
                                 format_func=lambda c: "All" if c == "All" else {"BOA": "BOA"}.get(c, engine.BANKS[c].NAME))
            # each bank's tick box in its colour (the colours of the charts, e.g. "Processed by bank")
            st.html("<style>" + "".join(
                f'.st-key-dash_bank_tabs [data-testid="stButtonGroup"] button:nth-of-type({i + 2}) {{--tick: {bank_color(c)};}}'
                for i, c in enumerate(all_codes)) + "</style>")
        # the drop-downs together, after the bank tabs
        # 30/11/2026: the two drop-downs share the rest of the line (next to the banks, or the whole next line on a
        # narrow screen), so no empty space is left on the right
        with st.container(key="dash_drops", horizontal=True, vertical_alignment="center", gap="small", width="stretch"):
            short_p = lambda k: ((lambda m, n: f"Week {n} · {m:%b %Y}")(*engine.week_number(k)) if kind == "week"
                                 else dashboard.describe(kind, k))
            # the period and what it is compared with: two drop-downs side by side, in the bar (24/10/2026)
            if options:
                st.selectbox("Period", options, index=options.index(first), key=drop_key, label_visibility="collapsed",
                             on_change=lambda: chosen.__setitem__(kind, state[drop_key]),
                             format_func=lambda k: "📅 " + short_p(k) + (
                                 "" if dashboard.is_complete(facts, kind, k, pick_banks) else " · partial"),
                             width="stretch", help="The period shown")
            st.markdown('<div class="dash-vs">vs</div>', unsafe_allow_html=True)
            st.selectbox("Compared with", ["none"] + vs_options, key=vs_key, label_visibility="collapsed",
                         format_func=lambda k: "No comparison" if isinstance(k, str) else short_p(k),
                         width="stretch", help="The period it is compared with (or none)")
            download_pop = None          # 24/10/2026: the ⬇ button is removed from the bar (each chart has its PDF)
    with gear_row:
        with st.popover("⚙", width="content", help="Currency, refresh, targets, reset, share on Slack"):
            _seg("Figures", ["reported", "latest"], "dash_figures",
                 fmt={"reported": "As reported", "latest": "Latest"}.get,
                 help="As reported: the saved reports only. Latest: plus the pending items received later, as of "
                      "the last \"Update the dashboard\" on the Follow-up page (the money collected, the "
                      "transactions and the rates stay the reports' own)")
            cur = _seg("Currency", ["All"] + found, "dash_cur",
                       help="RWF or USD: every count follows that currency. All: every currency (amounts are always "
                            "shown per currency, never added together)")
            st.toggle("Partial periods", key="dash_partial",
                      help="Also offer the periods whose reports are not all saved (e.g. a week that "
                           "starts in a month with no report). Off: only complete periods.")
            if st.button("🔄 Refresh", key="dash_refresh", width="stretch", help="Read the reports on Google Drive again"):
                forget_listings()
                state.dash_facts = {}
                if state.get("drive") is not None:
                    state.drive.forget_folders()
                st.rerun()
            if st.button("🎯 Change targets", key="dash_targets", width="stretch", help="Settings → Targets"):
                st.switch_page(PAGES["settings"])
            if st.button("↺ Reset every filter", key="dash_reset", width="stretch"):
                for k in [k for k in state if str(k).startswith("dash_") and k not in ("dash_facts",)]:
                    del state[k]
                st.rerun()
            if st.button("→ Go to the reconciliation", key="dash_back", width="stretch"):
                st.switch_page(PAGES["reconciliation"])
            st.divider()
            st.markdown("**⇪ Share this view on Slack**")
            share_pop = st.container()                 # filled below, once the figures are known

    if not options:
        st.info(f"No complete {kinds[kind].lower()} with saved reports yet"
                      + ("" if with_partial else " (switch on Partial periods, under ⚙, to see the incomplete ones)")
                      + ".")
        return

    # ---- the facts of the view (bank, status filter) and of the period compared with
    banks = ticked
    sel_all = dashboard.select(facts, kind, first, last, banks)
    bef_all = dashboard.select(facts, kind, *before_span, banks) if before_span else []
    no_compare = ""
    if bef_all and not dashboard.is_complete(facts, kind, before_span[0], banks):
        no_compare = (f"{dashboard.describe(kind, *before_span)} is not complete (some of its reports are not saved): "
                      "no comparison, rather than a misleading change.")
        bef_all = []
    sel = [f for f in sel_all if f.bank in banks]
    # like for like: the period before counts only the banks that have a report now too (a bank whose report is
    # missing now would otherwise look like a fall); the coverage line names the report that is missing
    bef = [f for f in bef_all if f.bank in banks and f.bank in {x.bank for x in sel}]
    span = dashboard.describe(kind, first, last)
    span_before = dashboard.describe(kind, *before_span) if before_span and bef else ""
    if not sel:
        st.markdown(f'<div class="rh-empty">📊 No report in this view ({_esc(span)}).</div>',
                          unsafe_allow_html=True)
        return
    now, before = dashboard.totals(sel, cur), (dashboard.totals(bef, cur) if bef else None)
    now_by = dashboard.by_bank(sel, cur, banks)
    bef_by = dashboard.by_bank(bef, cur, banks) if bef else {}
    scope_name = ("All banks" if pick == "All" else engine.BANKS[pick].FULL_NAME if pick != "Some"
                  else " + ".join(engine.BANKS[c].NAME for c in banks))

    # ---- the main view (22/10/2026): four key cards, then two rows of two charts; every figure from the reports
    tiles = dashboard.tiles(now, before, now_by, span_before)          # for the Excel / Slack exports below
    gaps = dashboard.partial(sel, kind, first, last)
    ever = {f.bank for f in facts if f.bank in banks}
    missing = [engine.BANKS[c].NAME for c in banks if c in ever and c not in {f.bank for f in sel}]
    # under the bar: what the view shows, and what it is missing
    version = (f"Latest · follow-up to {pd.Timestamp(pub['at']):%d/%m/%Y}" if latest and pub.get("at")
               else "Latest · the dashboard was never updated from the follow-up" if latest else "As reported")
    if latest and n_moved:                 # 02/12/2026: counted in the bank they were paid through (their Comment)
        version += f" · {n_moved:,} payment{'s' if n_moved != 1 else ''} moved to the bank they were paid through"
    # 01/12/2026: every bank's logo side by side, overlapping, like next to "Bank" in step 1: the ticked banks in
    # front (when not all are ticked), the others lightly faded; a click on a logo ticks / unticks that bank
    # (data-k / data-i: the button it clicks - "All" is the first button, so a bank is its place + 1)
    stack = "".join(f'<img class="bank-logo{" on" if pick != "All" and c in banks else ""}" alt="" data-k="dash_banks" '
                    f'data-i="{i + 1}" src="{bank_logo_uri(c)}" title="{_esc(engine.BANKS[c].FULL_NAME)}">'
                    for i, c in enumerate(all_codes) if bank_logo_uri(c))
    # 01/12/2026: the logos only (no names; each logo says its bank's name on hover)
    scope_html = f'<span class="bank-stack bank-stack-lg bank-stack-dash">{stack}</span>' if stack else _esc(scope_name)
    # 01/12/2026: the banks on the left, the period and the figures shown on the right
    st.markdown(f'<div class="dash-sub dash-sub2"><b>{scope_html}</b><span>{_esc(span)}'
                + (f" vs {_esc(span_before)}" if span_before else "") + f" · {_esc(version)}</span></div>"
                + (f'<div class="dash-miss">Not saved yet for {_esc(span)}: {_esc(", ".join(missing))}: '
                   "the figures do not include them.</div>" if missing else "")
                + (f'<div class="dash-miss">Partial: ' + _esc("; ".join(
                    f"{engine.BANKS[c].NAME} {n} of {full} {unit}" for c, k, n, full, unit in gaps)) + "</div>"
                   if gaps else "")
                + (f'<div class="dash-miss">{_esc(no_compare)}</div>' if no_compare else ""),
                unsafe_allow_html=True)
    # ---- the FOLLOW-UP card: the decisions saved so far, whichever figures are shown
    p_end = dashboard.period_end(dashboard.period_key(pd.Timestamp(last if last is not None else first), kind), kind)
    fu_days = int(SETTINGS["followup"]["days"])
    # 12/11/2026: the dashboard's FOLLOW-UP card counts the pending payments only; the Follow-up page keeps both
    fu_here = [i for i in followup.in_period(fu_items, first, p_end, banks) if i["type"] == "Pending"]
    fu_sum = followup.summary(fu_here, fu_dec, days=fu_days)
    # 28/10/2026: every saved report is followed up (no start date any more)
    fu = {"followed": True, "summary": fu_sum, "open_money": followup.money(fu_sum["open_amount"]),
          "unit": kinds[kind].lower(), "types": ("Pending",)}
    later = dashboard.later_amounts(fu_items, pub_dec, first, p_end, banks) if latest else None
    # 30/11/2026: the SUCCESS RATE card's pending = the invoices still NEW or EXPIRED in IremboPay (an item with no
    # invoice number is not counted); with Latest, less the items received later or failed on both sides (published)
    open_inv = [i for i in fu_here if i["invoice"] and str(i.get("status", "")).upper() in ("NEW", "EXPIRED")
                and (cur == "All" or i["currency"] == cur) and not (latest and i["key"] in pub_dec)]
    now = {**now, "pending_open": {}}
    for i in open_inv:
        now["pending_open"][i["currency"]] = now["pending_open"].get(i["currency"], 0) + 1
    kpis = dashboard_view.kpi_cards(now, before, fu, later=later, span=span,       # the page's PDF: every card
                                    span_before=span_before)
    st.html(dashboard_view.kpi_cards(now, before, fu, per_view=3, later=later,    # 12/11/2026: 3 cards, ‹ › for
                                     span=span, span_before=span_before))         # the others

    child = dashboard.children(facts, kind, first, last, cur, banks)
    labels = [c["label"] for c in child]
    part = [c["partial"] for c in child]
    tlabels = [lab + (" (part)" if p else "") for lab, p in zip(labels, part)]     # the tables: partial periods named
    per = {"year": "quarter", "quarter": "month", "month": "week", "week": "day"}[kind]
    over = f"Per {per} · {span}"
    star_note = (f'<div class="dc-note">* a {per} that is only partly in {_esc(span)}: only its part is counted</div>'
                 if any(part) else "")
    made = pd.Timestamp.now().strftime("%d %b %Y · %H:%M")
    # 19/11/2026: one currency at a time in each money card (Collection overview, Top merchants, Processed by bank's
    # amount), each card its own choice among the currencies with money in the period; ⚙ Currency sets them all
    order = ["RWF", "USD", "EUR", "GBP"]
    amt_curs = ([cur] if cur != "All" else
                sorted((c for c in found if any(ch["amounts"].get(c, 0.0) for ch in child)),
                       key=lambda c: (order.index(c) if c in order else len(order), c))) or ["RWF"]

    def card_cur(card):
        if state.get(f"dash_c_{card}") not in amt_curs:
            state[f"dash_c_{card}"] = amt_curs[0]
        return state[f"dash_c_{card}"]
    cur_amt, mcur = card_cur("amount"), card_cur("merchants")
    mt, _ = dashboard.merchants(sel, bef, mcur)
    with_data = sorted({engine.BANKS[f.bank].NAME for f in sel if f.merchants is not None and f.bank in engine.BANKS})
    if with_data and len(with_data) == len(engine.BANKS):          # 19/11/2026: every bank: "All banks"
        with_data = ["All banks"]
    charts = [
        ("payments", "Transactions over time", over,          # 23/11/2026: the processed transactions
         dashboard_view.lines(labels, [("Processed transaction", [c["processed"] for c in child], BRAND)], part,
                              fill=True) + dashboard_view.chart_legend([("Processed transaction", BRAND)]) + star_note,
         pd.DataFrame({"Period": tlabels, "Processed transaction": [c["processed"] for c in child],
                       "Received notification": [c["received"] for c in child]})),
        # 23/11/2026: the money collected (processed: in our bank accounts), the notified amount under each period
        ("amount", "Collection overview", over,
         dashboard_view.money_bars(labels, [c["amounts"].get(cur_amt, 0.0) for c in child], cur_amt, part,
                                   [c["notified"].get(cur_amt, 0.0) for c in child])
         + dashboard_view.collected_legend(cur_amt) + star_note,
         pd.DataFrame({"Period": tlabels,
                       **{f"{c} {what}": [round(ch[key].get(c, 0.0), 0 if c == "RWF" else 2) for ch in child]
                          for c in amt_curs for what, key in (("collected", "amounts"), ("notified", "notified"))}})),
        ("exceptions", "Exceptions by type", over,
         dashboard_view.lines(labels, [(n, [c[m] for c in child], col) for n, m, col in
                                       (("SLA violated", "sla", dashboard_view.EXC["SLA violated"]),
                                        ("Paid with other channel", "duplicate", dashboard_view.EXC["Paid with other channel"]),
                                        ("Pending notification", "pending", dashboard_view.EXC["Pending notification"]))], part)
         + dashboard_view.chart_legend(list(dashboard_view.EXC.items())) + star_note,
         pd.DataFrame({"Period": tlabels, "SLA violated": [c["sla"] for c in child],
                       "Paid with other channel": [c["duplicate"] for c in child],
                       "Pending notification": [c["pending"] for c in child]})),
        ("merchants", "Top merchants", f"{span} · {mcur} · " + (", ".join(with_data) if with_data else "no data"),
         dashboard_view.merchant_bars(mt, mcur),
         mt.head(5)[["Merchant", "Share %", "Transactions", "Amount"]].rename(
             columns={"Share %": "Share of received notifications %", "Amount": f"Amount ({mcur})"}).round(
             {"Share of received notifications %": 1, f"Amount ({mcur})": 0})),
    ]
    # ---- 27/10/2026: pending & delayed notifications, % of processed, per period (same periods as the charts)
    n_tab = dashboard_view.notif_table(child, tlabels)
    missing = dashboard.missing_children(facts, kind, first, last, banks)
    miss_note = (f'<div class="dc-note" style="color:#8A5B00">No report yet for: {_esc(", ".join(missing))} - '
                 f'{_esc(span)} is not complete</div>' if missing else "")
    n_rows = n_tab.iloc[:-1]                                   # the periods (the chart has no Total point)
    charts.append(("notif", "Pending & delayed notifications", over + " · % of processed transactions",
                   dashboard_view.lines(labels, [(name, list(n_rows[col]), colr) for (name, colr), col in
                                                 zip(dashboard_view.NOTIF, ("Delayed %", "Pending %"))], part)
                   + dashboard_view.chart_legend(dashboard_view.NOTIF) + star_note + miss_note,
                   n_tab))
    live = {   # on the screen: the same figures as interactive charts (they answer the cursor); None = HTML only
        "payments": (dashboard_view.alt_lines(charts[0][4], [("Processed transaction", BRAND)], fill=True),
                     star_note),
        "amount": (dashboard_view.alt_money_bars(charts[1][4], cur_amt),
                   dashboard_view.collected_legend(cur_amt) + star_note),
        "exceptions": (dashboard_view.alt_lines(charts[2][4], [(n, c) for n, c in dashboard_view.EXC.items()]),
                       dashboard_view.chart_legend(list(dashboard_view.EXC.items())) + star_note),
        "notif": (dashboard_view.alt_lines(
            pd.DataFrame({"Period": tlabels[:len(n_rows)], "Delayed % (after SLA)": list(n_rows["Delayed %"]),
                          "Pending % (never notified)": list(n_rows["Pending %"]),
                          "Processed": list(n_rows["Processed"]), "Delayed": list(n_rows["Delayed (after SLA)"]),
                          "Pending": list(n_rows["Pending (never notified)"])}), dashboard_view.NOTIF),
            dashboard_view.chart_legend(dashboard_view.NOTIF) + star_note + miss_note)} if labels else {}
    # ---- comparison mode (23/10/2026): this period against the one compared with, lined up by position (Week 1 with
    #      Week 1); the same banks on both sides (like the cards)
    if bef and before_span and labels:
        cmp_banks = [b for b in banks if b in {f.bank for f in sel}]
        child_b = dashboard.children(facts, kind, before_span[0], before_span[1], cur, cmp_banks)
        n_pos = max(len(child), len(child_b))
        pos = dashboard_view.position_labels(kind, n_pos)
        val = lambda rows, i, f: (f(rows[i]) if i < len(rows) else None)   # a period with fewer weeks: no point
        dates = lambda rows, i: (rows[i]["label"] if i < len(rows) else "–")
        now_n, bef_n = span, span_before
        p_tab = pd.DataFrame({"Position": pos,
                              now_n: [val(child, i, lambda c: c["processed"]) for i in range(n_pos)],
                              bef_n: [val(child_b, i, lambda c: c["processed"]) for i in range(n_pos)]})
        p_tab["Change %"] = [round((a - b) / b * 100, 1) if a is not None and b else None
                             for a, b in zip(p_tab[now_n].tolist(), p_tab[bef_n].tolist())]
        p_tab[f"Weeks of {now_n}" if kind == "month" else f"In {now_n}"] = [dates(child, i) for i in range(n_pos)]
        p_tab[f"Weeks of {bef_n}" if kind == "month" else f"In {bef_n}"] = [dates(child_b, i) for i in range(n_pos)]
        a_tab = pd.DataFrame({"Position": pos,
                              now_n: [val(child, i, lambda c: round(c["amounts"].get(cur_amt, 0.0))) for i in range(n_pos)],
                              bef_n: [val(child_b, i, lambda c: round(c["amounts"].get(cur_amt, 0.0))) for i in range(n_pos)]})
        tb = dashboard.totals(bef, cur)
        e_tab = pd.DataFrame({"Exception": list(dashboard_view.EXC),
                              now_n: [now["sla"], now["duplicate"], now["pending"]],
                              bef_n: [tb["sla"], tb["duplicate"], tb["pending"]]})
        e_tab["Change %"] = [round((a - b) / b * 100, 1) if b else None for a, b in zip(e_tab[now_n], e_tab[bef_n])]
        legend2 = lambda c: dashboard_view.chart_legend([(now_n, c), (f"{bef_n} (compared with)", dashboard_view.PREV)])
        lined = f"lined up by {'day' if kind == 'week' else per} ({pos[0]} with {pos[0]})"
        charts[0] = ("payments", "Transactions over time", f"{now_n} vs {bef_n} · {lined}",
                     dashboard_view.lines(pos, [(now_n, list(p_tab[now_n]), BRAND),
                                                (bef_n, list(p_tab[bef_n]), dashboard_view.PREV)]) + legend2(BRAND),
                     p_tab)
        charts[1] = ("amount", "Collection overview", f"{now_n} vs {bef_n} · amount collected in {cur_amt} · {lined}",
                     dashboard_view.group_bars(pos, [(now_n, list(a_tab[now_n]), dashboard_view.TEAL),
                                                     (bef_n, list(a_tab[bef_n]), dashboard_view.PREV)])
                     + legend2(dashboard_view.TEAL), a_tab)
        charts[2] = ("exceptions", "Exceptions by type", f"{now_n} vs {bef_n} · total of the period",
                     dashboard_view.group_bars(list(dashboard_view.EXC), [(now_n, list(e_tab[now_n]), dashboard_view.BAD),
                                                                          (bef_n, list(e_tab[bef_n]), dashboard_view.PREV)])
                     + legend2(dashboard_view.BAD), e_tab)
        charts[3] = (charts[3][0], charts[3][1], charts[3][2] + f" · change vs {bef_n}", charts[3][3],
                     mt.head(5)[["Merchant", "Share %", "Transactions", "Before", "Change %", "Note"]].rename(
                         columns={"Share %": "Share of received notifications %",
                                  "Before": f"Transactions {bef_n}"}).round({"Share of received notifications %": 1,
                                                                             "Change %": 1}))
        pr = lambda t, m: round(t[m] / t["processed"] * 100, 2) if t["processed"] else None
        n_cmp = pd.DataFrame({"Figure": ["Pending %", "Delayed %"], now_n: [pr(now, "pending"), pr(now, "sla")],
                              bef_n: [pr(tb, "pending"), pr(tb, "sla")]})
        n_cmp["Change (points)"] = [round(a - b, 2) if a is not None and b is not None else None
                                    for a, b in zip(n_cmp[now_n], n_cmp[bef_n])]
        charts[4] = ("notif", "Pending & delayed notifications", f"{now_n} vs {bef_n} · % of processed transactions",
                     dashboard_view.group_bars(["Pending %", "Delayed %"],
                                               [(now_n, [v or 0 for v in n_cmp[now_n]], dashboard_view.BAD),
                                                (bef_n, [v or 0 for v in n_cmp[bef_n]], dashboard_view.PREV)])
                     + legend2(dashboard_view.BAD), n_cmp)
        live = {"payments": (dashboard_view.alt_compare_lines(p_tab, now_n, bef_n, BRAND), legend2(BRAND)),
                "amount": (dashboard_view.alt_group_bars(a_tab, "Position", [(now_n, dashboard_view.TEAL),
                                                                             (bef_n, dashboard_view.PREV)]),
                           legend2(dashboard_view.TEAL)),
                "exceptions": (dashboard_view.alt_group_bars(e_tab, "Exception", [(now_n, dashboard_view.BAD),
                                                                                  (bef_n, dashboard_view.PREV)],
                                                             horizontal=True), legend2(dashboard_view.BAD)),
                "notif": (dashboard_view.alt_group_bars(n_cmp.fillna(0), "Figure", [(now_n, dashboard_view.BAD),
                                                                                    (bef_n, dashboard_view.PREV)],
                                                        horizontal=True), legend2(dashboard_view.BAD))}
    # ---- 28/10/2026: all banks only - each bank's share of the processed transactions (or of the amount processed),
    #      next to "Pending & delayed notifications"; a ring with the total inside
    if len(banks) > 1:                                    # 28/10/2026: all banks, or the banks ticked
        b_cur = card_cur("banks")                         # 19/11/2026: its own currency (⚙ sets all)
        b_measure = state.get("dash_bank_measure") if state.get("dash_bank_measure") in ("Transactions", "Amount", "Rate") \
            else "Transactions"
        b_colors = {c: bank_color(c) for c in engine.BANKS}
        if b_measure == "Rate":                           # 10/11/2026: each bank's success rate, the banks together inside
            r_tab = dashboard.bank_rates(now_by, bef_by if before_span else None)
            curs = dashboard.RATE_CURRENCIES             # 11/11/2026: + counts, and the amounts under one heading each
            heads = ([("Bank", "Bank", ""), ("Processed", "Total Transactions", ""),
                      ("Received", "Successful Transactions", "")]
                     + [(f"Amount received {c}", "Amount (Success)", c) for c in curs]
                     + [("Failed", "Failed Transactions", "")]
                     + [(f"Amount failed {c}", "Amount (Failed)", c) for c in curs]
                     + [("Rate %", "Success Rate (%)", "")]
                     + ([("Before %", f"Before ({span_before}) (%)", "")] if "Before %" in r_tab else []))
            r_table = r_tab[[h[0] for h in heads]].copy()
            r_table.columns = pd.MultiIndex.from_tuples([h[1:] for h in heads])
            charts.append(("banks", "Processed by bank",
                           f"{span} · success rate" + (f" · change vs {span_before}" if before_span and bef else ""),
                           dashboard_view.bank_rate_ring(r_tab, b_colors), r_table))
            if not r_tab.empty:
                live["banks"] = (dashboard_view.alt_bank_rate_ring(r_tab, b_colors),
                                 dashboard_view.bank_rate_list(r_tab, b_colors))
        else:
            b_unit = "processed" if b_measure == "Transactions" else b_cur
            b_tab = dashboard.bank_shares(now_by, bef_by if before_span else None,
                                          "processed" if b_unit == "processed" else "amount", b_cur)
            b_table = b_tab.drop(columns="Code").rename(columns={
                "Value": "Processed transactions" if b_unit == "processed" else f"Amount processed ({b_cur})",
                "Before": f"Before ({span_before})"})
            charts.append(("banks", "Processed by bank",
                           f"{span} · share of the " + ("processed transactions" if b_unit == "processed"
                                                        else f"amount processed in {b_cur}")
                           + (f" · change vs {span_before}" if before_span and bef else ""),
                           dashboard_view.bank_ring(b_tab, b_colors, b_unit), b_table))
            if not b_tab.empty:
                live["banks"] = (dashboard_view.alt_bank_ring(b_tab, b_colors, b_unit),
                                 dashboard_view.bank_list(b_tab, b_colors, b_unit))
    # 20/11/2026: "Processed by bank" up, in the place of "Exceptions by type", which goes down
    keys = [c[0] for c in charts]
    if "banks" in keys and "exceptions" in keys:
        i, j = keys.index("exceptions"), keys.index("banks")
        charts[i], charts[j] = charts[j], charts[i]
    for row in (charts[:2], charts[2:4], charts[4:]):
        cols = st.columns(len(row), gap="medium")
        for col, (key, title, sub, chart, table) in zip(cols, row):
            with col.container(border=True, key=f"dcard_{key}"):
                if key in ("notif", "banks"):                  # + ⬇ Excel (27/10/2026; Processed by bank 10/11/2026)
                    h1, h2, h3, h4 = st.columns([5.2, 1.4, 0.9, 1.0] if len(row) == 1 else [2.7, 1.7, 1.1, 1.3],
                                                vertical_alignment="center")   # 19/11/2026: "⬇ Excel" in full
                elif key in ("amount", "merchants") and len(amt_curs) > 1:   # 19/11/2026: + its currency box
                    if key == "amount":            # 23/11/2026: a line of their own under the title: the currency
                        h1, h3 = st.columns([5.6, 1.3], vertical_alignment="center")   # on the left, Chart | Table
                        hc, _, h2 = st.columns([1.45, 3.6, 1.85], vertical_alignment="center")   # under ⬇ PDF
                    else:
                        h1, hc, h2, h3 = st.columns([2.3, 1.45, 1.85, 1.3], vertical_alignment="center")
                    mine = cur_amt if key == "amount" else mcur
                    pick = f"dash_cur_{key}_{mine}"                  # drawn anew on the card's currency
                    hc.selectbox("Currency", amt_curs, index=amt_curs.index(mine), key=pick,
                                 label_visibility="collapsed", help="This card's currency (⚙ Currency sets every card)",
                                 on_change=lambda k=pick, c=key: state.__setitem__(f"dash_c_{c}", state[k]))
                else:
                    h1, h2, h3 = st.columns([3.4, 1.9, 1.35], vertical_alignment="center")
                h1.markdown(f'<div class="dc-t">{_esc(title)}</div><div class="dc-s">{_esc(sub)}</div>',
                            unsafe_allow_html=True)
                if key == "amount" and len(amt_curs) > 1:     # against the card's right edge, as ⬇ PDF above it
                    h2 = h2.container(horizontal=True, horizontal_alignment="right")
                shown = h2.segmented_control(f"{title}: view", ["Chart", "Table"], default="Chart",
                                             key=f"dash_view_{key}", label_visibility="collapsed") or "Chart"
                if key == "banks":                             # 28/10/2026: transactions or amount, per bank
                    bank_measure_tools(b_measure, amt_curs, b_cur)
                rate_view = key == "banks" and b_measure == "Rate"     # 10/11/2026: the success rates in bold, 2 decimals
                body = chart if shown == "Chart" else dashboard_view.table_html(
                    table, **({"bold": True, "decimals": 2} if rate_view else {}))

                pdf_body = body
                if key == "notif":                             # its PDF: the chart AND the table, whatever is shown
                    pdf_body = chart + '<div style="height:14px"></div>' + dashboard_view.table_html(table)

                def card_pdf(title=title, sub=sub, body=pdf_body):
                    """Made when clicked: exactly what the card shows (its chart or its table)."""
                    return dashboard_view.pdf(dashboard_view.card_page(title, sub, scope_name, span, body, made))
                h3.download_button("⬇ PDF", data=card_pdf, mime="application/pdf", key=f"dash_pdf_{key}",
                                   file_name=(f"{title.replace(' ', '_')}_{shown.lower()}_"
                                              f"{re.sub(r'[^0-9A-Za-z]+', '_', span)}.pdf" if key != "notif" else
                                              f"Pending_and_delayed_notifications_{re.sub(r'[^0-9A-Za-z]+', '_', scope_name)}_"
                                              f"{re.sub(r'[^0-9A-Za-z]+', '_', span)}.pdf"),
                                   help=(f"Download the {shown.lower()} shown as a PDF" if key != "notif"
                                         else "Download the chart and the table as a PDF"), width="stretch")
                if key in ("notif", "banks"):
                    sheet = "Notifications" if key == "notif" else "By bank"

                    def card_xlsx(table=table, title=title, sub=sub, sheet=sheet, rate_view=rate_view, key=key):
                        if key == "banks":                     # 10/11/2026: ranked, the biggest first
                            by = ("Success Rate (%)", "") if rate_view else table.columns[1]   # the rate / processed / amount
                            what = ("success rate (highest first)" if rate_view else
                                    "processed transactions (most first)" if b_measure == "Transactions"
                                    else f"amount processed in {b_cur} (most first)")
                            return dashboard_view.ranked_xlsx(table, f"Banks ranked by {what}",
                                                              f"{scope_name} · {sub} · made {made}", by, sheet)
                        buf = io.BytesIO()
                        with pd.ExcelWriter(buf, engine="openpyxl") as xw:
                            table.to_excel(xw, sheet_name=sheet, index=False, startrow=3)
                            ws = xw.sheets[sheet]
                            ws["A1"], ws["A2"] = f"{title} · {scope_name}", f"{sub} · made {made}"
                            from openpyxl.styles import Font
                            ws["A1"].font = Font(bold=True, size=13)
                            for col_cells in ws.columns:
                                ws.column_dimensions[col_cells[0].column_letter].width = 20
                            if rate_view:                      # 10/11/2026: the success rates in bold, 2 decimals
                                for cells in ws.iter_rows(min_row=5, max_row=4 + len(table)):
                                    for c in cells:
                                        c.font = Font(bold=True)
                                        if isinstance(c.value, (int, float)):
                                            c.number_format = "0.00"
                        return buf.getvalue()
                    xlsx_name = ("Pending_and_delayed_notifications" if key == "notif"
                                 else f"Processed_by_bank_{(b_measure if key == 'banks' else '').lower()}")
                    h4.download_button("⬇ Excel", data=card_xlsx, key=f"dash_xlsx_{key}", mime=XLSX_MIME,
                                       file_name=f"{xlsx_name}_{re.sub(r'[^0-9A-Za-z]+', '_', scope_name)}_"
                                                 f"{re.sub(r'[^0-9A-Za-z]+', '_', span)}.xlsx",
                                       help="Download the table as an Excel file", width="stretch",
                                       on_click="ignore")          # no page redraw: the PDF button stays ready
                if shown == "Chart" and key == "banks" and key in live:      # the ring, its list next to it
                    r1, r2 = st.columns([1, 1.35], vertical_alignment="center")
                    r1.altair_chart(live[key][0], width="stretch")
                    with r2:
                        st.html(live[key][1])
                elif shown == "Chart" and key in live:
                    st.altair_chart(live[key][0], width="stretch")
                    if live[key][1]:
                        st.html(dashboard_view.STYLE_D + live[key][1])
                else:
                    st.html(body)
    # (the Follow-up status chart was removed on 27/10/2026: the FOLLOW-UP card and the Follow-up page stay)
    grid = kpis + dashboard_view.STYLE + "".join(f'<div class="dv-card"><h3>{_esc(t)}</h3><div class="dv-sub">{_esc(sb)}</div>{ch}</div>'
                          for _, t, sb, ch, _ in charts)       # the page PDF (⬇ at the top) prints these blocks

    # what the downloads (PDF, Excel) cover: the periods up to the one shown
    base = "month" if kind == "custom" else kind
    unit = base
    end_key = pd.Timestamp(last if last is not None else first)
    n = {"day": 14, "week": 12, "month": 6, "quarter": 8, "year": 3}[base]

    # ---- exports: PDF, Excel, Slack summary (all from the figures above)
    items = dashboard.attention(now_by, bef_by, span)
    tr_all = dashboard.trend(facts, kind, end_key, n, cur, banks)
    labels = list(dict.fromkeys(tr_all.sort_values("period")["label"])) if len(tr_all) else [span]
    names_here = [engine.BANKS[c].FULL_NAME for c in banks if now_by.get(c) is not None]
    sc = dashboard.scorecard(now_by, bef_by, found)
    export = {
        "scope": scope_name, "period": span, "compared": span_before, "currencies": found if cur == "All" else [cur],
        "one_month": len(labels) == 1,
        "kpis": [(a, b, c, k in ("bad", "warn")) for a, b, c, k in tiles],
        "banks": [(engine.BANKS[c].FULL_NAME, bank_color(c) if c != "IM" else BRAND) for c in banks
                  if now_by.get(c) is not None],
        "months": labels,
        "processed": {nm: [int(tr_all[(tr_all["bank"] == nm) & (tr_all["label"] == lb)]["processed"].sum())
                           for lb in labels] for nm in names_here},
        "amount": {c: {nm: [float(sum(f.amounts["processed"].get(c, 0.0) for f in facts
                                      if engine.BANKS[f.bank].FULL_NAME == nm and f.kind == ("week" if base == "week" else "month")
                                      and dashboard.period_label(dashboard.period_key(f.start, base), base, True) == lb))
                                for lb in labels] for nm in names_here}
                   for c in (found if cur == "All" else [cur])},
        "status": [("Received by Irembo", now["received"], now["received"] / now["processed"] if now["processed"] else 0.0),
                   ("Pending notification", now["pending"], now["pending"] / now["processed"] if now["processed"] else 0.0),
                   ("Paid via another channel", now["duplicate"],
                    now["duplicate"] / now["processed"] if now["processed"] else 0.0)],
        "sla": [(engine.BANKS[c].FULL_NAME, t["sla"], t["sla"] / t["processed"] if t["processed"] else 0.0)
                for c, t in now_by.items() if t is not None],
        "report_columns": ["Bank", "Status", "Payments", "Received %", "On time %", "Pending", "Other channel"],
        "reports": [(r["Bank"], r["Status"], "–" if pd.isna(r.get("Payments")) else f"{int(r['Payments']):,}",
                     "–" if pd.isna(r.get("Received %")) else f"{r['Received %']:.2f}%",
                     "–" if pd.isna(r.get("On time %")) else f"{r['On time %']:.1f}%",
                     "–" if pd.isna(r.get("Pending")) else int(r["Pending"]),
                     "–" if pd.isna(r.get("Other channel")) else int(r["Other channel"])) for _, r in sc.iterrows()],
        "highlights": [(i["kind"] if i["kind"] in ("good", "warn", "bad") else "info", f"{i['title']} — {i['detail']}")
                       for i in items] or [("good", "Every bank with a report is on target.")],
        "merchants": [], "merchants_missing": 0}
    if download_pop is not None:                  # (the ⬇ menu: not shown since 24/10/2026)
        with download_pop:
            st.caption(f"{scope_name} · {span}")
            def dashboard_pdf_bytes():
                """Made when the button is clicked: the blocks on the screen (the same HTML, so the same live numbers)
                printed by Chrome; without Chrome, the earlier PDF layout of the same figures."""
                page = dashboard_view.print_page(grid, scope_name, span, span_before,
                                                 now["currencies"] if cur == "All" else [cur],
                                                 pd.Timestamp.now().strftime("%d %b %Y · %H:%M"))
                try:
                    return dashboard_view.pdf(page)
                except (RuntimeError, OSError, subprocess.SubprocessError):
                    return pdf_report.dashboard_pdf(export)
            try:
                st.download_button("⬇ PDF for the manager", data=dashboard_pdf_bytes, type="primary",
                                   file_name=f"Reports_dashboard_{'all_banks' if pick == 'All' else '_'.join(banks)}_"
                                             f"{re.sub(r'[^0-9A-Za-z]+', '_', span)}.pdf",
                                   mime="application/pdf", width="stretch", key="dash_pdf")
            except Exception as err:                     # the page stays usable even if the PDF cannot be made
                st.error(f"The PDF could not be made: {err}", icon="⚠️")
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as xw:
                pd.DataFrame(tiles, columns=["Figure", "Value", "Detail", "Status"]).to_excel(xw, sheet_name="Key figures", index=False)
                sc.drop(columns="code").to_excel(xw, sheet_name="Bank scorecard", index=False)
                tr_all.drop(columns=["code"], errors="ignore").to_excel(xw, sheet_name=f"Trend by {unit}", index=False)
                pd.DataFrame(items).drop(columns=["score"], errors="ignore").to_excel(xw, sheet_name="Needs attention", index=False)
                for c in found:
                    dashboard.merchants(sel, bef, c)[0].to_excel(xw, sheet_name=f"Merchants {c}", index=False)
                dashboard.coverage(facts, kind, first, end_key, banks).to_excel(xw, sheet_name="Data behind", index=False)
            st.download_button("⬇ Excel of this view", data=buf.getvalue(), mime=XLSX_MIME, width="stretch",
                               file_name=f"Reports_dashboard_{re.sub(r'[^0-9A-Za-z]+', '_', span)}.xlsx", key="dash_xlsx")
    with share_pop:
        # 01/12/2026: a summary for the managerial team (status, collected / not notified, banks below target)
        dash_slack_card(lambda tables: dashboard.slack_summary_payload(span, scope_name, now, now_by, before,
                                                                       span_before, tables=tables, facts=sel),
                        f"dashboard {span} {scope_name}")


# =====================================================================================================================
# 8a. FOLLOW-UP (22/10/2026): the pending and paid-twice items of the saved reports, and what finally happened to them
# =====================================================================================================================
def checkout_progress(checker, invoices):
    """The progress line of the background check. While it runs, it refreshes itself every 2 seconds; when every
    invoice is answered, the page is redrawn once so the column shows all the answers."""
    done, total, failed = checker.progress(invoices)
    running = done < total

    @st.fragment(run_every=2 if running else None)
    def line():
        d, t, f = checker.progress(invoices)
        if d < t:
            st.caption(f"🔎 IremboPay check: {d} of {t} invoices checked… (you can keep reviewing)")
            return
        if state.get("checkout_shown") != (tuple(invoices), d):   # everything answered: show it in the table once
            state.checkout_shown = (tuple(invoices), d)
            st.rerun()
        with st.container(horizontal=True, vertical_alignment="center", gap="small"):
            st.caption(f"🔎 IremboPay check: done ({t} invoice{'s' if t != 1 else ''})"
                       + (f" · {f} could not be checked" if f else ""))
            if f and st.button(f"↻ Check again ({f})", key="checkout_retry", type="tertiary"):
                checker.retry_failed(invoices)
                state.checkout_shown = None
                st.rerun()
            # 19/11/2026: every invoice looked up again (an answer can change: paid, expired since)
            if st.button("↻ Check all again", key="checkout_again", type="tertiary",
                         help="Ask IremboPay again for every invoice of this list"):
                checker.recheck(invoices)
                state.checkout_shown = None
                st.rerun()

    line()


def followup_data(client, root, refresh: bool = False):
    """(items, decisions) of the follow-up: the items of every saved report (28/10/2026: no start date, the period is
    chosen on the page), read once (kept for the session and on this computer, like the dashboard's figures), and
    the decisions shared on Drive."""
    start = None
    cached = state.get("history_index")
    if refresh or not cached or cached[0] != root:
        with irembo_loading("Reading the reports on Google Drive…", "Reconciliation Reports"):
            state.history_index = (root, list_reports(client, root))
            state.history_index_at = pd.Timestamp.now()
    reports = followup.latest_reports(state.history_index[1].records, start)
    if state.get("fu_items_version") != followup.CACHE_VERSION:     # 18/11/2026: items read by an older version of
        state.fu_items, state.fu_items_version = {}, followup.CACHE_VERSION   # the app (still open): read again
    cache = state.setdefault("fu_items", {})
    key = facts_cache.key
    todo = [r for r in reports if key(r) not in cache]
    if todo:
        stored = followup.cache_load(FOLLOWUP_CACHE)
        for r in todo:
            if key(r) in stored:
                cache[key(r)] = stored[key(r)]
        todo = [r for r in todo if key(r) not in cache]
    if todo:
        with irembo_loading(f"Reading {len(todo)} report{'s' if len(todo) > 1 else ''} from Google Drive…"):
            data = report_history.download_many(client, todo)
            fresh, skipped = {}, []
            for r in todo:
                content = data.get(r.file_id)
                if isinstance(content, Exception) or content is None:
                    skipped.append(f"{r.name}: " + friendly_error(content or DriveError("not downloaded"),
                                                                  "Downloading this report"))
                    continue                                # tried again next time
                p = report_history.parse_name(r.name)
                path = state.session_folder.file(p["kind"], r.name)
                try:
                    path.write_bytes(content)
                    cache[key(r)] = fresh[key(r)] = followup.items_from_report(path, r, p["code"])
                except Exception as err:                    # 02/11/2026: a bad report is left out, never a crash
                    msg = friendly_error(err, "Reading this report")
                    skipped.append(msg if msg.startswith(r.name) else f"{r.name}: {msg}")
                finally:
                    state.session_folder.remove(path)
            state.fu_skipped = skipped
            followup.cache_save(FOLLOWUP_CACHE, fresh, keep=[key(r) for r in reports])
    items = followup.collect(reports, start, lambda r: cache.get(key(r), []))
    if refresh or "fu_decisions" not in state:
        # 27/11/2026: one decisions file per person on Drive, read once and put together (services/followup.py)
        everyone = followup.load_all(client, root)
        state.fu_decisions = everyone["decisions"]
        state.fu_published = everyone["dashboard"]       # 24/11/2026: the dashboard's "Latest"
        state.fu_found = everyone["invoices"]            # 26/11/2026: invoices found for items with none
        state.fu_names = everyone["names"]               # 27/11/2026: the names shown in "Decided by"
    # 26/11/2026: BPR credits checked as bill payments come back as pending items; invoices found are filled in
    items = followup.with_found(followup.with_bill_payments(items, state.fu_decisions), state.get("fu_found") or {})
    return items, state.fu_decisions


def followup_page():
    st.markdown("<style>.block-container {max-width: 1600px;}</style>", unsafe_allow_html=True)
    client, problem = drive_client()
    root = config.load().reports_root_folder_id
    if client is None or not root:
        st.markdown(f'<div class="rh-empty">☁️ {_esc(problem or "No reports folder is set (reports_root_folder_id in drive_settings.toml).")}'
                    "<br>The follow-up reads the saved reports and keeps its decisions on Google Drive.</div>",
                    unsafe_allow_html=True)
        return
    days = int(SETTINGS["followup"]["days"])
    t1, t3, t2 = st.columns([3, 1.3, 1], vertical_alignment="center")
    t1.markdown(f'<div class="dash-sub">What happened to the <b>pending</b> and <b>paid twice</b> items of the saved '
                f'reports, after the report · overdue after <b>{days} days</b> (Settings)</div>', unsafe_allow_html=True)
    refresh = t2.button("🔄 Refresh", key="fu_refresh", width="stretch", help="Read the reports and the decisions again")
    try:
        items, decisions = followup_data(client, root, refresh)
    except Exception as err:                     # 02/11/2026: every error in plain words, never a crash
        st.error(friendly_error(err, "Reading the follow-up"), icon="⚠️")
        return
    left_out_icon(state.get("fu_skipped") or [])
    if not items:
        st.markdown('<div class="rh-empty">✅ No pending or paid-twice item in the saved reports.</div>',
                    unsafe_allow_html=True)
        return

    # ---- the period (28/10/2026, like the Dashboard): Week | Month | Quarter | Year | All, then the period itself;
    #      everything below (cards, list, reminder) is the items paid in that period
    ptypes = {"week": "Week", "month": "Month", "quarter": "Quarter", "year": "Year", "all": "All"}
    period_txt = "all periods"
    all_items = items                         # 26/11/2026: the invoices found in a file: every period
    with st.container(key="fu_tools", horizontal=True, vertical_alignment="center", gap="small"):
        with st.container(key="fu_kind_tabs", width="content"):
            ptype = _seg("Period type", list(ptypes), "fu_kind", default="month", fmt=ptypes.get, hide_label=True)
        if ptype != "all":
            options = sorted({dashboard.period_key(i["paid_on"], ptype) for i in items if i["paid_on"] is not None},
                             reverse=True)                  # the periods with items, the latest first
            if state.get(f"fu_period_{ptype}") not in options:
                state[f"fu_period_{ptype}"] = options[0] if options else None
            if options:
                st.selectbox("Period", options, key=f"fu_period_{ptype}", label_visibility="collapsed", width=260,
                             format_func=lambda k: "📅 " + dashboard.period_label(k, ptype))
    if ptype != "all":
        first = state.get(f"fu_period_{ptype}")
        items = followup.in_period(items, first, dashboard.period_end(first, ptype)) if first is not None else []
        period_txt = dashboard.period_label(first, ptype) if first is not None else ptypes[ptype].lower()
    if not items:
        st.caption(f"No pending or paid-twice item paid in {period_txt}.")
        return
    # 12/11/2026: the cards follow the Type and Bank chosen below (read from the last run: the filters are drawn
    # after the cards); "Show" is left out, so CHECKED still says how many of them are checked
    # 02/12/2026: an item received later through another bank (its Comment) is listed under that bank
    banks_here = sorted({followup.bank_now(i, decisions) for i in items},
                        key=lambda c: list(engine.BANKS).index(c) if c in engine.BANKS else 99)
    # 27/11/2026: no "All" in Show and Type any more: a choice left from before (or a button clicked off) is Pending
    for k in ("fu_view2", "fu_type"):
        if k in state and state[k] in ("All", None):
            del state[k]                                     # drawn again on its default, Pending
    kinds_now = state.get("fu_type", "Pending") or "Pending"     # 18/11/2026: Pending until another is chosen
    if state.get("fu_view2") == "Resolved":                       # 27/11/2026: Resolved lists every type
        kinds_now = "All"
    pick_now = state.get("fu_bank") if state.get("fu_bank") in banks_here else "All"
    # 30/11/2026: the currency chosen (the cards, the progress and the list follow it; Update Dashboard does not)
    curs_here = sorted({str(i.get("currency") or "") for i in items} - {""}, key=lambda c: (c != "RWF", c != "USD", c))
    cur_now = state.get("fu_cur") if state.get("fu_cur") in curs_here else "All"
    in_cur = lambda i: cur_now == "All" or i.get("currency") == cur_now
    # 24/11/2026: the dashboard's "Latest" figures add the items received later only once someone clicks here; a
    # decision saved afterwards waits for the next click
    # 24/11/2026: only the period and the bank chosen here (the items shown): the others stay as they were
    pub = state.get("fu_published") or {}
    in_view = {i["key"] for i in items if pick_now == "All" or i["bank"] == pick_now}
    now_keys = {k for k in in_view if decisions.get(k, {}).get("decision") == "Received later"}
    # 30/11/2026: the items "Failed on both sides" are published too (they leave the dashboard's Latest figures)
    now_failed = {k for k in in_view if decisions.get(k, {}).get("decision") == followup.FAILED_BOTH}
    waiting = (len(now_keys ^ (set(pub.get("keys") or []) & in_view))
               + len(now_failed ^ (set(pub.get("failed") or []) & in_view)))
    where = f"{period_txt} · {engine.bank_name(pick_now) if pick_now != 'All' else 'all banks'}"
    # the button in the IremboPay colours, small: dark teal, lime-green text, the count in an outlined pill; the
    # button and the line under it in one box on the right, as wide as the button: the line from edge to edge
    t3 = t3.container(key="fu_pub_box")
    st.html("""<style>.st-key-fu_pub_box{width:fit-content;margin-left:auto;align-items:stretch;gap:4px}
.st-key-fu_publish{display:flex;justify-content:flex-end}
.st-key-fu_publish button{background:#1F363B;color:#99E378;border:none;border-radius:9px;min-height:0;
padding:5px 12px;font-weight:700}
.st-key-fu_publish button:hover{background:#123239;color:#B4F098;border:none}
.st-key-fu_publish button p{font-size:13px;font-weight:700}
.st-key-fu_publish button code{background:transparent;color:#7CC86A;border:1px solid #3E8E41;border-radius:99px;
padding:0 7px;margin-left:4px;font-size:11px;font-family:inherit}
.st-key-fu_publish button:disabled{background:#1F363B;color:#99E378;opacity:.45}</style>""")
    if t3.button(f"Update Dashboard{f' `{waiting:,}`' if waiting else ''}", icon=":material/sync:", key="fu_publish",
                 width="content", disabled=not waiting,
                 help=f"Updates the dashboard for {where} only: its Latest figures (⚙ Figures) add the items "
                      "marked Received later, and take off the items marked Failed on both sides (no money "
                      "arrived: off processed, the amount collected and pending), as of this click. " + (f"Last update: {followup.decided_by(pub, state.get('fu_names') or {})}." if pub.get("at") else "Never updated yet.")):
        try:
            with irembo_loading("Updating the dashboard on Google Drive…"):
                state.fu_published = followup.publish(client, root, current_user(), in_view, current_user_name())
                state.fu_decisions = followup.load_decisions(client, root)[0]
            state.toast = f"Dashboard updated for {where}"
            st.rerun()
        except DriveError as err:
            st.error(str(err), icon="⚠️")
    # 24/11/2026: under the button, the items received later already on the dashboard and those waiting for a click
    shown = len(now_keys & set(pub.get("keys") or [])) + len(now_failed & set(pub.get("failed") or []))
    if shown or waiting:
        t3.html(f'<div style="display:flex;justify-content:space-between;font-size:12px;color:#5E7378">'
                f'<span>{shown:,} on the dashboard</span><span>·</span><span>{waiting:,} waiting</span></div>')
    scope = [i for i in items if (kinds_now == "All" or i["type"] == kinds_now) and (pick_now == "All" or i["bank"] == pick_now)
             and in_cur(i)]
    # 17/11/2026: the pending items can be chosen by what IremboPay says now (the background check below), once every
    # invoice of the Type and Bank chosen is checked; the cards follow that choice too
    checker = irembopay_checker()
    # "No invoice number" when it has none; 18/11/2026: an invoice still open shows as NEW (its IremboPay status)
    says = lambda i: {"Open, not paid yet": "NEW"}.get(checker.answer(i["invoice"]), checker.answer(i["invoice"]))
    pend = [i["invoice"] for i in scope if i["type"] == "Pending" and i["invoice"]]
    checker.add(pend)
    checked, to_check, _ = checker.progress(pend)
    # 27/11/2026: only the answers of the items the Show choice lists (Pending: no decision saved yet)
    view_now = state.get("fu_view2") or "Pending"
    answers = sorted({says(i) for i in scope if i["type"] == "Pending" and (
        view_now == "All" or (view_now == "Pending") == (not decisions.get(i["key"], {}).get("decision")))}
    ) if checked == to_check else []
    # 19/11/2026: the answer chosen is kept apart from its drop-down, which is drawn anew on it (after a check it comes
    # back on the choice, never on "All" while the list stays filtered)
    says_now = state.get("fu_says_pick") if kinds_now == "Pending" and state.get("fu_says_pick") in answers else "All"
    if says_now != "All":
        scope = [i for i in scope if says(i) == says_now]
    sm = followup.summary(scope, decisions, days=days)
    open_by = " · ".join(f"{sm['by_type'][t][0]:,} {t.lower()}" for t in followup.DECISIONS
                         if kinds_now in ("All", t) and sm["by_type"][t][1])
    # 18/11/2026: two words on the page: "Pending" (no decision recorded yet) and "Resolved" (a decision saved)
    cards = [("PENDING", f"{sm['open']:,}", open_by),
             ("AMOUNT PENDING", followup.money(sm["open_amount"]).replace(" · ", "<br>"), "still to follow up"),
             ("RESOLVED", f"{sm['resolved']:,} of {sm['total']:,}",
              f"{sm['resolved'] / sm['total'] * 100:.0f}% resolved after the report" if sm["total"] else ""),
             ("OVERDUE", f"{sm['overdue']:,}", f"pending for more than {days} days · oldest {sm['oldest']} days")]
    st.html(dashboard_view.STYLE_D + '<div class="dk">' + "".join(
        f'<div class="dk-c"><div class="dk-h"><span>{a}</span></div><div class="dk-v{" dk-v2" if "<br>" in b else ""}'
        f'{" dk-red" if a == "OVERDUE" and sm["overdue"] else ""}">{b}</div><div class="dk-s">{c}</div></div>'
        for a, b, c in cards) + "</div>")
    # 18/11/2026: the follow-up's progress, as a success: completed (a decision) and remaining, the same items as the
    # cards (period, Type, Bank, IremboPay says); the money received later after all; per bank
    done = [(i, decisions[i["key"]]["decision"]) for i in scope if decisions.get(i["key"], {}).get("decision")]
    later = [i for i, d in done if d == "Received later"]
    received = {c: sum(i["amount"] for i in later if i["currency"] == c)
                for c in sorted({i["currency"] for i in later}, key=lambda c: (c != "RWF", c))}
    per_bank = {}
    for i in scope:
        d, n = per_bank.get(i["bank"], (0, 0))
        per_bank[i["bank"]] = (d + 1, n) if decisions.get(i["key"], {}).get("decision") else (d, n + 1)
    by_bank = sorted(((engine.bank_name(b), d, n) for b, (d, n) in per_bank.items()), key=lambda r: (-(r[1] + r[2]), r[0]))
    label = " · ".join(v for v in (period_txt[:1].upper() + period_txt[1:], kinds_now if kinds_now != "All" else "",
                                   says_now if says_now != "All" else "",
                                   engine.bank_name(pick_now) if pick_now != "All" else "All banks",
                                   cur_now if cur_now != "All" else "") if v)
    # 27/11/2026: Show -> Resolved: the card shows the resolved items only (nothing about the pending ones)
    st.html(dashboard_view.followup_progress(sm["resolved"], sm["total"], received, sm["open_amount"], by_bank, label,
                                             only_resolved=state.get("fu_view2") == "Resolved"))

    # ---- the list: filters, then one row per item (the decision and the comment can be changed)
    f1, f2, f4, f3, f5 = st.columns([1.1, 1.9, 1.5, 1.3, 1.1])
    show = f1.segmented_control("Show", ["Pending", "Resolved"], default="Pending",
                                key="fu_view2") or "Pending"
    # 27/11/2026: the type is shown as "Pending notification", never confused with Show -> Pending (no decision yet);
    # 26/11/2026: BPR's "Not a bill payment?" only when there are some
    type_options = ["Pending", "Paid twice"] + (
        [followup.NOT_BILL] if any(i["type"] == followup.NOT_BILL for i in items) else [])
    if "fu_type" in state and state.fu_type not in type_options:
        del state["fu_type"]                                 # drawn again on its default, Pending
    if show == "Resolved":             # 27/11/2026: no Type for the resolved items: every type is listed
        kinds = "All"
    else:
        kinds = f2.segmented_control("Type", type_options, default="Pending", key="fu_type",
                                     format_func=lambda t: {"Pending": "Pending notification"}.get(t, t)) or "Pending"
    status = "All"
    if kinds == "Pending" and checked < to_check:              # the choice comes once every invoice is checked
        f4.selectbox("IremboPay says", [f"Checking… {checked} of {to_check}"], key="fu_says_wait", disabled=True,
                     help="Available when the IremboPay check is done")
    elif kinds == "Pending":
        # 19/11/2026: drawn anew on every run from the choice kept (the browser never shows an older one), and the
        # list follows that kept choice, so the box and the list always agree
        state.fu_says_n = state.get("fu_says_n", 0) + 1
        says_key = f"fu_says_{state.fu_says_n}"
        f4.selectbox("IremboPay says", ["All"] + answers, index=(["All"] + answers).index(says_now),
                     key=says_key, on_change=lambda k=says_key: state.__setitem__("fu_says_pick", state[k]),
                     help="What IremboPay's checkout says now about each pending invoice")
        status = says_now
    pick = f3.selectbox("Bank", ["All"] + banks_here, key="fu_bank",
                        format_func=lambda c: "All banks" if c == "All" else engine.bank_name(c))
    if state.get("fu_cur") not in ["All"] + curs_here + [None]:
        del state["fu_cur"]                                  # a currency no longer listed: back to All
    cur = f5.selectbox("Currency", ["All"] + curs_here, key="fu_cur",
                       format_func=lambda c: "All currencies" if c == "All" else c)
    rows = [i for i in items
            if (show == "All" or (show == "Pending") == (not decisions.get(i["key"], {}).get("decision")))
            and (kinds == "All" or i["type"] == kinds) and (pick == "All" or followup.bank_now(i, decisions) == pick)
            and (cur == "All" or i.get("currency") == cur)
            and (status == "All" or says(i) == status)]
    # 18/11/2026: 🔍 Search (below the table): the rows holding the text (invoice, reference, merchant, amount, ...)
    query = str(state.get("fu_search") or "").strip().lower()
    if query:
        rows = [i for i in rows if query in " ".join(str(v) for v in (
            i["invoice"], i["reference"], i["merchant"], f'{i["amount"]:.0f}', engine.bank_name(i["bank"]), i["type"],
            says(i) if i["type"] == "Pending" else "", decisions.get(i["key"], {}).get("comment", ""), i["report"])).lower()]
    tool_slot = None                    # 27/11/2026: where the "No invoice" menu goes (next to Search)
    if not rows:
        st.caption(f"Nothing in this view{f' with “{query}”' if query else ''}.")
        if query and st.button("Clear the search", icon=":material/close:", key="fu_search_clear"):
            state.fu_search = ""                   # the search box is under the table, not drawn when it is empty
            st.rerun()
    else:
        # IremboPay checkout, in the background (started above): a pending invoice now Paid is suggested "Received later"
        # 27/11/2026: the amount IremboPay gives for an invoice still open, next to the bank's; ⚠ when they differ
        def irembopay_amount(i):
            if i["type"] != "Pending" or not i["invoice"]:
                return ""
            amt = getattr(checker, "amount", lambda _: None)(i["invoice"])
            if amt is None:
                return "" if says(i) == irembopay_checkout.CHECKING else "not given"
            cur = checker.currency(i["invoice"]) or i["currency"]
            same = abs(amt - i["amount"]) < 0.005 and cur == i["currency"]
            return f"{amt:,.2f}".rstrip("0").rstrip(".") + f" {cur}" + ("" if same else " ⚠")
        table = pd.DataFrame([{
            "_key": i["key"],
            "Status": ("✅ Resolved" if decisions.get(i["key"], {}).get("decision")
                       else f"{'🔴' if followup.days_open(i) > days else '🟡'} Pending · {followup.days_open(i)} days"),
            # 02/12/2026: received later through another bank: "BK (from BPR)", as the Dashboard counts it
            "Bank": (engine.bank_name(i["bank"]) if followup.bank_now(i, decisions) == i["bank"]
                     else f'{engine.bank_name(followup.bank_now(i, decisions))} (from {engine.bank_name(i["bank"])})'),
            "Type": i["type"], "Invoice": i["invoice"] or "(no invoice)",
            "Invoice found in": i.get("found", ""),        # 26/11/2026: the file that gave an item with none its invoice
            "Description": i.get("description", ""),
            "Bank reference": i["reference"],               # 17/11/2026: the statement's own reference of the credit
            "Amount": i["amount"], "Currency": i["currency"],
            "IremboPay amount": irembopay_amount(i),
            "Channel": i.get("channel", ""),        # 18/11/2026: the bank statement's channel of the credit
            "Payment type": i.get("payment_type", ""),     # 23/11/2026: BPR only
            "Value date": i["paid_on"].date() if i["paid_on"] is not None else None, "Merchant": i["merchant"],
            "IremboPay says": says(i) if i["type"] == "Pending" else "",      # the same words as the filter
            "Decision": decisions.get(i["key"], {}).get("decision", ""),
            "Comment": decisions.get(i["key"], {}).get("comment", ""),
            "Decided by": followup.decided_by(decisions.get(i["key"]), state.get("fu_names") or {}),  # 27/11/2026
            "Report": i["report"]} for i in rows])
        suggest = table["Decision"].eq("") & table["Type"].eq("Pending") & table["IremboPay says"].eq("Paid")
        table.loc[suggest, "Decision"] = "Received later"      # a suggestion: saved only when you click Save
        if pend:                       # 11/11/2026: the line counts up by itself; the table is redrawn once all answered
            checkout_progress(checker, pend)
        # 26/11/2026: a BPR credit with no invoice whose description shows a transfer (FTCM..., another reference),
        # listed as pending by a report made before 23/11/2026: "Confirmed transfer" suggested (an empty description
        # can be a bill payment: never suggested)
        transfer = (table["Decision"].eq("") & table["Type"].eq("Pending") & table["Invoice"].eq("(no invoice)")
                    & table["Payment type"].str.startswith("Transfer") & table["Description"].ne(""))
        table.loc[transfer, "Decision"] = "Confirmed transfer"
        if suggest.any():
            st.caption(f"💡 {int(suggest.sum())} pending invoice(s) are now **Paid** in IremboPay: "
                       "\"Received later\" is filled in for you. Check them, then Save.")
        differ = table["IremboPay amount"].str.endswith("⚠")
        if differ.any():
            st.caption(f"⚠ {int(differ.sum())} invoice(s): the amount or currency in IremboPay is different from what "
                       "the bank received (column IremboPay amount).")
        if transfer.any():
            st.caption(f"💡 {int(transfer.sum())} BPR credit(s) with no invoice are bank transfers (from their "
                       "description): \"Confirmed transfer\" is filled in for you. Check them in the BPR portal, then Save.")
        DASH = "—"                                       # no decision yet, in the Decision column
        # 19/11/2026: the decisions of the type shown (Pending or Paid twice); both types in the list: each decision
        # that belongs to one type only says which ("Bank error reversed (paid twice)")
        types_here = list(dict.fromkeys(table["Type"]))
        TAG = {"Pending": "pending", "Paid twice": "paid twice", followup.NOT_BILL: "not a bill payment?"}

        def labelled(d, t):
            if len(types_here) < 2 or not d or sum(d in v for v in followup.DECISIONS.values()) > 1:
                return d
            return f"{d} ({TAG.get(t, t.lower())})"
        options = [DASH] + (followup.DECISIONS[types_here[0]] if len(types_here) == 1 else
                            sorted({labelled(d, t) for t, v in followup.DECISIONS.items() for d in v}))
        table["Decision"] = [labelled(d, t) for d, t in zip(table["Decision"], table["Type"])]
        options += sorted(set(table["Decision"]) - set(options) - {""})     # a decision no longer offered, saved before
        table["Decision"] = table["Decision"].replace("", DASH)
        # 02/12/2026: the Comment is chosen: the bank (or MoMo / Other) the payment was paid through; a comment typed
        # before stays a choice of its own row
        channels = followup.paid_through_options()
        comment_options = [""] + channels + sorted({c for c in table["Comment"] if c and c not in channels})
        # 18/11/2026: the table's own icons are hidden; Download and Search are buttons below it
        st.markdown('<style>.st-key-fu_table [data-testid="stElementToolbar"] {display: none;}</style>',
                    unsafe_allow_html=True)
        edited = st.container(key="fu_table").data_editor(
            table.drop(columns="_key"), hide_index=True, width="stretch",
            # 19/11/2026: + the decision list: an unsaved edit made with another list is dropped (never hidden)
            key=f"fu_editor_{period_txt}_{show}_{kinds}_{status}_{pick}_{query}_{'-'.join(types_here)}",
            disabled=[c for c in table.columns if c not in ("Decision", "Comment", "Invoice", "_key")],
            column_config={
                "Amount": st.column_config.NumberColumn("Amount", format="localized"),
                "Value date": st.column_config.DateColumn(          # 17/11/2026: the bank's date (was "Paid on")
                    "Value date", format="DD/MM/YYYY",
                    help="The date the bank received the payment (Ecobank: Request Date)"),
                "Decision": st.column_config.SelectboxColumn(
                    "Decision", options=options, width="medium",
                    help="Pending: Received later · Refunded · Bill payment (IremboPay money paid as a bill "
                         "payment, e.g. at an agent, even if IremboPay does not know the invoice) · "
                         "Confirmed transfer (IremboPay "
                         "money paid by bank transfer, nothing to follow up) · Failed on both sides (failed at the "
                         "bank and in IremboPay: no money received). Paid twice: Refunded · "
                         "Kept / used for another invoice · Bank error reversed. Not a bill payment? (BPR, checked in "
                         "the BPR portal): Confirmed transfer · Bill payment (it then comes back as a pending item). "
                         "— = no decision yet."),
                "Invoice found in": st.column_config.TextColumn(
                    "Invoice found in", help="For an item that had no invoice number: the file it was found in "
                                             "(Add invoices), who added it and when"),
                "Description": st.column_config.TextColumn(
                    "Description", help="The description on the bank statement (BPR: SZ... agent, 20... internet "
                                        "banking)"),
                "Bank reference": st.column_config.TextColumn(
                    "Bank reference", help="The credit's reference on the bank statement: I&M Tran Id · Ecobank Cba "
                                           "Ref No · BOA Ref no · BPR BANK_REFERENCE · BK OurReference"),
                "Channel": st.column_config.TextColumn(
                    "Channel", help="The channel on the bank statement: I&M and BPR from the description · Ecobank "
                                    "Source Channel · BOA from the description · BK Source"),
                "Payment type": st.column_config.TextColumn(
                    "Payment type", help="BPR: agent or internet banking bill payment, branch payment, bank transfer, "
                                         "or a transfer IremboPay does not know"),
                "Comment": st.column_config.SelectboxColumn(
                    "Comment", options=comment_options, width="medium",
                    help="The channel it was paid through: a bank, MoMo or Other. Received later through another "
                         "bank: the Dashboard's Latest figures count it in that bank"),
                "Invoice": st.column_config.TextColumn(
                    "Invoice", help="An item with no invoice: type its invoice number (12 digits, starting with 8), "
                                    "then Save. An invoice added in the follow-up (Invoice found in) can be "
                                    "corrected, or cleared to put the item back in No invoice. An invoice from "
                                    "the report cannot be changed"),
                "IremboPay says": st.column_config.TextColumn("IremboPay says", help="IremboPay checkout, now"),
                "IremboPay amount": st.column_config.TextColumn(
                    "IremboPay amount", help="The invoice's amount in IremboPay's checkout, now. ⚠ = different from the "
                                             "amount or currency the bank received. IremboPay gives it only for an "
                                             "invoice still open: \"not given\" for one paid or expired.")})
        edited["_key"] = table["_key"].values
        changes, bad, typed = {}, [], {}
        for (_, new), (_, old) in zip(edited.iterrows(), table.iterrows()):
            # 02/12/2026: an invoice typed on a row that had none (checked: 12 digits, the first one 8)
            inv, was = str(new["Invoice"] or "").strip(), old["Invoice"]
            if inv != was:
                if was != "(no invoice)" and old["Invoice found in"] and inv in ("", "(no invoice)"):
                    # 08/12/2026: an invoice added in the follow-up, taken back (a mistake): no invoice again
                    typed[new["_key"]] = {"invoice": "", "source": "removed"}
                elif was != "(no invoice)" and not old["Invoice found in"]:
                    bad.append(f"{was}: an invoice from the report cannot be changed")
                elif inv and inv != "(no invoice)":
                    if followup.INVOICE_RE.fullmatch(inv):
                        typed[new["_key"]] = {"invoice": inv, "source": "typed"}
                    else:
                        bad.append(f"{inv}: an invoice number has 12 digits and starts with 8")
            dec, com = str(new["Decision"] or "").replace(DASH, ""), str(new["Comment"] or "")
            dec = re.sub(r" \((pending|paid twice|not a bill payment\?)\)$", "", dec)   # the type's label, when several are listed
            before = decisions.get(new["_key"], {})
            if dec and dec not in followup.DECISIONS[new["Type"]] and not (
                    dec == before.get("decision") and dec in followup.RETIRED.get(new["Type"], [])):
                bad.append(f"{new['Invoice']}: \"{dec}\" is not a choice for a {new['Type'].lower()} item")
            elif dec != before.get("decision", "") or (dec and com != before.get("comment", "")):
                changes[new["_key"]] = {"decision": dec, "comment": com}
        for b in bad:
            st.error(b, icon="⚠️")
        c1, c3, c4, tool_slot, _ = st.columns([1.6, 1, 1, 1.5, 0.9])
        n_ch = len(changes) + len(typed)                 # 02/12/2026: the decisions and the invoices typed
        if c1.button(f"💾 Save {n_ch} change{'s' if n_ch != 1 else ''}", type="primary",
                     key="fu_save", disabled=not n_ch or bool(bad), width="stretch",
                     help="Your decisions are saved only when you click Save. They are shared on Google Drive "
                          "(your own \"Follow-up decisions\" file in Reconciliation Reports): everyone sees the same"):
            try:
                with irembo_loading("Saving on Google Drive…"):
                    if changes:
                        state.fu_decisions = followup.save_decisions(client, root, changes, current_user(),
                                                                     current_user_name())
                    if typed:
                        state.fu_found = followup.save_found(client, root, typed, current_user(), current_user_name())
                    state.fu_names = {**(state.get("fu_names") or {}), current_user(): current_user_name()}
                state.toast = f"{n_ch} follow-up change{'s' if n_ch != 1 else ''} saved"
                st.rerun()
            except DriveError as err:
                st.error(str(err), icon="⚠️")
        # the Excel in the success rate's style (dashboard_view.ranked_xlsx), in the table's order, without a rank
        sheet = edited.drop(columns="_key").assign(Decision=lambda d: d["Decision"].replace(DASH, ""))
        view = " · ".join(v for v in (show, kinds if kinds != "All" else "", status if status != "All" else "",
                                      engine.bank_name(pick) if pick != "All" else "All banks",
                                      f"search “{query}”" if query else "") if v)
        out = dashboard_view.ranked_xlsx(sheet, f"Follow-up · {period_txt}",
                                         f"{view} · {len(sheet):,} items · made {pd.Timestamp.now():%d/%m/%Y %H:%M}",
                                         None, "Follow-up", rank=False)
        c3.download_button("Download", out, icon=":material/download:", width="stretch", key="fu_download",
                           file_name=f"Follow-up {period_txt} {pd.Timestamp.now():%Y-%m-%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           help="The rows shown, as an Excel file")
        with c4.popover("Search", icon=":material/search:", width="stretch", help="Show only the rows holding a text"):
            st.text_input("Search", key="fu_search", placeholder="Invoice, bank reference, merchant, amount…",
                          label_visibility="collapsed")

    # 26/11/2026: the pending items with no invoice number (every period): a sheet to ask BPR for their invoices, and
    # a file that gives them one (that sheet filled in, a statement with an invoice list, an IremboPay export).
    # 27/11/2026: both in one "No invoice" menu next to Search, no longer under the page
    # 02/12/2026: the menu and the sheet follow the period and the bank chosen ("All" for every period); a file
    # added still gives an invoice to any period's payment
    lost = followup.no_invoice([i for i in items if pick == "All" or i["bank"] == pick], decisions)
    lost_all = followup.no_invoice(all_items, decisions)

    @st.dialog("Add invoices from a file", width="medium")
    def add_invoices():
        st.caption(f"{len(lost_all):,} pending payment{'s' if len(lost_all) != 1 else ''} (every period) have no "
                   "invoice number. Upload the "
                   "sheet BPR sent back, a statement with an invoice list on another sheet, or an IremboPay export: "
                   "each row with one invoice number and the payment's bank reference or description gives it that "
                   "invoice. IremboPay is then checked as for any pending invoice.")
        up = st.file_uploader("File", type=["xlsx", "xls", "csv"], key="fu_inv_file", label_visibility="collapsed")
        if up is not None:
            try:
                found = followup.find_invoices(all_items, decisions, followup.read_list(up.getvalue(), up.name),
                                               up.name)
            except Exception as err:
                st.error(friendly_error(err, "Reading this file"), icon="⚠️")
                found = {}
            st.caption(f"Found in this file: **{len(found):,}** of the {len(lost_all):,} payments with no invoice "
                       "number.")
            if found and st.button(f"Save {len(found):,} invoice{'s' if len(found) != 1 else ''}", type="primary",
                                   key="fu_inv_save", help="Shared on Google Drive, like the decisions"):
                try:
                    # 02/12/2026: a spinner in the pop-up itself (the page's loader cannot be drawn from a pop-up)
                    with st.spinner("Saving on Google Drive…"):
                        state.fu_found = followup.save_found(client, root, found, current_user(),
                                                             current_user_name())
                    state.toast = f"{len(found):,} invoice{'s' if len(found) != 1 else ''} added"
                    st.rerun()
                except DriveError as err:
                    st.error(str(err), icon="⚠️")

    lost_keys = {i["key"] for i in lost}            # 27/11/2026: only when the table lists one of them
    if lost and tool_slot is not None and any(i["key"] in lost_keys for i in rows):
        # a small menu (two entries, each with one line under it); the upload opens in its own window
        st.html("""<style>
.st-key-fu_noinv_menu{gap:2px;min-width:250px;max-width:290px}
.st-key-fu_noinv_menu button{justify-content:flex-start;padding:6px 8px;border-radius:7px;width:100%}
.st-key-fu_noinv_menu button:hover{background:#EEF4F3}
.st-key-fu_noinv_menu button p{font-size:14px;font-weight:600;color:#123239}
.st-key-fu_noinv_menu [data-testid="stCaptionContainer"]{margin:-6px 0 6px 34px}
.st-key-fu_noinv_menu [data-testid="stCaptionContainer"] p{font-size:12px}
</style>""")
        ask = followup.to_ask(lost, decisions, "BPR")
        with tool_slot.popover(f"No invoice ({len(lost):,})", icon=":material/receipt_long:", width="stretch",
                               help=f"Pending payments with no invoice number ({period_txt} · "
                                    f"{engine.bank_name(pick) if pick != 'All' else 'all banks'}): IremboPay cannot be "
                                    "checked for them until they get one"):
            with st.container(key="fu_noinv_menu"):
                if ask:
                    sheet = pd.DataFrame([{"Bank reference": i["reference"], "Description": i.get("description", ""),
                                           "Amount": i["amount"], "Currency": i["currency"],
                                           "Value date": i["paid_on"].date() if i["paid_on"] is not None else None,
                                           "Invoice number": ""} for i in ask])
                    st.download_button(
                        f"Sheet to ask BPR ({len(ask):,})", dashboard_view.ranked_xlsx(
                            sheet, "BPR bill payments with no invoice number",
                            f"{len(ask):,} credits · please fill in the invoice number · {pd.Timestamp.now():%d/%m/%Y}",
                            None, "Invoices", rank=False),
                        icon=":material/download:", type="tertiary", key="fu_ask_bpr",
                        file_name=f"BPR invoices to find {pd.Timestamp.now():%Y-%m-%d}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    st.caption(f"{len(ask):,} bill payment{'s' if len(ask) != 1 else ''} · Excel to send to BPR")
                if st.button("Add invoices from a file", icon=":material/upload:", type="tertiary", key="fu_add_inv"):
                    add_invoices()
                st.caption("The sheet BPR sent back, a statement…")
        # room under the toolbar, so the menu opens downwards (it opens upwards when the page ends just below it)
        st.html('<div style="height:190px"></div>')
    # 18/11/2026: no Slack follow-up reminder on this page any more


# =====================================================================================================================
# 7c. CARD PAYMENTS (25/11/2026): IremboPay's card payments against the gateways' exports (CyberSource, MPGS), not the
#     bank statement: successful, failed with the error in plain words, and what does not match (services/cards.py)
# =====================================================================================================================
def cards_page():
    st.markdown('<div class="dash-sub">IremboPay\'s card payments against the gateways\' own statements '
                '(<b>CyberSource</b> Transaction Search / Secure Acceptance, <b>MPGS</b>) · linked by the invoice '
                'number · Kigali time</div>', unsafe_allow_html=True)
    u1, u2 = st.columns(2)
    pay_up = u1.file_uploader("IremboPay card payments (.csv)", type=["csv"], accept_multiple_files=True,
                              key="cards_pay", help="The usual IremboPay export (invoice_number, amount, paid_at, "
                                                    "provider_reference, transaction_status …)")
    gw_up = u2.file_uploader("Gateway exports: CyberSource / MPGS (.csv)", type=["csv"], accept_multiple_files=True,
                             key="cards_gw", help="Several files at once; each is recognised by its column titles")
    if not pay_up or not gw_up:
        st.markdown('<div class="rh-empty">💳 Add the IremboPay card export and at least one gateway export.</div>',
                    unsafe_allow_html=True)
        return
    try:
        pay_raw = [pd.read_csv(f, dtype=str) for f in pay_up]
        pay = cards.read_irembopay(pd.concat(pay_raw).drop_duplicates())
        gw, bad, gw_raw = [], [], []
        for f in gw_up:
            df = pd.read_csv(f, dtype=str)
            (gw.append(cards.read_gateway(df)) if cards.kind_of(df) else bad.append(f.name))
            gw_raw.append(df)
        if bad:
            st.warning("Not a CyberSource or MPGS export, left out: " + ", ".join(bad), icon="⚠️")
        if not gw:
            return
        gw = pd.concat(gw).drop_duplicates(["account", "reference", "status", "time"])
    except Exception as err:                     # every error in plain words, never a crash
        st.error(friendly_error(err, "Reading the card files"), icon="⚠️")
        return
    accounts = sorted(gw.account.dropna().unique())
    first, last = gw.time.min().date(), gw.time.max().date()
    f1, f2, f3 = st.columns([1, 1, 2.4], vertical_alignment="bottom")
    a = f1.date_input("From", value=first, format="DD/MM/YYYY", key="cards_from")
    b = f2.date_input("To", value=last, format="DD/MM/YYYY", key="cards_to")
    pick = f3.multiselect("Gateway accounts", accounts, default=accounts, key="cards_accounts",
                          help="bokc00052 / bokc00053 = BK CyberSource · BOK000181 / BOK000182 = BK MPGS")
    if not pick or a > b:
        st.caption("Choose at least one account and a From date before the To date.")
        return
    res = cards.reconcile(pay, gw, a, b, accounts=pick)
    c0, c1, c2, c3, c4 = st.columns(5)
    c0.metric("Successful", f"{res['successful']:,}", help=cards._money(res["successful_amounts"]), border=True)
    c1.metric("Failed on the gateway", f"{res['failed']:,}", border=True,
              help=" · ".join(f"{k}: {n:,}" for k, n in res["afterwards"].items())
              + f" · {res['failed_tries']:,} failed tries in all, including the invoices paid on a later try")
    c2.metric("Need checking", f"{res['issues']:,}", border=True,
              help="Charged but not paid in IremboPay · paid in IremboPay but not charged · different amount")
    c3.metric("Charged then reversed", f"{len(res['frames']['Charged then reversed']):,}", border=True)
    # 30/11/2026: an invoice charged twice by the card gateway: the extra charge is to refund
    c4.metric("Charged more than once", f"{res.get('charged_twice', 0):,}", border=True,
              help="To refund: " + cards._money(res.get("to_refund", {})))
    first_t, last_t = res["covered"]
    i_first, i_last = res["irembopay_covers"]
    st.caption(f"Successful amount: {cards._money(res['successful_amounts'])} · the gateway files cover "
               f"{first_t:%d/%m/%Y %H:%M} – {last_t:%d/%m/%Y %H:%M}"
               + (f" · the IremboPay file {i_first:%d/%m/%Y %H:%M} – {i_last:%d/%m/%Y %H:%M} (compared only "
                  "where both reach)" if i_last is not None else ""))
    d1, d2 = st.columns([1, 3], vertical_alignment="top")
    d1.download_button("⬇ Excel report", data=cards.excel_bytes(res, sources=cards.source_sheets(pay_raw, gw_raw)),
                       mime=XLSX_MIME, type="primary", width="stretch",
                       file_name=f"Card payments {'-'.join(pick)} {a:%d-%m-%Y} to {b:%d-%m-%Y}.xlsx")
    with d2.expander("Summary for Slack (copy)"):
        st.code(cards.slack_text(res), language=None)
    names = ["Successful", "Failed", "Failed tries", "Charged, not paid in IremboPay", "Paid in IremboPay, not charged",
             "Different amount", "Charged then reversed", cards.CHARGED_TWICE]
    labels = [f"{n} ({len(res['frames'][n]):,})" for n in names] + ["Per merchant"]
    tabs = st.tabs(labels)
    for tab, name in zip(tabs, names):
        with tab:
            if name == "Failed" and len(res["errors"]):
                st.dataframe(res["errors"].rename("Failed invoices").rename_axis("Error").reset_index(),
                             hide_index=True, width="content")
            if name == "Failed tries" and len(res["frames"][name]):     # 30/11/2026: why cards are declined
                st.caption("Why cards are declined, most frequent first (every failed try)")
                st.dataframe(cards.decline_reasons(res), hide_index=True, width="content",
                             column_config={"%": st.column_config.NumberColumn(format="percent")})
            if name == cards.CHARGED_TWICE and len(res["frames"][name]):
                st.caption("Each charge of an invoice charged more than once. The one IremboPay recorded is kept; "
                           "the others are to refund: " + cards._money(res.get("to_refund", {})))
            st.dataframe(res["frames"][name], hide_index=True, width="stretch")
    with tabs[-1]:                                                       # 30/11/2026: successful payments per merchant
        st.dataframe(cards.merchant_table(res), hide_index=True, width="stretch",
                     column_config={"%": st.column_config.NumberColumn(format="percent")})


if PAGE == "cards":
    cards_page()
    page_done()
    st.stop()


if PAGE == "followup":
    followup_page()
    page_done()
    st.stop()


if PAGE == "dashboard":
    dashboard_page()
    page_done()
    st.stop()                                   # the steps are hidden while the dashboard is open


# =====================================================================================================================
# 8b. REPORT HISTORY (side panel "Report History"): reports on Google Drive first, older ones on this computer
#     Only names are listed; a report is downloaded only when "View" or "Get file" is clicked.
# =====================================================================================================================
if PAGE == "reports":
    t1, t2, t3 = st.columns([1.35, 2.6, .9], vertical_alignment="center")
    if t1.button("→  Go to the reconciliation", key="history_back", width="stretch"):
        state.history_file = None                           # a fetched file leaves memory
        st.switch_page(PAGES["reconciliation"])
    source = t2.segmented_control("Source", ["☁ Google Drive", "💻 This computer (older)"], default="☁ Google Drive",
                                  key="history_source", label_visibility="collapsed") or "☁ Google Drive"
    on_drive = source.startswith("☁")
    client, problem, index = None, "", None
    if on_drive:
        if t3.button("🔄 Refresh", key="history_refresh", width="stretch", help="List Google Drive again"):
            forget_listings()
        client, problem = drive_client()
        root = config.load().reports_root_folder_id
        if client is None or not root:
            problem = problem or "No reports folder is set (reports_root_folder_id in drive_settings.toml)."
        else:
            cached = state.get("history_index")
            if not cached or cached[0] != root:
                try:
                    with irembo_loading("Reading the reports on Google Drive…", "Reconciliation Reports"):
                        state.history_index = (root, list_reports(client, root))
                        state.history_index_at = pd.Timestamp.now()
                except DriveError as err:
                    problem, state.history_index = str(err), None
            if state.get("history_index"):
                index = state.history_index[1]
    else:
        local = report_history.local_records(BASE_DIR, None)
        index = report_history.DriveIndex(local, [], sorted({r.folder for r in local}))

    # ---- header: where this is, and what is in it
    if on_drive:
        crumb, title = "My Drive › Bank Reconciliation › <b>Reconciliation Reports</b>", "📁 Reconciliation Reports"
    else:
        crumb, title = "This computer › Bank Reconciliation › <b>output</b>", "💻 Older reports on this computer"
    subtitle = ("Reconciliation reports saved on Google Drive" if on_drive
                else "Reports made before Google Drive was used. Listed only: they are not copied anywhere.")
    st.markdown(f'<div class="rh-head"><div class="rh-crumb">{crumb}</div><div class="rh-title">{title}</div>'
                f'<div class="rh-sub">{subtitle}</div></div>', unsafe_allow_html=True)

    if problem:
        st.markdown(f'<div class="rh-empty">☁️ {_esc(problem)}</div>', unsafe_allow_html=True)
    elif index is not None:
        # ---- three stat cards: how many reports, how many banks, the latest save
        n_reports = len({(r.folder, r.stem) for r in index.records})
        n_banks = len({r.bank for r in index.records})
        times = [t for t in ((local_time(r.modified) if on_drive else r.modified) for r in index.records)
                 if pd.notna(t)]
        latest = max(times) if times else None
        k = st.columns(3)
        for col, (label, value, sub, small) in zip(k, (
                ("Total reports", f"{n_reports:,}", "Available", False),
                ("Banks", f"{n_banks:,}", "With reports", False),
                ("Latest save", f"{latest:%d %b}" if latest is not None else "–",
                 f"{latest:%Y}" if latest is not None else "Nothing saved yet", True))):
            with col.container(border=True):
                st.markdown(f'<div class="rh-k-label">{label}</div>'
                            f'<div class="rh-k-value{" small" if small else ""}">{value}</div>'
                            f'<div class="rh-k-sub">{sub}</div>', unsafe_allow_html=True)

        # ---- Find a report: bank and month come from the report names, wherever the files are
        with st.container(border=True):
            st.markdown('<div class="rh-sec-title">Find a report</div>', unsafe_allow_html=True)
            query = st.text_input("Search", placeholder="Search by bank, month or filename", icon=":material/search:",
                                  label_visibility="collapsed", key=f"history_query_{on_drive}")
            banks_found = sorted({r.bank for r in index.records})
            f1, f2 = st.columns(2)
            h_bank = f1.selectbox("Bank", ["All"] + banks_found, key=f"history_bank_{on_drive}",
                                  label_visibility="collapsed",
                                  format_func=lambda c: "All banks" if c == "All" else
                                  (engine.BANKS[c].FULL_NAME if c in engine.BANKS else c))
            months = sorted({r.month for r in index.records if h_bank == "All" or r.bank == h_bank}, reverse=True)
            h_month = f2.selectbox("Month", ["All"] + months, key=f"history_month_{on_drive}",
                                   label_visibility="collapsed",
                                   format_func=lambda m: "All months" if m == "All"
                                   else f"{pd.Timestamp(m + '-01'):%B %Y}")
        q = query.strip().lower()
        bank_words = {r.bank: f"{engine.bank_name(r.bank)} {engine.BANKS[r.bank].FULL_NAME}" if r.bank in engine.BANKS
                      else r.bank for r in index.records}           # 'I&M' finds the I&M reports too
        records = [r for r in report_history.filter_records(index.records, None if h_bank == "All" else h_bank,
                                                            None if h_month == "All" else h_month)
                   if not q or q in f"{r.title} {r.name} {r.kind} {r.folder} {_period_text(r)} "
                                    f"{bank_words.get(r.bank, '')}".lower()]

        # ---- Saved reports: one row per report
        with st.container(border=True):
            n = len({(r.folder, r.stem) for r in records})
            st.markdown(f'<div class="rh-sec"><span class="rh-sec-title">Saved reports</span>'
                        f'<span class="rh-count">{n} result{"" if n == 1 else "s"}</span></div>',
                        unsafe_allow_html=True)
            st.divider()
            if not index.records:
                st.markdown('<div class="rh-empty">🗂 No report here yet.<br>Reports saved with <b>☁ Save to '
                            'Google Drive</b> appear here, by bank and month.</div>' if on_drive else
                            '<div class="rh-empty">🗂 No older report on this computer.</div>', unsafe_allow_html=True)
            elif not records:
                st.markdown('<div class="rh-empty">🔎 No report matches your search.</div>', unsafe_allow_html=True)
            elif n > 2:                         # more than 2 reports: two are shown, the others by scrolling
                with st.container(height=470, border=False, key="rh_scroll"):
                    history_list(records, client, on_drive)
            else:
                history_list(records, client, on_drive)
    page_done()
    st.stop()                                   # the steps are hidden while Report History is open


def drive_panel():
    """Settings page: Google Drive (who it is used as, sign in / out, test connection, upload test)."""
    drive_cfg = config.load()
    if drive_cfg.problems():
        st.caption("Not set up: " + " ".join(drive_cfg.problems()))
        st.caption("See *Google Drive setup* in README.md.")
    else:
        client, problem = drive_client()
        # ---- who Drive is used as: your Google account (OAuth, default) or the service account (fallback)
        if client is not None:
            if not state.get("drive_email"):
                try:
                    state.drive_email = client.account_email()
                except DriveError as err:
                    st.caption(f"❌ {err}")
            st.caption(("Signed in as " if drive_cfg.is_oauth else "Service account: ")
                       + f"**{state.get('drive_email') or '?'}**")
        elif drive_cfg.is_oauth:
            st.caption(problem)
        else:
            st.caption(f"❌ {problem}")
        if drive_cfg.is_oauth and drive_cfg.sign_in_from_env:
            st.caption("The sign-in comes from the .env file: it is changed there, not here.")
        elif drive_cfg.is_oauth:
            if client is None and st.button("Sign in with Google", type="primary", width="stretch",
                                            key="drive_sign_in"):
                try:
                    with irembo_loading("Waiting for the Google sign-in in your browser (up to 5 minutes)…"):
                        email = google_drive.sign_in(drive_cfg)
                    state.drive_key, state.drive_email, state.drive_checks = None, email, []
                    state.toast = f"Signed in to Google Drive as {email}"
                    st.rerun()
                except DriveError as err:
                    st.error(str(err), icon="⚠️")
            if client is not None and st.button("Sign out", width="stretch", key="drive_sign_out"):
                google_drive.sign_out(drive_cfg)
                state.drive, state.drive_key, state.drive_email, state.drive_checks = None, None, None, []
                state.toast = "Signed out of Google Drive"
                st.rerun()
        if client is not None:
            t1, t2 = st.columns(2)
            if t1.button("Test connection", width="stretch", key="drive_test"):
                checks = []
                for folder_id, label, write in ((drive_cfg.reports_root_folder_id, "Reports folder", True),
                                                (drive_cfg.irembopay_folder_id, "IremboPay folder", False)):
                    if folder_id:
                        checks += client.check_access(folder_id, label, write).lines
                    else:
                        checks.append((False, f"{label}: no folder ID set"))
                state.drive_checks = checks
            if t2.button("Upload test", width="stretch", key="drive_upload_test",
                         disabled=not drive_cfg.reports_root_folder_id,
                         help="Uploads a small test file to the reports folder, checks it, reads it back and "
                              "moves only that file to the bin. Reports are never touched."):
                with irembo_loading("Testing an upload to Google Drive…"):
                    state.drive_checks = client.upload_test(drive_cfg.reports_root_folder_id).lines
        for ok, text in state.get("drive_checks", []):
            st.caption(f"{'✅' if ok else '❌'} {text}")
        if state.get("drive_checks") and st.button("✖ Clear", width="stretch", key="drive_clear_checks"):
            state.drive_checks = []                     # hide the results of the last test
            st.rerun()


def slack_panel():
    """Settings page: the Slack webhook (save, send a test, remove)."""
    # the webhook of the channel the report messages go to; kept on this computer only, never shown in full
    hook = slack.load_webhook()
    if hook:
        st.caption(f"✅ Messages go to **{slack.masked(hook)}**")
    if slack.from_env():                        # 18/12/2026: Docker's .env holds it
        st.caption("The webhook comes from the .env file: it is changed there, not here." if hook else
                   "❌ BANK_RECON_SLACK_WEBHOOK in the .env file is not a Slack webhook URL.")
    elif not hook:
        st.caption("Not set up: paste the Incoming Webhook URL of the Slack channel. It is kept on this "
                   "computer only (outside the project folder) and is never shown again.")
    new_hook = "" if slack.from_env() else st.text_input(
        "Replace the webhook URL" if hook else "Slack webhook URL", type="password", key="slack_settings_url",
        placeholder="https://hooks.slack.com/services/…")
    if not slack.from_env() and st.button("Save webhook", type="primary", width="stretch", key="slack_settings_save",
                                          disabled=not new_hook):
        try:
            slack.save_webhook(new_hook)
            state.slack_checks = []
            state.toast = "Slack webhook saved"
            st.rerun()
        except slack.SlackError as err:
            st.error(str(err), icon="⚠️")
    if hook:
        s1, s2 = st.columns(2)
        if s1.button("Send test", width="stretch", key="slack_settings_test",
                     help="Posts a short test message to the channel"):
            try:
                with irembo_loading("Sending a test message…"):
                    slack.send("✅ Test message from the Bank Reconciliation app: the webhook works.", hook)
                state.slack_checks = [(True, "Test message sent: check the channel.")]
            except slack.SlackError as err:
                state.slack_checks = [(False, str(err))]
        if not slack.from_env() and s2.button("Remove", width="stretch", key="slack_settings_remove",
                     help="Forget this webhook (messages cannot be sent until a new one is saved)"):
            state.slack_confirm_remove = True
        if state.get("slack_confirm_remove"):
            st.warning("Remove the Slack webhook from this computer?", icon="⚠️")
            y, n = st.columns(2)
            if y.button("Yes, remove", type="primary", width="stretch", key="slack_remove_yes"):
                slack.remove_webhook()
                state.slack_confirm_remove, state.slack_checks = False, []
                state.toast = "Slack webhook removed"
                st.rerun()
            if n.button("Cancel", width="stretch", key="slack_remove_no"):
                state.slack_confirm_remove = False
                st.rerun()
    for ok, text in state.get("slack_checks", []):
        st.caption(f"{'✅' if ok else '❌'} {text}")


# =====================================================================================================================
# 8d. BANK MANAGEMENT: the banks' business settings (editable by editors and administrators, kept in
#     app_settings.json) and their technical settings (read only, administrators only: they are in banks/<bank>.py)
# 8e. SETTINGS: the targets, who may change settings, Google Drive, Slack
# =====================================================================================================================
def access_line(user: str, role: str):
    """Who is using the app and what they may do here."""
    if not user:
        st.info("Sign in to Google Drive (Settings → Google Drive) to change settings. Until then they can only be "
                "viewed.", icon=":material/lock:")
    else:
        what = {"admin": "can change every setting and see the technical settings",
                "editor": "can change the targets and the SLA days",
                "viewer": "can view the settings (ask an administrator to make you an editor)"}[role]
        st.caption(f"Signed in as **{user}** · {app_settings.ROLES[role]}: {what}.")


def history_table(match=None):
    """The changes recorded in app_settings.json (newest first), optionally only those whose name contains `match`."""
    rows = [h for h in reversed(SETTINGS["history"]) if match is None or match in h["what"]]
    if rows:
        st.dataframe(pd.DataFrame(rows).rename(columns={"at": "When", "by": "Who", "what": "Setting",
                                                        "before": "Before", "after": "After"}),
                     hide_index=True, width="stretch", height=min(38 + 35 * len(rows), 280))
    else:
        st.caption("No change recorded yet.")


def bank_management_page():
    user = current_user()
    role = app_settings.role(user, SETTINGS)
    access_line(user, role)
    tabs = st.tabs([engine.BANKS[c].FULL_NAME for c in engine.BANKS])
    for tab, (code, b) in zip(tabs, engine.BANKS.items()):
        with tab:
            # ---- business settings: changed in the app, without changing the code
            with st.container(border=True):
                st.markdown('<div class="card-title">Business settings</div>', unsafe_allow_html=True)
                day_col = b.COLUMNS["payment_date"]
                if engine.option(b, "SLA_DAYS_SETTING", True):
                    now_days = app_settings.sla_days(SETTINGS, b)
                    unit = app_settings.sla_unit(b)
                    new_days = st.number_input(f"SLA: {unit} allowed between the bank {day_col} and IremboPay paid_at",
                                               0, app_settings.sla_max(b), now_days, key=f"bm_sla_{code}",
                                               disabled=not app_settings.can_edit(role),
                                               help=(f"0 = paid_at must be on the same day as the bank {day_col}. "
                                                     if unit == "days" else
                                                     f"Counted in whole minutes: 1 = paid_at in the same minute as the "
                                                     f"bank {day_col} or the next one; more = SLA violated. ")
                                                    + "Used by every reconciliation of this bank from now on.")
                    if app_settings.can_edit(role) and st.button("Save", type="primary", key=f"bm_save_{code}",
                                                                  disabled=new_days == now_days):
                        try:
                            app_settings.set_sla_days(b, new_days, user)
                            state.toast = f"{b.NAME}: SLA {unit} saved ({new_days})"
                            st.rerun()
                        except app_settings.SettingsError as err:
                            st.error(str(err), icon="⚠️")
                else:
                    st.caption(f"SLA rule of {b.NAME}: the bank {day_col} and IremboPay paid_at must be in the same "
                               "minute. It is part of the bank's rules (no days to set).")
                st.markdown("**Changes**")
                history_table(f"{b.NAME}:")
            # ---- technical settings: in the code, changed by a developer
            with st.container(border=True):
                st.markdown('<div class="card-title">Technical settings</div>', unsafe_allow_html=True)
                if role != "admin":
                    st.caption("Restricted to administrators: statement formats, columns and matching rules are part "
                               "of the code and are changed by a developer.")
                    continue
                st.caption(f"Read only: they are in reconciliation_app/banks/{b.__name__.rsplit('.', 1)[-1]}.py and "
                           "are changed by a developer (a change of rule is planned and approved first).")
                options = ["MONDAY_AFTER_WEEKEND", "DAY_BEFORE_CURRENCIES", "ONE_FILE_PER_CURRENCY",
                           "MISSING_DAYS_BLOCK", "ACCEPT_EARLIER_DAYS", "REVERSE_CHECK", "PAYMENT_FILE_TYPES",
                           "SLA_DAYS_SETTING", "SLA_DIFF_COLUMN", "DUPLICATE_KEY"]
                rows = [("Code", b.CODE), ("Name", b.FULL_NAME), ("IremboPay payment_provider", b.PROVIDER),
                        ("Currencies", ", ".join(b.CURRENCIES)), ("Statement file types", ", ".join(b.FILE_TYPES)),
                        ("Statement sheet in the report", b.STATEMENT_SHEET),
                        ("Paid statuses", ", ".join(sorted(b.COMPLETED_STATUSES))),
                        ("Pending statuses", ", ".join(sorted(b.PENDING_STATUSES)))]
                rows += [(f"Column: {k}", str(v)) for k, v in b.COLUMNS.items()]
                rows += [(f"Option: {k}", str(getattr(b, k))) for k in options if hasattr(b, k)]
                st.dataframe(pd.DataFrame(rows, columns=["Setting", "Value"]), hide_index=True, width="stretch",
                             height=min(38 + 35 * len(rows), 520))
                doc = (b.__doc__ or "").strip()
                if doc:
                    with st.expander("How this bank's statement is read and matched"):
                        st.code(doc, language=None, wrap_lines=True)


def settings_page():
    user = current_user()
    role = app_settings.role(user, SETTINGS)
    access_line(user, role)
    # ---- targets: the Dashboard and the Slack message compare the actual figures with them
    with st.container(border=True):
        st.markdown('<div class="card-title">🎯 Targets</div>', unsafe_allow_html=True)
        st.caption("The Dashboard colours each figure against these targets (green reached, red missed), and the "
                   "Slack message uses them for its 🟢 / 🔴.")
        t = SETTINGS["targets"]
        c1, c2 = st.columns(2)
        receipt = c1.number_input("Notifications received (%)", 50.0, 100.0, round(t["receipt"] * 100, 2), 0.1,
                                  key="set_t_receipt", disabled=not app_settings.can_edit(role),
                                  help="Received by Irembo / payments processed must be at least this")
        ontime = c2.number_input("Payments on time (SLA) (%)", 50.0, 100.0, round(t["ontime"] * 100, 2), 0.5,
                                 key="set_t_ontime", disabled=not app_settings.can_edit(role),
                                 help="(Payments processed - SLA violated) / payments processed must be at least this")
        changed = round(receipt / 100, 6) != round(t["receipt"], 6) or round(ontime / 100, 6) != round(t["ontime"], 6)
        if app_settings.can_edit(role) and st.button("Save targets", type="primary", key="set_t_save",
                                                     disabled=not changed):
            try:
                app_settings.set_targets(receipt / 100, ontime / 100, user)
                state.toast = "Targets saved"
                st.rerun()
            except app_settings.SettingsError as err:
                st.error(str(err), icon="⚠️")
        st.markdown("**Changes**")
        history_table("Target")
    # ---- public holidays: a payment made on a weekend or a holiday is posted on the next working day
    with st.container(border=True):
        st.markdown('<div class="card-title">📅 Public holidays</div>', unsafe_allow_html=True)
        st.caption("A payment made on a weekend or a public holiday is posted on the next working day. When a period "
                   "ends on one, step 3 asks for the statement of the next working day (I&M), e.g. a week ending "
                   "Sunday 05/04 needs Wednesday 08/04 (Easter Monday 06/04 and 07/04 are holidays). Easter and the Eid dates "
                   "change every year: "
                   "check them.")
        hol = pd.DataFrame(SETTINGS["holidays"] or [], columns=["date", "name"])
        hol["date"] = pd.to_datetime(hol["date"], errors="coerce")
        edited = st.data_editor(hol, key="set_holidays", hide_index=True, width="stretch",
                                num_rows="dynamic" if app_settings.can_edit(role) else "fixed",
                                disabled=not app_settings.can_edit(role),
                                column_config={"date": st.column_config.DateColumn("Date", format="DD/MM/YYYY",
                                                                                   required=True),
                                               "name": st.column_config.TextColumn("Holiday", width="large")})
        rows = [{"date": f"{d:%Y-%m-%d}" if pd.notna(d) else "", "name": n or ""}
                for d, n in zip(pd.to_datetime(edited["date"], errors="coerce"), edited["name"])]
        changed = app_settings._clean_holidays(rows) != SETTINGS["holidays"]
        if app_settings.can_edit(role) and st.button("Save holidays", type="primary", key="set_holidays_save",
                                                     disabled=not changed):
            try:
                app_settings.set_holidays(rows, user)
                state.toast = "Public holidays saved"
                st.rerun()
            except app_settings.SettingsError as err:
                st.error(str(err), icon="⚠️")
        st.markdown("**Changes**")
        history_table("Public holidays")
    # ---- follow-up: the reports followed up and the days before an open item is overdue
    with st.container(border=True):
        st.markdown('<div class="card-title">📋 Follow-up</div>', unsafe_allow_html=True)
        # 28/10/2026: no "Follow the reports from" date any more - the period is chosen on the Follow-up page
        st.caption("An item still open after this many days is overdue (red, and in the reminder). The period is "
                   "chosen on the Follow-up page.")
        fu = SETTINGS["followup"]
        c1, _ = st.columns(2)
        fu_days = c1.number_input("Overdue after (days)", 1, 90, int(fu["days"]), key="set_fu_days",
                                  disabled=not app_settings.can_edit(role))
        changed = int(fu_days) != int(fu["days"])
        if app_settings.can_edit(role) and st.button("Save follow-up", type="primary", key="set_fu_save",
                                                     disabled=not changed):
            try:
                app_settings.set_followup(fu["from"], int(fu_days), user)
                state.toast = "Follow-up settings saved"
                st.rerun()
            except app_settings.SettingsError as err:
                st.error(str(err), icon="⚠️")
        st.markdown("**Changes**")
        history_table("Follow-up")
    # ---- 18/11/2026: who keeps each bank's dashboard summary file on Drive (read-only: in the code, the same for all)
    with st.container(border=True):
        st.markdown('<div class="card-title">🗂 Dashboard summary files</div>', unsafe_allow_html=True)
        st.caption("Each bank has one summary file on Google Drive (in its folder) that makes the Dashboard fast. Only "
                   "the person who keeps it updates it; the others' apps read it. This list is in the code "
                   "(services/report_summary.py, KEEPERS), so everyone's app follows the same one: to change it, "
                   "ask a developer.")
        me = (user or "").lower()
        st.dataframe(pd.DataFrame([{"Bank": engine.bank_name(code), "Summary file": report_summary.bank_name(code),
                                    "Kept by": who + (" (you)" if who.lower() == me else "")}
                                   for code, who in report_summary.KEEPERS.items()]),
                     hide_index=True, width="stretch")
    # ---- who may change settings
    with st.container(border=True):
        st.markdown('<div class="card-title">👥 Access</div>', unsafe_allow_html=True)
        admins = sorted(app_settings.admins())
        st.markdown("**Administrators** (set up on this computer in drive_settings.toml, [access] admins): "
                    + (", ".join(admins) if admins else "none yet"))
        editors = SETTINGS["editors"]
        if role == "admin":
            text = st.text_area("Editors (one Google account per line)", "\n".join(editors), key="set_editors",
                                help="They can change the targets, the SLA days and the public holidays")
            new = [e for e in text.replace(",", "\n").splitlines() if e.strip()]
            if st.button("Save editors", type="primary", key="set_editors_save",
                         disabled=sorted(e.strip().lower() for e in new) == editors):
                try:
                    app_settings.set_editors(new, user)
                    state.toast = "Editors saved"
                    st.rerun()
                except app_settings.SettingsError as err:
                    st.error(str(err), icon="⚠️")
        else:
            st.markdown("**Editors**: " + (", ".join(editors) if editors else "none"))
        history_table("Editors")
    # ---- integrations (the same as in the side panel before)
    with st.container(border=True):
        st.markdown('<div class="card-title">☁ Google Drive</div>', unsafe_allow_html=True)
        drive_panel()
    with st.container(border=True):
        st.markdown('<div class="card-title">💬 Slack</div>', unsafe_allow_html=True)
        slack_panel()


if PAGE == "banks":
    bank_management_page()
    page_done()
    st.stop()
if PAGE == "settings":
    settings_page()
    page_done()
    st.stop()


# ---- step 5, every bank: the IremboPay checkout check (integrations/irembopay_checkout.py)
CHECKOUT_BANKS = set(engine.BANKS)           # the banks whose not-found invoices are looked up on IremboPay: all
CHECK_COL = "IremboPay check"
CREDITED_AGAIN = "Invoice credited again"    # start of the review reason of an extra credit (banks/bpr.py)
SELECT = "☑"                                 # the tick column of an exceptions table (to fill rows at once)


def fill_bar(part: pd.DataFrame, key: str):
    """27/10/2026: "Fill [Report table] for [rows] [Comment] [Apply to N rows] [Undo]" above an exceptions table.
    The rows: the ones still empty, the ones ticked, all, or by what IremboPay's check said. A fill sets the Report
    table, Reviewed = Yes and the comment; it changes nothing until "Save decisions". Edits already made by hand in the
    table are kept (they are folded in before the table is drawn again). Returns (the rows with the fills, the
    table's widget key)."""
    import copy
    fills = state.setdefault(f"{key}_fills", {})              # {row: {column: value}}: fills + hand edits kept
    ver = state.get(f"{key}_ver", 0)
    ekey_v = f"{key}_v{ver}"
    part = part.copy()
    for idx, ch in fills.items():
        for c, v in ch.items():
            if idx in part.index and c in part:
                part.at[idx, c] = v

    def by_hand() -> dict:                                     # the table's own edits since it was last drawn
        rows = (state.get(ekey_v) or {}).get("edited_rows", {}) if isinstance(state.get(ekey_v), dict) else {}
        return {part.index[int(i)]: ch for i, ch in rows.items() if int(i) < len(part)}
    now = part.copy()
    ticked = []
    for idx, ch in by_hand().items():
        for c, v in ch.items():
            if c == SELECT:
                if v:
                    ticked.append(idx)
            elif c in now:
                now.at[idx, c] = v
    empty = now["Report table"].fillna("").astype(str).isin(["", DASH])
    # the counts are on the "Apply to N rows" button (a chosen label is not redrawn when only its count changes)
    choices = [("empty", "The rows still empty", empty),
               ("ticked", "The rows ticked ☑", now.index.isin(ticked)),
               ("all", "All rows (replaces what is there)", pd.Series(True, index=now.index))]
    if CHECK_COL in now:
        for ans in sorted(a for a in now[CHECK_COL].fillna("").astype(str).unique() if a):
            hit = now[CHECK_COL].astype(str).eq(ans)
            choices.append((f"check:{ans}", f"Rows where IremboPay check = {ans}", hit))
    with st.container(horizontal=True, vertical_alignment="center", gap="small", key=f"{key}_fillbar"):
        st.markdown("**Fill**")
        table_to = st.selectbox("Report table", engine.TABLE_CHOICES, key=f"{key}_fill_t",
                                label_visibility="collapsed", width=215)
        st.markdown("for")
        pick = st.selectbox("Rows", [c[0] for c in choices], key=f"{key}_fill_rows", label_visibility="collapsed",
                            format_func=lambda k: next(c[1] for c in choices if c[0] == k), width=250)
        comment = st.text_input("Comment", key=f"{key}_fill_c", placeholder="Comment (optional)",
                                label_visibility="collapsed", width="stretch")
        mask = pd.Series(next(c[2] for c in choices if c[0] == pick), index=now.index).astype(bool)
        n = int(mask.sum())
        if st.button(f"Apply to {n:,} row{'s' if n != 1 else ''}", type="primary", key=f"{key}_fill_go", disabled=not n):
            state[f"{key}_undo"] = copy.deepcopy(fills)
            for idx, ch in by_hand().items():                  # keep what was typed in the table
                fills.setdefault(idx, {}).update({c: v for c, v in ch.items() if c != SELECT})
            for idx in now.index[mask]:
                f = fills.setdefault(idx, {})
                f["Report table"], f["Reviewed (Yes/No)"] = table_to, "Yes"
                if comment.strip():
                    f["Comment"] = comment.strip()
            state[f"{key}_ver"] = ver + 1                      # the table is drawn again with the fills
            state[f"{key}_msg"] = f'Filled {n:,} row{"s" if n != 1 else ""} with "{table_to}" · you can still change any row before saving'
            st.rerun()
        if st.button("↺ Undo", key=f"{key}_fill_undo", disabled=f"{key}_undo" not in state,
                     help="Put back the rows as they were before the last fill"):
            state[f"{key}_fills"] = state.pop(f"{key}_undo")
            state[f"{key}_ver"] = ver + 1
            state[f"{key}_msg"] = "Fill undone: the rows are as they were before"
            st.rerun()
    if state.get(f"{key}_msg"):                 # shown once, under the bar; it fades out by itself (CSS .fill-msg)
        st.markdown(f'<div class="fill-msg">✓ {_esc(state.pop(f"{key}_msg"))}</div>', unsafe_allow_html=True)
    part.insert(0, SELECT, False)
    return part, ekey_v


def _fmt_when(v) -> str:
    """A statement date for a read-only cell (dd/mm/yyyy, with hh:mm when it has a time); blank when unknown.
    Text dates are day first (05/10/2026 = 5 October), as on the I&M and Bank of Africa statements."""
    text = str(v or "").strip()
    day_first = bool(pd.Series([text]).str.match(r"^\d{1,2}/\d{1,2}/\d{4}").iloc[0])
    t = pd.to_datetime(v, errors="coerce", dayfirst=day_first)
    if pd.isna(t):
        return ""
    return f"{t:%d/%m/%Y}" if t == t.normalize() else f"{t:%d/%m/%Y %H:%M}"


def review_payments() -> pd.DataFrame:
    """The IremboPay rows of the files added (for the decisions filled in Exception Resolution), joined once per set
    of files."""
    pays = [f for f in accepted_files()[0] if f.kind == "payments"]
    key = tuple(sorted(f.digest for f in pays))
    if state.get("review_payments_key") != key:
        cols = ["invoice_number", "paid_at", "payment_provider", "transaction_status", "created_at"]
        state.review_payments = (pd.concat([f.data[[c for c in cols if c in f.data]] for f in pays], ignore_index=True)
                                 if pays else pd.DataFrame(columns=cols))
        state.review_payments_key = key
    return state.review_payments


# =====================================================================================================================
# 9. STEP 1 - PERIOD: the bank, day / week / month, the date, and the optional comparison
#    (+ the No-Transaction Report: "Generate" first opens its preview page, the Excel is downloaded from there)
# =====================================================================================================================
def render_no_tx_preview(period, bank, made_at, previous=None):
    """The No-Transaction Report as it will be in Excel: the same rows (engine.no_transaction_rows), texts and
    colours as engine.no_transaction_excel()."""
    rows = "".join(
        "<tr>" + "".join(f'<td class="num">{v:,}</td>' if isinstance(v, int) else
                         f'<td class="num">{_esc(v)}</td>' if v in ("N/A", "No change") or str(v).endswith("%")
                         else f"<td>{_esc(v or '')}</td>"
                         for v in r)
        + "</tr>" for r in engine.no_transaction_rows(bank, previous))
    st.markdown(f"""<div class="ntx-paper">
<h3>{_esc(bank.FULL_NAME)} – {_esc(period.name[0].upper() + period.name[1:])}</h3>
<div class="meta"><span>Reporting period: {period.start:%d/%m/%Y} to {period.last_day:%d/%m/%Y}</span>
<span>Generated on: {made_at:%A %d/%m/%Y}</span></div>
<table>
<tr><th class="band" colspan="6">Reconciliation Summary</th></tr>
<tr><th>Category</th><th>Currency</th><th>Number of Transactions</th><th>Total Amount</th>
<th>{_esc(engine.previous_column(period))}</th><th>VS prev {_esc(period.unit)} (%)</th></tr>
{rows}
<tr class="gap"><td colspan="6"></td></tr>
<tr class="status-head"><td>Reconciliation status</td><td colspan="5"></td></tr>
<tr class="status"><td colspan="6" class="title">{_esc(engine.NO_TX_STATUS)}</td></tr>
<tr class="status"><td colspan="6">{_esc(engine.NO_TX_NOTE)}</td></tr>
</table></div>""", unsafe_allow_html=True)


if state.step == 1 and state.get("no_tx_preview"):
    mem = state.no_tx_mem
    made_at = mem["made_at"]
    with st.container(border=True):
        st.markdown('<div class="card-title">No-Transaction Report · preview</div>', unsafe_allow_html=True)
        st.caption(f"This is the Excel report that will be generated for {bank.FULL_NAME}, {period.name}. "
                   "Check it, then download it, or go back to change the bank or the period.")
        if mem.get("previous") is not None:
            st.caption(f"{engine.previous_column(period)}: the transactions of {mem['compared_with']}.")
        else:
            st.warning(f"No {bank.NAME} report found for {period.previous().name}"
                       + (f" ({mem['problem']})" if mem.get("problem") else "")
                       + f": the {engine.previous_column(period)} column shows N/A. Make or upload that report "
                       "(Compare, in step 1), then generate again.", icon="⚠️")
        render_no_tx_preview(period, bank, made_at, mem.get("previous"))
        st.download_button("⬇ Download Excel report", data=mem["xlsx"], file_name=mem["name"], mime=XLSX_MIME,
                           type="primary", key="no_tx_download")

    # ---- ☁ Save to Google Drive and 💬 Send to Slack: the same as step 6 (Excel only: there is no PDF here)
    with st.container(border=True):
        st.markdown('<div class="card-title">☁ Save to Google Drive</div>', unsafe_allow_html=True)
        save_to_drive_card(mem, skey="no_tx_drive")
    with st.container(border=True):
        st.markdown('<div class="card-title">💬 Send to Slack</div>', unsafe_allow_html=True)
        link = drive_link("no_tx_drive")
        slack_send_card(slack_message.build_no_transactions(bank, period, link, mem.get("previous")), mem["name"],
                        link,
                        key="no_tx_slack")
    c1, _, _ = st.columns([1, 2, 1.3])
    if c1.button("← Back", width="stretch", key="no_tx_back"):
        state.no_tx_preview = False
        st.rerun()

elif state.step == 1:
    with st.container(border=True):
        st.markdown('<div class="card-title">① Choose the period</div>', unsafe_allow_html=True)
        if MANY_BANKS:
            # 01/12/2026: the banks' logos side by side (overlapping) next to the word "Bank", above the buttons
            # the chosen bank's logo in front, in full colour; the others faded
            # 01/12/2026: a click on a logo chooses that bank (it clicks the bank's button: data-i = its place)
            logos = "".join(f'<img class="bank-logo{" on" if c == state.get("bank_code") else ""}" alt="" data-i="{i}" '
                            f'src="{bank_logo_uri(c)}" title="{_esc(engine.bank_name(c))}">'
                            for i, c in enumerate(engine.BANKS) if bank_logo_uri(c))
            st.html(f'<div class="bank-lbl">Bank<span class="bank-stack bank-stack-lg" '
                    f'title="{_esc(", ".join(engine.bank_name(c) for c in engine.BANKS))}">{logos}</span></div>')
            st.segmented_control("Bank", list(engine.BANKS), key="bank_code", selection_mode="single",
                                 format_func=engine.bank_name, label_visibility="collapsed")
            if bank.CODE == "CARD":           # 30/11/2026: all the card gateways, or one of them alone
                if state.get("card_gateway") not in ["All"] + bank.GATEWAYS:
                    state.card_gateway = "All"
                st.segmented_control("Gateway", ["All"] + bank.GATEWAYS, key="card_gateway",
                                     selection_mode="single",
                                     help="All = CyberSource (bokc00052, bokc00053) and MPGS (BOK000181, BOK000182). "
                                          "A report of one gateway alone is for download: it is not saved on Drive "
                                          "nor sent to Slack, so the dashboard keeps the report of all gateways.")
        else:
            st.markdown(f"**Bank:** {bank.FULL_NAME}")
        if state.result is not None and state.result.bank != bank.CODE:     # bank changed: old result no longer valid
            state.result = None
        c1, c2, c3 = st.columns([1.3, 1, 1.7], vertical_alignment="bottom")
        c1.segmented_control("Report type", ["Day", "Week", "Month"], key="report_label", selection_mode="single")
        c2.date_input("Date", key="picked", format="DD/MM/YYYY", help="Any day inside the day / week / month you want")
        period = engine.make_period((state.report_label or "Month").lower(), state.picked)
        c3.markdown(f"**{period.name[0].upper() + period.name[1:]}**  \n<span class='muted'>"
                    f"{period.start:%d/%m/%Y} to {period.last_day:%d/%m/%Y}</span>", unsafe_allow_html=True)

        # ---- only a period that has ended can be reconciled (a day at midnight, a week on Monday, a month on the 1st)
        not_ended = engine.period_not_ended(period)
        if not_ended:
            st.error(not_ended.replace("\n", "  \n"), icon="⛔")

        # ---- comparison: the previous report of this bank must exist (on Drive, in output/, or uploaded) or be made
        prev = period.previous()
        st.checkbox(f"Compare with previous period ({prev.name})", key="compare",
                    help="Adds a 'VS prev' column to each table. When not ticked, the report is unchanged.")
        ready = not not_ended
        if state.compare and not not_ended:             # a blocked period: nothing to compare yet
            with irembo_loading(f"Looking for the {bank.NAME} {prev.name} report…"):   # shown only if it takes a moment
                found, problem = find_previous(prev)
            if found is not None:                       # a short note that fades out by itself (section 3)
                st.markdown(f'<div class="prev-found"><b>{_esc(prev.name)} report found</b> '
                            f'<span>{_esc(found["where"])} · used for the comparison</span></div>',
                            unsafe_allow_html=True)
            else:
                ready = False
                st.warning(f"No {bank.NAME} report found for {prev.name}" + (f" ({problem})" if problem else ""),
                           icon="⚠️")
                u1, u2 = st.columns([2, 1], vertical_alignment="bottom")
                up = u1.file_uploader(f"Upload the {prev.name} report (.xlsx)", type=["xlsx"],
                                      key=f"prev_report_{state.uploader_round}")
                if up is not None:
                    try:                        # checked by the engine, then kept in memory only
                        session = state.session_folder
                        path = engine.save_uploaded_report(BASE_DIR, prev, up.name, up.getvalue(), bank,
                                                           root=session.private())
                        state.prev_reports[(bank.CODE, prev.store_key)] = {
                            "where": "(uploaded)", "name": path.name, "bytes": path.read_bytes()}
                        session.remove(path)
                        st.toast(f"Report for {prev.name} added", icon="✅")
                    except engine.ReconError as err:
                        state.run_error = str(err)
                    state.uploader_round += 1
                    st.rerun()
                if u2.button(f"Make the {prev.name} report first", width="stretch"):
                    state.pending = {"picked": prev.start.date(), "compare": False}
                    st.rerun()
                if state.run_error:
                    st.error(state.run_error, icon="⚠️")

        # 27/10/2026: no "Choose report generation method" block any more - always the normal reconciliation
    no_tx = False
    if no_tx:                                   # the report is seen first, on its own page (below)
        c1, _, c3 = st.columns([1, 2, 1.3])
        if c3.button("Generate No-Transaction Report →", type="primary", width="stretch", disabled=bool(not_ended),
                     help="This period has not ended yet" if not_ended else None):
            state.no_tx_preview = True
            made_at = pd.Timestamp.now()            # made once: the file downloaded is the one saved on Drive
            with irembo_loading(f"Looking for the {bank.NAME} {period.previous().name} report…"):
                previous, compared_with, problem = previous_counts()
            state.no_tx_mem = {"name": engine.report_path(Path("."), period, bank).name, "made_at": made_at,
                               "xlsx": engine.no_transaction_excel(period, bank, made_at, previous),
                               "previous": previous, "compared_with": compared_with, "problem": problem}
            state.no_tx_drive = None
            st.rerun()
    STEP1_UPLOAD = not no_tx and ready          # 27/10/2026: the files are added on this same page, under the period

# =====================================================================================================================
# 10. STEP 1 (continued) - UPLOAD, under the period on the same page (27/10/2026): the bank statements + the
#     IremboPay payment file (read in memory, never saved)
# =====================================================================================================================
if state.step == 1 and not state.get("no_tx_preview") and STEP1_UPLOAD:     # ③ the files, on the step-1 page
    acc, rej = accepted_files()
    # ---- what to upload (depends on the bank)
    monday = engine.extra_monday(period, bank)
    need_to = monday or period.last_day
    day_before = " and ".join(bank.DAY_BEFORE_CURRENCIES)
    per_currency = engine.option(bank, "ONE_FILE_PER_CURRENCY", True)
    pay_types = engine.option(bank, "PAYMENT_FILE_TYPES", ["csv"])
    pay_label = ", ".join(f".{t}" for t in pay_types)
    types = ", ".join(f".{t}" for t in bank.FILE_TYPES)
    st.markdown(f'<div class="card-title">② Upload the files for {period.name}</div>', unsafe_allow_html=True)

    # ---- the two cards; each new file is read at once and listed below
    u1, u2 = st.columns(2)
    with u1.container(border=True, key="up_bank_card"):        # 1. bank statements: from this computer
        st.markdown(f'<div class="up-head"><div class="up-tile">{UP_SVG["bank"]}</div><div>'
                    f'<div class="up-title">1. {"Gateway exports" if bank.CODE == "CARD" else "Bank statement"}</div>'
                    f'<div class="up-sub">{_esc(bank.FULL_NAME)}</div>'
                    f'</div></div>', unsafe_allow_html=True)
        bank_src, from_drive_bank = "This computer", []
        if engine.option(bank, "DRIVE_STATEMENTS", ""):            # Ecobank: Google Drive or this computer
            if state.get("bank_source_of") != bank.CODE:            # Google Drive first when it is set up
                # 04/12/2026: Ecobank, BPR, BK and I&M open on Drive whenever their folder is set (not signed in
                # yet: the card says so)
                state.bank_source = ("Google Drive" if getattr(config.load(), bank.DRIVE_STATEMENTS, "")
                                     else "This computer")
                state.bank_source_of = bank.CODE
            with st.container(horizontal=True, vertical_alignment="center", gap="small", key="bank_src_row"):
                bank_src = st.segmented_control("Bank statements from", ["Google Drive", "This computer"],
                                                key="bank_source", label_visibility="collapsed",
                                                on_change=keep_choice, args=("bank_source",),
                                                width="stretch") or "Google Drive"
                state._bank_source_last = bank_src
                # read the Drive folder again (e.g. after a file was added there): an icon next to the source
                if bank_src == "Google Drive" and st.button("", icon=":material/refresh:", key="drive_stmt_again",
                                                            type="tertiary", help="Read the Google Drive folder again"):
                    state.drive_stmt_key = None
                    state.drive_stmt_fresh = True             # the folder's list is read again too
                    st.rerun()
            if bank_src == "Google Drive":
                drive_end = need_to + pd.Timedelta(days=1 if engine.option(bank, "DAY_AFTER_RECOMMENDED", False) else 0)
                from_drive_bank = statements_from_drive(drive_end)
        bank_files = sorted((f for f in acc if f.kind == "bank"), key=lambda x: (x.currency != "RWF", x.currency, x.first))
        if bank_files:                 # the files added fill the upload area: one card each, ✕ removes it
            # as tall as the files; a scroll only past 8 files (26/10/2026: no empty space)
            # 27/10/2026: many files - the list is as tall as the room the IremboPay card leaves (it scrolls), so
            # the two cards end on the same line
            with st.container(height=220 if len(bank_files) > 8 else "content", border=False, key="up_bank_files"):
                for row in range(0, len(bank_files), 2):
                    for col, f in zip(st.columns(2, gap="small"), bank_files[row:row + 2]):
                        with col.container(border=True, key=f"upf_{f.digest}"):
                            days = (f"{f.first:%d/%m}" if f.first.date() == f.last.date()
                                    else f"{f.first:%d/%m} – {f.last:%d/%m}")
                            cur_cls = "usd" if f.currency == "USD" else "rwf"
                            st.markdown(f'<div class="upf" title="{_esc(f.name)}"><div class="upf-ic {cur_cls}">'
                                        f'{_esc(f.name.rsplit(".", 1)[-1].upper()[:4])}</div><div class="upf-t">'
                                        f'<div class="upf-d">{days}</div><div class="upf-n">'
                                        + (f'<span class="upf-c {cur_cls}">{_esc(f.currency)}</span> ' if f.currency else "")
                                        + f'{f.rows:,} rows</div></div></div>',
                                        unsafe_allow_html=True)
                            if st.button("✕", key=f"upf_x_{f.digest}", type="tertiary"):
                                state.files.pop(f.digest, None)
                                state.result = None
                                state.uploader_round += 1
                                st.rerun()
            st.markdown(f'<div class="upf-foot">{len(bank_files)} file{"s" if len(bank_files) != 1 else ""}'
                        + (" · scroll to see them all" if len(bank_files) > 10 else "") + " · ✕ removes one</div>",
                        unsafe_allow_html=True)
        elif bank_src == "This computer":
            # the upload area on its own: it grows so this card has no empty space under its text (section 3 CSS)
            st.markdown(f'<div class="up-drop up-drop-fill">{UP_SVG["file"]}<div class="up-drop-title">'
                        f'{"Upload gateway exports" if bank.CODE == "CARD" else "Upload bank file"}'
                        f'</div><div class="up-drop-sub">{"Excel" if set(bank.FILE_TYPES) <= {"xls", "xlsx"} else "Bank"}'
                        f' format · {types}</div></div>', unsafe_allow_html=True)
        help_lines = [f"Upload the {' and '.join(bank.CURRENCIES) + ' ' if per_currency else ''}statements "
                      f"covering <b>{period.start:%d/%m} to {need_to:%d/%m/%Y}</b>."]
        if bank.CODE == "CARD":                  # 30/11/2026: the gateways' exports play the part of the statement
            help_lines = [f"Upload the CyberSource and MPGS exports (.csv, several at once) covering "
                          f"<b>{period.start:%d/%m} to {need_to:%d/%m/%Y}</b>."]
        if monday is not None:
            closed = engine.closed_days_before(monday)
            hol = [engine.HOLIDAYS[d] for d in closed if d in engine.HOLIDAYS]
            help_lines.append(f"Include <b>{monday:%A %d/%m}</b>: payments of the "
                              + (f"holiday ({', '.join(hol)})" if hol and len(hol) == len(closed)
                                 else "weekend and holiday" if hol else "weekend")
                              + " are posted on the next working day.")
        if day_before:
            help_lines.append(f"Recommended: the {day_before} statement of <b>{period.day_before:%d/%m/%Y}</b> "
                              "(the day before).")
        if engine.option(bank, "DAY_AFTER_RECOMMENDED", False):
            help_lines.append(f"Recommended: the statement of <b>{period.last_day + pd.Timedelta(days=1):%d/%m/%Y}</b> "
                              "(the day after: late evening payments are booked the next morning).")
        # 27/10/2026: the note ABOVE the button, so "Choose bank file" ends the card, level with "Add selected file"
        st.markdown(f'<div class="up-help">{"<br>".join(help_lines) if not bank_files and bank_src == "This computer" else ""}</div>',
                    unsafe_allow_html=True)
        bank_folder_files = (folder_field(f"{bank.NAME} {'gateway exports' if bank.CODE == 'CARD' else 'bank files'} "
                                          f"folder ({types})", f"bank_folder_{bank.CODE}",
                                          bank.FILE_TYPES) if bank_src == "This computer" else [])

    pay_folder_files, from_drive = [], None
    with u2.container(border=True, key="up_pay_card"):         # 2. IremboPay file: Google Drive or this computer
        st.markdown(f'<div class="up-head"><div class="up-tile">{UP_SVG["cloud"]}</div><div>'
                    f'<div class="up-title">2. IremboPay file</div><div class="up-sub">Choose a source</div>'
                    f'</div></div>', unsafe_allow_html=True)
        drive_ready = drive_client()[0] is not None and bool(config.load().irembopay_folder_id)
        if "pay_source" not in state:                          # 26/11/2026: this computer first, Drive when chosen
            state.pay_source = "This computer"
        source = st.segmented_control("IremboPay file from", ["Google Drive", "This computer"], key="pay_source",
                                      on_change=keep_choice, args=("pay_source",),
                                      label_visibility="collapsed") or "This computer"
        state._pay_source_last = source
        if source == "This computer":
            pay_files = sorted((f for f in acc if f.kind == "payments"), key=lambda x: x.first)
            if pay_files:              # the files added fill the upload area: one card each, ✕ removes it
                with st.container(height=380 if len(pay_files) > 4 else "content", border=False, key="up_pay_files"):
                    for f in pay_files:                     # usually one file: a full-width card each
                        with st.container(border=True, key=f"upf_{f.digest}"):
                            days = (f"{f.first:%d/%m}" if f.first.date() == f.last.date()
                                    else f"{f.first:%d/%m} – {f.last:%d/%m}")
                            st.markdown(f'<div class="upf" title="{_esc(f.name)}"><div class="upf-ic pay">'
                                        f'{_esc(f.name.rsplit(".", 1)[-1].upper()[:4] if "." in f.name else "CSV")}'
                                        f'</div><div class="upf-t"><div class="upf-d">{days}</div><div class="upf-n">'
                                        f'<span class="upf-c pay">IremboPay</span> {f.rows:,} rows</div></div>'
                                        '</div>', unsafe_allow_html=True)
                            if st.button("✕", key=f"upf_x_{f.digest}", type="tertiary"):
                                state.files.pop(f.digest, None)
                                state.result = None
                                state.uploader_round += 1
                                st.rerun()
                st.markdown(f'<div class="upf-foot">{len(pay_files)} file{"s" if len(pay_files) != 1 else ""}'
                            " · ✕ removes one</div>", unsafe_allow_html=True)
            else:
                st.markdown(f'<div class="up-drop up-drop-fill">{UP_SVG["file"]}<div class="up-drop-title">Upload '
                            f'IremboPay file</div><div class="up-drop-sub">{pay_label.replace(".", "").upper()} format'
                            f' · {pay_label}</div></div>', unsafe_allow_html=True)
            st.markdown(f'<div class="up-help">{"" if pay_files else f"The IremboPay payment file for <b>{period.name}</b>."}'
                        '</div>', unsafe_allow_html=True)
            pay_folder_files = folder_field(f"IremboPay payment files folder ({pay_label})", f"pay_folder_{bank.CODE}",
                                            pay_types)
        else:
            from_drive = irembopay_from_drive(pay_types)

    with st.container(border=bool(acc or rej or state.read_errors)):   # what was added, and what was refused
        new = ([(name, content, "bank") for name, content in bank_folder_files]
               + [(name, content, "payments") for name, content in pay_folder_files]
               + ([from_drive] if from_drive else []) + from_drive_bank)
        if new:
            with irembo_loading("Reading the files…"):
                for name, content, kind in new:
                    digest = engine.file_digest(content)
                    if digest in state.files or digest in state.unopened:
                        state.read_errors.append(f"{name}: the same file was already added.")
                        continue
                    if read_cache.outside(name, content, kind, bank, period, FILE_DAYS, digest):
                        state.unopened[digest] = (name, content, kind)         # known: not for this period
                        continue
                    try:
                        f = read_file(name, content, kind)
                        if engine.accept_file(period, f, [], bank):      # not for this period: its rows are not kept
                            read_cache.forget(content, kind, bank)       # (a BK month: 100,000 rows a file); it is
                            state.unopened[digest] = (name, content, kind)   # read again if a period needs it
                            continue
                        state.files[digest] = f
                        if kind == "payments":
                            state.toast = f"IremboPay file added: {name}"      # a short pop-up after the reload
                    except engine.ReconError as err:
                        state.read_errors.append(str(err))
                    except Exception as err:
                        state.read_errors.append(f"{name}: could not be read ({err}).")
            state.uploader_round += 1          # empty the upload boxes; the files are listed below
            state.result = None
            st.rerun()

        # ---- one summary line ----
        if per_currency:
            n_cur = {f"Bank {cur}": sum(f.kind == "bank" and f.currency == cur for f in acc) for cur in bank.CURRENCIES}
        else:
            n_cur = {"Bank statements": sum(f.kind == "bank" for f in acc)}
        n_pay = sum(f.kind == "payments" for f in acc)
        if acc:
            line = (f"**{len(acc)} file(s) added** · "
                    + " · ".join(f"{label}: **{n}**" for label, n in n_cur.items())
                    + f" · Payment file: **{n_pay}**")
            if all(n_cur.values()) and n_pay:
                st.success(line, icon="✅")
            else:
                st.warning(line, icon="⚠️")

        # ---- added files: one compact table (select rows to remove them) ----
        if acc:
            ordered = sorted(acc, key=lambda x: (x.kind, x.currency, x.first))
            table = pd.DataFrame({
                "File": [f.name for f in ordered],
                # 30/11/2026: a card gateway export says which gateway and account (e.g. "MPGS BOK000181")
                "Type": [("Bank" if f.kind == "bank" else "Payments") if not (f.kind == "bank" and f.bank == "CARD")
                         else " · ".join(sorted({f"{engine.get_bank('CARD').gateway_of(a)} {a}"
                                                 for a in (f.balances or {}).get("accounts", [])})) or "Card gateway"
                         for f in ordered],
                "Currency": [f.currency or "–" for f in ordered],
                "From": [f.first.date() for f in ordered],
                "To": [f.last.date() for f in ordered],
                "Rows": [f.rows for f in ordered]})
            event = st.dataframe(
                table, hide_index=True, width="stretch", height=min(38 + 35 * len(table), 300),
                on_select="rerun", selection_mode="multi-row", key=f"files_{state.uploader_round}",
                column_config={"File": st.column_config.TextColumn("File", width="large"),
                               "From": st.column_config.DateColumn("From", format="DD/MM/YYYY"),
                               "To": st.column_config.DateColumn("To", format="DD/MM/YYYY"),
                               "Rows": st.column_config.NumberColumn("Rows", format="localized")})
            picked_rows = event.selection.rows
            if picked_rows and st.button(f"🗑 Remove {len(picked_rows)} selected file(s)"):
                for i in picked_rows:
                    state.files.pop(ordered[i].digest, None)
                state.result = None
                state.uploader_round += 1
                st.rerun()
            elif not picked_rows:
                st.caption("Tick a row on the left to remove a file.")

        # ---- ignored files: folded away ----
        ignored = [m.split(": ", 1) if ": " in m else [m, ""] for m in state.read_errors + rej]
        if ignored:
            with st.expander(f"⛔ {len(ignored)} file(s) ignored", expanded=False):
                st.dataframe(pd.DataFrame(ignored, columns=["File", "Why"]), hide_index=True, width="stretch",
                             column_config={"Why": st.column_config.TextColumn("Why", width="large")})
                if st.button(f"🗑 Remove all {len(ignored)} ignored file(s)"):
                    accepted_ids = {f.digest for f in acc}
                    for digest in [d for d in state.files if d not in accepted_ids]:
                        state.files.pop(digest)         # files outside the period
                    state.unopened = {}                 # (and those known to be, not opened)
                    state.read_errors = []              # wrong files and files added twice
                    st.rerun()
    has_bank = any(f.kind == "bank" for f in acc)
    has_pay = any(f.kind == "payments" for f in acc)
    c1, _, c3 = st.columns([1, 2, 1.3])
    if c3.button("Next: check →", type="primary", width="stretch", disabled=not (has_bank and has_pay),
                 help=None if has_bank and has_pay else "Add at least one bank file and the payment file"):
        state.run_error = None
        go(2)

# =====================================================================================================================
# 11. STEP 3 - CHECK: the checklist (engine.check_period), then "Run reconciliation"
# =====================================================================================================================
elif state.step == 2:     # Check
    acc, _ = accepted_files()
    chk = engine.check_period(period, card_gateway_files(acc), bank)     # 30/11/2026: Cards, one gateway: its files
    with st.container(border=True):
        st.markdown(f'<div class="card-title">③ Check: {period.name}</div>', unsafe_allow_html=True)
        # one compact list (26/10/2026: no empty space between the lines). 27/10/2026: a warning about a line (same
        # label, e.g. "Ecobank statements: …") is not repeated in a yellow box - it is that line's ⓘ explanation
        tips, boxes = {}, []
        for w in chk.warnings:
            label, _, rest = w.partition(": ")
            hit = next((i for i, (_, text) in enumerate(chk.lines) if rest and text.startswith(label + ":")), None)
            if hit is None:
                boxes.append(w)
            else:
                tips[hit] = (tips[hit] + " " if hit in tips else "") + rest[:1].upper() + rest[1:]
        st.markdown("<div class='chk-lines'>" + "".join(
            f"<div class='chk-line'>{'✅' if ok else '❌'} {_esc(text)}"
            + (f"<span class='chk-i' tabindex='0'>{HELP_SVG}<span class='chk-tip'>{_esc(tips[i])}</span></span>"
               if i in tips else "") + "</div>" for i, (ok, text) in enumerate(chk.lines)) + "</div>",
            unsafe_allow_html=True)
        for w in boxes:
            st.warning(w, icon="⚠️")
        if chk.blocking:
            st.error("Run is blocked until the missing bank files are added. Go back to Upload.", icon="⛔")
        if compare:
            st.caption(f"The report will be compared with {period.previous().name}.")
        if state.run_error:
            st.error(state.run_error, icon="⚠️")
    c1, _, c3 = st.columns([1, 1.5, 1.8])
    if c1.button("← Back", width="stretch"):
        go(1)
    if c3.button("▶  Run reconciliation", type="primary", width="stretch", disabled=bool(chk.blocking)):
        try:
            with irembo_loading(f"Reconciling {period.name}…"):
                state.result = run_reconciliation(acc)
            state.run_error = None
            go(3)
        except Exception as err:                 # the app's own message, or the problem in plain words
            state.run_error = friendly_error(err, "The reconciliation")
            st.rerun()

# =====================================================================================================================
# 12. STEP 4 - RECONCILE & EXCEPTION RESOLUTION (one page since 27/10/2026): the result of the matching (bank rows,
#     matched, not found, amounts), then under it the exceptions to resolve
# =====================================================================================================================
elif state.step == 3:     # Reconcile & Exception Resolution
    res = state.result
    if res is None:
        go(2)
    with st.container(border=True):
        st.markdown(f'<div class="card-title">✅ Reconciliation completed · {bank.NAME.replace("&", "&amp;")} · '
                    f'{period.name[0].upper() + period.name[1:]}</div>', unsafe_allow_html=True)
        st.caption(f"Reconciled on {res.ran_at:%A %d/%m/%Y} at {res.ran_at:%H:%M}")
        amounts = [f"{cur} {short_amount(d['amount'])}" for cur, d in res.by_currency.items()]
        k = st.columns(4, border=True)
        k[0].metric("Bank rows", f"{res.bank_rows:,}")
        k[0].caption(f"payments of {period.name}")
        # 27/10/2026: the match rate is important - bold, under the number
        k[1].markdown(f'<div class="mt-l">Matched</div><div class="mt-v">{res.matched:,}</div>'
                      f'<div class="mt-pv">{(f"{res.matched / res.bank_rows:.2%}" if res.bank_rows else "–")}'
                      f' <span class="mt-ps">of bank rows</span></div>', unsafe_allow_html=True)
        # 27/10/2026: only the difference Bank rows - Matched; the rows to resolve are in the table below
        # 27/11/2026: the credits counted but never matched (BK: card, POS, transfers) are neither matched nor not found
        not_bill = getattr(res, "not_bill", 0)
        nf = res.bank_rows - res.matched - not_bill
        k[2].markdown(f'<div class="mt-l">Not found</div><div class="mt-v">{nf:,}</div>'
                      f'<div class="mt-pv">{(f"{nf / res.bank_rows:.2%}" if res.bank_rows else "–")}'
                      f' <span class="mt-ps">of bank rows</span></div>', unsafe_allow_html=True)
        to_review = getattr(res, "to_review", res.not_found)    # not found + found but to check (BPR)
        k[3].metric("Amount", amounts[0] if amounts else "–")
        k[3].caption(" · ".join(amounts[1:]) or "")
        if not_bill:
            st.caption(f"{not_bill:,} credits are not bill payments (card, POS, bank transfers, charges, no invoice "
                       "number): counted as received, never matched nor checked.")
            off = getattr(res, "not_counted", 0)       # 11/12/2026: BK, the card terminals of another card account
            if off:
                terms = getattr(engine.get_bank(res.bank), "NOT_COUNTED_TERMINALS", [])
                st.caption(f"Of them, {off:,} card credits from {' and '.join(terms)} (another card account, asked to "
                           "BK) are listed in Other credits (BK) but not counted in Processed.")
        st.markdown("  \n".join(f"**{cur}** · {d['rows']:,} rows · {d['matched']:,} matched · "
                                f"{d['not_found']:,} not found"
                                + (f" · {d['not_bill']:,} not bill payments" if d.get("not_bill") else "")
                                for cur, d in res.by_currency.items()))
        if to_review == 0:
            st.success("All rows matched. No exceptions to resolve.", icon="✅")

    # ---- EXCEPTION RESOLUTION, under the result on the same page (27/10/2026): the rows not found in IremboPay;
    #      "Save decisions" saves and runs again. Nothing to resolve: no card, only "Next: download"
    edited = None
    if to_review:
        with st.container(border=True):
            to_review = getattr(res, "to_review", res.not_found)
            reviewed = to_review - res.not_reviewed
            st.markdown(f'<div class="card-title">Exception Resolution: the invoices '
                        f'{"not found in IremboPay" if to_review == res.not_found else "to check"} '
                        f'<span class="muted">({reviewed} of {to_review} resolved)</span></div>', unsafe_allow_html=True)
            if to_review == 0:
                st.success("Nothing to resolve: every bank payment was found in IremboPay.", icon="✅")
            else:
                st.progress(reviewed / to_review)
                with st.expander("How to choose the Report table", expanded=False):     # 27/10/2026: closed
                    st.markdown(
                        "| Report table | Use it when |\n|---|---|\n"
                        f"| **Notification received** | paid on {bank.NAME} and recorded in IremboPay |\n"
                        "| **Pending notification** | the invoice is still NEW in IremboPay |\n"
                        "| **Paid with other channel** | IremboPay says it was paid another way (type the provider if known) |\n"
                        "| **Failed notification** | the invoice is not in IremboPay at all |\n"
                        "| **Exclude** | not an Irembo payment (it stays in the statement with your comment, "
                        "counted in no table) |\n\n"
                        "Review and confirm all exception decisions before saving.  \n"
                        "*Suggested from* indicates a previously recorded decision requiring confirmation.")

                # ---- the review table: the bank columns are read only, the decision columns can be edited
                paid_col, amount_col = bank.COLUMNS["payment_date"], bank.COLUMNS["amount"]
                shown = ["Reviewed (Yes/No)", "Report table", paid_col, "Currency", amount_col, "invoice_number",
                         "Bank channel", engine.SUGGEST_COL, "SLA violated (Yes/No)", "Correct invoice number",
                         "payment_status", "payment_provider", "paid_at (YYYY-MM-DD HH:MM:SS)", "Merchant name", "Comment"]
                DASH = "—"                          # shown for "not chosen yet" in the dropdown columns
                DROPDOWNS = ["Reviewed (Yes/No)", "Report table", "SLA violated (Yes/No)"]
                choose_cur = engine.option(bank, "CURRENCY_FROM_IREMBOPAY", False)   # BPR: no currency on the statement
                if hasattr(bank, "review_reasons"):          # found rows can be in review too: say why each row is here
                    shown.insert(shown.index("Bank channel") + 1, "Reason")
                if choose_cur:
                    shown.insert(shown.index("Report table") + 1, engine.CURRENCY_CHOSEN)
                    DROPDOWNS.append(engine.CURRENCY_CHOSEN)
                table = res.review.copy()
                # ---- every bank: what IremboPay's checkout says about each invoice, looked up in the background and only
                #      shown (read only, never saved, never fills a decision): the reviewer concludes
                checking = bank.CODE in CHECKOUT_BANKS
                answers = {}
                if checking:
                    checker = irembopay_checker()
                    invoices = table["invoice_number"].fillna("").astype(str).tolist()
                    checker.add(invoices)
                    table[CHECK_COL] = [checker.answer(i) for i in invoices]
                    answers = dict(zip(invoices, table[CHECK_COL]))
                    shown = shown[:shown.index("invoice_number") + 1] + [CHECK_COL] + shown[shown.index("invoice_number") + 1:]
                    checkout_progress(checker, invoices)
                # 17/11/2026: the empty Report table cells are filled with what the agreed rules decide
                # (engine.rule_decisions: IremboPay's own record, the checkout's answer, no invoice number, a reversal);
                # a choice already made is never replaced, and every row can still be changed before saving
                table, filled = engine.rule_decisions(table, review_payments(), bank, answers)
                left = int(table["Report table"].fillna("").astype(str).str.strip().eq("").sum())
                if filled or left:
                    st.caption("Filled automatically, check and confirm: " + (" · ".join(
                        f"{n:,} {what} → {choice}" for what, n, choice in filled) or "nothing")
                        + (f". Left for you to decide: {left:,}" if left else "") + ".")
                # ---- "Mark all as reviewed": Reviewed = Yes on every row at once (a row set by hand stays as it is)
                all_key = f"review_all_{bank.CODE}_{period.store_key}"
                m1, m2 = st.columns([1, 3], vertical_alignment="center")
                # done = every invoice checked (rows without an invoice number are not looked up, so they never count)
                still_checking = checking and (lambda d, t, f: d < t)(*checker.progress(invoices))
                if not state.get(all_key):
                    if m1.button("✓ Mark all as reviewed", key=f"{all_key}_on", width="stretch", disabled=still_checking,
                                 help="Available when the IremboPay check is done" if still_checking else None):
                        state[all_key] = True
                        st.rerun()
                else:
                    if m1.button("↺ Undo mark all", key=f"{all_key}_off", width="stretch"):
                        state[all_key] = False
                        st.rerun()
                  
                if state.get(all_key):
                    table["Reviewed (Yes/No)"] = "Yes"
                for c in DROPDOWNS:
                    table[c] = table[c].fillna("").astype(str).replace("", DASH)
                def review_editor(part, key, extra=None):
                    """extra: read-only columns shown after the invoice ({column: title}). 27/10/2026: a "Fill" bar
                    above the table fills many rows at once (fill_bar); a tick column chooses rows."""
                    extra = extra or {}
                    cols = shown
                    if extra:
                        at = shown.index("invoice_number") + 1
                        cols = shown[:at] + list(extra) + shown[at:]
                    part, ekey_v = fill_bar(part, f"{key}_{res.ran_at:%H%M%S}")
                    return st.data_editor(
                    part[[SELECT] + cols], hide_index=True, width="stretch", key=ekey_v,
                    disabled=[paid_col, "Currency", amount_col, "invoice_number", "Bank channel", engine.SUGGEST_COL,
                              CHECK_COL, "Reason"] + list(extra),
                    column_config={**{c: st.column_config.TextColumn(t) for c, t in extra.items()},
                        SELECT: st.column_config.CheckboxColumn(" ", width=40, help="Tick rows to fill them at once (Fill)"),
                        "Reviewed (Yes/No)": st.column_config.SelectboxColumn("Reviewed", options=[DASH, "Yes", "No"], width=95),
                        "Bank channel": st.column_config.TextColumn("Channel", width=80),
                        "Report table": st.column_config.SelectboxColumn("Report table", options=[DASH] + engine.TABLE_CHOICES,
                                                                         width="medium"),
                        paid_col: (st.column_config.DatetimeColumn(paid_col.replace("_", " ").capitalize(), format="DD/MM/YYYY HH:mm")
                                   if paid_col in engine.option(bank, "DATETIME_COLUMNS", [])
                                   else st.column_config.DateColumn(paid_col.replace("_", " ").capitalize(), format="DD/MM/YYYY")),
                        amount_col: st.column_config.NumberColumn("Amount", format="localized"),
                        "invoice_number": "Invoice",
                        CHECK_COL: st.column_config.TextColumn(
                            "IremboPay check", width="medium",
                            help="What IremboPay's checkout says about this invoice (Paid, Expired, Open, not paid yet, "
                                 "Not an IremboPay invoice). Shown to help you conclude: it is not saved and does not "
                                 "choose the Report table. 'Paid' does not say which channel was used."),
                        engine.SUGGEST_COL: st.column_config.TextColumn("Suggested from"),
                        "SLA violated (Yes/No)": st.column_config.SelectboxColumn("SLA violated", options=[DASH, "Yes", "No"]),
                        "Correct invoice number": st.column_config.TextColumn("Correct invoice"),
                        "payment_status": st.column_config.TextColumn("Status"),
                        "payment_provider": st.column_config.TextColumn("Provider"),
                        "paid_at (YYYY-MM-DD HH:MM:SS)": st.column_config.TextColumn("paid_at", help="YYYY-MM-DD HH:MM:SS"),
                        "Merchant name": st.column_config.TextColumn("Merchant"),
                        "Reason": st.column_config.TextColumn("Why it is here", width="medium"),
                        engine.CURRENCY_CHOSEN: st.column_config.SelectboxColumn(
                            "Choose currency", options=[DASH] + list(bank.CURRENCIES), width=110,
                            help="Not in IremboPay: choose the currency of this credit (the statement has none)"),
                    })

                ekey = f"review_{bank.CODE}_{period.store_key}"
                no_inv = table["invoice_number"].isna() | table["invoice_number"].astype(str).str.strip().isin(["", "None", "nan"])
                reason = table["Reason"].fillna("").astype(str) if "Reason" in table else pd.Series("", index=table.index)
                again = reason.str.startswith(CREDITED_AGAIN)
                if engine.option(bank, "SEPARATE_CREDITED_AGAIN", False) and again.any():
                    # an invoice credited more than once (BPR): the extra credits in a table of their own, each next to
                    # the credit the report counted (its bank reference, agent reference and value date)
                    ref_col, desc_col = bank.COLUMNS["reference"], bank.COLUMNS["description"]
                    counted = reason.str.extract(r"the (?:credit|request) counted is (\S+)", expand=False).fillna("")
                    stmt, needed = {}, set(counted) - {""}
                    for f in state.files.values():                  # only the rows of those references (a BK month
                        if f.kind == "bank" and ref_col in f.data:  # has 650,000 statement rows)
                            hit = f.data[f.data[ref_col].astype(str).str.strip().isin(needed)]
                            for r, d, v in zip(hit[ref_col], hit.get(desc_col, [""] * len(hit)),
                                               hit.get(paid_col, [""] * len(hit))):
                                stmt.setdefault(str(r).strip(), ("" if pd.isna(d) else str(d), v))
                    table["_c_ref"] = counted
                    table["_c_desc"] = [stmt.get(r, ("", ""))[0] for r in counted]
                    table["_c_when"] = [_fmt_when(stmt.get(r, ("", ""))[1]) for r in counted]
                    table["_ref"] = table[ref_col].fillna("").astype(str) if ref_col in table else ""
                    table["_desc"] = table[desc_col].fillna("").astype(str) if desc_col in table else ""
                    extra = {"_ref": "Bank reference", "_desc": "Agent / description", "_c_ref": "Counted: bank ref",
                             "_c_desc": "Counted: agent / description", "_c_when": "Counted: value date"}
                    parts = []
                    if (~again).any():
                        parts.append(review_editor(table[~again], ekey))
                    # 27/10/2026: a short title; the explanation behind the ⓘ (shown on hover) for whoever needs it
                    st.markdown("**Duplicate Invoice**",
                                help="The bank credited these invoices more than once. The credit already counted is "
                                     "shown on the right (*Counted: …* columns); each row here is the extra credit.\n\n"
                                     "Choose its Report table like any exception. A table that already has the invoice "
                                     "does not count it again - the report's *Report note* says where each credit went."
                                     "\n\nA wrong DOC ID / invoice number: type the right one in *Correct invoice*.")
                    parts.append(review_editor(table[again], ekey + "_again", extra))
                    edited = pd.concat(parts).loc[table.index][shown]
                elif engine.option(bank, "SEPARATE_NO_INVOICE", False) and no_inv.any():
                    # the credits without invoice (BPR: no DOC ID) in a table of their own, under the others
                    parts = []
                    if (~no_inv).any():
                        parts.append(review_editor(table[~no_inv], ekey))
                    st.markdown(f"**Credits without DOC ID ({int(no_inv.sum())})** · the invoice is not on the statement: "
                                "type it in *Correct invoice* when you find it, or choose the table and the currency.")
                    parts.append(review_editor(table[no_inv], ekey + "_noinv"))
                    edited = pd.concat(parts).loc[table.index]
                else:
                    edited = review_editor(table, ekey)
                for c in DROPDOWNS:
                    edited[c] = edited[c].fillna(DASH).replace(DASH, "")
                yes_now = int(edited["Reviewed (Yes/No)"].fillna("").eq("Yes").sum())
                no_table = int((edited["Reviewed (Yes/No)"].fillna("").eq("Yes") & edited["Report table"].fillna("").eq("")).sum())
                st.caption(f"{yes_now} of {len(edited)} marked Yes"
                           + (f" · {no_table} without a Report table (they count as Failed notification)" if no_table else ""))
                # ---- the result at a glance, as chosen now (before saving)
                chosen = edited["Report table"].fillna("")
                now = {t: int(chosen.eq(t).sum()) for t in engine.TABLE_CHOICES}
                now["without a Report table"] = int(chosen.eq("").sum())
                st.markdown(f"**Result:** {result_line(now)}")
    c1, c2, c3 = st.columns([1, 1.5, 1.8])
    if c1.button("← Back", width="stretch"):
        go(2)
    if getattr(res, "to_review", res.not_found) and c3.button("💾  Save decisions", type="primary", width="stretch"):
        full = res.review.copy()
        for c in engine.EDIT_COLS:
            if c in edited:                     # the currency column is shown only for banks without one (BPR)
                full[c] = edited[c].fillna("").astype(str).values
        try:
            engine.save_decisions(BASE_DIR, period, full, bank)
            acc, _ = accepted_files()
            with irembo_loading("Saving and making the report…"):
                state.result = run_reconciliation(acc)
            st.toast("Decisions saved", icon="💾")
            go(3 if state.result.stopped_for_review else 4)
        except Exception as err:                 # 02/11/2026: every error, in plain words (no traceback)
            st.error(friendly_error(err, "Saving the decisions"), icon="⚠️")
    if not res.stopped_for_review and (c3 if not to_review else c2).button(
            "Next: download →", type="secondary" if to_review else "primary", width="stretch"):
        go(4)
    if getattr(res, "currency_to_choose", 0):         # BPR: the only thing left on these rows is their currency
        st.warning(f"**{res.currency_to_choose} credit(s) still need a currency.** They are not in IremboPay (no DOC ID), "
                   "so the statement does not say RWF or USD: choose it in the **Choose currency** column of the "
                   "*Credits without DOC ID* table, then **Save decisions** again.", icon="⚠️")
    if res.not_reviewed:
        st.info("The report is made as soon as every exception is resolved (Reviewed = Yes) and saved.", icon="⏸️")

# =====================================================================================================================
# 14. STEP 5 - REPORT & EXPORT
#     ① summary of the run   ② saved on Drive and sent to Slack (Quick Export removed on 27/10/2026)
#     ③ Custom Report (closed until "Customize Report"): type, sections, views, layout, preview, export
# =====================================================================================================================
elif state.step == 4:     # Report & Export
    res = state.result
    mem = state.get("report_mem")
    if (res is None or res.stopped_for_review or res.report_file is None
            or not mem or mem["name"] != res.report_file.name):           # the report is kept in memory only
        go(2)
    main = next((b for b in res.blocks if b[0] in ("Summary-Monthly", "Summary-Daily")), res.blocks[0])

    # ---- ① the summary of the run
    with st.container(border=True):
        st.markdown('<div class="card-title">📊 Report &amp; Export</div>', unsafe_allow_html=True)
        st.markdown(f"**{bank.FULL_NAME} · {period.name[0].upper() + period.name[1:]}**")
        st.caption(f"Reconciled {res.ran_at:%d %b %Y · %H:%M}"
                   + (f" · compared with {res.compared_with}" if res.compared_with else ""))
        # once the report is made, the reviewed rows are simply in the table their decision chose: they are not
        # counted or listed again here (the decisions are seen in Exception Resolution only)
        # the report's own figures (its summary tables): the same numbers as the Excel, Slack and the dashboard
        fig = engine.report_figures(res.blocks)
        k = st.columns(3, border=True)
        k[0].metric("Processed transaction", f"{fig['processed']:,}",
                    help="Invoices on both sides (statement and IremboPay), each counted once")
        k[1].metric("Received notification", f"{fig['received']:,}", help="Notifications received by Irembo")
        k[2].metric("Received notification rate", f"{fig['rate']:.2%}" if fig["rate"] is not None else "N/A",
                    help="Received notification ÷ Processed transaction")
        st.markdown("  \n".join(f"**{cur}** · Processed transaction {p:,} · Received notification {r:,}"
                                for cur, p, r in fig["currencies"]))
        for level, text in res.messages:
            if level == "warning":                  # only problems are shown (no "all good" messages)
                st.warning(text, icon="⚠️")
        for note in getattr(res, "coverage_note", []):  # a day with no statement: short, the explanation on the ⓘ
            label, days = (note.split(": ", 1) + [""])[:2]
            src = label.replace(" statements", "")
            tip = (f"No {src} statement covers {days}. Either there was no transaction, or the statement is missing "
                   f"- then the payments of {days} are not in this report. Check with {bank.NAME} and run again with "
                   "the statement if needed. This note is only in the app (not in the Slack message).")
            st.markdown(f"<div class='cov-note'>⚠️ No statement for <b>{_esc(days)}</b> ({_esc(src)})"
                        f"<span class='chk-i' tabindex='0'>{HELP_SVG}<span class='chk-tip'>{_esc(tip)}</span></span>"
                        "</div>", unsafe_allow_html=True)
        with st.expander("Summary tables"):
            render_summary(res.blocks, period.report_type, res.merchants)

    # (the Quick Export block was removed on 27/10/2026: the report is saved on Drive below, with its links)

    # ---- saved to Google Drive and sent to Slack automatically (once per report)
    with st.container(border=True):
        st.markdown('<div class="card-title">📤 Saved &amp; shared</div>', unsafe_allow_html=True)
        auto_delivery(res, mem)

    # ---- ③ Custom Report: closed until asked for
    with st.container(border=True):
        # 30/11/2026: when open, ✖ Close is also at the top right (the one under the sections is far down)
        if state.get("customize"):
            h1, h2 = st.columns([5, 1], vertical_alignment="center")
            h1.markdown('<div class="card-title">⚙ Custom Report</div>', unsafe_allow_html=True)
            if h2.button("✖ Close", key="cr_close_top", width="stretch", help="Close the Custom Report"):
                state.customize = state.cr_preview = False
                st.rerun()
        else:
            st.markdown('<div class="card-title">⚙ Custom Report</div>', unsafe_allow_html=True)
        if not state.get("customize"):
            st.caption("Need a different report? Select the sections, visualizations and layout you want to include.")
            if st.button("Customize Report →", key="cr_open"):
                state.customize = True
                st.rerun()
        elif not getattr(res, "sheets", None):      # a run made before this version of the app
            st.info("Run the reconciliation again to customize this report.", icon="ℹ️")
        else:
            groups = engine.chart_groups(period)
            if state.get("cr_type") not in engine.REPORT_TYPES:   # first time, or a type that no longer exists
                state.cr_type = "Full Report"
                apply_report_type()

            st.markdown("**REPORT TYPE**")
            st.radio("Report type", list(engine.REPORT_TYPES), key="cr_type", horizontal=True,
                     captions=[d for d, _ in engine.REPORT_TYPES.values()], on_change=apply_report_type,
                     label_visibility="collapsed")

            st.markdown("**REPORT SECTIONS**")
            st.caption("Select the information to include.")
            s_cols = st.columns(2)
            for i, (key, (title, _, _)) in enumerate(engine.CUSTOM_SECTIONS.items()):
                s_cols[i % 2].checkbox(title, key=f"cr_sec_{key}")
            a1, a2, _ = st.columns([1, 1, 4])
            a1.button("Select all", on_click=tick_all_sections, args=(True,), key="cr_all", width="stretch")
            a2.button("Clear all", on_click=tick_all_sections, args=(False,), key="cr_none", width="stretch")

            chosen = [k for k in engine.CUSTOM_SECTIONS if state.get(f"cr_sec_{k}")]
            if chosen:
                st.markdown("**VISUALIZATION**")
                for key in chosen:
                    title, _, views = engine.CUSTOM_SECTIONS[key]
                    v1, v2, v3, v4 = st.columns([1.4, 1.2, 1, 1], vertical_alignment="center")
                    v1.markdown(title)
                    if state.get(f"cr_as_{key}") not in views:
                        state[f"cr_as_{key}"] = views[0]
                    shown_as = v2.selectbox("Display as", views, key=f"cr_as_{key}", disabled=len(views) == 1,
                                            label_visibility="collapsed")
                    if shown_as in (engine.BAR, engine.LINE):          # chart options: grouping and currency
                        if key == "merchants":                         # a merchant chart: the top 10 merchants
                            v3.caption("Top 10 merchants")
                        else:
                            v3.selectbox("Group by", groups, key=f"cr_by_{key}", label_visibility="collapsed",
                                         format_func=lambda g: f"By {g.lower()}")
                        v4.selectbox("Currency", ["All"] + bank.CURRENCIES, key=f"cr_cur_{key}",
                                     label_visibility="collapsed",
                                     format_func=lambda c: "All currencies" if c == "All" else c)

            st.markdown("**REPORT LAYOUT**")
            l1, l2 = st.columns(2)
            l1.radio("Orientation", ["Landscape", "Portrait"], key="cr_orient", horizontal=True)
            l2.radio("Density", ["Standard", "Compact"], key="cr_density", horizontal=True)
            st.caption("Include in the overview")
            i_cols = st.columns(len(engine.CUSTOM_INCLUDE))
            for col, (key, label) in zip(i_cols, engine.CUSTOM_INCLUDE.items()):
                if f"cr_inc_{key}" not in state:
                    state[f"cr_inc_{key}"] = True
                col.checkbox(label, key=f"cr_inc_{key}")

            content = engine.custom_content(res, custom_options(groups), bank)
            p1, _, p3 = st.columns([1.2, 2, 1])
            if p1.button("👁 Preview Report", key="cr_preview_btn", width="stretch"):
                state.cr_preview = True
            if p3.button("✖ Close", key="cr_close", width="stretch"):
                state.customize = state.cr_preview = False
                st.rerun()
            if state.get("cr_preview"):
                render_custom_preview(content)

            st.markdown("**EXPORT**")
            e1, e2 = st.columns([1, 1.6], vertical_alignment="bottom")
            fmt = e1.radio("Format", ["Excel", "PDF"], key="cr_fmt", horizontal=True)
            if not chosen:
                e2.button("⬇ Generate & Download Report", disabled=True, width="stretch", key="cr_dl_off",
                          help="Select at least one section")
            else:
                try:
                    if fmt == "PDF":
                        data, ext, mime = pdf_report.custom_pdf(content), "pdf", "application/pdf"
                    else:
                        data, ext, mime = engine.custom_excel(content), "xlsx", XLSX_MIME
                    e2.download_button("⬇ Generate & Download Report", data=data,
                                       file_name=f"{content['file_stem']}.{ext}", mime=mime, type="primary",
                                       width="stretch", key="cr_dl")
                except Exception as err:
                    e2.error(f"The custom report could not be made: {err}", icon="⚠️")

    c1, _, c3 = st.columns([1, 1.5, 1.8])
    if c1.button("← Back", width="stretch"):
        go(3)                                   # back to Reconcile & Exception Resolution (one step since 27/10/2026)
    if c3.button("🔄  New report", width="stretch"):
        state.files, state.unopened, state.read_errors, state.result = {}, {}, [], None
        for k in [k for k in state if str(k).endswith("_folder_" + bank.CODE + "_scanned")]:
            del state[k]                        # 02/12/2026: the folders are read again for the new report
        state.customize = state.cr_preview = False
        state.report_mem = state.drive_save = None          # the report leaves memory (it is on Drive if saved)
        state.session_folder.clear()                        # only this session's own temporary folder
        go(1)


# 27/10/2026: the step is drawn - the page loader (shown on a step change) goes away
page_done()
