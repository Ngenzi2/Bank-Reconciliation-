"""
THE DASHBOARD'S MAIN VIEW (22/10/2026): four key cards (Total transactions, Collected amount, Success rate, SLA), then
Transactions over time, Collection overview, Exceptions by type and Top merchants; each chart interactive on the screen (Altair) and drawn as an
SVG for its PDF, with its table.
Every number, curve, slice and line is computed from the facts of the saved reports (services/dashboard.py);
nothing is typed by hand. IremboPay colours: white / pale teal surfaces, dark teal text and figures, brand green for
results that are good, red / amber for problems only.

    kpi_cards / lines / money_bars / merchant_bars / table_html / card_page / alt_lines / alt_money_bars
"""
from __future__ import annotations

import re
import base64
import hashlib
import math
from html import escape

import pandas as pd

TEAL, ACC, PALE, GREEN, AMBER, AMBER_L, BAD, MUT = ("#123239", "#2B8A99", "#EAF4F5", "#99E378", "#D4A72C", "#E9C46A",
                                                     "#C2413D", "#5E7378")


SVG_STYLE = (f"text{{font-family:Nunito,'Segoe UI',Helvetica,Arial,sans-serif}} .dv-ax{{font-size:10.5px;fill:{MUT}}} "
             f".dv-gl{{stroke:#E6EEF0;stroke-dasharray:3 4}} .dv-t1{{font-size:10.5px;fill:#CFE3E6}} "
             f".dv-t2{{font-size:15px;fill:#fff;font-weight:800}} .dv-dc{{font-size:28px;font-weight:800;fill:{TEAL}}} "
             f".dv-ds{{font-size:11.5px;fill:{MUT}}}")


def _img(svg: str, style: str = "width:100%;display:block") -> str:
    """An SVG drawing as an <img> (Streamlit removes inline <svg> from its HTML); its text styles go inside it."""
    svg = svg.replace("<svg ", '<svg xmlns="http://www.w3.org/2000/svg" ', 1)
    svg = svg.replace(">", f"><style>{SVG_STYLE}</style>", 1)
    return f'<img alt="" style="{style}" src="data:image/svg+xml;base64,{base64.b64encode(svg.encode()).decode()}"/>'


def short(v: float, digits: int = 1) -> str:
    for size, unit in ((1e9, "B"), (1e6, "M"), (1e3, "K")):
        if abs(v) >= size:
            return f"{v / size:,.{digits}f}{unit}"
    return f"{v:,.0f}"


# ---- drawings ------------------------------------------------------------------------------------------------------
def _smooth(pts, floor=None):
    """A smooth curve through the points that never goes above or below its two neighbours (monotone cubic,
    Fritsch-Carlson): between two weeks it shows no value higher or lower than theirs, so no false peak."""
    n = len(pts)
    h = [pts[i + 1][0] - pts[i][0] for i in range(n - 1)]
    dl = [(pts[i + 1][1] - pts[i][1]) / h[i] for i in range(n - 1)]
    m = [dl[0]] + [0.0 if dl[i - 1] * dl[i] <= 0 else (dl[i - 1] + dl[i]) / 2 for i in range(1, n - 1)] + [dl[-1]]
    for i in range(n - 1):
        if dl[i] == 0:
            m[i] = m[i + 1] = 0.0
            continue
        a, b = m[i] / dl[i], m[i + 1] / dl[i]
        if a * a + b * b > 9:
            t = 3 / math.sqrt(a * a + b * b)
            m[i], m[i + 1] = t * a * dl[i], t * b * dl[i]
    path = f"M{pts[0][0]:.1f},{pts[0][1]:.1f}"
    for i in range(n - 1):
        (x1, y1), (x2, y2) = pts[i], pts[i + 1]
        path += (f" C{x1 + h[i] / 3:.1f},{y1 + m[i] * h[i] / 3:.1f} {x2 - h[i] / 3:.1f},{y2 - m[i + 1] * h[i] / 3:.1f} "
                 f"{x2:.1f},{y2:.1f}")
    return path


def _nice(vmax: float):
    """(axis top, step) with about 4 steps: 1, 2, 2.5, 5 x 10^n."""
    if vmax <= 0:
        return 1, 1
    raw = vmax / 4
    mag = 10 ** math.floor(math.log10(raw))
    step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
    return step * math.ceil(vmax / step), step


def _axis(L, R, T, B, top, step):
    out, v = "", 0.0
    while v <= top + 1e-9:
        y = B - v / top * (B - T)
        out += (f'<line x1="{L}" x2="{R}" y1="{y:.1f}" y2="{y:.1f}" class="dv-gl"/>'
                f'<text x="{L - 8}" y="{y + 4:.1f}" class="dv-ax" text-anchor="end">{short(v) if v else "0"}</text>')
        v += step
    return out


STYLE = f'''<style>
.dv{{font-family:"Nunito","Segoe UI",system-ui,sans-serif;color:{TEAL}}}
.dv-hero{{margin:0 0 16px}} .dv-hl{{font-size:14px;font-weight:800;color:{MUT}}}
.dv-hv{{font-size:46px;font-weight:800;letter-spacing:-1px;color:{TEAL};display:flex;align-items:center;gap:14px;line-height:1.15}}
.dv-hp{{font-size:14.5px;color:{MUT};margin-top:4px}} .dv-hp b{{color:{TEAL}}}
.dv-grid{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr)) minmax(0,1.25fr);gap:16px}}
.dv-card{{background:#fff;border:1px solid #E1EEF0;border-radius:18px;padding:18px 18px;box-shadow:0 4px 16px rgba(18,50,57,.06);min-width:0}}
.dv-s2{{grid-column:span 2}} .dv-s3{{grid-column:span 3}}
.dv-k .dv-ic svg{{width:38px;height:38px}} .dv-kl{{font-size:13.5px;font-weight:800;color:{MUT};margin-top:10px}}
.dv-kv{{font-size:26px;font-weight:800;margin:4px 0 10px;color:{TEAL}}}
.dv-kf{{display:flex;justify-content:space-between;align-items:center;gap:6px}}
.dv-go{{width:28px;height:28px;border-radius:50%;background:{PALE};display:flex;align-items:center;justify-content:center;
  font-size:19px;color:{TEAL}!important;text-decoration:none!important;flex:none}}
.dv-ks{{font-size:12px;color:{MUT};margin-top:8px}}
.dv-pill{{font-size:12px;font-weight:800;padding:3px 9px;border-radius:999px;white-space:nowrap}}
.dv-pill.g{{background:{GREEN};color:{TEAL}}} .dv-pill.r{{background:#FBE5E4;color:{BAD}}}
.dv-pill.a{{background:#FBF0DC;color:#8A5B00}} .dv-pill.n{{background:#EEF2F3;color:{MUT}}}
.dv-hv .dv-pill{{font-size:17px;padding:5px 12px}}
.dv-ct{{display:flex;justify-content:space-between;align-items:center;margin-bottom:4px}}
.dv-ct h3{{margin:0;font-size:17px;color:{TEAL};font-weight:800;padding:0}} .dv-ct small{{color:{MUT};font-size:12px;font-weight:700}}
.dv-sub{{font-size:12px;color:{MUT};margin-bottom:6px}}
.dv-ch{{width:100%;display:block}} .dv-ax{{font-size:10.5px;fill:{MUT}}} .dv-gl{{stroke:#E6EEF0;stroke-dasharray:3 4}}
.dv-t1{{font-size:10.5px;fill:#CFE3E6}} .dv-t2{{font-size:15px;fill:#fff;font-weight:800}}
.dv-row{{display:flex;align-items:center;gap:10px;padding:10px 0;border-top:1px solid #EEF3F4}} .dv-row:first-of-type{{border-top:0}}
.dv-ri{{width:32px;height:32px;border-radius:9px;background:{PALE};display:flex;align-items:center;justify-content:center;
  color:{TEAL};font-weight:800;flex:none}}
.dv-rn{{font-weight:800;font-size:13.5px}} .dv-rs{{font-size:11.5px;color:{MUT}}} .dv-row .dv-pill{{margin-left:auto}}
.dv-dwrap{{display:flex;align-items:center;justify-content:space-between;gap:10px}}
.dv-dc{{font-size:28px;font-weight:800;fill:{TEAL}}} .dv-ds{{font-size:11.5px;fill:{MUT}}}
.dv-lg{{display:flex;gap:9px;align-items:flex-start;margin:9px 0;font-size:13.5px}}
.dv-dot{{width:11px;height:11px;border-radius:50%;margin-top:4px;flex:none}} .dv-mut{{color:{MUT};font-size:12px}}
.dv-wk{{max-width:280px;margin-top:8px}} .dv-empty{{font-size:13px;color:{MUT};padding:16px 0}}
@media (max-width:1100px){{.dv-grid{{grid-template-columns:repeat(2,minmax(0,1fr))}} .dv-s2,.dv-s3{{grid-column:span 2}}}}
</style>'''


# ---- the PDF of the view: the same blocks as on the screen (the same HTML), printed by Chrome --------------------
def _chrome() -> str | None:
    """Google Chrome (or Chromium / Edge) on this computer, used to print the view as a PDF; None if there is none."""
    import shutil
    from pathlib import Path
    for p in ("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
              "/Applications/Chromium.app/Contents/MacOS/Chromium",
              "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
              r"C:\Program Files\Google\Chrome\Application\chrome.exe",
              r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"):
        if Path(p).exists():
            return p
    return next((w for w in map(shutil.which, ("google-chrome", "chromium", "chromium-browser", "chrome")) if w), None)


def print_page(grid: str, scope: str, period: str, compared: str, currencies: list, made: str) -> str:
    """One A4 landscape page: a band (bank, period, compared with, currencies, when it was made, all from the view
    on the screen), then the blocks of the view."""
    cur_txt = (f"amounts in {' and '.join(currencies)} (each on its own)" if len(currencies) > 1
               else f"amounts in {currencies[0]}" if currencies else "")
    band = (f'<div class="pb"><div class="pl"><div class="pk">{escape(scope.upper())}</div>'
            f'<div class="pt">Reports Dashboard</div><div class="ps">{escape(period)}'
            f'{" · " + escape(cur_txt) if cur_txt else ""}</div></div><div class="pr">'
            f'<div class="pm">PERIOD</div><div class="pv">{escape(period)}</div>'
            f'<div class="pm">COMPARED WITH</div><div class="pv">{escape(compared or "—")}</div>'
            f'<div class="pm">GENERATED ON</div><div class="pv">{escape(made)}</div></div></div>')
    return f'''<!doctype html><html><head><meta charset="utf-8">
<link href="https://fonts.googleapis.com/css2?family=Nunito:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>
@page {{size: A4 landscape; margin: 8mm;}}
html, body {{margin: 0; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact;}}
body {{width: 1680px; zoom: .62; font-family: Nunito, "Segoe UI", system-ui, sans-serif;}}
.dv-grid {{grid-template-columns: repeat(4, minmax(0, 1fr)) minmax(0, 1.25fr) !important; gap: 14px !important;}}
.dv-s2 {{grid-column: span 2 !important;}}
.dv-card {{break-inside: avoid; box-shadow: none !important;}}
.dv-go {{display: none !important;}}
.dv-s2 > img {{height: 235px !important;}}
.dv-card > img {{max-height: 190px;}}
.pb {{background: {TEAL}; border-left: 9px solid {GREEN}; border-radius: 12px; display: flex; margin-bottom: 16px;
      font-family: Helvetica, Arial, sans-serif; color: #fff;}}
.pl {{flex: 1; padding: 26px 34px; display: flex; flex-direction: column; justify-content: center;}}
.pk {{color: {GREEN}; font-weight: 700; font-size: 19px; letter-spacing: .02em;}}
.pt {{font-size: 40px; font-weight: 700; margin: 2px 0 6px;}} .ps {{font-size: 19px; color: #D6E4E6;}}
.pr {{width: 400px; border-left: 1px solid rgba(255,255,255,.14); padding: 20px 32px;}}
.pm {{font-size: 16px; color: #D6E4E6; margin-top: 8px;}} .pm:first-child {{margin-top: 0;}}
.pv {{font-size: 19px; font-weight: 700;}}
</style></head><body>
{band}{grid}
</body></html>'''


def pdf(page_html: str, timeout: int = 60) -> bytes:
    """The PDF of a page printed by headless Chrome. RuntimeError when Chrome is missing or fails."""
    import subprocess
    import tempfile
    from pathlib import Path
    chrome = _chrome()
    if chrome is None:
        raise RuntimeError("Google Chrome was not found on this computer")
    with tempfile.TemporaryDirectory() as tmp:
        src, out = Path(tmp) / "dashboard.html", Path(tmp) / "dashboard.pdf"
        src.write_text(page_html, encoding="utf-8")
        run = subprocess.run([chrome, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                              "--run-all-compositor-stages-before-draw", "--virtual-time-budget=4000",
                              f"--user-data-dir={tmp}/profile", f"--print-to-pdf={out}", src.as_uri()],
                             capture_output=True, timeout=timeout)
        if not out.exists() or out.stat().st_size == 0:
            raise RuntimeError(f"Chrome could not print the PDF ({run.stderr.decode(errors='ignore')[-300:]})")
        return out.read_bytes()


# =====================================================================================================================
# THE DASHBOARD (22/10/2026): four key cards, then two rows of two charts, each chart with a Table view and a PDF
# =====================================================================================================================
USD_C, EXC = ("#2E7D4F", {"SLA violated": BAD, "Paid with other channel": AMBER, "Pending notification": "#E58A2C"})


def _arrow(now, before, good_up=True, points=False, fmt=lambda v: f"{v:,}"):
    """'↗ 2.1% from 4,290' (green when good, red when bad), or None when there is nothing to compare with."""
    if now is None or before is None:
        return None
    if points:
        diff = (now - before) * 100
        if abs(diff) < 0.005:
            return f'<span class="dk-n">= no change from {fmt(before)}</span>'
        txt, up = f"{abs(diff):.2f} pts", diff > 0
    else:
        if not before:
            return None
        x = (now - before) / before * 100
        if abs(x) < 0.05:
            return f'<span class="dk-n">= no change from {fmt(before)}</span>'
        txt, up = f"{abs(x):.1f}%", x > 0
    good = up == good_up
    return f'<span class="{"dk-g" if good else "dk-r"}">{"↗" if up else "↘"} {txt}</span> from {fmt(before)}'


def followup_progress(done: int, total: int, received: dict, still_open: dict, by_bank: list, label: str,
                      only_resolved: bool = False) -> str:
    """18/11/2026, the Follow-up page: what is completed (a decision recorded) and what remains, as a success.
    received: {currency: amount} marked "Received later"; still_open: {currency: amount} of the remaining items;
    by_bank: [(bank, completed, remaining)]. label: the period and filters shown (the same items as the cards).
    only_resolved (27/11/2026, Show -> Resolved): the resolved items only, nothing about the pending ones."""
    ok, ok_l, left, left_l, left_d = "#2E7D4F", "#DFF3E6", "#D4A72C", "#FBF1D9", "#9A7414"
    pct = done / total * 100 if total else 0
    money = lambda amounts: " · ".join(f"{escape(c)} {v:,.0f}" for c, v in amounts.items() if v)
    # 18/11/2026: by bank as a table without lines: each number right under its heading
    if only_resolved:                  # 27/11/2026: one green bar per bank, as long as its share of the resolved items
        top = max((d for _, d, _ in by_bank), default=0) or 1
        rows = "".join(
            f'<tr><td>{escape(name)}</td><td class="fp-bt"><span class="fp-sb"><i style="width:{d / top * 100:.0f}%;'
            f'background:{ok}"></i></span></td><td class="fp-num" style="color:{ok}">{d:,}</td></tr>'
            for name, d, _ in by_bank if d)
        rows = ('<tr class="fp-gap"><td colspan="3"></td></tr>' + rows) if rows else ""
        tiles = (f'<div class="fp-tile" style="background:{ok_l}"><div class="fp-n" style="color:{ok}">{done:,}</div>'
                 f'<div class="fp-l">RESOLVED</div><div class="fp-m">'
                 f'{money(received) + " received later" if money(received) else "nothing received later yet"}</div></div>')
        right = (f'<table class="fp-tb"><tr><th>BY BANK</th><th></th><th class="fp-num">resolved</th></tr>{rows}</table>'
                 if rows else '<div class="fp-s">No item resolved yet</div>')
    banks = "".join(
        f'<tr><td>{escape(name)}</td><td class="fp-bt"><span class="fp-sb"><i style="width:{d / (d + n) * 100:.0f}%;'
        f'background:{ok}"></i><i style="width:{n / (d + n) * 100:.0f}%;background:{left}"></i></span></td>'
        f'<td class="fp-num" style="color:{ok}">{d:,}</td><td class="fp-num" style="color:{left_d}">{n:,}</td></tr>'
        for name, d, n in by_bank if d + n)
    # 18/11/2026: an empty row under the headings takes any extra height, so the last bank is level with the
    # "% resolved" line of the left block (both rows 32px, both blocks ending at the same bottom)
    if banks:
        banks = '<tr class="fp-gap"><td colspan="4"></td></tr>' + banks
    return (STYLE_D + f"""<style>
.fp{{border:1px solid #E1EEF0;border-radius:16px;padding:20px 26px;background:linear-gradient(180deg,#FBFEFC,#fff);
font-family:Nunito,'Segoe UI',sans-serif;color:{TEAL};box-shadow:0 2px 6px rgba(18,50,57,.05)}}
.fp-t{{display:flex;justify-content:space-between;align-items:center;gap:12px}}
.fp-k{{font-size:13px;font-weight:800;letter-spacing:.08em;color:{MUT};display:flex;gap:9px;align-items:center}}
.fp-k i{{width:24px;height:24px;border-radius:50%;background:{ok_l};color:{ok};display:grid;place-items:center;
font-style:normal}}
.fp-p{{font-size:12.5px;color:{MUT};background:{PALE};padding:4px 11px;border-radius:20px;font-weight:700}}
.fp-g{{display:grid;grid-template-columns:1fr 1fr;gap:32px;margin-top:16px;align-items:stretch}}
.fp-left{{display:flex;flex-direction:column}}             /* 18/11/2026: as tall as the bank table, tops level */
.fp-tiles{{display:grid;grid-template-columns:1fr 1fr;gap:12px;flex:1}}
.fp-tile{{border-radius:12px;padding:13px 15px}}
.fp-n{{font-size:30px;font-weight:800;line-height:1}}
.fp-l{{font-size:12.5px;color:{MUT};margin-top:5px;font-weight:800;letter-spacing:.04em}}
.fp-m{{font-size:13px;margin-top:6px;font-weight:700}}
.fp-bar{{display:flex;height:11px;border-radius:8px;overflow:hidden;background:{PALE};flex:1}}
.fp-s{{font-size:13px;color:{MUT};margin-top:7px}}
.fp-foot{{height:32px;display:flex;align-items:center;margin-top:8px}}
.fp-under{{height:20px;line-height:20px;margin-top:2px}}      /* under the bar; the bank table keeps the same room */
.fp-right{{display:flex;flex-direction:column;padding-bottom:22px}}
.fp-tb{{width:100%;border-collapse:collapse;font-size:14px;flex:1}}
.fp-tb th,.fp-tb td{{border:0;padding:0;background:none;vertical-align:middle}}
.fp-tb tr:not(.fp-gap) td{{height:32px}} .fp-tb tr.fp-gap td{{height:auto}} .fp-tb th{{height:22px}}
.fp-tb th{{font-size:12px;font-weight:800;color:{MUT};text-align:left;padding:0 0 6px;line-height:1.2}}
.fp-tb td:first-child{{white-space:nowrap;padding-right:14px}}
.fp-tb th:first-child{{letter-spacing:.07em}}
.fp-tb .fp-bt{{width:48%;padding:0 18px 0 12px}}
.fp-tb .fp-num,.fp-tb th.fp-num{{width:90px;text-align:center;vertical-align:middle;font-weight:800;
font-variant-numeric:tabular-nums}}
.fp-tb th.fp-num{{font-weight:700}}
.fp-tb th.fp-num::before{{content:"";display:inline-block;width:9px;height:9px;border-radius:3px;margin-right:5px}}
.fp-sb{{display:flex;height:9px;border-radius:6px;overflow:hidden;background:{PALE}}}
.fp-sb i{{display:block;height:100%}}
@media (max-width:900px){{.fp-g{{grid-template-columns:1fr}}}}
</style>""" + (f"""<style>.fp-tiles.fp-one{{grid-template-columns:1fr}}</style><div class="fp"><div class="fp-t">
<div class="fp-k"><i>✓</i>FOLLOW-UP · RESOLVED</div><div class="fp-p">{escape(label)}</div></div><div class="fp-g">
<div class="fp-left"><div class="fp-tiles fp-one">{tiles}</div>
<div class="fp-s fp-under">{done:,} item{"s" if done != 1 else ""} with a decision saved</div></div>
<div class="fp-right">{right}</div></div></div>
<style>.fp-tb th.fp-num:nth-child(3)::before{{background:{ok}}}</style>""" if only_resolved else f"""<div class="fp"><div class="fp-t"><div class="fp-k"><i>✓</i>FOLLOW-UP PROGRESS</div>
<div class="fp-p">{escape(label)}</div></div><div class="fp-g"><div class="fp-left"><div class="fp-tiles">
<div class="fp-tile" style="background:{ok_l}"><div class="fp-n" style="color:{ok}">{done:,}</div>
<div class="fp-l">RESOLVED</div><div class="fp-m">{money(received) + " received later" if money(received) else "nothing received later yet"}</div></div>
<div class="fp-tile" style="background:{left_l}"><div class="fp-n" style="color:{left_d}">{total - done:,}</div>
<div class="fp-l">PENDING</div><div class="fp-m">{money(still_open) + " still to follow up" if money(still_open) else "nothing left"}</div></div>
</div><div class="fp-foot"><div class="fp-bar"><i style="width:{pct:.0f}%;background:{ok}"></i><i style="width:{100 - pct:.0f}%;background:{left}"></i></div></div>
<div class="fp-s fp-under"><b>{pct:.0f}%</b> resolved · {done:,} of {total:,} items</div></div>
<div class="fp-right">{f'<table class="fp-tb"><tr><th>BY BANK</th><th></th><th class="fp-num">resolved</th><th class="fp-num">pending</th></tr>{banks}</table>' if banks else '<div class="fp-s">No item</div>'}</div>
</div></div>
<style>.fp-tb th.fp-num:nth-child(3)::before{{background:{ok}}} .fp-tb th.fp-num:nth-child(4)::before{{background:{left}}}</style>"""))


def rate_bar(rate, pending: int, target: float | None = None) -> str:
    """30/11/2026: under the SUCCESS RATE: a bar of the rate (teal), the rest up to 100% in amber (not received), a
    mark at the target (Settings), then the pending notifications ("12 pending": paid twice not included). The bar runs from 0% to 100%."""
    if rate is None:
        return ""
    if target is None:
        from services import dashboard
        target = dashboard.TARGET_RECEIPT
    lo = 0.0
    at = lambda v: max(0.0, min(100.0, (v - lo) / (1 - lo) * 100))
    tgt = f"{target * 100:.1f}".rstrip("0").rstrip(".") + "%"
    return (f'<div class="dk-rb"><i style="width:{at(rate):.2f}%"></i><b style="left:{at(target):.2f}%" '
            f'title="target {tgt}"></b></div>'
            f'<div class="dk-rl"><span>{lo * 100:.0f}%</span><span>target {tgt} ▲</span></div>'
            # 30/11/2026: the "N pending" line is switched off for now (to bring back: remove the # below)
            # f'<div class="dk-rt"><b>{max(pending, 0):,}</b> pending</div>'
            )


def rate_target(target: float | None = None) -> str:
    """30/11/2026: the target in a green tile, the lower half of the SUCCESS RATE card."""
    if target is None:
        from services import dashboard
        target = dashboard.TARGET_RECEIPT
    tgt = f"{target * 100:.1f}".rstrip("0").rstrip(".") + "%"
    return f'<div class="dk-tg"><span>Target</span><b>{tgt}</b><i>notifications received</i></div>'


def rate_rows(now: dict) -> str:
    """30/11/2026: under the SUCCESS RATE, one row per currency (its rate and its pending notifications) - only when more
    than 2 currencies had payments: the COLLECTED AMOUNT card then has a second row of tiles, and the two cards stay
    the same height. With 1 or 2 currencies the card stays as it was."""
    order = ["RWF", "USD", "EUR", "GBP"]
    by = {c: v for c, v in (now.get("by_currency") or {}).items() if v.get("processed")}
    if len(by) <= 2:
        return ""
    curs = [c for c in order if c in by] + sorted(c for c in by if c not in order)
    pct = lambda r: f"{r * 100:.1f}".rstrip("0").rstrip(".") + "%"
    return ('<div class="dk-fu dk-rc">' + "".join(
        f'<div><span><b>{escape(c)}</b>{pct(by[c].get("received", 0) / by[c]["processed"])}</span>'
        f'<span>{(now["pending_open"].get(c, 0) if "pending_open" in now else by[c].get("pending", 0)):,} pending</span>'
        '</div>' for c in curs)
        + "</div>")


MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December"]


def period_names(span: str, span_before: str) -> tuple:
    """01/12/2026: the names over the two numbers of a comparison (big, small), for every kind of period:
    month 'October' / 'OCT' · week 'Week 2 · Oct' / 'W2 OCT' · day '05/10' · quarter 'Q4 2026' / 'Q4' ·
    year '2026' · several months 'Jul–Sep 2026' / 'JUL–SEP'. When the two short names are the same (October 2025 vs
    October 2026, Q4 vs Q4), the year is added."""
    def one(x):
        x = (x or "").strip()
        m = re.match(r"^(" + "|".join(MONTHS) + r") (\d{4})$", x)                     # October 2026
        if m:
            return m.group(1), m.group(1)[:3].upper(), m.group(2)
        m = re.match(r"^Week (\d+) · (\w+) (\d{4})", x)                              # Week 2 · October 2026 (05/10)
        if m:
            return f"Week {m.group(1)} · {m.group(2)[:3]}", f"W{m.group(1)} {m.group(2)[:3].upper()}", m.group(3)
        m = re.match(r"^\w+day (\d{2}/\d{2})/(\d{4})$", x)                           # Monday 05/10/2026
        if m:
            return m.group(1), m.group(1), m.group(2)
        m = re.match(r"^(Q\d) (\d{4})$", x)                                           # Q4 2026
        if m:
            return f"{m.group(1)} {m.group(2)}", m.group(1), m.group(2)
        m = re.match(r"^(\w{3}) (\d{4}) – (\w{3}) (\d{4})$", x)                       # Jul 2026 – Sep 2026
        if m:
            return f"{m.group(1)}–{m.group(3)} {m.group(4)}", f"{m.group(1)}–{m.group(3)}".upper(), m.group(4)
        if re.match(r"^\d{4}$", x):                                                     # 2026
            return x, x, x
        return (x or "Before"), (x or "Before").upper()[:10], ""
    (a, sa, ya), (b, sb, yb) = one(span), one(span_before)
    if sa == sb and ya != yb:                          # the same name in two years: say the year
        sa, sb = f"{sa} {ya[-2:]}".strip(), f"{sb} {yb[-2:]}".strip()
        if a == b:
            a, b = f"{a} {ya}", f"{b} {yb}"
    return a, b, sa, sb


def _chip(now, before, good_up=True, points=False) -> str:
    """01/12/2026: the change between the two periods in a small coloured label: '↘ 15.3%', '↗ 0.37 pts',
    '= no change', 'new' (nothing before), or an empty label (nothing in either period) that keeps the place."""
    if not now and not before:
        return '<u class="dk-ch dk-chn" style="visibility:hidden">–</u>'
    if points:
        if now is None or before is None:
            return '<u class="dk-ch dk-chn">–</u>'
        diff = (now - before) * 100
        if abs(diff) < 0.005:
            return '<u class="dk-ch dk-chn">= no change</u>'
        txt, up = f"{abs(diff):.2f} pts", diff > 0
    else:
        if not before:
            return '<u class="dk-ch dk-chn">new</u>'
        x = (now - before) / before * 100
        if abs(x) < 0.05:
            return '<u class="dk-ch dk-chn">= no change</u>'
        txt, up = f"{abs(x):.1f}%", x > 0
    return f'<u class="dk-ch {"dk-chg" if up == good_up else "dk-chr"}">{"↗" if up else "↘"} {txt}</u>'


def _tri(title: str, a: str, b: str, chip: str, la: str, lb: str, cls: str = "") -> str:
    """01/12/2026: a title, then this period's number, the change, and the earlier period's number (both large)."""
    return (f'<div class="dk-w">{title}</div><div class="dk-tri"><div><em>{la}</em><b class="{cls}">{a}</b></div>'
            f'<div class="dk-mid">{chip}</div><div><em>{lb}</em><b class="dk-pv">{b}</b></div></div>')


def kpi_cards(now: dict, before: dict | None, fu: dict | None = None, per_view: int | None = None,
              later: dict | None = None, span: str = "", span_before: str = "") -> str:
    """COLLECTED AMOUNT (23/11/2026: processed, the money in our bank accounts, with the notified amount under it;
    each currency on its own, never added) · RATE (received notification ÷ processed transaction) · TRANSACTIONS
    (processed) · SLA (% violated). With a comparison: the change; else what it is.
    per_view (12/11/2026): show that many cards, the others behind the ‹ › arrows (the page's PDF: every card).
    later (24/11/2026, ⚙ Figures "Latest"): {currency: amount received later}, already in now's notified amount;
    shown in the hover box as "in the reports" + "received later"."""
    money = lambda t, m: {c: a.get(m, 0.0) for c, a in (t or {}).get("amounts", {}).items()}
    amt, amt_b = money(now, "processed"), (money(before, "processed") if before else None)
    notified = money(now, "received")
    order = ["RWF", "USD", "EUR", "GBP"]
    curs = [c for c in order if c in amt] + sorted(c for c in amt if c not in order)
    # 30/11/2026: the tiles always show RWF, USD, EUR and GBP (a currency with nothing in the period: a grey 0 tile),
    # so the COLLECTED AMOUNT card keeps the same two rows whatever the period
    tile_curs = order + [c for c in curs if c not in order]
    rate = lambda t: t["received"] / t["processed"] if t and t["processed"] else None
    sla = lambda t: t["sla"] / t["processed"] if t and t["processed"] else None
    pend = lambda t: t.get("pending", 0) / t["processed"] if t and t["processed"] else None
    # a share above 0 that would round to 0 (e.g. 1 of 50,000) is shown as "<0.01%", never as "0.00%"
    pct = lambda v, n=2: ("N/A" if v is None else f"<{10 ** -n:.{n}f}%" if 0 < v * 100 < 0.5 * 10 ** -n
                          else f"{v * 100:.{n}f}%")
    # 20/11/2026: one tile per currency in the IremboPay colours (dark teal, the currency in lime green); a currency
    # with nothing collected in the period is greyed out. 23/11/2026: the notified amount under the collected one.
    # 24/11/2026: 3 decimals (a follow-up update shows: 1.483B -> 1.484B); the full amounts in a hover box like the
    # charts' (with "Latest": what the reports said and what was received later)
    sym = {"USD": "$ ", "EUR": "€ ", "GBP": "£ "}

    def tip(c):
        n = notified.get(c, 0.0)
        rows_ = [("Collected", f"{amt.get(c, 0.0):,.0f}"), ("Notified", f"{n:,.0f}")]
        if later is not None and later.get(c):
            rows_ += [("in the reports", f"{n - later[c]:,.0f}"), ("received later", f"+{later[c]:,.0f}")]
        return (f'<div class="dk-tip"><table><tr><td>{c}</td><td></td></tr>'
                + "".join(f"<tr><td>{k}</td><td>{v}</td></tr>" for k, v in rows_) + "</table></div>")
    amount_big = ('<div class="dk-cur">' + "".join(
        f'<div class="dk-ct{"" if amt.get(c) else " dk-c0"}"><span>{sym.get(c, "")}{c}</span>'
        f'<b>{short(amt[c], 3) if amt.get(c) else "0"}</b>'
        f'<i>Notified {short(notified.get(c, 0.0), 3) if notified.get(c) else "0"}</i>{tip(c)}</div>' for c in tile_curs)
                  + "</div>") if curs else "–"

    def rows(label, top, pairs, tail=""):
        """09/11/2026: the FOLLOW-UP card's design - a label (or the change), a line, then label | number rows."""
        lines = "".join(f'<div><span>{k}</span><b>{v:,}</b></div>' for k, v in pairs)
        return f'{top or label}<div class="dk-fu">{lines}</div>{tail}'

    pend_money = {c: v for c in curs if (v := (now.get("amounts", {}).get(c, {}) or {}).get("pending", 0.0))}
    amount_sub = (" · ".join(f"{c} " + (_arrow(amt[c], amt_b.get(c), fmt=lambda v: short(v)) or "no earlier figure")
                             for c in curs) if amt_b is not None else "Total collected (money in our bank accounts)")
    cards = [
        # 20/11/2026: TRANSACTIONS first, the AMOUNT in the middle, then RATE
        # 23/11/2026: processed and notified each in a box, in the colours of the Collection overview chart
        # (dark = processed / collected, light teal = notified); the change vs before under the processed one
        ("TOTAL TRANSACTIONS", "tx",
         f'<div class="dk-bx dk-pt"><b>{now["processed"]:,}</b><span><i class="dk-dot" style="background:{TEAL}">'
         '</i>Processed transactions in this period</span></div>',
         (_arrow(now["processed"], before["processed"]) if before else "")
         + f'<div class="dk-bx dk-nt"><b>{now["received"] + now.get("later", 0):,}</b><span><i class="dk-dot" style="background:{ACC}">'
           '</i>Notified transactions in this period</span></div>'),
        ("COLLECTED AMOUNT", "money", amount_big, amount_sub),
        # 30/11/2026: the upper half = the rate, what it is and the bar; the lower half = the target (green tile)
        ("SUCCESS RATE", "rate", pct(rate(now)) + '<div class="dk-sd">'
         + (_arrow(rate(now), rate(before), points=True, fmt=pct) if before else "Received notification ÷ processed transaction")
         + rate_bar(rate(now), sum(now["pending_open"].values()) if "pending_open" in now else now.get("pending", 0))
         # 30/11/2026: the rows per currency are switched off for now (to bring back: remove the # below)
         # + rate_rows(now)
         + "</div>", rate_target()),
        ("SLA", "sla", pct(sla(now), 1),
         rows("Violated", _arrow(sla(now), sla(before), good_up=False, points=True, fmt=lambda v: pct(v, 1))
              if before else None, [("Violated", now["sla"]), ("Processed", now["processed"])])),
        # 27/10/2026: pending notifications ÷ processed (debited at the bank, never notified to IremboPay)
        ("PENDING", "pending", pct(pend(now)),             # 27/10/2026: 2 decimals (4 of 10,506 = 0.04%, not 0.0%)
         rows("Not notified", _arrow(pend(now), pend(before), good_up=False, points=True, fmt=pct) if before else None,
              [("Not notified", now.get("pending", 0)), ("Processed", now["processed"])],
              " · ".join(f"{c} {v:,.0f}" for c, v in pend_money.items()) + " not notified" if pend_money else "")),
    ]
    if before:
        # 01/12/2026 (month to month): each figure of the two periods side by side, both large, the change between
        # them; the currency tiles show the two amounts only (no "Notified" line)
        la, lb, sa, sb = period_names(span, span_before)
        got = lambda t: t["received"] + t.get("later", 0)
        tx = (f'<div class="dk-bx dk-pt dk-cmp">' + _tri("Processed", f'{now["processed"]:,}', f'{before["processed"]:,}',
                                                          _chip(now["processed"], before["processed"]), la, lb) + "</div>",
              f'<div class="dk-bx dk-nt dk-cmp">' + _tri("Notified to Irembo", f"{got(now):,}", f"{got(before):,}",
                                                          _chip(got(now), got(before)), la, lb, "dk-ac") + "</div>")
        # two amounts in one tile: billions with 3 decimals (1.437B), thousands and millions with 1 (912.1K)
        tile_amt = lambda v: "0" if not v else short(v, 3 if abs(v) >= 1e9 else 1)
        tiles = ('<div class="dk-cur dk-cmp">' + "".join(
            f'<div class="dk-ct{"" if amt.get(c) or amt_b.get(c) else " dk-c0"}"><span>{sym.get(c, "")}{c}</span>'
            f'<div class="dk-tp"><div><em>{sa}</em><b>{tile_amt(amt.get(c))}</b></div>'
            f'<div><em>{sb}</em><b class="dk-pv">{tile_amt(amt_b.get(c))}</b></div></div>'
            f'{_chip(amt.get(c, 0.0), amt_b.get(c, 0.0))}{tip(c)}</div>' for c in tile_curs) + "</div>")
        rate_now = rate(now)
        cards[0] = ("TOTAL TRANSACTIONS", "tx", tx[0], tx[1])
        cards[1] = ("COLLECTED AMOUNT", "money", tiles, "Collected: the money in our bank accounts")
        cards[2] = ("SUCCESS RATE", "rate", '<div class="dk-cmpr">' + _tri("Notified", pct(rate_now), pct(rate(before)),
                                                                            _chip(rate_now, rate(before), points=True), la, lb)
                    + rate_bar(rate_now, 0) + "</div>", rate_target())

    # the follow-up after the report (services/followup.py): the report's figures are never changed, the follow-up
    # is shown next to them
    if fu is not None:
        if fu.get("followed"):
            s = fu["summary"]
            # 30/10/2026: the money still to follow up is shown on the FOLLOW-UP card only, not on AMOUNT
            # 03/11/2026: no "% after follow-up" line on RECEIVED; the card shows the report's own rate only
            # 12/11/2026: red when less than half is checked (not when an item is overdue)
            red = " dk-red" if s["resolved"] * 2 < s["total"] else ""
            if s["total"]:
                # 30/10/2026: "4 / 75" then "Checked", the open items per type, and the money still open
                rows = "".join(f'<div><span>{t}</span><b>{s["by_type"][t][0]:,}</b></div>'
                               for t in fu.get("types", ("Pending", "Paid twice")))
                sub = (f'Resolved<div class="dk-fu">{rows}</div>'    # 18/11/2026: "Resolved", like the Follow-up page
                       + (f'{escape(fu["open_money"])} pending' if s["open"] else "Every item resolved"))
                cards.append(("FOLLOW-UP", "fu", f'<span class="{red.strip()}">{s["resolved"]:,} / {s["total"]:,}'
                                                 f'</span>', sub))
            else:
                cards.append(("FOLLOW-UP", "fu", '<span class="dk-msg">Nothing to check</span>',
                              "No pending payment after the report" if fu.get("types") == ("Pending",)
                              else "No pending or paid-twice payment after the report"))
        else:
            cards.append(("FOLLOW-UP", "fu", f'<span class="dk-msg">Not tracked for this {escape(fu.get("unit", "period"))}</span>',
                          "We track what happened to pending and paid-twice payments after the report"))
    html = ["".join(f'<div class="dk-c"><div class="dk-h"><span>{label}</span>{KPI_ICON[ic]}</div>'
                    f'<div class="dk-v{" dk-v2" if "<br>" in big else ""}">{big}</div><div class="dk-s">{sub}</div></div>')
            for label, ic, big, sub in cards]
    if not per_view or len(cards) <= per_view:
        return (f'{STYLE_D}<div class="dk" style="grid-template-columns:repeat({len(cards)},minmax(0,1fr))">'
                + "".join(html) + "</div>")
    return STYLE_D + carousel(html, per_view)


def carousel(items: list, per_view: int) -> str:
    """12/11/2026: `per_view` cards side by side, the next ones behind the ‹ › arrows, with dots for the pages. No
    script (the page's HTML runs none): each page is a radio button, the arrows and the dots are its labels."""
    n = len(items)
    starts = sorted({min(i, n - per_view) for i in range(0, n, per_view)})        # the first card of each page
    key = "car" + hashlib.md5("".join(items).encode()).hexdigest()[:8]     # its own names on the page
    radios = "".join(f'<input type="radio" name="{key}" id="{key}-{p}" class="car-r"{" checked" if p == 0 else ""}>'
                     for p in range(len(starts)))
    css = "".join(
        f"#{key}-{p}:checked~.car-v .car-t{{transform:translateX(calc(-{s} * (100% + 13px) / {per_view}))}}"
        f"#{key}-{p}:checked~.car-n .car-p{p}{{display:flex}}"
        f"#{key}-{p}:checked~.car-d label[for={key}-{p}]{{background:{TEAL}}}"
        for p, s in enumerate(starts))
    # 20/11/2026: both arrows always there, in the same place; the one with nowhere to go is faded
    arrows = "".join(
        (f'<label for="{key}-{p - 1}" class="car-a car-l car-p{p}" title="Previous">‹</label>' if p else
         f'<span class="car-a car-l car-off car-p{p}">‹</span>')
        + (f'<label for="{key}-{p + 1}" class="car-a car-rt car-p{p}" title="Next">›</label>' if p < len(starts) - 1 else
           f'<span class="car-a car-rt car-off car-p{p}">›</span>')
        for p in range(len(starts)))
    dots = "".join(f'<label for="{key}-{p}" title="Cards {s + 1}–{s + per_view} of {n}"></label>'
                   for p, s in enumerate(starts))
    track = "".join(f'<div class="car-i" style="flex:0 0 calc((100% - {13 * (per_view - 1)}px) / {per_view})">{c}</div>'
                    for c in items)
    return (f'<style>{css}</style><div class="car">{radios}<div class="car-v"><div class="car-t">{track}</div></div>'
            f'<div class="car-n">{arrows}</div><div class="car-d">{dots}</div></div>')


def lines(labels: list, series: list, partial: list | None = None, fill: bool = False) -> str:
    """A line chart: series [(name, [values], colour)] over the labels (a '*' marks a partial period)."""
    W, H, L, R, T, B = 600, 270, 46, 588, 30, 232
    n = len(labels)
    if not n:
        return '<div class="dv-empty">No period to show.</div>'
    top, step = _nice(max([v for _, vals, _ in series for v in vals if v is not None and not pd.isna(v)] + [1]))
    xs = [L + 18 + (i * (R - L - 36) / (n - 1) if n > 1 else (R - L - 36) / 2) for i in range(n)]
    g = _axis(L, R, T, B, top, step)
    for name, vals, col in series:
        here = [(x, v, lab) for x, v, lab in zip(xs, vals, labels) if v is not None and not pd.isna(v)]
        xs_s, vals, labs = [h[0] for h in here], [h[1] for h in here], [h[2] for h in here]
        pts = [(x, B - v / top * (B - T)) for x, v in zip(xs_s, vals)]
        if len(pts) > 1:
            path = _smooth(pts, B)
            if fill:
                g += (f'<defs><linearGradient id="dlf" x1="0" x2="0" y1="0" y2="1"><stop offset="0" stop-color="{col}" '
                      f'stop-opacity=".18"/><stop offset="1" stop-color="{col}" stop-opacity="0"/></linearGradient></defs>'
                      f'<path d="{path} L{pts[-1][0]:.1f},{B} L{pts[0][0]:.1f},{B} Z" fill="url(#dlf)"/>')
            g += f'<path d="{path}" fill="none" stroke="{col}" stroke-width="2.4"/>'
        g += "".join(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3.2" fill="{col}"><title>{escape(name)} · '
                     f'{escape(lab)}: {v:,.0f}</title></circle>' for (x, y), v, lab in zip(pts, vals, labs))
    every = max(1, math.ceil(n / 12))
    for i, (x, lab) in enumerate(zip(xs, labels)):
        if i % every == 0 or i == n - 1:
            star = "*" if partial and partial[i] else ""
            g += f'<text x="{x:.1f}" y="{B + 18}" class="dv-ax" text-anchor="middle">{escape(lab)}{star}</text>'
    return _img(f'<svg viewBox="0 0 {W} {H}">{g}</svg>')


# 19/11/2026: the amount chart shows one currency at a time (tabs), each in its own colour
CUR_C = {"RWF": TEAL, "USD": USD_C, "EUR": ACC, "GBP": AMBER}


def notified_c(cur: str) -> str:
    """23/11/2026: the colour of the notified amounts under the bars (never the bars' own colour)."""
    return MUT if CUR_C.get(cur, TEAL) == ACC else ACC


def collected_legend(cur: str) -> str:
    """The dots under the Collection overview: the bars (collected) and the figures under them (notified)."""
    return chart_legend([("Collected", CUR_C.get(cur, TEAL)), ("Notified", notified_c(cur))])


def money_bars(labels: list, values: list, cur: str, partial: list | None = None, notified: list | None = None) -> str:
    """The amount collected per period in ONE currency, its amount on each bar (the PDF; 19/11/2026: no second axis);
    23/11/2026: the notified amount under each period."""
    W, H, L, R, T, B = 600, 270 + (18 if notified else 0), 52, 588, 34, 232
    n = len(labels)
    if not n:
        return '<div class="dv-empty">No period to show.</div>'
    top, step = _nice(max(list(values) + [1]))
    g = _axis(L, R, T, B, top, step)
    slot = (R - L) / n
    bw = min(40, slot * .5)
    col = CUR_C.get(cur, TEAL)
    for i, lab in enumerate(labels):
        cx, v = L + slot * (i + .5), values[i]
        h = v / top * (B - T) if top else 0
        g += (f'<rect x="{cx - bw / 2:.1f}" y="{B - h:.1f}" width="{bw:.1f}" height="{h:.1f}" rx="3" fill="{col}">'
              f'<title>{escape(lab)} · {cur} {v:,.0f}</title></rect>')
        if v:
            g += (f'<text x="{cx:.1f}" y="{B - h - 6:.1f}" class="dv-ax" text-anchor="middle" font-weight="800" '
                  f'fill="{TEAL}">{short(v)}</text>')
        star = "*" if partial and partial[i] else ""
        g += (f'<text x="{cx:.1f}" y="{B + (35 if notified else 18)}" class="dv-ax" text-anchor="middle">'
              f'{escape(lab)}{star}</text>')
        if notified:                                  # above the period's name
            g += (f'<text x="{cx:.1f}" y="{B + 17}" class="dv-ax" text-anchor="middle" fill="{notified_c(cur)}">'
                  f'{short(notified[i]) if notified[i] else "0"}</text>')
    return _img(f'<svg viewBox="0 0 {W} {H}">{g}</svg>')


def chart_legend(items: list) -> str:
    return '<div class="dl">' + "".join(f'<span><i style="background:{c}"></i>{escape(n)}</span>'
                                         for n, c in items) + "</div>"


def _mchange(m) -> str:
    """' · ↗ 8%' / ' · new' after a merchant, when a period is compared with (columns Before, Change %, Note)."""
    note = getattr(m, "Note", "") or ""
    if note == "new":
        return ' · <span class="dk-g">new</span>'
    ch = getattr(m, "_6", None)                       # "Change %"
    if ch is None or pd.isna(ch):
        return ""
    return f' · <span class="{"dk-g" if ch >= 0 else "dk-r"}">{"↗" if ch >= 0 else "↘"} {abs(ch):.0f}%</span>'


def merchant_bars(table: pd.DataFrame, cur: str, n: int = 5) -> str:
    """The top merchants: the bar = share of the received notifications (%), then the number of transactions; the
    amount on hover."""
    rows = table.head(n)
    if rows.empty:
        return '<div class="dv-empty">No merchant data in the reports of this period (made before 12/10/2026).</div>'
    palette = [TEAL, ACC, USD_C, AMBER, "#7A8F94"]
    top = max(rows["Share %"].max(), 1e-9)
    return STYLE_D + '<div class="dm">' + "".join(
        f'<div class="dm-r" data-tip="{escape(str(m.Merchant))} · {cur} {m.Amount:,.0f} received · '
        f'{m.Transactions:,} transactions · {m._4:.1f}%">'
        f'<span class="dm-n" title="{escape(str(m.Merchant))}"><i style="background:{palette[i % 5]}"></i>'
        f'{escape(str(m.Merchant))}</span>'                    # 19/11/2026: full name on hover, bar in its colour
        f'<span class="dm-b"><span style="width:{m._4 / top * 100:.1f}%;background:{palette[i % 5]}"></span></span>'
        f'<span class="dm-v"><b>{m._4:.1f}%</b><span>{m.Transactions:,}{_mchange(m)}</span></span></div>'
        for i, m in enumerate(rows.itertuples())) + (
        f'<div class="dm-note">Bar: share of the {cur} received notifications; the figure after it: transactions. '
        f'Hover a merchant for its amount.</div></div>')


def _fmt_share(v: float, unit: str) -> str:
    return f"{v:,.0f}" if unit == "processed" else f"{unit} {short(v)}"


def bank_list(table: pd.DataFrame, colors: dict, unit: str) -> str:
    """28/10/2026: next to the banks' ring: each bank (its colour), its figure and its share, the biggest first,
    then the most used bank. unit: "processed" (transactions) or a currency (amount processed)."""
    if table.empty:
        return ""
    head = "Processed" if unit == "processed" else f"Amount ({unit})"
    cell = "padding:7px 0;border-bottom:1px solid #E6EEF0"
    rows = "".join(
        f'<tr><td style="{cell};padding-left:19px;text-indent:-19px"><i style="display:inline-block;width:11px;'
        f'height:11px;border-radius:3px;'
        f'background:{colors.get(r.Code, MUT)};margin-right:8px;vertical-align:-1px"></i>{escape(r.Bank)}</td>'
        f'<td style="{cell};text-align:right;white-space:nowrap;padding-left:14px">{_fmt_share(r.Value, unit)}'
        f'{_bchange(r)}</td>'
        f'<td style="{cell};text-align:right;font-weight:800;white-space:nowrap;padding-left:18px">{r._4:.1f}%</td></tr>'
        for r in table.itertuples())
    top = table.iloc[0]
    return (f'<div style="font-family:Nunito,\'Segoe UI\',sans-serif;font-size:13px;color:{TEAL}">'
            f'<table style="width:100%;border-collapse:collapse"><thead><tr style="color:{MUT};font-size:11.5px">'
            f'<th style="text-align:left;font-weight:600">Bank</th><th style="text-align:right;font-weight:600;'
            f'white-space:nowrap;padding-left:14px">'
            f'{head}</th><th style="text-align:right;font-weight:600;padding-left:18px">Share</th></tr></thead><tbody>{rows}</tbody>'
            f'</table><div style="margin-top:12px;font-weight:800">Most used: {escape(top["Bank"])} '
            f'({top["Share %"]:.1f}%)</div></div>')


def _bchange(r) -> str:
    """' ↗ 8%' after a bank's figure when a period is compared with."""
    ch = getattr(r, "_6", None)                         # "Change %"
    if ch is None or pd.isna(ch):
        return ""
    if abs(ch) < 0.5:
        return f' <span style="color:{MUT};font-size:11.5px">= 0%</span>'
    return (f' <span style="color:{"#2E7D4F" if ch >= 0 else BAD};font-size:11.5px">'
            f'{"↗" if ch >= 0 else "↘"} {abs(ch):.0f}%</span>')


def bank_ring(table: pd.DataFrame, colors: dict, unit: str) -> str:
    """28/10/2026: the banks' share as a ring (pie with a hole, the total inside) + the list next to it - the drawing
    used in the PDFs (the screen uses alt_bank_ring)."""
    if table.empty:
        return '<div class="dv-empty">No processed transaction in this period.</div>'
    total, cx, cy, ro, ri = float(table["Value"].sum()), 110, 110, 100, 62
    parts, a0 = [], -math.pi / 2
    for r in table.itertuples():
        a1 = a0 + 2 * math.pi * r.Value / total
        col = colors.get(r.Code, MUT)
        if r.Value >= total:                            # one bank only: a full ring
            parts.append(f'<circle cx="{cx}" cy="{cy}" r="{(ro + ri) / 2}" fill="none" stroke="{col}" '
                         f'stroke-width="{ro - ri}"/>')
        else:
            p = lambda a, rad: f"{cx + rad * math.cos(a):.2f} {cy + rad * math.sin(a):.2f}"
            big = 1 if a1 - a0 > math.pi else 0
            parts.append(f'<path d="M {p(a0, ro)} A {ro} {ro} 0 {big} 1 {p(a1, ro)} L {p(a1, ri)} '
                         f'A {ri} {ri} 0 {big} 0 {p(a0, ri)} Z" fill="{col}" stroke="#fff" stroke-width="2"/>')
        a0 = a1
    centre = f"{total:,.0f}" if unit == "processed" else short(total)
    sub = "processed" if unit == "processed" else f"{unit} processed"
    svg = (f'<svg viewBox="0 0 220 220">{"".join(parts)}<text x="{cx}" y="{cy + 2}" text-anchor="middle" '
           f'class="dv-dc">{centre}</text><text x="{cx}" y="{cy + 22}" text-anchor="middle" class="dv-ds">{sub}'
           f'</text></svg>')
    return (f'<div style="display:flex;gap:22px;align-items:center;flex-wrap:wrap">'
            f'<div style="flex:0 0 200px">{_img(svg, "width:200px;display:block")}</div>'
            f'<div style="flex:1 1 220px">{bank_list(table, colors, unit)}</div></div>')


def alt_bank_ring(table: pd.DataFrame, colors: dict, unit: str):
    """The same ring on the screen: hovering a bank shows its figure, its share (and the change when compared)."""
    import altair as alt
    names = list(table["Bank"])
    t = table.assign(Shown=[_fmt_share(v, unit) for v in table["Value"]])
    tips = [alt.Tooltip("Bank:N"), alt.Tooltip("Shown:N", title="Processed" if unit == "processed" else f"Amount ({unit})"),
            alt.Tooltip("Share %:Q", format=".1f")]
    if "Change %" in t.columns:
        tips.append(alt.Tooltip("Change %:Q", format="+.1f", title="Change % vs compared"))
    ring = alt.Chart(t).mark_arc(innerRadius=62, outerRadius=100, stroke="#fff", strokeWidth=2).encode(
        theta=alt.Theta("Value:Q", stack=True),
        color=alt.Color("Bank:N", scale=alt.Scale(domain=names, range=[colors.get(c, MUT) for c in t["Code"]]),
                        legend=None),
        order=alt.Order("Value:Q", sort="descending"), tooltip=tips)
    total = float(table["Value"].sum())
    centre = pd.DataFrame({"t": [f"{total:,.0f}" if unit == "processed" else short(total)],
                           "s": ["processed" if unit == "processed" else f"{unit} processed"]})
    big = alt.Chart(centre).mark_text(fontSize=22, fontWeight=800, color=TEAL, dy=-6).encode(text="t:N")
    small = alt.Chart(centre).mark_text(fontSize=11.5, color=MUT, dy=14).encode(text="s:N")
    return _alt_theme(alt.layer(ring, big, small), height=230)


NOT_NOTIFIED = "#E3E9EB"          # 10/11/2026: the part of the success-rate ring that was processed but not notified


def _rate_parts(table: pd.DataFrame, colors: dict) -> list:
    """[(label, value, colour)]: each bank's notifications received, then the processed ones not notified (grey)."""
    parts = [(r.Bank, float(r.Received), colors.get(r.Code, MUT)) for r in table.itertuples() if r.Received]
    missing = float(table["Processed"].sum() - table["Received"].sum())
    return parts + ([("Not notified", missing, NOT_NOTIFIED)] if missing > 0 else [])


def _rate_change(ch) -> str:
    """' ↗ 0.40 pts' after a bank's rate (its "Change pts") when a period is compared with."""
    if ch is None or pd.isna(ch):
        return ""
    if abs(ch) < 0.005:
        return f' <span style="color:{MUT};font-size:11.5px;font-weight:600">= 0 pts</span>'
    return (f' <span style="color:{"#2E7D4F" if ch >= 0 else BAD};font-size:11.5px;font-weight:600">'
            f'{"↗" if ch >= 0 else "↘"} {abs(ch):.2f} pts</span>')


def bank_rate_list(table: pd.DataFrame, colors: dict) -> str:
    """10/11/2026: next to the success-rate ring: each bank (its colour) and its success rate, then the lowest one."""
    if table.empty:
        return ""
    cell = "padding:7px 0;border-bottom:1px solid #E6EEF0"
    rows = "".join(
        f'<tr><td style="{cell};padding-left:19px;text-indent:-19px"><i style="display:inline-block;width:11px;'
        f'height:11px;border-radius:3px;background:{colors.get(r["Code"], MUT)};margin-right:8px;vertical-align:-1px">'
        f'</i>{escape(r["Bank"])}</td>'
        f'<td style="{cell};text-align:right;font-weight:800;white-space:nowrap;padding-left:18px">{r["Rate %"]:.2f}%'
        f'{_rate_change(r.get("Change pts"))}</td></tr>'
        for r in table.to_dict("records"))
    low = table.sort_values("Rate %", kind="stable").iloc[0]
    return (f'<div style="font-family:Nunito,\'Segoe UI\',sans-serif;font-size:13px;color:{TEAL}">'
            f'<table style="width:100%;border-collapse:collapse"><thead><tr style="color:{MUT};font-size:11.5px">'
            f'<th style="text-align:left;font-weight:600">Bank</th><th style="text-align:right;font-weight:600;'
            f'padding-left:18px">Success rate</th></tr></thead><tbody>{rows}</tbody></table>'
            f'<div style="margin-top:12px;font-weight:800">Lowest: {escape(low["Bank"])} ({low["Rate %"]:.2f}%)</div></div>')


def _rate_text(table: pd.DataFrame) -> str:
    from services import dashboard
    v = dashboard.overall_rate(table)
    return "N/A" if v is None else f"{v:.2f}%"


def bank_rate_ring(table: pd.DataFrame, colors: dict) -> str:
    """10/11/2026: the success rate as a ring - each bank's notifications received in its colour, the processed ones
    not notified in grey, the rate of the banks together inside - + the list next to it (the drawing of the PDFs;
    the screen uses alt_bank_rate_ring)."""
    if table.empty:
        return '<div class="dv-empty">No processed transaction in this period.</div>'
    parts = _rate_parts(table, colors)
    total, cx, cy, ro, ri = sum(v for _, v, _ in parts), 110, 110, 100, 62
    svg_parts, a0 = [], -math.pi / 2
    for _, v, col in parts:
        a1 = a0 + 2 * math.pi * v / total
        if v >= total:                                  # every one notified by one bank: a full ring
            svg_parts.append(f'<circle cx="{cx}" cy="{cy}" r="{(ro + ri) / 2}" fill="none" stroke="{col}" '
                             f'stroke-width="{ro - ri}"/>')
        else:
            p = lambda a, rad: f"{cx + rad * math.cos(a):.2f} {cy + rad * math.sin(a):.2f}"
            big = 1 if a1 - a0 > math.pi else 0
            svg_parts.append(f'<path d="M {p(a0, ro)} A {ro} {ro} 0 {big} 1 {p(a1, ro)} L {p(a1, ri)} '
                             f'A {ri} {ri} 0 {big} 0 {p(a0, ri)} Z" fill="{col}" stroke="#fff" stroke-width="2"/>')
        a0 = a1
    svg = (f'<svg viewBox="0 0 220 220">{"".join(svg_parts)}<text x="{cx}" y="{cy + 2}" text-anchor="middle" '
           f'class="dv-dc">{_rate_text(table)}</text><text x="{cx}" y="{cy + 22}" text-anchor="middle" '
           f'class="dv-ds">success rate</text></svg>')
    return (f'<div style="display:flex;gap:22px;align-items:center;flex-wrap:wrap">'
            f'<div style="flex:0 0 200px">{_img(svg, "width:200px;display:block")}</div>'
            f'<div style="flex:1 1 220px">{bank_rate_list(table, colors)}</div></div>')


def alt_bank_rate_ring(table: pd.DataFrame, colors: dict):
    """The same ring on the screen: hovering a part shows the bank and its success rate (grey: not notified)."""
    import altair as alt
    parts = _rate_parts(table, colors)
    rates = dict(zip(table["Bank"], table["Rate %"]))
    t = pd.DataFrame({"Part": [n for n, _, _ in parts], "Value": [v for _, v, _ in parts],
                      "o": range(len(parts)),
                      "Success rate": [f"{rates[n]:.2f}%" if n in rates else "–" for n, _, _ in parts]})
    ring = alt.Chart(t).mark_arc(innerRadius=62, outerRadius=100, stroke="#fff", strokeWidth=2).encode(
        theta=alt.Theta("Value:Q", stack=True),
        color=alt.Color("Part:N", scale=alt.Scale(domain=list(t["Part"]), range=[c for _, _, c in parts]), legend=None),
        order=alt.Order("o:Q"),
        tooltip=[alt.Tooltip("Part:N", title="Bank"), alt.Tooltip("Success rate:N")])
    centre = pd.DataFrame({"t": [_rate_text(table)], "s": ["success rate"]})
    big = alt.Chart(centre).mark_text(fontSize=22, fontWeight=800, color=TEAL, dy=-6).encode(text="t:N")
    small = alt.Chart(centre).mark_text(fontSize=11.5, color=MUT, dy=14).encode(text="s:N")
    return _alt_theme(alt.layer(ring, big, small), height=230)


def ranked_xlsx(table: pd.DataFrame, title: str, sub: str, by: str | None, sheet: str = "By bank",
                rank: bool = True) -> bytes:
    """10/11/2026: a table as an Excel file, ranked: a centred title and line above it, a Rank column (the biggest
    `by` first), the header in IremboPay teal, every cell centred and bold, thin lines inside and a thick one around.
    Rates (%) with 2 decimals, shares and changes with 1, counts and amounts with thousands separators. Two-level
    columns (top, sub; 11/11/2026): two header rows, the top merged over its sub-columns, a column whose sub is ""
    merged down both rows. 18/11/2026: by=None and rank=False keep the table's order without a Rank column (the
    Follow-up page's Excel, in the same style); a date as DD/MM/YYYY."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    import datetime
    ranked = (table.sort_values(by, ascending=False, kind="stable") if by is not None else table).reset_index(drop=True)
    two = isinstance(ranked.columns, pd.MultiIndex)
    if rank:
        ranked.insert(0, ("Rank", "") if two else "Rank", range(1, len(ranked) + 1))
    pairs = [tuple(c) if two else (c, "") for c in ranked.columns]
    cols = [f"{t} {sub}".strip() for t, sub in pairs]
    ranked.columns = cols
    fmt = {c: ("0.00" if "(%)" in c else "+0.0;-0.0;0.0" if c.startswith("Change") else "0.0" if c.endswith("%")
               else "#,##0") for c in cols}
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    centre = Alignment(horizontal="center", vertical="center")
    for row, text, font in ((1, title, Font(bold=True, size=14, color=TEAL.lstrip("#"))),
                            (2, sub, Font(size=10, color=MUT.lstrip("#")))):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(cols))
        ws.cell(row, 1, text).font = font
        ws.cell(row, 1).alignment = centre
    thin, thick = Side(style="thin", color="7F8C8D"), Side(style="medium", color=TEAL.lstrip("#"))
    first = 4
    head = first + 1 if two else first                    # the last header row
    ws.append([])
    if two:
        ws.append([t for t, _ in pairs])
        ws.append([sub for _, sub in pairs])
    else:
        ws.append(cols)
    for r in ranked.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in r])
    last = head + len(ranked)
    for r in range(first, last + 1):
        for c, name in enumerate(cols, 1):
            cell = ws.cell(r, c)
            cell.alignment = centre
            cell.border = Border(left=thick if c == 1 else thin, right=thick if c == len(cols) else thin,
                                 top=thick if r == first else thin, bottom=thick if r in (head, last) else thin)
            if r <= head:
                cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=TEAL.lstrip("#"))
            else:
                cell.font = Font(bold=True)
                if isinstance(cell.value, (int, float)) and name != "Rank":
                    cell.number_format = fmt[name]
                elif isinstance(cell.value, (datetime.date, datetime.datetime)):
                    cell.number_format = "DD/MM/YYYY"
        ws.row_dimensions[r].height = 22
    for c, name in enumerate(cols, 1):
        label = pairs[c - 1][1] or pairs[c - 1][0]       # a sub-column: as wide as its sub and its numbers
        width = 8 if name == "Rank" else max(12 if pairs[c - 1][1] else 14, len(label) + 4,
                                              *(len(f"{v:,.0f}" if isinstance(v, (int, float)) and not pd.isna(v)
                                                    else str(v)) + 4 for v in ranked[name]) if len(ranked) else [14])
        ws.column_dimensions[ws.cell(first, c).column_letter].width = width
    if two:                                               # the headings: merged over their sub-columns, or down
        c = 1
        while c <= len(pairs):
            top, sub = pairs[c - 1]
            end = c
            while sub and end < len(pairs) and pairs[end][0] == top and pairs[end][1]:
                end += 1
            if sub:
                if end > c:
                    ws.merge_cells(start_row=first, start_column=c, end_row=first, end_column=end)
            else:
                ws.merge_cells(start_row=first, start_column=c, end_row=head, end_column=c)
            c = end + 1
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def table_html(df: pd.DataFrame, bold: bool = False, decimals: int | None = None) -> str:
    """The numbers behind a chart, as a plain table (numbers right-aligned). bold: every row in bold; decimals: the
    decimal numbers (not the counts) always with this many decimals (10/11/2026, the success rates: 100.00, not 100).
    Two-level columns (top, sub) give a heading over its sub-columns (11/11/2026: "Amount (Success)" over RWF, USD…);
    a column whose sub is "" takes both header rows."""
    head = "".join(f"<th>{escape(str(c))}</th>" for c in df.columns)
    if isinstance(df.columns, pd.MultiIndex):
        groups = []                                       # [(top, [subs])], neighbours with the same top together
        for top, sub in df.columns:
            if sub and groups and groups[-1][0] == top and groups[-1][1][-1]:
                groups[-1][1].append(sub)
            else:
                groups.append((top, [sub]))
        head = "".join(f'<th rowspan="2">{escape(str(t))}</th>' if not subs[0] else
                       f'<th colspan="{len(subs)}" class="g">{escape(str(t))}</th>' for t, subs in groups)
        head += "</tr><tr>" + "".join(f"<th>{escape(str(sub))}</th>" for t, subs in groups if subs[0] for sub in subs)
    blank = lambda v: v is None or (isinstance(v, float) and pd.isna(v)) or str(v) in ("nan", "None", "<NA>")
    body = "".join("<tr>" + "".join(
        '<td class="n">–</td>' if blank(v) else
        f'<td class="{"n" if isinstance(v, (int, float)) else ""}">'
        f'{escape(f"{v:,.{decimals}f}" if decimals is not None and isinstance(v, float) else f"{v:,.2f}" if isinstance(v, float) and not float(v).is_integer() else f"{v:,.0f}" if isinstance(v, (int, float)) else str(v))}</td>'
        for v in row) + "</tr>" for row in df.itertuples(index=False))
    # 12/11/2026: in a frame as wide as its card, scrolled sideways when the table is wider (the Bank column stays)
    return (f'{STYLE_D}<div class="dt-w"><table class="dt{" dt-b" if bold else ""}"><thead><tr>{head}</tr></thead>'
            f'<tbody>{body}</tbody></table></div>')


def card_page(title: str, sub: str, scope: str, period: str, body: str, made: str) -> str:
    """One chart (or its table) on an A4 landscape page, with the scope and period, for its PDF."""
    return f'''<!doctype html><html><head><meta charset="utf-8">
<link href="https://fonts.googleapis.com/css2?family=Nunito:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>@page {{size: A4 landscape; margin: 12mm;}} html, body {{margin: 0; background: #fff;
-webkit-print-color-adjust: exact; print-color-adjust: exact; font-family: Nunito, "Segoe UI", system-ui, sans-serif;
color: {TEAL};}} .pb {{background: {TEAL}; border-left: 8px solid {GREEN}; border-radius: 10px; color: #fff;
padding: 14px 22px; margin-bottom: 18px;}} .pk {{color: {GREEN}; font-weight: 800; font-size: 13px;}}
.pt {{font-size: 24px; font-weight: 800;}} .ps {{font-size: 13px; color: #D6E4E6;}} .sub {{color: {MUT};
font-size: 13px; margin: -8px 0 12px;}} img {{max-height: 120mm;}}</style></head><body>
<div class="pb"><div class="pk">{escape(scope.upper())} · {escape(period)}</div><div class="pt">{escape(title)}</div>
<div class="ps">IremboPay Reports Dashboard · generated on {escape(made)}</div></div>
<div class="sub">{escape(sub)}</div>{body}</body></html>'''


_KPI = {
    "money": '<path d="M4 7h16v10H4z" fill="none" stroke-width="1.6"/><circle cx="12" cy="12" r="2.4" fill="none" stroke-width="1.6"/>',
    "rate": '<path d="M5 19L19 5" stroke-width="1.6"/><circle cx="7" cy="7" r="2.2" fill="none" stroke-width="1.6"/><circle cx="17" cy="17" r="2.2" fill="none" stroke-width="1.6"/>',
    "tx": '<path d="M4 8h13l-3-3M20 16H7l3 3" fill="none" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "fu": '<path d="M5 4h14v16H5z" fill="none" stroke-width="1.6"/><path d="M8 12l3 3 5-6" fill="none" stroke-width="1.6" stroke-linecap="round"/>',
    "sla": '<circle cx="12" cy="13" r="7" fill="none" stroke-width="1.6"/><path d="M12 9v4l3 2M10 3h4" fill="none" stroke-width="1.6" stroke-linecap="round"/>',
    "pending": '<path d="M7 3h10M7 21h10M8 3c0 5 8 5 8 9s-8 4-8 9M16 3c0 5-8 5-8 9s8 4 8 9" fill="none" stroke-width="1.6" stroke-linecap="round"/>'}
KPI_ICON = {k: _img(f'<svg viewBox="0 0 24 24" stroke="{MUT}">{v}</svg>', "width:20px;height:20px;display:block")
            for k, v in _KPI.items()}

STYLE_D = f'''<style>
.dk{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:13px;font-family:"Nunito","Segoe UI",system-ui,sans-serif;color:{TEAL}}}
.dk-c{{background:#fff;border:1px solid #E1EEF0;border-radius:12px;padding:15px 17px;box-shadow:0 1px 3px rgba(18,50,57,.06);min-width:0}}
.dk-h{{display:flex;justify-content:space-between;align-items:center;font-size:11px;font-weight:700;letter-spacing:.06em;color:{MUT}}}
.dk-v{{font-size:26px;font-weight:800;margin:7px 0 5px;line-height:1.15}} .dk-v2{{font-size:19px}}
.dk-cur{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:2px 0 4px}}
.dk-ct{{background:{TEAL};border-radius:10px;padding:8px 11px;min-width:0}}
/* 24/11/2026: the full amounts on hover, in a box like the charts' tooltips */
.dk-ct{{position:relative}} .dk-tip{{display:none;position:absolute;left:40%;top:calc(100% - 6px);z-index:30;
background:#fff;border:1px solid #D5DEE0;border-radius:4px;box-shadow:0 4px 14px rgba(0,0,0,.18);padding:6px 9px;
font-family:"Nunito","Segoe UI",system-ui,sans-serif;font-size:12px;color:{TEAL};white-space:nowrap}}
.dk-ct:hover .dk-tip{{display:block}} .dk-tip td{{padding:1px 5px}} .dk-tip td:first-child{{color:{MUT};text-align:right}}
.dk-tip td:last-child{{font-weight:700}} .dk-tip tr:first-child td{{color:{MUT};text-align:center}}
@media print{{.dk-tip{{display:none!important}}}}
.dk-ct span{{display:block;color:#99E378;font-size:11.5px;font-weight:800;letter-spacing:.06em}}
.dk-ct b{{display:block;color:#fff;font-size:20px;font-weight:800;white-space:nowrap}}
.dk-ct i{{display:block;font-style:normal;color:#CFE3E6;font-size:11.5px;font-weight:700;margin-top:2px;white-space:nowrap}}
.dk-c0{{background:#EEF2F3}} .dk-c0 span,.dk-c0 b,.dk-c0 i{{color:#A7B3B6}}
.dk-s{{font-size:11.5px;color:{MUT}}}
.dk-fu{{border-top:1px solid #E1EEF0;margin:8px 0 6px;padding-top:6px}}
.dk-rb{{position:relative;height:9px;border-radius:6px;background:{AMBER_L};margin-top:12px;overflow:visible}}
.dk-rb i{{display:block;height:100%;border-radius:6px 0 0 6px;background:{ACC}}}
.dk-rb b{{position:absolute;top:-4px;width:2px;height:17px;background:{TEAL};transform:translateX(-1px)}}
.dk-rl{{display:flex;justify-content:space-between;font-size:11px;color:{MUT};margin-top:4px}}
.dk-rt{{margin-top:8px}} .dk-rt b{{color:{TEAL}}}
.dk-tg{{border-radius:8px;padding:8px 11px;background:#DFF3E6;display:flex;flex-direction:column;justify-content:center}}
.dk-tg span{{font-size:11px;font-weight:800;letter-spacing:.06em;color:#2E7D4F;text-transform:uppercase}}
.dk-tg b{{font-size:24px;font-weight:800;color:#2E7D4F;line-height:1.15}} .dk-tg i{{font-style:normal;font-size:11.5px;color:#2E7D4F}}
.dk-rc span:first-child b{{color:{MUT};font-weight:800;margin-right:10px}} .dk-rc span:last-child{{color:{MUT}}}
.dk-fu div{{display:flex;justify-content:space-between;gap:8px;line-height:1.7}} .dk-fu b{{color:{TEAL};font-weight:700}}
/* 30/11/2026: TOTAL TRANSACTIONS, COLLECTED AMOUNT and SUCCESS RATE: the title, then two equal halves (10px apart) and a
   footer line - so the line between the two halves is at the same height in the three cards */
.dk-c:has(.dk-pt),.dk-c:has(.dk-cur),.dk-c:has(.dk-tg){{display:grid;grid-template-rows:auto 1fr 1fr 18px;row-gap:10px}}
.dk-c:has(.dk-pt)>.dk-v,.dk-c:has(.dk-cur)>.dk-v,.dk-c:has(.dk-tg)>.dk-v{{margin:0}}
.dk-c:has(.dk-pt)>.dk-v{{grid-row:2;display:flex}} .dk-c:has(.dk-pt)>.dk-v .dk-bx{{flex:1}}
.dk-c:has(.dk-pt)>.dk-s{{grid-row:3;display:flex;flex-direction:column}} .dk-c:has(.dk-pt) .dk-nt{{flex:1;margin-top:0}}
.dk-c:has(.dk-pt) .dk-bx{{display:flex;flex-direction:column;justify-content:center}}
.dk-c:has(.dk-cur)>.dk-v{{grid-row:2 / span 2;display:flex;flex-direction:column}}
.dk-c:has(.dk-cur) .dk-cur{{flex:1;margin:0;grid-template-rows:1fr 1fr;row-gap:10px}}
.dk-c:has(.dk-cur) .dk-cur:not(:has(.dk-ct:nth-child(3))){{flex:0 0 auto;grid-template-rows:auto}}
.dk-c:has(.dk-cur)>.dk-s{{grid-row:4;align-self:end;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}}
.dk-c:has(.dk-tg)>.dk-v{{grid-row:2}} .dk-c:has(.dk-tg)>.dk-s{{grid-row:3;display:flex}} .dk-c:has(.dk-tg) .dk-tg{{flex:1}}
.dk-sd{{font-size:11.5px;font-weight:400;color:{MUT};line-height:1.4;margin-top:5px}}
/* 01/12/2026: month to month - the two periods side by side, both large, the change between them */
.dk-cmp.dk-bx{{background:none;padding:0}} .dk-nt.dk-cmp{{border-top:1px solid #E1EEF0;padding-top:10px}}
.dk-w{{font-size:13px;font-weight:800;color:{TEAL};margin-bottom:2px}}
.dk-tri{{display:grid;grid-template-columns:auto auto auto;justify-content:space-between;align-items:end;gap:8px}}
.dk-tri em,.dk-tp em{{display:block;font-style:normal;font-size:10.5px;font-weight:800;letter-spacing:.07em;color:{MUT};text-transform:uppercase}}
.dk-tri b{{display:block;font-size:26px;font-weight:800;color:{TEAL};line-height:1.15;white-space:nowrap}}
.dk-tri b.dk-ac{{color:{ACC}}} .dk-tri b.dk-pv,.dk-tp b.dk-pv{{color:#7E8E92}} .dk-mid{{padding-bottom:6px}}
.dk-ch{{display:inline-block;text-decoration:none;font-size:11.5px;font-weight:800;padding:2px 8px;border-radius:10px;white-space:nowrap}}
.dk-chr{{background:#FBE4E1;color:{BAD}}} .dk-chg{{background:#E3F3DA;color:#2E7D4F}} .dk-chn{{background:#EEF2F2;color:{MUT}}}
.dk-cmp .dk-ct{{display:flex;flex-direction:column;justify-content:flex-start}}
.dk-tp{{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:2px 0 6px}} .dk-tp em{{color:#A9C2C6}}
.dk-tp b{{font-size:19px!important}} .dk-tp b.dk-pv{{color:#B9CBCE!important}}
.dk-cmp .dk-ct .dk-ch{{align-self:flex-start}} .dk-cmp .dk-ct .dk-chr{{background:#4A2B2B;color:#FFB4A8}}
.dk-cmp .dk-ct .dk-chg{{background:#24452F;color:#A3DE83}} .dk-cmp .dk-ct .dk-chn{{background:#2A4248;color:#C9D9DC}}
.dk-cmp .dk-c0 .dk-tp em,.dk-cmp .dk-c0 .dk-tp b{{color:#9AA6A8!important}}
.dk-cmpr{{font-size:13px;font-weight:400}}
.dk-dot{{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px;vertical-align:middle}}
.dk-bx{{border-radius:8px;padding:8px 11px}}
.dk-bx b{{display:block;font-weight:800;line-height:1.15;margin-bottom:3px}}
.dk-bx span{{display:block;font-size:11.5px;font-weight:400;color:{MUT}}}
.dk-pt{{background:#EEF3F4}} .dk-pt b{{font-size:26px;color:{TEAL}}}
.dk-nt{{background:{PALE};margin-top:10px}} .dk-nt b{{font-size:21px;color:{ACC}}}
.dk-red{{color:{BAD}}}.dk-msg{{font-size:16px;line-height:1.3;display:block}} .dk-g{{color:#2E7D4F;font-weight:800}} .dk-r{{color:{BAD};font-weight:800}} .dk-n{{color:{MUT}}}
.dl{{display:flex;flex-wrap:wrap;justify-content:center;gap:14px;font-size:11.5px;color:{TEAL};margin-top:4px;font-family:"Nunito",system-ui,sans-serif}}
.dl i{{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px}}
.dm{{font-family:"Nunito","Segoe UI",system-ui,sans-serif;color:{TEAL}}}
.dm-r{{display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,2fr) 170px;align-items:center;gap:14px;padding:11px 8px;
  border-radius:10px;position:relative;cursor:default;transition:background .12s}}
.dm-r:hover{{background:{PALE}}} .dm-r:hover .dm-b span{{background:{ACC}}}
.dm-r:hover::after{{content:attr(data-tip);position:absolute;right:8px;top:-28px;background:{TEAL};color:#fff;font-size:11px;
  font-weight:700;padding:5px 10px;border-radius:8px;white-space:nowrap;z-index:5;box-shadow:0 4px 12px rgba(18,50,57,.18)}}
.dm-n{{font-size:12.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}} .dm-n i{{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:9px}}
.dm-b{{height:10px;border-radius:99px;background:#EEF3F4;overflow:hidden}} .dm-b span{{display:block;height:100%;border-radius:99px;background:{TEAL}}}
.dm-v{{font-size:11.5px;color:{MUT};white-space:nowrap;display:flex;justify-content:flex-start;gap:18px}}
.dm-v b{{color:{TEAL};font-size:12.5px;min-width:46px;text-align:right}}   /* 28/10/2026: % | transactions, apart */
.dm-note{{font-size:12px;color:{MUT};margin-top:10px}}
.dt{{width:100%;border-collapse:collapse;font-family:"Nunito","Segoe UI",system-ui,sans-serif;font-size:12px;color:{TEAL}}}
.dt th{{text-align:left;font-weight:800;color:{MUT};border-bottom:1px solid #E1EEF0;padding:7px 8px}}
.dt td{{border-bottom:1px solid #F0F4F5;padding:7px 8px}} .dt-b td{{font-weight:800}} .dt td.n{{text-align:right;font-variant-numeric:tabular-nums}}
.dt th:not(:first-child){{text-align:right}} .dt th.g{{text-align:center;border-bottom:1px solid #C9DADD}}
.dt-w{{max-width:100%;overflow-x:auto}} .dt td{{white-space:nowrap}}
.dt-w .dt thead tr:first-child th:first-child,.dt-w .dt td:first-child{{position:sticky;left:0;background:#fff;z-index:1;box-shadow:inset -1px 0 0 #E1EEF0}}
@media print{{.dt-w{{overflow:visible}}}}
@media (max-width:1100px){{.dk{{grid-template-columns:repeat(2,minmax(0,1fr))}}}}
.car{{position:relative;font-family:"Nunito","Segoe UI",system-ui,sans-serif;color:{TEAL}}} .car-r{{display:none}}
.car-v{{overflow-x:clip;overflow-y:visible;padding:2px 1px 4px;position:relative;z-index:3}} .car-t{{display:flex;gap:13px;transition:transform .35s ease}}
.car-i{{display:flex;min-width:0}} .car-i>.dk-c{{flex:1}}
.car-a{{display:none;position:absolute;bottom:0;width:32px;height:32px;border-radius:50%;
border:2px solid #fff;align-items:center;justify-content:center;font-size:22px;font-weight:800;line-height:1;
cursor:pointer;color:{GREEN};background:{TEAL};box-shadow:0 2px 6px rgba(18,50,57,.3);user-select:none}}
.car-a:hover{{background:#1E4A52}}   /* the IremboPay logo's colours: dark teal, lime-green arrow */
.car-off{{opacity:.3;cursor:default;box-shadow:none}} .car-off:hover{{background:{TEAL}}}
/* 19/11/2026: the arrows beside the dots, under the cards: they never cover a number */
.car-l{{left:calc(50% - 74px)}} .car-rt{{right:calc(50% - 74px)}} .car-a{{z-index:2}}
.car-d{{display:flex;justify-content:center;align-items:center;gap:7px;margin-top:6px;height:32px}}
.car-d label{{display:flex;width:8px;height:8px;border-radius:50%;background:#D4E3E6;cursor:pointer}}
</style>'''


# ---- the same charts, interactive on the screen (Altair: the figures follow the cursor); the PDF keeps the drawings
def _alt_theme(chart, height=250):
    return (chart.properties(height=height)
            .configure_view(strokeWidth=0)
            .configure_axis(labelColor=MUT, titleColor=MUT, gridColor="#E6EEF0", gridDash=[3, 4], domain=False,
                            tickColor="#E6EEF0", labelFont="Nunito", titleFont="Nunito", labelFontSize=11)
            .configure_legend(orient="bottom", labelColor=TEAL, labelFont="Nunito", labelFontSize=12, title=None,
                              symbolType="circle")
            .configure(font="Nunito"))


def alt_lines(table: pd.DataFrame, series: list, fill: bool = False):
    """Line chart of table columns series [(column, colour)] over table["Period"]; hovering a period shows every
    figure of that period (a vertical guide follows the cursor)."""
    import altair as alt
    names = [c for c, _ in series]
    order = list(table["Period"])
    long = table.melt(id_vars="Period", value_vars=names, var_name="Figure", value_name="Value")
    x = alt.X("Period:N", sort=order, title=None, axis=alt.Axis(labelAngle=0, labelOverlap=False))   # every period named
    color = alt.Color("Figure:N", scale=alt.Scale(domain=names, range=[c for _, c in series]),
                      legend=None)                      # the legend is drawn under the chart (chart_legend)
    hover = alt.selection_point(fields=["Period"], nearest=True, on="pointerover", clear="pointerout", empty=False)
    base = alt.Chart(long).encode(x=x, y=alt.Y("Value:Q", title=None, axis=alt.Axis(format=",.0f", tickMinStep=1)),
                                  color=color)
    layers = []
    if fill and len(series) == 1:
        layers.append(base.mark_area(interpolate="monotone", opacity=.15))
    layers.append(base.mark_line(interpolate="monotone", strokeWidth=2.6))
    layers.append(base.mark_circle(size=40).encode(opacity=alt.value(1)))
    tips = [alt.Tooltip("Period:N")] + [alt.Tooltip(f"{c}:Q", format=",") for c in table.columns if c != "Period"]
    rule = (alt.Chart(table).mark_rule(color=TEAL, strokeDash=[4, 4], opacity=.5)
            .encode(x=x, opacity=alt.condition(hover, alt.value(.6), alt.value(0)), tooltip=tips).add_params(hover))
    points = base.mark_circle(size=110).encode(opacity=alt.condition(hover, alt.value(1), alt.value(0))).transform_filter(hover)
    return _alt_theme(alt.layer(*layers, rule, points))


def stacked_bars(labels: list, parts: list) -> str:
    """Stacked bars per period: parts [(name, [values], colour)] (drawn for the PDF)."""
    W, H, L, R, T, B = 600, 270, 46, 588, 30, 232
    n = len(labels)
    if not n:
        return '<div class="dv-empty">No period to show.</div>'
    totals = [sum(p[1][i] for p in parts) for i in range(n)]
    top, step = _nice(max(totals + [1]))
    g = _axis(L, R, T, B, top, step)
    slot = (R - L) / n
    bw = min(34, slot * .5)
    for i, lab in enumerate(labels):
        x, y = L + slot * (i + .5) - bw / 2, B
        for name, vals, col in parts:
            h = vals[i] / top * (B - T)
            if h:
                g += (f'<rect x="{x:.1f}" y="{y - h:.1f}" width="{bw:.1f}" height="{h:.1f}" fill="{col}">'
                      f'<title>{escape(lab)} · {escape(name)}: {vals[i]:,}</title></rect>')
                y -= h
        g += f'<text x="{x + bw / 2:.1f}" y="{B + 18}" class="dv-ax" text-anchor="middle">{escape(lab)}</text>'
    return _img(f'<svg viewBox="0 0 {W} {H}">{g}</svg>')


def alt_stacked(table: pd.DataFrame, parts: list):
    """The same stacked bars, interactive: hovering a bar shows every figure of its period."""
    import altair as alt
    names = [n for n, _ in parts]
    long = table.melt(id_vars="Period", value_vars=names, var_name="Status", value_name="Items")
    tips = [alt.Tooltip("Period:N")] + [alt.Tooltip(f"{c}:Q", format=",") for c in table.columns if c != "Period"]
    chart = (alt.Chart(long).mark_bar(size=34).encode(
        x=alt.X("Period:N", sort=list(table["Period"]), title=None, axis=alt.Axis(labelAngle=0)),
        y=alt.Y("Items:Q", stack=True, title=None, axis=alt.Axis(format=",d", tickMinStep=1)),
        color=alt.Color("Status:N", scale=alt.Scale(domain=names, range=[c for _, c in parts]), legend=None),
        order=alt.Order("order:Q")).transform_calculate(order=f"indexof({names!r}, datum.Status)"))
    hover = (alt.Chart(table).mark_bar(size=34, opacity=0).encode(
        x=alt.X("Period:N", sort=list(table["Period"])), y=alt.Y("Total:Q"), tooltip=tips))
    return _alt_theme(alt.layer(chart, hover))


# ---- comparison mode (23/10/2026): this period against the one compared with, lined up by position -----------------
PREV = "#9FB3B7"                                         # the period compared with: a lighter colour (dashed line)


def position_labels(kind: str, n: int) -> list:
    """How periods are lined up when two are compared: by their place in the period (Week 1 with Week 1)."""
    if kind == "week":
        return ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"][:n] + [f"Day {i}" for i in range(8, n + 1)]
    unit = {"month": "Week", "quarter": "Month", "year": "Q"}[kind]
    return [f"{unit} {i}" if unit != "Q" else f"Q{i}" for i in range(1, n + 1)]


def group_bars(labels: list, series: list) -> str:
    """Bars side by side per label, one per series [(name, [values], colour)], one scale (drawn for the PDF)."""
    W, H, L, R, T, B = 600, 270, 52, 588, 30, 232
    n = len(labels)
    if not n:
        return '<div class="dv-empty">No period to show.</div>'
    top, step = _nice(max([v for _, vals, _ in series for v in vals if v is not None and not pd.isna(v)] + [1]))
    g = _axis(L, R, T, B, top, step)
    slot = (R - L) / n
    bw = min(20, slot * .7 / max(len(series), 1))
    for i, lab in enumerate(labels):
        x0 = L + slot * (i + .5) - bw * len(series) / 2
        for j, (name, vals, col) in enumerate(series):
            v = vals[i] if i < len(vals) and vals[i] is not None and not pd.isna(vals[i]) else 0
            h = v / top * (B - T)
            g += (f'<rect x="{x0 + j * bw:.1f}" y="{B - h:.1f}" width="{bw - 2:.1f}" height="{h:.1f}" rx="2" '
                  f'fill="{col}"><title>{escape(lab)} · {escape(name)}: {v:,.0f}</title></rect>')
        g += f'<text x="{L + slot * (i + .5):.1f}" y="{B + 18}" class="dv-ax" text-anchor="middle">{escape(lab)}</text>'
    return _img(f'<svg viewBox="0 0 {W} {H}">{g}</svg>')


def _tips(table: pd.DataFrame, fmt: str) -> list:
    """Every column of a table in the tooltip: numbers formatted, text as it is."""
    import altair as alt
    out = []
    for c in table.columns:
        num = pd.api.types.is_numeric_dtype(pd.to_numeric(table[c], errors="coerce")) and \
            pd.to_numeric(table[c], errors="coerce").notna().any() and c not in ("Position", "Exception")
        out.append(alt.Tooltip(f"{c}:Q", format=fmt) if num else alt.Tooltip(f"{c}:N"))
    return out


def alt_compare_lines(table: pd.DataFrame, now: str, before: str, color: str):
    """Two lines over the same positions: this period (solid) and the one compared with (dashed, lighter); hovering
    a point (or near it) shows both periods' figures, their dates and the change."""
    import altair as alt
    table = table.copy()
    for c in (now, before, "Change %"):                  # numbers (a missing week = NaN, not a mixed column)
        if c in table:
            table[c] = pd.to_numeric(table[c], errors="coerce")
    order = list(table["Position"])
    long = table.melt(id_vars="Position", value_vars=[now, before], var_name="Period", value_name="Value")
    long = long.dropna(subset=["Value"]).merge(table, on="Position")
    x = alt.X("Position:N", sort=order, title=None, axis=alt.Axis(labelAngle=0))
    col = alt.Color("Period:N", scale=alt.Scale(domain=[now, before], range=[color, PREV]), legend=None)
    dash = alt.StrokeDash("Period:N", scale=alt.Scale(domain=[now, before], range=[[1, 0], [6, 4]]), legend=None)
    base = alt.Chart(long).encode(x=x, y=alt.Y("Value:Q", title=None, axis=alt.Axis(format=",.0f")), color=col)
    tips = _tips(table, ",")
    hover = alt.selection_point(fields=["Position"], nearest=True, on="pointerover", clear="pointerout", empty=False)
    points = base.mark_circle(size=60).encode(
        size=alt.condition(hover, alt.value(140), alt.value(60)), tooltip=tips).add_params(hover)
    # the whole height above each position answers the cursor (an invisible wide band), not only the small points
    band = alt.Chart(table).mark_rule(strokeWidth=36, opacity=0.001).encode(x=x, tooltip=tips)
    return _alt_theme(alt.layer(base.mark_line(interpolate="monotone", strokeWidth=2.6).encode(strokeDash=dash),
                                points, band))


def alt_money_bars(table: pd.DataFrame, cur: str):
    """The amount collected per period in ONE currency (the column '<cur> collected'), its amount on each bar; hovering
    a bar shows it in full with the notified amount (19/11/2026: one currency at a time, chosen in the card;
    23/11/2026: collected = the money in our bank accounts)."""
    import altair as alt
    col, ncol = f"{cur} collected", f"{cur} notified"
    t = table[["Period", col, ncol]].rename(columns={col: "Amount", ncol: "Notified"})
    t["Label"] = t["Amount"].map(lambda v: short(v) if v else "")
    # 23/11/2026: the period's name lower down, the notified amount between it and the bar
    x = alt.X("Period:N", sort=list(t["Period"]), title=None, axis=alt.Axis(labelAngle=0, labelPadding=22))
    bars = alt.Chart(t).mark_bar(width=34, cornerRadiusTopLeft=3, cornerRadiusTopRight=3,
                                 color=CUR_C.get(cur, TEAL)).encode(
        x=x, y=alt.Y("Amount:Q", title=cur, axis=alt.Axis(format="~s")),
        tooltip=[alt.Tooltip("Period:N"),
                 alt.Tooltip("Amount:Q", title=f"{cur} collected", format=",.2f" if cur != "RWF" else ",.0f"),
                 alt.Tooltip("Notified:Q", title=f"{cur} notified", format=",.2f" if cur != "RWF" else ",.0f")])
    labels = alt.Chart(t).mark_text(dy=-8, fontWeight=800, color=TEAL).encode(x=x, y="Amount:Q", text="Label:N")
    # 23/11/2026: the notified amount (short, e.g. 1.5B) above each period's name in its own colour (the dots under
    # the chart say which is which), as in the PDF; hovering it shows the full amount
    t["Under"] = t["Notified"].map(lambda v: short(v) if v else "0")
    fmt = ",.2f" if cur != "RWF" else ",.0f"
    under = alt.Chart(t).mark_text(baseline="top", dy=6, fontSize=10.5, color=notified_c(cur)).encode(
        x=x, y=alt.value({"expr": "height"}), text="Under:N",             # under the axis, whatever its height
        tooltip=[alt.Tooltip("Period:N"), alt.Tooltip("Notified:Q", title=f"{cur} notified", format=fmt)])
    return _alt_theme(alt.layer(bars, labels, under))


def alt_group_bars(table: pd.DataFrame, cat: str, series: list, horizontal: bool = False):
    """Bars side by side per category (series [(column, colour)]), one scale; hovering shows every figure."""
    import altair as alt
    names = [c for c, _ in series]
    long = table.melt(id_vars=cat, value_vars=names, var_name="Series", value_name="Value")
    tips = _tips(table, ",.0f")
    long = long.merge(table, on=cat)
    color = alt.Color("Series:N", scale=alt.Scale(domain=names, range=[c for _, c in series]), legend=None)
    if horizontal:
        chart = alt.Chart(long).mark_bar(cornerRadiusEnd=3).encode(
            y=alt.Y(f"{cat}:N", sort=list(table[cat]), title=None, axis=alt.Axis(labelLimit=220)),
            yOffset=alt.YOffset("Series:N", sort=names),
            x=alt.X("Value:Q", title=None, axis=alt.Axis(format=",.0f")), color=color, tooltip=tips)
    else:
        chart = alt.Chart(long).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
            x=alt.X(f"{cat}:N", sort=list(table[cat]), title=None, axis=alt.Axis(labelAngle=0)),
            xOffset=alt.XOffset("Series:N", sort=names),
            y=alt.Y("Value:Q", title=None, axis=alt.Axis(format="~s")), color=color, tooltip=tips)
    return _alt_theme(chart)


# =====================================================================================================================
# PENDING & DELAYED NOTIFICATIONS (27/10/2026): per period, against the processed transactions
#     Pending = debited at the bank, never notified to IremboPay (at report time) · Delayed = SLA violated
# =====================================================================================================================
NOTIF = [("Delayed % (after SLA)", AMBER), ("Pending % (never notified)", BAD)]


def _money(money: dict, metric: str) -> str:
    parts = [f"{c} {short(a.get(metric, 0.0))}" for c, a in money.items() if a.get(metric)]
    return " · ".join(parts) or "–"


def notif_table(child: list, labels: list) -> pd.DataFrame:
    """One row per period + a Total row: processed (count, amount), pending and delayed (count, % of processed,
    amount), received rate - all from the reports' figures."""
    pct = lambda n, d: round(n / d * 100, 2) if d else None
    rows, tot, money = [], {"processed": 0, "pending": 0, "sla": 0, "received": 0}, {}
    for c, lab in zip(child, labels):
        m = c.get("money", {})
        for cur, a in m.items():
            for k, val in a.items():
                money.setdefault(cur, {}).setdefault(k, 0.0)
                money[cur][k] += val
        for k in tot:
            tot[k] += c[k]
        rows.append((lab, c, m))
    rows.append(("Total", tot, money))
    return pd.DataFrame([{"Period": lab, "Processed": int(t["processed"]), "Processed amount": _money(m, "processed"),
                          "Pending (never notified)": int(t["pending"]), "Pending %": pct(t["pending"], t["processed"]),
                          "Pending amount": _money(m, "pending"), "Delayed (after SLA)": int(t["sla"]),
                          "Delayed %": pct(t["sla"], t["processed"]),
                          "Received rate %": pct(t["received"], t["processed"])} for lab, t, m in rows])
