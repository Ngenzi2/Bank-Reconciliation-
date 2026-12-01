"""01/12/2026: the Dashboard's comparison cards: the two periods side by side, both large, the change between them,
for every kind of period (not only months)."""
import pytest

from services import dashboard_view as V


@pytest.mark.parametrize("a,b,want", [
    ("October 2026", "September 2026", ("October", "September", "OCT", "SEP")),
    ("Week 2 · October 2026 (05/10)", "Week 1 · October 2026 (28/09)", ("Week 2 · Oct", "Week 1 · Oct", "W2 OCT", "W1 OCT")),
    ("Monday 05/10/2026", "Sunday 04/10/2026", ("05/10", "04/10", "05/10", "04/10")),
    ("Q4 2026", "Q3 2026", ("Q4 2026", "Q3 2026", "Q4", "Q3")),
    ("2026", "2025", ("2026", "2025", "2026", "2025")),
    ("Jul 2026 – Sep 2026", "Apr 2026 – Jun 2026", ("Jul–Sep 2026", "Apr–Jun 2026", "JUL–SEP", "APR–JUN")),
    ("October 2026", "October 2025", ("October 2026", "October 2025", "OCT 26", "OCT 25")),
])
def test_period_names_for_every_kind_of_period(a, b, want):
    assert V.period_names(a, b) == want


def tot(p, r, amts):
    return {"processed": p, "received": r, "sla": 0, "pending": 0, "duplicate": 0, "later": 0, "pending_open": {},
            "amounts": {c: {"processed": a, "received": a} for c, a in amts.items()}}


def test_cards_show_both_periods_and_the_change():
    now, bef = tot(83322, 81478, {"RWF": 1.437e9, "USD": 912085}), tot(98380, 96560, {"RWF": 1.437e9, "USD": 790000})
    html = V.kpi_cards(now, bef, span="October 2026", span_before="September 2026")
    for x in ("83,322", "98,380", "81,478", "96,560", "↘ 15.3%", "↘ 15.6%", "912.1K", "790.0K", "↗ 15.5%",
              "= no change", "OCTOBER".title(), "SEP", "Notified to Irembo"):
        assert x in html, x
    assert "Notified 1.437B" not in html                       # the tiles show the two amounts only
    assert 'class="dk-ct dk-c0"' in html and "visibility:hidden" in html   # GBP: grey, its chip place kept


def test_without_a_comparison_the_cards_stay_as_before():
    html = V.kpi_cards(tot(100, 99, {"RWF": 5e6}), None)
    assert 'class="dk-tri"' not in html and "Processed transactions in this period" in html
