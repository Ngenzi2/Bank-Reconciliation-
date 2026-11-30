"""SUCCESS RATE card (30/11/2026): a bar to the target, and one row per currency only when more than 2 currencies."""
import pytest
from services import dashboard_view as v


def card(by_currency):
    now = {"processed": sum(x["processed"] for x in by_currency.values()),
           "received": sum(x["received"] for x in by_currency.values()), "sla": 0,
           "pending": sum(x.get("pending", 0) for x in by_currency.values()),
           "amounts": {c: {"processed": 1.0, "received": 1.0} for c in by_currency}, "by_currency": by_currency}
    return v.kpi_cards(now, None, None)


@pytest.mark.skip(reason="pending line and rows per currency switched off for now (30/11/2026)")
def test_two_currencies_keep_the_card_as_it_was():
    html = card({"RWF": {"processed": 1000, "received": 980, "pending": 12},
                 "USD": {"processed": 100, "received": 90, "pending": 3}})
    assert "<b>15</b> pending" in html and 'class="dk-fu dk-rc"' not in html          # the bar and "not received", no rows


@pytest.mark.skip(reason="pending line and rows per currency switched off for now (30/11/2026)")
def test_more_than_two_currencies_add_a_row_each():
    html = card({"RWF": {"processed": 1000, "received": 979, "pending": 21, "duplicate": 0},
                 "USD": {"processed": 100, "received": 91, "pending": 2, "duplicate": 7},
                 "EUR": {"processed": 10, "received": 10}, "GBP": {"processed": 0, "received": 0}})
    assert 'class="dk-fu dk-rc"' in html and "97.9%" in html and "91%" in html and "100%" in html
    assert "21 pending" in html and "2 pending" in html and "9 pending" not in html   # paid twice not counted
    assert "<b>GBP</b>" not in html                                   # nothing processed in GBP: no row


@pytest.mark.skip(reason="pending line and rows per currency switched off for now (30/11/2026)")
def test_the_bar_starts_at_zero_and_marks_the_target():
    bar = v.rate_bar(0.9756, 2188, target=0.99)
    assert "width:97.56%" in bar and "left:99.00%" in bar and "<span>0%</span>" in bar
    assert "<b>2,188</b> pending" in bar and "target 99% ·" not in bar
