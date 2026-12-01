"""01/12/2026: the dashboard's Slack message for the managerial team (services/dashboard.slack_summary)."""
import pandas as pd

from services import dashboard as D


def tot(processed, received, sla, pending, duplicate, amounts):
    t = {"processed": processed, "received": received, "sla": sla, "pending": pending, "duplicate": duplicate,
         "reports": 1, "currencies": list(amounts), "amounts": amounts}
    return t


NOW = tot(90051, 87863, 2088, 98, 640, {
    "RWF": {"processed": 1.6e9, "pending": 2.65e6, "duplicate": 9.05e6},
    "USD": {"processed": 1.3e6, "pending": 6013.0, "duplicate": 1987.0},
    "EUR": {"processed": 7400.0}})
BY = {"ECO": tot(2460, 2142, 570, 10, 0, {"RWF": {"processed": 1e8}}),
      "BK": tot(82951, 81107, 1900, 60, 325, {"RWF": {"processed": 1.4e9}}),
      "BPR": tot(677, 664, 5, 1, 0, {"RWF": {"processed": 1e7}}),
      "IM": tot(753, 753, 0, 0, 0, {"RWF": {"processed": 1e7}})}


def test_summary_table_and_every_bank_best_first():
    text = D.slack_summary("October 2026", "All banks", NOW, BY, sent_on=pd.Timestamp("2026-12-01"))
    print(text)
    assert "Reconciliation summary — All banks | October 2026" in text and "Sent 1 December 2026" in text
    assert "🔴 Off target — notified to Irembo 97.57% (target 99%)" in text
    assert "GBP" in text and "Not notified" in text and "738" in text and "11.7M" in text and "8.0K" in text
    assert "*Banks*" in text and "best first" not in text and "below target" not in text
    lines = text.splitlines()
    order = [next(i for i, l in enumerate(lines) if l.startswith(n)) for n in ("I&M", "BPR", "Bank of Kigali", "Ecobank")]
    assert order == sorted(order)                                  # every bank of the view, the best first


def test_one_bank_shows_its_top_merchants():
    from types import SimpleNamespace as NS
    card = tot(371, 371, 0, 0, 0, {"RWF": {"processed": 16.9e6}, "USD": {"processed": 73400.0}})
    facts = [NS(merchants={("Merchant A", "RWF"): (120, 5e6), ("Merchant A", "USD"): (10, 900.0),
                           ("Merchant B", "USD"): (90, 30000.0), ("Merchant C", "RWF"): (5, 1000.0)})]
    text = D.slack_summary("October 2026", "Card payments", card, {"CARD": card}, facts=facts)
    print(text)
    assert "🟢 On target" in text and "Top 5 merchants" in text and "Banks" not in text
    lines = text.splitlines()
    a = next(l for l in lines if l.startswith("Merchant A"))
    assert "130" in a and "5.0M" in a and "900" in a
    assert lines.index(a) < lines.index(next(l for l in lines if l.startswith("Merchant B")))
    assert "No merchant data" in D.slack_summary("October 2026", "Card payments", card, {"CARD": card},
                                                 facts=[NS(merchants=None)])


def test_payload_has_slack_tables_like_the_report_message():
    """Slack's own tables (lines), like the report message; fewer tables when Slack refuses them."""
    p = D.slack_summary_payload("October 2026", "All banks", NOW, BY, sent_on=pd.Timestamp("2026-12-01"))
    kinds = [b["type"] for b in p["blocks"]]
    assert kinds.count("table") == 2 and kinds[0] == "header"
    summary = next(b for b in p["blocks"] if b["type"] == "table")
    assert [c["text"] for c in summary["rows"][0]] == ["Category", "Transactions", "RWF", "USD", "EUR", "GBP"]
    assert [c["text"] for c in summary["rows"][2]][:2] == ["Not notified", "738"]
    one = D.slack_summary_payload("October 2026", "All banks", NOW, BY, tables=1)
    assert [b["type"] for b in one["blocks"]].count("table") == 1
    none = D.slack_summary_payload("October 2026", "All banks", NOW, BY, tables=0)
    assert "table" not in [b["type"] for b in none["blocks"]] and "```" in str(none["blocks"])
