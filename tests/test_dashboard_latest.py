"""Dashboard ⚙ Figures (24/11/2026): "As reported" = the saved reports; "Latest" = plus the pending items marked
"Received later", as of the last "Update the dashboard" on the Follow-up page (here a fake Drive)."""
import pandas as pd
import pytest

from services import dashboard as d
from services import dashboard_view, followup
from test_followup import FakeDrive, item


def fact(kind="month", start="2026-10-01", end="2026-10-31", bank="IM"):
    counts = {"processed": {"RWF": 100}, "received": {"RWF": 97}, "sla": {"RWF": 0}, "pending": {"RWF": 3},
              "duplicate": {"RWF": 0}}
    amounts = {"processed": {"RWF": 1_567_395_147.0}, "received": {"RWF": 1_483_016_451.0}, "sla": {"RWF": 0.0},
               "pending": {"RWF": 1_500_000.0}, "duplicate": {"RWF": 0.0}}
    return d.Fact(bank, kind, pd.Timestamp(start), pd.Timestamp(end), counts, amounts, None)


def test_latest_adds_the_items_received_later_to_the_notified_money():
    month, week = fact(), fact("week", "2026-10-05", "2026-10-11")
    items = [item("a", amount=1_200_000, paid="2026-10-08"), item("b", amount=300_000, paid="2026-10-20"),
             item("c", amount=50, paid="2026-10-08", bank="ECO")]
    dec = {"a": {"decision": "Received later"}, "b": {"decision": "Refunded"}, "c": {"decision": "Received later"}}
    new_month, new_week = d.with_followup([month, week], items, dec)
    for f in (new_month, new_week):                       # a: I&M, paid on 08/10, in the month and in its week
        assert f.amounts["received"]["RWF"] == 1_484_216_451.0
        assert f.amounts["pending"]["RWF"] == 300_000.0 and f.counts["pending"]["RWF"] == 2
        assert f.counts["received"]["RWF"] == 97 and f.counts["later"]["RWF"] == 1   # the rate stays the report's own
        assert f.amounts["processed"]["RWF"] == 1_567_395_147.0           # and the money collected
    assert month.amounts["received"]["RWF"] == 1_483_016_451.0            # the facts read are never changed
    assert d.later_amounts(items, dec, "2026-10-01", "2026-10-31", ["IM"]) == {"RWF": 1_200_000}
    assert d.with_followup([month], items, {}) == [month]


def test_the_tile_shows_3_decimals_and_the_full_amounts_on_hover():
    t = d.totals(d.with_followup([fact()], [item("a", amount=1_200_000, paid="2026-10-08")],
                                 {"a": {"decision": "Received later"}}))
    html = dashboard_view.kpi_cards(t, None, later={"RWF": 1_200_000.0})
    assert "<b>1.567B</b>" in html and "Notified 1.484B" in html
    assert t["received"] == 97 and t["later"] == 1 and d.rates(t)["receipt"] == 0.97        # the rate: the report's
    assert "<b>98</b>" in html                                                               # the Notified tile: +1
    assert "<td>Notified</td><td>1,484,216,451</td>" in html
    assert "<td>in the reports</td><td>1,483,016,451</td>" in html and "<td>received later</td><td>+1,200,000</td>" in html
    plain = dashboard_view.kpi_cards(d.totals([fact()]), None)            # As reported: no follow-up rows
    assert "Notified 1.483B" in plain and "received later" not in plain


def test_update_the_dashboard_keeps_the_received_later_items_of_that_moment():
    drive = FakeDrive()
    assert followup.load_published(drive, "root") == {}
    followup.save_decisions(drive, "root", {"a": {"decision": "Received later", "comment": ""},
                                            "b": {"decision": "Refunded", "comment": ""}}, "ann@irembo.com")
    pub = followup.publish(drive, "root", "ann@irembo.com")
    assert pub["keys"] == ["a"] and pub["by"] == "ann@irembo.com"
    # a decision saved afterwards waits for the next update; saving keeps what the dashboard shows
    followup.save_decisions(drive, "root", {"c": {"decision": "Received later", "comment": ""}}, "bob@irembo.com")
    assert followup.load_published(drive, "root")["keys"] == ["a"]
    assert set(followup.load_decisions(drive, "root")[0]) == {"a", "b", "c"}
    assert followup.publish(drive, "root", "bob@irembo.com")["keys"] == ["a", "c"]


def test_update_the_dashboard_for_the_period_and_bank_chosen_only():
    """The Follow-up page's period and bank: only their items are updated; the others keep what the dashboard had."""
    drive = FakeDrive()
    followup.save_decisions(drive, "root", {"oct_im": {"decision": "Received later", "comment": ""}}, "ann@irembo.com")
    followup.publish(drive, "root", "ann@irembo.com", scope=["oct_im"])
    followup.save_decisions(drive, "root", {"oct_im": {"decision": "", "comment": ""},           # undone in October
                                            "oct_eco": {"decision": "Received later", "comment": ""},
                                            "nov_im": {"decision": "Received later", "comment": ""}}, "bob@irembo.com")
    pub = followup.publish(drive, "root", "bob@irembo.com", scope=["nov_im"])     # November · I&M only
    assert pub["keys"] == ["nov_im", "oct_im"]                  # October stays as it was until it is updated
    assert followup.publish(drive, "root", "bob@irembo.com", scope=["oct_im", "oct_eco"])["keys"] == ["nov_im", "oct_eco"]


def test_failed_on_both_sides_leaves_processed_the_money_and_pending():
    """30/11/2026: an item decided "Failed on both sides" (published): no money arrived, so in the Latest figures it
    leaves processed, the money collected and pending; the received figures stay the report's own."""
    month = fact()
    items = [item("f", amount=500_000, paid="2026-10-08")]
    new = d.with_followup([month], items, {"f": {"decision": followup.FAILED_BOTH}})[0]
    assert new.counts["processed"]["RWF"] == 99 and new.amounts["processed"]["RWF"] == 1_566_895_147.0
    assert new.counts["pending"]["RWF"] == 2 and new.amounts["pending"]["RWF"] == 1_000_000.0
    assert new.counts["received"]["RWF"] == 97 and "later" not in new.counts
    assert month.counts["processed"]["RWF"] == 100                       # the facts read are never changed


def test_update_the_dashboard_publishes_the_failed_ones_too():
    drive = FakeDrive()
    followup.save_decisions(drive, "root", {"a": {"decision": "Received later", "comment": ""},
                                            "f": {"decision": followup.FAILED_BOTH, "comment": ""}}, "ann@irembo.com")
    board = followup.publish(drive, "root", "ann@irembo.com")
    assert board["keys"] == ["a"] and board["failed"] == ["f"]
    assert followup.load_published(drive, "root")["failed"] == ["f"]


@pytest.mark.skip(reason="pending line switched off for now (30/11/2026)")
def test_the_success_rate_counts_the_invoices_still_new_or_expired():
    now = {"processed": 100, "received": 97, "sla": 0, "pending": 3, "amounts": {"RWF": {"processed": 1.0}},
           "pending_open": {"RWF": 2}}
    html = dashboard_view.kpi_cards(now, None, None)
    assert "<b>2</b> pending" in html                                    # not the report's 3 (one had no invoice)


# ---- 02/12/2026: a pending payment received later through another bank (its Comment) moves there in Latest -------
def test_the_comment_is_a_channel_and_names_a_bank():
    opts = followup.paid_through_options()
    assert {"Through I&M channel", "Through Ecobank channel", "Through Bank of Africa channel", "Through BPR channel",
            "Through BK channel", "Through Cards channel", "Through MoMo channel", "Through another channel"} <= set(opts)
    assert followup.bank_of_comment("Through BK channel") == "BK"
    assert followup.bank_of_comment("Through Bank of Africa channel") == "BOA"
    assert followup.bank_of_comment("BK") == "BK"                         # a comment saved before 02/12/2026
    assert followup.bank_of_comment("Through MoMo channel") is None and followup.bank_of_comment("checked") is None
    # the Bank column / filter: received later through BK -> BK; any other decision keeps the bank that had it
    it = item("a", bank="BPR")
    assert followup.bank_now(it, {"a": {"decision": "Received later", "comment": "Through BK channel"}}) == "BK"
    assert followup.bank_now(it, {"a": {"decision": "Refunded", "comment": "Through BK channel"}}) == "BPR"
    assert followup.bank_now(it, {}) == "BPR"
    assert followup.INVOICE_RE.fullmatch("886246923183") and not followup.INVOICE_RE.fullmatch("88624692318")


def test_publish_keeps_the_bank_a_received_later_item_was_paid_through():
    drive = FakeDrive()
    followup.save_decisions(drive, "root", {"a": {"decision": "Received later", "comment": "Through BK channel"},
                                            "b": {"decision": "Received later", "comment": "Through MoMo channel"},
                                            "c": {"decision": "Refunded", "comment": "Through BK channel"}},
                            "ann@irembo.com")
    pub = followup.publish(drive, "root", "ann@irembo.com")
    assert pub["keys"] == ["a", "b"] and pub["moved"] == {"a": "BK"}


def test_latest_moves_a_payment_to_the_bank_it_was_paid_through():
    bpr, bk = fact(bank="BPR"), fact(bank="BK")
    items = [item("a", amount=10_000, paid="2026-10-08", bank="BPR"), item("b", amount=500, paid="2026-10-09", bank="BPR")]
    dec = {"a": {"decision": "Received later", "moved_to": "BK"}, "b": {"decision": "Received later"}}
    assert d.moved_items([bpr, bk], items, dec) == {"a": "BK"}
    new_bpr, new_bk = d.with_followup([bpr, bk], items, dec)
    # BPR: a leaves (processed and pending, count and amount); b is received later there as before
    assert new_bpr.counts["processed"]["RWF"] == 99 and new_bpr.amounts["processed"]["RWF"] == 1_567_385_147.0
    assert new_bpr.counts["pending"]["RWF"] == 1 and new_bpr.counts["later"]["RWF"] == 1
    # BK: a is processed and received there, so its rate never goes above 100%
    assert new_bk.counts["processed"]["RWF"] == 101 and new_bk.counts["received"]["RWF"] == 98
    assert new_bk.amounts["received"]["RWF"] == 1_483_026_451.0
    t = d.totals([new_bpr, new_bk])
    assert t["processed"] == 200 and d.rates(d.totals([new_bk]))["receipt"] <= 1
    # no BK report for that day: the payment stays in BPR (received later there)
    assert d.moved_items([bpr], items, dec) == {}
    assert d.with_followup([bpr], items, dec)[0].counts["later"]["RWF"] == 2


def test_an_item_the_report_already_counts_is_not_added_again():
    # 02/12/2026: a report made after the follow-up lists the decisions it used ("Follow-up applied")
    import pandas as pd
    from services import dashboard as d
    f = d.Fact("BPR", "month", pd.Timestamp("2026-11-01"), pd.Timestamp("2026-11-30"),
               {"processed": {"RWF": 10}, "received": {"RWF": 10}, "pending": {"RWF": 0}},
               {"processed": {"RWF": 1000.0}, "received": {"RWF": 1000.0}, "pending": {"RWF": 0.0}},
               applied=frozenset({"k1"}))
    item = {"key": "k1", "bank": "BPR", "type": "Pending", "paid_on": pd.Timestamp("2026-11-10"),
            "amount": 100.0, "currency": "RWF"}
    out = d.with_followup([f], [item], {"k1": {"decision": "Received later"}})
    assert out[0].counts == f.counts and out[0].amounts == f.amounts
