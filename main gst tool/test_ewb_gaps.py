#!/usr/bin/env python3
"""
Regression tests for the invoice-wise EWB / e-invoice gap blocks (#29-#32, gst_checks_ewb_gaps).

Each test pins one way a FALSE discrepancy used to (or could) appear -- formatting differences between sources --
and one way a REAL discrepancy must still be reported. Synthetic data only.
Run:  python3 -m pytest test_ewb_gaps.py   (or)   python3 test_ewb_gaps.py
"""
import datetime as dt
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import gst_core as mpu                      # noqa: E402
import gst_checks_ewb_gaps as gaps          # noqa: E402

SELF = "05AKBPB5184D1ZP"
SUP = "05AAJCP7526N2ZV"
BUYER = "09BDKPR4041N1ZZ"


def ewb(docno, day, party, assess=1000.0, tax=0.0, field="from_gstin", no="1"):
    d = dict(ewbno=no, ewbdate=day, docno=docno, docdate=day, assess=assess, taxval=tax, from_gstin="", to_gstin="")
    d[field] = party
    return d


def a2row(invno, invdate, taxable=1000.0, gstin=SUP, igst=0.0, **kw):
    r = dict(gstin=gstin, supplier="SUP", invno=invno, invdate=invdate, invval=taxable, taxable=taxable, igst=igst,
             cgst=0.0, sgst=0.0, month="Apr-23", cancel_date="", amend_type="", source="", irn="", irn_date="")
    r.update(kw)
    return r


def r2a(rows, month="Apr-23"):
    return dict(available=True, b2b={month: rows})


def build(a2rows=(), ewb_in=(), ewb_out=(), g1=None, einv=None, einv_ok=True, month="Apr-23"):
    mpu.EWB_COVERAGE.clear()
    return {f.ref: f for f in gaps.build(
        month, g1 or {}, einv or {}, einv or {}, r2a(list(a2rows), month), list(ewb_out), list(ewb_in), SELF,
        True, True, einv_ok)}


def statuses(f):
    return [r[0] for r in f.rows[1:]]


# ---------------------------------------------------------------- normalisation helpers
def test_number_normalisation():
    assert gaps.norm_no("0017") == gaps.norm_no("17") == "17"
    assert gaps.norm_no(" inv - 0045 ") == "INV/45"
    assert gaps.norm_no("2023-24/011") == "2023/24/11"
    assert gaps.norm_flat("INV-45") == gaps.norm_flat("inv45")
    assert gaps.norm_no(None) == "" and gaps.norm_no("") == ""
    assert gaps.norm_no("10") != gaps.norm_no("1")                       # a trailing zero is NOT a leading zero
    assert gaps.norm_no("A100") != gaps.norm_no("A10")


def test_date_formats():
    d = dt.date(2023, 4, 12)
    for v in ("2023-04-12", "12/04/2023", "12-04-2023", "2023-04-12 00:00:00", dt.datetime(2023, 4, 12), d):
        assert gaps.to_date(v) == d, v
    assert gaps.to_date("") is None and gaps.to_date(None) is None and gaps.to_date("garbage") is None
    assert gaps.to_date("31/02/2023") is None


# ---------------------------------------------------------------- #29 false positives that must NOT appear
def test_leading_zero_and_iso_date_is_available():
    """Real case: 2A 'invoice 0017' vs e-way bill doc '17' -- was reported MISSING."""
    f = build([a2row("0017", "2023-04-13", 63901.5)], [ewb("17", dt.date(2023, 4, 13), SUP, 63901.5)])["#29"]
    assert statuses(f) == ["AVAILABLE"]


def test_case_space_and_gstin_whitespace():
    f = build([a2row(" inv/45 ", "13/04/2023", gstin=" 05aajcp7526n2zv ")],
              [ewb("INV/45", dt.date(2023, 4, 13), SUP)])["#29"]
    assert statuses(f) == ["AVAILABLE"]


def test_punctuation_difference_is_available():
    f = build([a2row("INV-45", "2023-04-13")], [ewb("INV45", dt.date(2023, 4, 13), SUP)])["#29"]
    assert statuses(f) == ["AVAILABLE"] and f.rows[1][gaps.HDR_INWARD_EWB.index("Matched By")].startswith("invoice no")


def test_serial_date_value_with_typo_in_prefix():
    """Real case: 'NI/23-24/134' on 2A vs 'NII/23-24/134' on the e-way bill (same day, same value)."""
    f = build([a2row("NI/23-24/134", "2024-01-06", 46809.55)],
              [ewb("NII/23-24/134", dt.date(2024, 1, 6), SUP, 46809.55)], month="Apr-23")["#29"]
    assert statuses(f) == ["AVAILABLE"]


def test_financial_year_prefix_serial():
    f = build([a2row("2022-23/0101", "2024-01-01", 46733.5)],
              [ewb("101", dt.date(2024, 1, 1), SUP, 46733.5)])["#29"]
    assert statuses(f) == ["AVAILABLE"]


def test_cancelled_invoice_is_not_missing():
    f = build([a2row("5", "2023-04-13", 90000.0, cancel_date="20/05/2023")], [])["#29"]
    assert statuses(f) == ["CANCELLED"] and "MISSING" not in statuses(f)


def test_duplicate_2a_listing_counted_once():
    rows = [a2row("9", "2023-04-13"), a2row("9", "2023-04-13")]
    f = build(rows, [])["#29"]
    assert len(f.rows) - 1 == 1 and "duplicate" in f.detail


def test_numeric_value_types_in_ewb():
    # a text / blank assessable value in a hand-edited export must not crash the build
    for bad in ("1000", None, "n/a"):
        f = build([a2row("17", "2023-04-13", 1000.0)], [ewb("17", dt.date(2023, 4, 13), SUP, assess=bad)])
        assert f["#29"].rows[1][0] == "AVAILABLE"


# ---------------------------------------------------------------- #29 must NOT over-match
def test_adjacent_invoice_with_same_value_is_only_possible():
    """Real case: invoice 2196 vs e-way bill 2195, same day, same value -- different invoices."""
    f = build([a2row("2196", "2023-06-27", 112242.65)], [ewb("2195", dt.date(2023, 6, 27), SUP, 112242.65)])["#29"]
    assert statuses(f) == ["POSSIBLE MATCH"]


def test_same_number_other_year_is_possible_not_available():
    f = build([a2row("17", "2023-04-13", 5000.0)], [ewb("17", dt.date(2022, 4, 13), SUP, 5000.0)])["#29"]
    assert statuses(f) == ["POSSIBLE MATCH"]


def test_same_number_different_supplier_is_missing():
    f = build([a2row("17", "2023-04-13", 80000.0)], [ewb("17", dt.date(2023, 4, 13), "05ZZZZZ9999Z1Z9", 80000.0)])["#29"]
    assert statuses(f) == ["MISSING"]


def test_missing_reports_evidence_and_priority():
    other = "07AAJCP7526N2ZV"                       # a Delhi supplier: inter-state for a taxpayer in state 05
    f = build([a2row("77", "2023-04-13", 80000.0, gstin=other)],
              [ewb("12", dt.date(2023, 4, 2), other, 100.0)])["#29"]
    row = dict(zip(gaps.HDR_INWARD_EWB, f.rows[1]))
    assert row["Status"] == "MISSING" and row["Priority / Remark"].startswith("HIGH")
    assert "12" in row["Evidence"] and "Searched 1" in row["Evidence"]
    assert f.sev == "REVIEW"


def test_intra_state_miss_is_not_called_high():
    f = build([a2row("77", "2023-04-13", 80000.0)], [ewb("12", dt.date(2023, 4, 2), SUP, 100.0)])["#29"]
    row = dict(zip(gaps.HDR_INWARD_EWB, f.rows[1]))
    assert row["Status"] == "MISSING" and not row["Priority / Remark"].startswith("HIGH")
    assert "intra-state" in row["Priority / Remark"]


def test_small_invoice_low_priority():
    f = build([a2row("77", "2023-04-13", 900.0)], [])["#29"]
    row = dict(zip(gaps.HDR_INWARD_EWB, f.rows[1]))
    assert row["Status"] == "MISSING" and "not mandatory" in row["Priority / Remark"]


def test_blank_invoice_number_never_matches():
    f = build([a2row("", "2023-04-13")], [ewb("", dt.date(2023, 4, 13), SUP)])["#29"]
    assert statuses(f) == ["MISSING"]


def test_reconciliation_adds_up():
    rows = [a2row("1", "2023-04-13"), a2row("2", "2023-04-13", cancel_date="x"), a2row("3", "2023-04-13", 80000.0)]
    f = build(rows, [ewb("1", dt.date(2023, 4, 13), SUP)])["#29"]
    assert "= 3 document(s) examined" in f.detail and len(f.rows) - 1 == 3


# ---------------------------------------------------------------- coverage / missing sources
def test_month_outside_ewb_file_range_is_not_tested():
    mpu.EWB_COVERAGE.clear()
    mpu.EWB_COVERAGE["in"] = {"Oct-23", "Nov-23"}
    mpu.EWB_COVERAGE["out"] = {"Oct-23"}
    fs = {f.ref: f for f in gaps.build("Apr-23", {"1": dict(taxable=1, igst=0, cgst=0, sgst=0, pos="Delhi", gstin=BUYER,
                                                            date="01-04-2023")}, {}, {}, r2a([a2row("1", "2023-04-13")]),
                                       [], [], SELF, True, True, True)}
    mpu.EWB_COVERAGE.clear()
    assert fs["#29"].sev == gaps.eway.SKIP and "NOT TESTED" in fs["#29"].detail and "Oct-23" in fs["#29"].detail
    assert fs["#30"].sev == gaps.eway.SKIP


def test_no_2a_or_no_ewb_file_is_skipped_not_missing():
    mpu.EWB_COVERAGE.clear()
    fs = {f.ref: f for f in gaps.build("Apr-23", {}, {}, {}, dict(available=False), [], [], SELF, False, False, False)}
    assert all(f.sev == gaps.eway.SKIP for f in fs.values())


# ---------------------------------------------------------------- #30 outward
def g1(no="931", date="17-10-2023", taxable=1000.0, igst=180.0, pos="Uttar Pradesh", gstin=BUYER):
    return {no: dict(taxable=taxable, igst=igst, cgst=0.0, sgst=0.0, invval=taxable + igst, pos=pos, gstin=gstin,
                     date=date)}


def test_outward_match_and_missing():
    d = dt.date(2023, 10, 17)
    f = build(ewb_out=[ewb("0931", d, BUYER, 1000.0, field="to_gstin")], g1=g1("931"), month="Oct-23")["#30"]
    assert statuses(f) == ["AVAILABLE"]
    f = build(ewb_out=[ewb("999", d, BUYER, 1000.0, field="to_gstin")], g1=g1("931", taxable=90000.0), month="Oct-23")["#30"]
    row = dict(zip(gaps.HDR_OUTWARD_EWB, f.rows[1]))
    assert row["Status"] == "MISSING" and row["Priority / Remark"].startswith("HIGH")      # inter-state, > 50k


def test_outward_recipient_differs_still_found_by_number():
    d = dt.date(2023, 10, 17)
    f = build(ewb_out=[ewb("931", d, "09OTHERGSTIN1Z1", 1000.0, field="to_gstin")], g1=g1("931"), month="Oct-23")["#30"]
    assert statuses(f) == ["AVAILABLE"] and "recipient" in f.rows[1][gaps.HDR_OUTWARD_EWB.index("Priority / Remark")]


# ---------------------------------------------------------------- #31 / #32 e-invoice
def test_inward_einvoice_irn_and_source():
    rows = [a2row("1", "2023-04-13", 80000.0, irn="abc"), a2row("2", "2023-04-13", 80000.0, source="E-Invoice"),
            a2row("3", "2023-04-13", 80000.0), a2row("4", "2023-04-13", 100.0),
            a2row("5", "2023-04-13", 80000.0, cancel_date="x")]
    f = build(rows, [])["#31"]
    assert sorted(statuses(f)) == ["AVAILABLE", "AVAILABLE", "CANCELLED", "MISSING"]      # the Rs 100 invoice is out of scope


def test_inward_einvoice_skipped_when_2a_has_no_irn_data_at_all():
    f = build([a2row("3", "2023-04-13", 80000.0)], [])["#31"]
    assert f.sev == gaps.eway.SKIP and "no IRN" in f.detail


def test_outward_einvoice_match_formats_and_missing():
    gi = {}
    gi.update(g1("0045", taxable=80000.0)); gi.update(g1("INV-7", taxable=80000.0)); gi.update(g1("88", taxable=80000.0))
    gi.update(g1("55", taxable=100.0))
    einv = {"45": dict(taxable=80000.0, invval=94400.0), "INV7": dict(taxable=80000.0, invval=94400.0)}
    f = build(g1=gi, einv=einv)["#32"]
    by_no = {r[gaps.HDR_OUTWARD_EINV.index("Invoice No")]: r[0] for r in f.rows[1:]}
    assert by_no == {"0045": "AVAILABLE", "INV-7": "AVAILABLE", "88": "MISSING"}           # 55 (Rs 100) out of scope


def test_outward_einvoice_not_tested_without_file():
    f = build(g1=g1("88", taxable=80000.0), einv_ok=False)["#32"]
    assert f.sev == gaps.eway.SKIP


if __name__ == "__main__":
    import traceback
    fails = 0
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            try:
                fn(); print(f"[PASS] {name}")
            except Exception:
                fails += 1; print(f"[FAIL] {name}"); traceback.print_exc()
    sys.exit(1 if fails else 0)
