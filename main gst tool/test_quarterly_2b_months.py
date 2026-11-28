"""Regression tests: quarterly GSTR-2B with a monthly GSTR-3B, e-way bill coverage and matching.
Synthetic data only. Run: python test_quarterly_2b_months.py"""
import datetime as dt

import gst_core as mpu
import gst_checks_monthly as eway
import gstr2b_adapter as ad

FAILED = []


def check(name, ok):
    print(f"[{'PASS' if ok else 'FAIL'}] {name}")
    if not ok:
        FAILED.append(name)


def row(gstin, filed, months="Apr-23;May-23;Jun-23", **kw):
    r = dict(gstin=gstin, filing_date=filed, months_covered=months, period="Apr-23..Jun-23", filed_period=None,
             date=None, itc_avail="Yes", rcm="No", igst=0.0, cgst=0.0, sgst=0.0, cess=0.0)
    r.update(kw)
    return r


def test_allocation():
    d = dt.date
    monthly_a = row("M", d(2023, 5, 10))                 # filed 10 May -> April
    monthly_b = row("M", d(2023, 5, 24))                 # late April filing -> May's statement
    qrmp = row("Q", d(2023, 6, 13))                      # IFF supplier, 13th -> still May
    old = row("M", d(2023, 4, 8))                        # filed before the quarter's first cut-off -> April
    last = row("M", d(2023, 7, 11))                      # -> June, never outside the quarter
    tag_only = row("T", None, filed_period="May-23")
    rows = [monthly_a, monthly_b, qrmp, old, last, tag_only]
    out = ad.allocate_months(dict(b2b=rows, cdnr=[], itc=[]))
    got = [out[id(r)] for r in rows]
    check(f"one month per row {got}", got == ["Apr-23", "May-23", "May-23", "Apr-23", "Jun-23", "May-23"])
    single = row("M", d(2023, 5, 24), months="Apr-23")
    check("monthly block is left alone", ad.allocate_months(dict(b2b=[single], cdnr=[], itc=[]))[id(single)] == "Apr-23")


def test_coverage():
    mpu.set_ewb_coverage([{"month": "Apr-23"}, {"month": "Jun-23"}], [])
    check("month inside the file's span is covered", mpu.ewb_covered("out", "May-23"))
    check("month after the file ends is not", not mpu.ewb_covered("out", "Jul-23"))
    check("empty direction covers nothing", not mpu.ewb_covered("in", "Apr-23"))
    R = [eway.F("#25", "ratio", eway.FLAG, "x"), eway.F("#13", "in", eway.REVW, "x"), eway.F("#22", "col", eway.INFO, "x")]
    eway._apply_coverage(R, False, False, "Jul-23")
    check("uncovered checks become SKIPPED", [f.sev for f in R] == [eway.SKIP, eway.SKIP, eway.INFO])
    mpu.EWB_COVERAGE.clear()


def test_matching():
    check("serial ignores the financial year",
          [eway._serial(x) for x in ("JAI/2023-24/01", "1", "4/22-23", "INV/23-27/159")] == ["1", "1", "4", "159"])
    inv = dict(gstin="G1", invno="JAI/2023-24/10", date="12/04/2023", taxable=181650.0, igst=0.0, cgst=4541.0, sgst=4541.0)
    m = eway.InwardMatcher([inv], [])

    def ewb(day, assess):
        return [dict(docdate=dt.date(2023, 4, day), assess=assess, taxval=9082.0)]
    check("short number + date + value matches", m.match(("G1", "10"), ewb(12, 181650.0))[0] == "serial")
    check("other serial is only a possible match", m.match(("G1", "11"), ewb(12, 181650.0))[0] == "value")
    check("different value does not match", m.match(("G1", "10"), ewb(12, 99000.0))[0] is None)
    check("other supplier does not match", m.match(("G2", "10"), ewb(12, 181650.0))[0] is None)


if __name__ == "__main__":
    test_allocation()
    test_coverage()
    test_matching()
    print("\nALL PASSED" if not FAILED else f"\n{len(FAILED)} FAILED")
    raise SystemExit(1 if FAILED else 0)
