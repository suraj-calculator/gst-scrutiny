#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for the GST Prime canonical layer (einv_prime_adapter.py). Run:  python test_einv_prime_adapter.py
Synthetic files cover the edge cases; the real-sample checks run only when the sample folder exists
(env GST_PRIME_SAMPLES, default /tmp/samples/prime) so the suite never depends on private data."""
import datetime as dt
import glob
import os
import shutil
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import einv_prime_adapter as A          # noqa: E402
import gst_core as mpu                   # noqa: E402

HDR = ["S.No", "GSTIN of the Receiver Tax Payer", "Invoice Number", "Invoice Date", "Reverse Charge", "Tax Rate",
       "Taxable Value", "SGST", "CGST", "IGST", "CESS"]
G = "06AADFT3025B2ZS"
NB = "\xa0"


def make(path, rows, title="\nGST-Prime: FORM GST-R1\n", header=HDR, declared=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append([title])
    ws.append([f" | Total Records: {len(rows) if declared is None else declared} (All Amounts Are In INR)"])
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def inv(n, no, date, taxable=1000.0, igst=50.0, gstin=G, rate=5.0, sgst=0.0, cgst=0.0, cess=0.0):
    return [n, gstin, no, date, "N", rate, taxable, sgst, cgst, igst, cess]


def note(n, taxable, igst, gstin=G, rate=5.0, sgst=0.0, cgst=0.0):
    return [n, gstin, NB, NB, "N", rate, taxable, sgst, cgst, igst, 0.0]


class Base(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        A.clear_cache()

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def f(self, name, rows, **kw):
        return make(os.path.join(self.d, name), rows, **kw)


class TestInvoices(Base):
    def test_normal_invoice_month_by_invoice_date(self):
        p = self.f("a.xlsx", [inv(1, 9230510007, dt.datetime(2023, 4, 3)), inv(2, "0012", dt.datetime(2023, 5, 31))])
        d = A.build_canonical(p, "b2b")
        L = d["lines"]
        self.assertEqual([x["period"] for x in L], ["Apr-23", "May-23"])
        self.assertEqual(L[0]["invno"], "9230510007")
        self.assertEqual(L[1]["invno"], "0012")                 # leading zeros of text identifiers preserved
        self.assertTrue(all(x["doc_type"] == A.DT_INVOICE and x["fy"] == "2023-24" for x in L))
        self.assertEqual(dict(d["meta"])["status"], "OK")
        self.assertIsNone(L[0].get("irn"))                      # no IRN field is ever invented

    def test_date_in_other_month_than_upload_month_is_not_moved(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2024, 3, 31)), inv(2, 2, dt.datetime(2024, 4, 1))])
        L = A.build_canonical(p, "b2b")["lines"]
        self.assertEqual((L[0]["period"], L[0]["fy"]), ("Mar-24", "2023-24"))
        self.assertEqual((L[1]["period"], L[1]["fy"]), ("Apr-24", "2024-25"))

    def test_text_date_and_unreadable_date(self):
        p = self.f("a.xlsx", [inv(1, 1, "05-06-2023"), inv(2, 2, "not a date")])
        d = A.build_canonical(p, "b2b")
        self.assertEqual(d["lines"][0]["period"], "Jun-23")
        self.assertEqual(d["lines"][1]["period"], "")
        self.assertEqual(d["lines"][1]["status"], "PROCESSED_FLAGGED")
        self.assertTrue(any(i["severity"] == "High" and i["field"] == "Invoice Date" for i in d["issues"]))

    def test_blank_and_text_amounts_reject_row_never_zero(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3), taxable=None), inv(2, 2, dt.datetime(2023, 4, 3), igst="abc"),
                              inv(3, 3, dt.datetime(2023, 4, 3))])
        d = A.build_canonical(p, "b2b")
        self.assertEqual([x["status"] for x in d["lines"]], ["REJECTED", "REJECTED", "PROCESSED"])
        self.assertIsNone(d["lines"][0]["taxable"])
        self.assertEqual(dict(d["meta"])["rows_rejected"], 2)
        self.assertEqual(dict(d["meta"])["status"], "OK_WITH_WARNINGS")

    def test_negative_amount_in_invoice_file_is_not_an_invoice(self):
        d = A.build_canonical(self.f("a.xlsx", [inv(1, 5, dt.datetime(2023, 4, 3), taxable=-100.0, igst=-5.0)]), "b2b")
        self.assertEqual(d["lines"][0]["doc_type"], A.DT_UNIDENT)
        self.assertEqual(d["lines"][0]["taxable"], -100.0)      # source sign untouched

    def test_cross_file_duplicate_excluded_same_file_retained(self):
        r = inv(1, 77, dt.datetime(2023, 4, 3))
        a = self.f("a.xlsx", [r, inv(2, 77, dt.datetime(2023, 4, 3))])           # repeated inside one file
        b = self.f("b.xlsx", [inv(1, 77, dt.datetime(2023, 4, 3)), inv(2, 78, dt.datetime(2023, 4, 4))])
        d = A.build_canonical([a, b], "b2b")
        st = {(x["src_file"], x["src_row"]): x["status"] for x in d["lines"]}
        self.assertEqual(st[("a.xlsx", 4)], "PROCESSED")
        self.assertEqual(st[("a.xlsx", 5)], "PROCESSED_FLAGGED")                 # retained, flagged
        self.assertEqual(st[("b.xlsx", 4)], "EXCLUDED_DUPLICATE_ROW")           # same invoice in 2 files: once
        self.assertEqual(st[("b.xlsx", 5)], "PROCESSED")
        self.assertEqual(sum(1 for x in d["lines"]), 4)                        # nothing disappeared

    def test_identical_file_uploaded_twice(self):
        a = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3))])
        b = os.path.join(self.d, "copy.xlsx")
        shutil.copy(a, b)
        d = A.build_canonical([a, b], "b2b")
        self.assertEqual(dict(d["meta"])["rows_read"], 1)
        self.assertEqual([f["status"][:8] for f in d["files"]], ["PROCESSE", "EXCLUDED"])

    def test_total_records_mismatch_and_bad_gstin_and_tax_mismatch(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3), gstin="BAD"), inv(2, 2, dt.datetime(2023, 4, 3), igst=999.0)],
                   declared=5)
        d = A.build_canonical(p, "b2b")
        cats = {i["category"] for i in d["issues"]}
        self.assertIn("Incomplete data ingestion", cats)
        self.assertIn("Invalid format", cats)
        self.assertIn("Inconsistent values", cats)


class TestNotes(Base):
    def test_negative_is_credit_note(self):
        d = A.build_canonical(self.f("n.xlsx", [note(1, -850.0, -42.5)]), "cdn")
        L = d["lines"][0]
        self.assertEqual((L["doc_type"], L["period"], L["invno"]), (A.DT_CREDIT, "", ""))
        self.assertEqual((L["taxable"], L["abs_taxable"], L["igst"]), (-850.0, 850.0, -42.5))   # signs preserved

    def test_positive_zero_and_mixed_sign_never_guessed(self):
        d = A.build_canonical(self.f("n.xlsx", [note(1, 100.0, 5.0), note(2, 0.0, 0.0), note(3, -100.0, 5.0)]), "cdn")
        self.assertEqual([x["doc_type"] for x in d["lines"]], [A.DT_UNIDENT] * 3)
        self.assertTrue(all(x["status"] == "PROCESSED_FLAGGED" for x in d["lines"]))

    def test_rounding_off_note_with_zero_tax(self):
        d = A.build_canonical(self.f("n.xlsx", [note(1, -0.5, 0.0, rate=0.0)]), "cdn")
        self.assertEqual(d["lines"][0]["doc_type"], A.DT_CREDIT)

    def test_positive_debit_rule_only_when_verified(self):
        m = A._mapping()
        old = m["note_sign_rules"]["positive_is_debit_note_verified"]
        try:
            m["note_sign_rules"]["positive_is_debit_note_verified"] = True
            d = A.build_canonical(self.f("n.xlsx", [note(1, 100.0, 5.0)]), "cdn")
            self.assertEqual(d["lines"][0]["doc_type"], A.DT_DEBIT)
        finally:
            m["note_sign_rules"]["positive_is_debit_note_verified"] = old

    def test_note_file_in_invoice_slot_is_reported_not_reclassified(self):
        d = A.build_canonical(self.f("n.xlsx", [note(1, -850.0, -42.5)]), "b2b")
        self.assertTrue(any(i["category"] == "Incorrect classification" for i in d["issues"]))
        self.assertEqual(d["lines"][0]["doc_type"], A.DT_UNIDENT)

    def test_invoice_file_in_note_slot_is_flagged(self):
        d = A.build_canonical(self.f("n.xlsx", [inv(1, 9230510007, dt.datetime(2023, 4, 3))]), "cdn")
        self.assertIn("document number present", d["lines"][0]["flag"])


class TestStructure(Base):
    def test_not_a_prime_file_rejected(self):
        p = self.f("x.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3))], title="Something else")
        with self.assertRaises(mpu.PeriodParseError):
            A.build_canonical(p, "b2b")
        self.assertFalse(A.is_prime_file(p))

    def test_missing_required_column_rejected_with_message(self):
        hdr = [h for h in HDR if h != "Taxable Value"]
        p = make(os.path.join(self.d, "m.xlsx"), [[1, G, 1, dt.datetime(2023, 4, 3), "N", 5.0, 0, 0, 50.0, 0.0]], header=hdr)
        with self.assertRaises(mpu.PeriodParseError) as cm:
            A.build_canonical(p, "b2b")
        self.assertIn("no usable file", str(cm.exception))

    def test_bad_file_does_not_stop_good_file(self):
        good = self.f("g.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3))])
        bad = os.path.join(self.d, "bad.xlsx")
        open(bad, "wb").write(b"not excel")
        d = A.build_canonical([good, bad], "b2b")
        self.assertEqual(dict(d["meta"])["files_received"], 2)
        self.assertEqual(dict(d["meta"])["files_processed"], 1)
        self.assertTrue(any(i["severity"] == "Critical" for i in d["issues"]))

    def test_non_numeric_sno_row_is_kept_as_rejected(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3)), ["Total", "", "", "", "", "", 1000.0, 0, 0, 50.0, 0]])
        d = A.build_canonical(p, "b2b")
        self.assertEqual([x["status"] for x in d["lines"]], ["PROCESSED", "REJECTED"])

    def test_missing_months_no_error_and_canonical_roundtrip(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3)), inv(2, 2, dt.datetime(2023, 9, 3))])
        d = A.build_canonical(p, "b2b")
        out = A.write_canonical(d, os.path.join(self.d, "out"))
        self.assertEqual(A.canonical_kind(out), "b2b")
        back = A.get_data(out)
        self.assertEqual(len(back["lines"]), 2)
        self.assertEqual(dict(back["meta"])["months_present"], "Apr-23;Sep-23")
        self.assertEqual(len(A.active_lines(out)), 2)

    def test_original_file_never_modified(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3))])
        before = A.sha256_of(p)
        A.build_canonical(p, "b2b")
        self.assertEqual(before, A.sha256_of(p))

    def test_deterministic(self):
        p = self.f("a.xlsx", [inv(1, 1, dt.datetime(2023, 4, 3)), inv(2, 2, dt.datetime(2023, 5, 3))])
        a, b = A.build_canonical(p, "b2b"), A.build_canonical(p, "b2b")
        strip = lambda d: [{k: v for k, v in x.items()} for x in d["lines"]]      # noqa: E731
        self.assertEqual(strip(a), strip(b))


SAMPLES = os.environ.get("GST_PRIME_SAMPLES", "/tmp/samples/prime")


@unittest.skipUnless(glob.glob(os.path.join(SAMPLES, "GST-Prime FORM GST-R1*.xlsx")), "real GST Prime samples not present")
class TestRealSamples(Base):
    def test_real_sample_set(self):
        fs = sorted(glob.glob(os.path.join(SAMPLES, "GST-Prime FORM GST-R1*.xlsx")))
        kinds = [A.detect_kind(f) for f in fs]
        self.assertEqual((kinds.count("b2b"), kinds.count("cdn")), (12, 11))
        out = A.build_for_run(fs, os.path.join(self.d, "out"))
        b, c = A.get_data(out["b2b"]), A.get_data(out["cdn"])
        self.assertEqual((dict(b["meta"])["rows_processed"], dict(c["meta"])["rows_processed"]), (1161, 41))
        self.assertEqual(dict(b["meta"])["status"], "OK")
        self.assertEqual({x["doc_type"] for x in c["lines"]}, {A.DT_CREDIT})
        self.assertTrue(all(x["taxable"] < 0 for x in c["lines"]) and all(x["taxable"] > 0 for x in b["lines"]))
        self.assertAlmostEqual(sum(x["taxable"] for x in b["lines"]), 338289478.38, places=2)
        self.assertAlmostEqual(sum(x["taxable"] for x in c["lines"]), -1385161.52, places=2)
        self.assertTrue(all(f["reconciliation"] == "MATCH" for f in b["files"] + c["files"]))


if __name__ == "__main__":
    unittest.main(verbosity=1)
