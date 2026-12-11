#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GST PRIME E-INVOICE  vs  THE OTHER INPUT FILES
==============================================
Builds two NEW sheets of the Master workbook (nothing existing is touched):

  'Prime E-Inv Recon'     - the same Left / Right / Difference / Result layout and styling as every monthly
                            Comparison sheet (gst_report.write_comparison is reused), month by month:
                              B.  GST Prime B2B invoices  vs  GSTR-1 B2B (totals, count)
                              B2. invoice-level (both directions; timing differences recognised)
                              B3. GST Prime vs BO Web e-invoice (only when both were uploaded)
                              E.  GST Prime vs outward E-Way Bill documents
                              N.  GST Prime credit/debit notes vs GSTR-1 CDNR
  'Prime E-Inv Data Log'  - validation status, file inventory, exception report, duplicate / rejected rows and the
                            note-month assignment table (audit trail).

Month rule (per instruction): a Prime INVOICE belongs to the month of its own invoice date; it is compared with
the GSTR-1 of the month the engine already uses for that file. An invoice dated in one month but reported in the
GSTR-1 of another is recognised by a full-year look-up and shown as EXPLAINED (timing), not as a mismatch.
A Prime NOTE row has no date in the export, so its month is taken from the GSTR-1 note it matches (same receiver
GSTIN and same absolute taxable value / IGST / CGST / SGST); a note that matches nothing has no month and is
reported in the full-year section. Credit and debit notes are never added to invoice totals.

All sums use Decimal; the values shown are the source values (signs and amounts untouched) except where a row says
'absolute' (notes are compared by absolute amount because GSTR-1 shows note amounts unsigned).
"""

import re
from collections import Counter, defaultdict
from decimal import Decimal

from openpyxl.styles import Alignment, Font

import einv_prime_adapter as pa
import gst_checks_monthly as ana
import gst_parsers_returns as raw
import gst_report as uni

TOL = Decimal(str(raw.TOLERANCE))
Z = Decimal(0)
SECT_B = "B. GST Prime vs GSTR-1 B2B"
SECT_B2 = "B2. GST Prime vs GSTR-1 (invoice-level)"
SECT_B3 = "B3. GST Prime vs BO Web E-Invoice"
SECT_E = "E. GST Prime vs Outward E-Way Bill"
SECT_N = "N. GST Prime Credit/Debit Notes vs GSTR-1 CDNR"
TITLEF = Font(bold=True, size=13, color="1F3864")


def _D(x):
    try:
        return Decimal(str(round(float(x or 0), 2)))
    except (TypeError, ValueError):
        return Z


def _f(d):
    return float(d)


def _key(invno, gstin):
    return (pa.norm_invno(invno), str(gstin or "").strip().upper())


def _sum(rows, f):
    return sum((_D(r[f]) for r in rows), Z)


class _Month:
    """GSTR-1 side of one month, from the engine's own reader (never re-parsed differently)."""

    def __init__(self, path, month):
        lines = ana.read_gstr1_lines(path, month) if path else None
        self.available = lines is not None
        self.inv = [L for L in (lines or []) if L["kind"] == "INV"]
        self.cn = [L for L in (lines or []) if L["kind"] == "CN" and L.get("sheet") == "cdnr"]


def _by_inv(rows, f_inv="invno", f_gstin="gstin"):
    d = defaultdict(lambda: dict(taxable=Z, igst=Z, cgst=Z, sgst=Z, cess=Z, n=0, raw=""))
    for r in rows:
        k = _key(r[f_inv], r[f_gstin])
        a = d[k]
        a["taxable"] += _D(r["taxable"]); a["igst"] += _D(r["igst"]); a["cgst"] += _D(r["cgst"])
        a["sgst"] += _D(r["sgst"]); a["cess"] += _D(r.get("cess")); a["n"] += 1; a["raw"] = r[f_inv]
    return d


def _tax(a):
    return a["igst"] + a["cgst"] + a["sgst"] + a["cess"]


def build(wb, ctx):
    """Create the two sheets. ctx: months (ordered list), g1_map {month: path}, bo_map {month: path},
    ewb_out_rows, b2b_paths, cdn_paths, self_gstin. Returns a one-line status string."""
    b2b_paths, cdn_paths = ctx.get("b2b_paths") or [], ctx.get("cdn_paths") or []
    if not (b2b_paths or cdn_paths):
        return "GST Prime data not supplied - sheets not created."
    prime_inv, prime_cn, datas = [], [], []
    for p in b2b_paths:
        d = pa.get_data(p); datas.append(d); prime_inv += [L for L in d["lines"] if str(L["status"]).startswith("PROCESSED")]
    for p in cdn_paths:
        d = pa.get_data(p); datas.append(d); prime_cn += [L for L in d["lines"] if str(L["status"]).startswith("PROCESSED")]
    g1_map, bo_map = ctx.get("g1_map") or {}, ctx.get("bo_map") or {}
    prime_months = sorted({L["period"] for L in prime_inv if L["period"]},
                          key=lambda m: (int(m[-2:]), pa._MON.index(m[:3])))
    months = list(ctx.get("months") or [])
    extra = [m for m in prime_months if m not in months]
    all_months = months + extra

    g1 = {m: _Month(g1_map.get(m), m) for m in all_months}
    # full-year GSTR-1 invoice index: key -> {month: agg}
    g1_fy = defaultdict(dict)
    for m, gm in g1.items():
        for k, a in _by_inv(gm.inv).items():
            if k[0] and k[0] != "NONE":
                g1_fy[k][m] = a
    prime_by_month = defaultdict(list)
    for L in prime_inv:
        prime_by_month[L["period"]].append(L)
    prime_fy = defaultdict(dict)
    for m, rows in prime_by_month.items():
        for k, a in _by_inv(rows).items():
            if k[0]:
                prime_fy[k][m] = a

    C = []
    def add(sect, check, ll, lv, rl, rv, tag="", override=None):
        C.append((sect, check, ll, _f(lv) if isinstance(lv, Decimal) else lv, rl,
                  _f(rv) if isinstance(rv, Decimal) else rv, tag) + ((override,) if override else ()))

    for m in all_months:
        rows = prime_by_month.get(m, [])
        gm = g1[m]
        pm = _by_inv(rows)
        unid = [r for r in rows if r["doc_type"] != pa.DT_INVOICE]
        if not gm.available:
            add(f"{m} | {SECT_B}", "GSTR-1 not available for this month", "GST Prime", _sum(rows, "taxable"),
                "GSTR-1", None, "SKIPPED -- no GSTR-1 data for this month (outside the months covered by the "
                "GSTR-1/GSTR-3B files); GST Prime figure shown for reference only.", "SKIPPED")
            continue
        named = [L for L in gm.inv if L["invno"]]
        gn = _by_inv(named)
        note_unid = (f" {len(unid)} Prime row(s) are not classed as ordinary invoices (see 'Prime E-Inv Data Log')."
                     if unid else "")
        tag = ("Prime lists valid e-invoices only (no IRN / cancellation column in the export). Prime month = month "
               "of the invoice date; GSTR-1 month = the engine's own period." + note_unid)
        for head, f in (("taxable value", "taxable"), ("IGST", "igst"), ("CGST", "cgst"), ("SGST", "sgst"), ("CESS", "cess")):
            add(f"{m} | {SECT_B}", f"B2B {head}", "GST Prime", _sum(rows, f), "GSTR-1 B2B (named)", _sum(named, f), tag)
        add(f"{m} | {SECT_B}", "B2B unique invoice count", "GST Prime", len(pm), "GSTR-1 B2B named-inv count", len(gn),
            "Count of distinct (invoice number, recipient GSTIN).")
        # ---- B2 invoice level ----
        keys = {k for k in (set(pm) | set(gn)) if k[0] and k[0] != "NONE"}
        for k in sorted(keys):
            a, b = gn.get(k), pm.get(k)               # a = GSTR-1, b = Prime
            lbl = f"Invoice {(b or a)['raw']} (GSTIN {k[1]})"
            if a and b:
                if abs(a["taxable"] - b["taxable"]) > TOL:
                    add(f"{m} | {SECT_B2}", f"{lbl} - taxable", "GSTR-1 (all rate-lines)", a["taxable"],
                        "GST Prime", b["taxable"], "INVOICE-LEVEL GAP - same invoice number and GSTIN in both, value differs.")
                if abs(_tax(a) - _tax(b)) > TOL:
                    add(f"{m} | {SECT_B2}", f"{lbl} - total tax", "GSTR-1 (all rate-lines)", _tax(a),
                        "GST Prime", _tax(b), "INVOICE-LEVEL GAP - tax differs for the same invoice.")
                continue
            if a and not b:
                elsewhere = prime_fy.get(k, {})
                if elsewhere:
                    pm2, ag = next(iter(elsewhere.items()))
                    ok = abs(ag["taxable"] - a["taxable"]) <= TOL
                    add(f"{m} | {SECT_B2}", f"{lbl} - taxable", "GSTR-1 (all rate-lines)", a["taxable"], "GST Prime",
                        ag["taxable"], f"TIMING - reported in GSTR-1 {m} but its invoice date falls in {pm2} (GST Prime "
                        f"month by invoice date)." + ("" if ok else " Values also differ - verify."),
                        "EXPLAINED" if ok else None)
                else:
                    add(f"{m} | {SECT_B2}", f"{lbl} - taxable", "GSTR-1 (all rate-lines)", a["taxable"], "GST Prime",
                        Z, "IN GSTR-1, NOT IN GST PRIME - no e-invoice record for this invoice in the Prime data "
                        "(could be a genuinely non-e-invoiced invoice, an exempt supply, a cancelled e-invoice (Prime "
                        "omits cancelled) or a missing Prime month) - verify; do not treat as a violation unchecked.")
            else:
                elsewhere = g1_fy.get(k, {})
                if elsewhere:
                    gmn, ag = next(iter(elsewhere.items()))
                    ok = abs(ag["taxable"] - b["taxable"]) <= TOL
                    add(f"{m} | {SECT_B2}", f"{lbl} - taxable", "GSTR-1 (other month)", ag["taxable"], "GST Prime",
                        b["taxable"], f"TIMING - invoice dated in {m} (Prime) but reported in the GSTR-1 of {gmn}."
                        + ("" if ok else " Values also differ - verify."), "EXPLAINED" if ok else None)
                else:
                    add(f"{m} | {SECT_B2}", f"{lbl} - taxable", "GSTR-1 (all rate-lines)", Z, "GST Prime",
                        b["taxable"], "IN GST PRIME E-INVOICE, NOT IN GSTR-1 of any month - e-invoiced but not "
                        "declared in GSTR-1 (or the GSTR-1 invoice number/GSTIN differs) - verify.")
        blank = [L for L in gm.inv if not L["invno"]]
        add(f"{m} | {SECT_B2}", "GSTR-1 taxable lines with BLANK invoice no (should be 0)", "GSTR-1 blank-invno lines",
            len(blank), "Target", 0, "DATA INTEGRITY - taxable value on a line with no invoice number." if blank else "")
        # ---- B3 vs BO ----
        bo_path = bo_map.get(m)
        if bo_path:
            import einv_adapter
            bo = einv_adapter.parse_einv(bo_path, m)
            if bo.get("available"):
                for head, key, f in (("taxable value", "taxable", "taxable"), ("IGST", "IGST", "igst"),
                                     ("CGST", "CGST", "cgst"), ("SGST", "SGST", "sgst")):
                    add(f"{m} | {SECT_B3}", f"B2B {head}", "GST Prime", _sum(rows, f), "BO Web E-Invoice",
                        _D(bo[key]), "BO Web figure excludes cancelled e-invoices; Prime by invoice-date month, BO by "
                        "its own tax period.")
                bo_inv = defaultdict(lambda: [Z, Z])
                for (inv, gstin, rate), v in bo["lines"].items():
                    bo_inv[_key(inv, gstin)][0] += _D(v[0]); bo_inv[_key(inv, gstin)][1] += _D(v[1])
                for k in sorted(set(bo_inv) | set(pm)):
                    a, b = bo_inv.get(k), pm.get(k)
                    if a and b and abs(a[0] - b["taxable"]) <= TOL:
                        continue
                    lbl = f"Invoice {(b or {}).get('raw') or k[0]} (GSTIN {k[1]})"
                    add(f"{m} | {SECT_B3}", f"{lbl} - taxable", "BO Web E-Invoice", a[0] if a else Z, "GST Prime",
                        b["taxable"] if b else Z, "SOURCE DIFFERENCE - " + (
                            "in BO Web, not in GST Prime (could be timing across months)" if a and not b else
                            "in GST Prime, not in BO Web (could be timing across months)" if b and not a else
                            "value differs between the two sources - conflict flagged, neither overwritten"))
                for c in bo.get("cancelled", []):
                    add(f"{m} | {SECT_B3}", f"Cancelled in BO Web: invoice {c['invno']} (GSTIN {c['gstin']})",
                        "BO Web (cancelled)", _D(c["taxable"]), "GST Prime", Z, "EXPECTED - the GST Prime export "
                        "contains valid e-invoices only (observed: all 5 BO-cancelled invoices of the sample are absent "
                        "from it).", "EXPLAINED")
        # ---- E vs outward EWB ----
        ewb = ctx.get("ewb_out_rows") or []
        if ewb:
            e_m = ewb_filter(ewb, m)
            if not e_m:
                add(f"{m} | {SECT_E}", "Outward EWB data for this month", "EWB-Out rows", 0, "GST Prime", None,
                    "SKIPPED -- no outward E-Way Bill rows for this month (file not supplied or month not covered); "
                    "this is a data-availability gap, not a pass.", "SKIPPED")
                continue
            out_by_doc = defaultdict(list)
            for e in e_m:
                out_by_doc[e["docno"]].append(e)
            taxb = {d for d, es in out_by_doc.items() if _sum(es, "taxval") > TOL and str(d).strip() not in ("", "None")}
            fy_start = _fy_start(prime_inv)
            gaps = 0
            prior = 0
            for d in sorted(taxb, key=str):
                nk = pa.norm_invno(d)
                hit = [(mm, a) for k, per in prime_fy.items() if k[0] == nk for mm, a in per.items()]
                assess = _sum(out_by_doc[d], "assess")
                dd = ana._parse_date(out_by_doc[d][0].get("docdate"))
                if not hit and fy_start and dd and dd < fy_start:
                    prior += 1
                    add(f"{m} | {SECT_E}", f"EWB-Out doc {d}: dated {dd} (before the Prime period)", "EWB assessable value",
                        assess, "GST Prime", Z, "EXPLAINED - the document is dated before the first day of the financial "
                        f"year of the GST Prime data ({fy_start}); it belongs to an earlier year's e-invoices.", "EXPLAINED")
                elif not hit:
                    gaps += 1
                    add(f"{m} | {SECT_E}", f"EWB-Out doc {d}: no e-invoice in GST Prime", "EWB assessable value", assess,
                        "GST Prime", Z, "Tax-bearing outward EWB document with no GST Prime e-invoice in any month (B2C / "
                        "below-threshold / exempt movements may legitimately have none) - REVIEW.", "REVIEW")
                else:
                    pv = sum((a["taxable"] for _, a in hit), Z)
                    if pv and abs(assess - pv) / pv > Decimal("0.01"):
                        add(f"{m} | {SECT_E}", f"EWB-Out doc {d}: value vs GST Prime taxable", "EWB assessable value",
                            assess, "GST Prime", pv, ">1% gap between EWB assessable value and e-invoice taxable value "
                            "(freight / discount can explain it).", "REVIEW")
            counted = len(taxb) - prior
            add(f"{m} | {SECT_E}", "Tax-bearing EWB-Out docs / found in GST Prime", "EWB-Out tax-bearing docs", counted,
                "Found in GST Prime", counted - gaps, "Zero-tax movements (delivery challan / stock transfer) are excluded "
                f"as in EWB check #5; {prior} document(s) dated before the Prime financial year are listed above as EXPLAINED "
                "and not counted.", "REVIEW" if gaps else None)

    # ---- N. notes: month assigned from the matched GSTR-1 note ----
    pool = defaultdict(list)            # (gstin, abs taxable, abs igst, abs cgst, abs sgst) -> [(month, gstr1 line)]
    for m in all_months:
        for L in g1[m].cn:
            pool[(L["gstin"].upper(), _D(abs(L["taxable"])), _D(abs(L["igst"])), _D(abs(L["cgst"])), _D(abs(L["sgst"])))].append((m, L))
    assign = []                         # data-log rows
    note_month = defaultdict(list)
    unmatched_prime = []
    used = set()
    for L in prime_cn:
        k = (L["gstin"].upper(), _D(L["abs_taxable"]), _D(L["abs_igst"]), _D(L["abs_cgst"]), _D(L["abs_sgst"]))
        cand = [(i, mm, g) for i, (mm, g) in enumerate(pool.get(k, [])) if (k, i) not in used]
        if cand:
            i, mm, g = cand[0]
            used.add((k, i))
            note_month[mm].append(L)
            assign.append((L, mm, g, "matched"))
        else:
            unmatched_prime.append(L)
            assign.append((L, "", None, "UNMATCHED"))
    for m in all_months:
        gm = g1[m]
        if not gm.available:
            continue
        pn = note_month.get(m, [])
        for head, f, gf in (("taxable value", "abs_taxable", "taxable"), ("IGST", "abs_igst", "igst"),
                            ("CGST", "abs_cgst", "cgst"), ("SGST", "abs_sgst", "sgst")):
            add(f"{m} | {SECT_N}", f"Notes {head} (absolute)", "GST Prime notes (month from matched GSTR-1 note)",
                _sum(pn, f), "GSTR-1 CDNR", sum((_D(abs(L[gf])) for L in gm.cn), Z),
                "Prime note rows carry no date, so a note is placed in the month of the GSTR-1 note it matches. "
                "Difference = GSTR-1 notes with no Prime counterpart.")
        for k, lst in pool.items():
            for i, (mm, g) in enumerate(lst):
                if mm == m and (k, i) not in used:
                    add(f"{m} | {SECT_N}", f"GSTR-1 note {g['invno']} dated {g['invdate'] or '-'} (GSTIN {g['gstin']}) - taxable",
                        "GSTR-1 CDNR (absolute)", _D(abs(g["taxable"])), "GST Prime", Z,
                        "IN GSTR-1 CDNR, NO MATCHING PRIME NOTE (same GSTIN + amounts) - the note may be a debit note, "
                        "outside e-invoicing, or missing from the uploaded Prime note files - verify.")
    if unmatched_prime:
        for L in unmatched_prime:
            add(f"FY | {SECT_N} - Prime notes not found in GSTR-1", f"Prime note ({L['src_file']} row {L['src_row']}, GSTIN "
                f"{L['gstin']}) - taxable (absolute)", "GST Prime note", _D(L["abs_taxable"]), "GSTR-1 CDNR", Z,
                "IN GST PRIME, NO MATCHING GSTR-1 NOTE of any month - month cannot be assigned; verify.")
    add(f"FY | {SECT_N} - totals", "Prime notes: rows / matched to a GSTR-1 note", "Prime note rows", len(prime_cn),
        "Matched", len(prime_cn) - len(unmatched_prime), "")
    unident = [L for L in prime_cn if L["doc_type"] != pa.DT_CREDIT]
    if unident:
        add(f"FY | {SECT_N} - totals", "Prime note rows NOT classed as Credit Note (manual verification)", "Count",
            len(unident), "Target", 0, "Positive / zero / mixed-sign rows - the Prime export has no note-type column and "
            "'positive = Debit Note' is unverified.", "REVIEW")

    ws = wb.create_sheet("Prime E-Inv Recon")
    raw.PERIOD_LABEL = all_months[0] if all_months else raw.PERIOD_LABEL
    uni.write_comparison(ws, C, only_mismatch=False)
    ws.cell(1, 1, "GST SCRUTINY  -  GST PRIME E-INVOICE vs OTHER INPUT FILES  -  Full year, month by month").font = TITLEF
    totals = _write_log(wb.create_sheet("Prime E-Inv Data Log"), datas, prime_inv, prime_cn, assign, all_months,
                        prime_by_month, note_month)
    nrows = sum(1 for r in C)
    return (f"'Prime E-Inv Recon' ({nrows} comparison rows) and 'Prime E-Inv Data Log' written; "
            f"validation: {totals}.")


def _fy_start(prime_inv):
    ds = [L["invdate"] for L in prime_inv if L.get("invdate")]
    if not ds:
        return None
    import datetime as dt
    d = dt.date.fromisoformat(min(ds))
    return dt.date(d.year if d.month >= 4 else d.year - 1, 4, 1)


def ewb_filter(rows, month):
    import gst_parsers_returns as ewbp
    return ewbp.filter_by_month(rows, month)


# ----------------------------------------------------------------------------------------
def _write_log(ws, datas, prime_inv, prime_cn, assign, months, prime_by_month, note_month):
    r = 1
    ws.cell(r, 1, "GST PRIME E-INVOICE - DATA LOG, VALIDATION & EXCEPTION REPORT").font = TITLEF
    r += 2
    # --- independent reconciliation of output vs source ---
    ws.cell(r, 1, "1. Validation").font = Font(bold=True, size=11, color="1F3864"); r += 1
    checks = []
    for d in datas:
        meta = dict(d["meta"]); kind = meta["prime_kind"]
        act = [L for L in d["lines"] if str(L["status"]).startswith("PROCESSED")]
        src_t = _sum([{"v": f["src_sum_taxable"]} for f in d["files"] if not str(f["status"]).startswith(("EXCL", "REJ"))], "v")
        out_t = _sum(act, "taxable")
        rej_t = _sum([L for L in d["lines"] if L["status"] == "REJECTED" and L["taxable"] is not None], "taxable")
        dup_t = _sum([L for L in d["lines"] if L["status"] == "EXCLUDED_DUPLICATE_ROW"], "taxable")
        ok = abs(src_t - (out_t + rej_t + dup_t)) <= Decimal("0.05") * max(1, len(d["lines"]))
        checks.append((f"{pa.KIND_LABEL[kind]}: source taxable total = processed + excluded duplicate + rejected",
                       _f(src_t), _f(out_t + rej_t + dup_t), ok))
        if kind == "b2b":
            by_m = sum((_sum(prime_by_month[m], "taxable") for m in prime_by_month if m), Z)
            nom = _sum(prime_by_month.get("", []), "taxable")
            checks.append(("B2B: month-wise totals + no-month rows = full-year processed total", _f(out_t), _f(by_m + nom),
                           abs(out_t - (by_m + nom)) <= TOL))
        else:
            tot_assigned = sum((_sum(v, "taxable") for v in note_month.values()), Z)
            un = _sum([L for (L, mm, g, s) in assign if s == "UNMATCHED"], "taxable")
            checks.append(("Notes: assigned-to-month + unmatched = processed total", _f(out_t), _f(tot_assigned + un),
                           abs(out_t - (tot_assigned + un)) <= TOL))
        for f in d["files"]:
            checks.append((f"File '{f['file']}': source totals re-read independently", f["src_sum_taxable"],
                           f["line_sum_taxable"], f["reconciliation"] == "MATCH" or str(f["status"]).startswith(("EXCL", "REJ"))))
    hdr = ["Check", "Expected / source", "Actual / output", "Result"]
    for i, h in enumerate(hdr, 1):
        ws.cell(r, i, h)
    uni._style_header(ws, r, len(hdr)); r += 1
    for name, a, b, ok in checks:
        ws.cell(r, 1, name); ws.cell(r, 2, a).number_format = "#,##0.00"; ws.cell(r, 3, b).number_format = "#,##0.00"
        c = ws.cell(r, 4, "PASS" if ok else "FAIL"); c.fill = uni.SEV_FILL["PASS" if ok else "FLAG"]; c.font = uni.SEV_FONT["PASS" if ok else "FLAG"]
        r += 1
    issues = [i for d in datas for i in d["issues"]]
    nsev = Counter(i["severity"] for i in issues)
    failed = sum(1 for c in checks if not c[3])
    if failed or nsev["Critical"]:
        overall = "Validation Failed"
    elif nsev["High"] or nsev["Medium"] or any(L["doc_type"] != pa.DT_CREDIT for L in prime_cn) or \
            any(s == "UNMATCHED" for (_, _, _, s) in assign):
        overall = "Processing Completed with Exceptions"
    else:
        overall = "Validation Passed (file-level and record-level checks above)"
    r += 1
    ws.cell(r, 1, "Overall status:").font = Font(bold=True)
    ws.cell(r, 2, overall).font = Font(bold=True, color="9C0006" if overall != "Validation Passed (file-level and record-level checks above)" else "006100")
    r += 1
    ws.cell(r, 1, "Exceptions by severity:"); ws.cell(r, 2, ", ".join(f"{k} {nsev[k]}" for k in ("Critical", "High", "Medium", "Low")))
    r += 1
    ws.cell(r, 1, "Checks NOT performed:"); ws.cell(r, 2, "Annual GSTR-1 / GSTR-3B cross-verification (deferred by instruction). "
                                                          "IRN-based duplicate/conflict detection vs BO Web (the Prime export has no IRN) - done on invoice number + GSTIN.")
    r += 2
    # --- file inventory ---
    ws.cell(r, 1, "2. File inventory").font = Font(bold=True, size=11, color="1F3864"); r += 1
    from einv_prime_adapter import FILE_COLS
    for i, h in enumerate(FILE_COLS, 1):
        ws.cell(r, i, h)
    uni._style_header(ws, r, len(FILE_COLS)); r += 1
    for d in datas:
        for f in d["files"]:
            for i, h in enumerate(FILE_COLS, 1):
                ws.cell(r, i, f.get(h))
            r += 1
    r += 1
    # --- exception report ---
    from einv_prime_adapter import EXC_COLS
    ws.cell(r, 1, f"3. Exception report ({len(issues)})").font = Font(bold=True, size=11, color="1F3864"); r += 1
    for i, h in enumerate(EXC_COLS, 1):
        ws.cell(r, i, h)
    uni._style_header(ws, r, len(EXC_COLS)); r += 1
    if not issues:
        ws.cell(r, 1, "No exceptions recorded.").font = Font(italic=True, color="006100"); r += 1
    for it in issues:
        for i, h in enumerate(EXC_COLS, 1):
            ws.cell(r, i, uni._excel_safe(it.get(h)))
        r += 1
    r += 1
    # --- non-processed rows ---
    odd = [L for d in datas for L in d["lines"] if not str(L["status"]).startswith("PROCESSED") or L["status"] == "PROCESSED_FLAGGED"]
    ws.cell(r, 1, f"4. Flagged / excluded / rejected rows ({len(odd)}) - duplicates are listed here with the reason").font = Font(bold=True, size=11, color="1F3864"); r += 1
    cols = ["src_file", "src_row", "kind", "doc_type", "gstin", "invno", "invdate", "taxable", "igst", "cgst", "sgst", "cess", "status", "flag"]
    for i, h in enumerate(cols, 1):
        ws.cell(r, i, h)
    uni._style_header(ws, r, len(cols)); r += 1
    for L in odd:
        for i, h in enumerate(cols, 1):
            ws.cell(r, i, uni._excel_safe(L.get(h)))
        r += 1
    r += 1
    # --- note month assignment ---
    ws.cell(r, 1, f"5. Prime credit/debit note -> month assignment ({len(assign)} note rows)").font = Font(bold=True, size=11, color="1F3864"); r += 1
    cols = ["Prime file", "Row", "Receiver GSTIN", "Doc type (basis in canonical file)", "Taxable (source sign)", "IGST", "CGST", "SGST",
            "Result", "Month assigned", "GSTR-1 note no.", "GSTR-1 note date"]
    for i, h in enumerate(cols, 1):
        ws.cell(r, i, h)
    uni._style_header(ws, r, len(cols)); r += 1
    for (L, mm, g, s) in assign:
        vals = [L["src_file"], L["src_row"], L["gstin"], L["doc_type"], L["taxable"], L["igst"], L["cgst"], L["sgst"], s, mm,
                g["invno"] if g else "", str(g["invdate"] or "") if g else ""]
        for i, v in enumerate(vals, 1):
            ws.cell(r, i, v)
        r += 1
    for i in range(1, 20):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = 22
    ws.column_dimensions["A"].width = 60
    return overall
