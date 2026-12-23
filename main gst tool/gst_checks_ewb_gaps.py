#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
INVOICE-WISE EWB / E-INVOICE GAP BLOCKS  (appended to every '<Month> EWB Detail' sheet)

  #29  GSTR-2A inward invoices            vs  inward  e-way bills
  #30  GSTR-1  outward invoices           vs  outward e-way bills
  #31  GSTR-2A inward invoices > Rs 50k   vs  e-invoice (IRN on the 2A row)
  #32  GSTR-1  outward invoices > Rs 50k  vs  e-invoice file

Every invoice gets exactly ONE status, and a status is only ever "MISSING" after the record has been looked for
in several independent ways (so a formatting difference can never by itself create a discrepancy):

  AVAILABLE         found; the "Matched By" column says how
  POSSIBLE MATCH    something plausible was found but not conclusive (same serial but different value, same number
                    but a different date, same value + date but a different number ...) -- verify by hand
  CANCELLED         the supplier cancelled the document on GSTR-2A: no e-way bill / IRN is expected
  MISSING           nothing found; the "Evidence" column states exactly what was searched and the nearest records

Matching rules (all comparisons are on normalised values, never on raw text):
  * party GSTIN: trimmed + upper-cased; a record with no GSTIN can only be matched as POSSIBLE
  * document number: case, spaces and separators ignored, leading zeros ignored ('0017' = '17' = 'INV/0017'
    only against 'INV/17'), then punctuation-insensitive ('INV-45' = 'INV45'), then running serial + same date
    + similar value ('NI/23-24/134' = 'NII/23-24/134')
  * dates: dd/mm/yyyy, dd-mm-yyyy, yyyy-mm-dd, datetime and date objects are all understood; an unreadable date
    never decides a match either way
  * e-way bills are searched across the WHOLE year (an e-way bill can be raised in a later month)
  * only months an e-way bill file actually covers are tested; a month outside the file's range is NOT TESTED
  * duplicate documents (same party + number + date) are counted once

Purely additive: nothing here feeds the dashboard, severity counts or any existing check. An e-way bill is only
required when goods move (and e-invoicing only above the turnover limit), so MISSING is a "verify", never a
proven breach; the sheet says so.
"""
import re
import datetime as _dt

import gst_core as mpu
import gst_checks_monthly as eway

THRESHOLD = 50000.0
DATE_GAP_DAYS = 45          # same document number but dates this far apart = probably a reused number
NEAR_DAYS = 3               # window for the value + date (different number) possible match

AVAIL, POSS, MISS, CANC = "AVAILABLE", "POSSIBLE MATCH", "MISSING", "CANCELLED"
_ORDER = {MISS: 0, POSS: 1, AVAIL: 2, CANC: 3}

HDR_INWARD_EWB = ("Status", "Supplier GSTIN", "Supplier Name", "Invoice No", "Invoice Date", "2A Month",
                  "Taxable (Rs)", "IGST", "CGST", "SGST", "Total (Rs)", "Supply", "EWB No.", "EWB Doc No",
                  "EWB Doc Date", "EWB Date", "EWB Assess (Rs)", "Matched By", "Priority / Remark", "Evidence")
HDR_OUTWARD_EWB = ("Status", "Recipient GSTIN", "Invoice No", "Invoice Date", "POS", "Taxable (Rs)", "IGST",
                   "CGST", "SGST", "Total (Rs)", "Supply", "EWB No.", "EWB Doc No", "EWB Doc Date", "EWB Date",
                   "EWB Assess (Rs)", "Matched By", "Priority / Remark", "Evidence")
HDR_INWARD_EINV = ("Status", "Supplier GSTIN", "Supplier Name", "Invoice No", "Invoice Date", "2A Month",
                   "Taxable (Rs)", "Total (Rs)", "2A Source", "IRN", "IRN Date", "Remark")
HDR_OUTWARD_EINV = ("Status", "Recipient GSTIN", "Invoice No", "Invoice Date", "POS", "Taxable (Rs)",
                    "Total (Rs)", "E-Invoice No", "E-Invoice Taxable (Rs)", "E-Invoice Value (Rs)", "Matched By",
                    "Remark")

EINV_NOTE = ("E-invoicing is mandatory only for a taxpayer whose aggregate turnover crossed the notified limit "
             "(Rs 10 cr from 1-Oct-2022, Rs 5 cr from 1-Aug-2023) and only for B2B / export / SEZ supplies; "
             "this tool does not know that turnover, so MISSING = verify applicability.")


# ----------------------------------------------------------------------
# normalisation
# ----------------------------------------------------------------------
def norm_no(v):
    """Document number key: upper case, every run of spaces / punctuation becomes one '/', leading zeros of every
    digit run dropped.  '0017' -> '17';  'inv - 0045' -> 'INV/45';  '2023-24/011' -> '2023/24/11'."""
    s = re.sub(r"[^A-Z0-9]+", "/", str(v if v is not None else "").upper()).strip("/")
    return re.sub(r"(?<![0-9])0+(?=[0-9])", "", s)


def norm_flat(v):
    """Punctuation-free form of norm_no: 'INV-45' and 'INV45' agree."""
    return norm_no(v).replace("/", "")


def norm_gstin(v):
    return re.sub(r"\s+", "", str(v or "")).upper()


def to_date(v):
    """date / datetime / 'dd/mm/yyyy' / 'dd-mm-yyyy' / 'yyyy-mm-dd[ time]' -> date, else None."""
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    s = str(v or "").strip()
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        y, mo, d = m.groups()
    else:
        m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", s)
        if not m:
            return None
        d, mo, y = m.groups()
    try:
        return _dt.date(int(y), int(mo), int(d))
    except ValueError:
        return None


def fmt_date(v):
    d = to_date(v)
    return d.strftime("%d/%m/%Y") if d else (str(v) if v not in (None, "") else "")


def serial_of(v):
    return eway._serial(v)


def close(a, b):
    return eway._close(a, b)


# ----------------------------------------------------------------------
# e-way bill matching
# ----------------------------------------------------------------------
class EwbIndex:
    """Pre-computed normalised keys for one direction's e-way bills."""

    def __init__(self, rows, party_field):
        self.rows, self.party_field = [], party_field
        self.by_sep, self.by_flat, self.by_party = {}, {}, {}
        for e in rows:
            r = dict(e)
            for k in ("assess", "taxval"):          # tolerate blanks / text in a hand-edited export
                try:
                    r[k] = float(e.get(k) or 0.0)
                except (TypeError, ValueError):
                    r[k] = 0.0
            r["_party"] = norm_gstin(e.get(party_field))
            r["_sep"], r["_flat"] = norm_no(e.get("docno")), norm_flat(e.get("docno"))
            r["_ser"], r["_date"] = serial_of(e.get("docno")), to_date(e.get("docdate"))
            r["_tot"] = r["assess"] + r["taxval"]
            self.rows.append(r)
            self.by_sep.setdefault((r["_party"], r["_sep"]), []).append(r)
            self.by_flat.setdefault((r["_party"], r["_flat"]), []).append(r)
            self.by_party.setdefault(r["_party"], []).append(r)


def _date_gap(a, b):
    return abs((a - b).days) if a and b else None


def _best_by_date(cands, d):
    """The candidate whose document date is closest to d (unknown dates sort last)."""
    return min(cands, key=lambda r: (_date_gap(r["_date"], d) is None, _date_gap(r["_date"], d) or 0))


def match_ewb(idx, party, docno, day, taxable, total):
    """-> (status, [ewb rows], matched_by, note).  status in AVAILABLE / POSSIBLE MATCH / MISSING."""
    p, sep, flat, ser = norm_gstin(party), norm_no(docno), norm_flat(docno), serial_of(docno)
    if not sep:
        return MISS, [], "", "invoice number is blank in the source"
    # T1: identical normalised number
    for key, table, how in (((p, sep), idx.by_sep, "invoice no"),
                            ((p, flat), idx.by_flat, "invoice no (punctuation differs)")):
        cands = table.get(key)
        if cands:
            best = _best_by_date(cands, day)
            gap = _date_gap(best["_date"], day)
            if gap is not None and gap > DATE_GAP_DAYS:
                return POSS, [best], how, (f"same number but the e-way bill document is dated "
                                           f"{fmt_date(best['_date'])}, {gap} days from the invoice -- is the number "
                                           f"reused across years?")
            same = [r for r in cands if r["_date"] == best["_date"]]
            return AVAIL, same, how, ""
    # T2: same party + running serial + same date
    if ser and day:
        cands = [r for r in idx.by_party.get(p, []) if r["_ser"] == ser and r["_date"] == day]
        if cands:
            r = cands[0]
            if close(r["assess"], taxable) or close(r["_tot"], total):
                return AVAIL, cands, "serial + date + value", f"number text differs: e-way bill carries '{r['docno']}'"
            return POSS, cands, "serial + date", (f"same serial and date but value differs (e-way bill assessable "
                                                  f"{r['assess']:,.2f} vs taxable {taxable:,.2f}); number text: "
                                                  f"'{r['docno']}'")
    # T3: same party + value + date within a few days, different number -> never a conclusive match
    if day:
        cands = [r for r in idx.by_party.get(p, [])
                 if r["_date"] and abs((r["_date"] - day).days) <= NEAR_DAYS
                 and (close(r["assess"], taxable) or close(r["_tot"], total))]
        if cands:
            r = _best_by_date(cands, day)
            return POSS, [r], "value + date only", (f"similar value on a nearby date but a different number "
                                                    f"('{r['docno']}') -- probably a different invoice")
    return MISS, [], "", ""


def evidence_for(idx, party, day, direction_label):
    p = norm_gstin(party)
    near = idx.by_party.get(p, [])
    total = len(idx.rows)
    if not near:
        return f"Searched {total} {direction_label} e-way bill(s) in the file: none involves this GSTIN."
    best = sorted(near, key=lambda r: (_date_gap(r["_date"], day) is None, _date_gap(r["_date"], day) or 0))[:3]
    listing = "; ".join(f"{r['docno']} ({fmt_date(r['_date'])})" for r in best)
    return (f"Searched {total} {direction_label} e-way bill(s); {len(near)} involve this GSTIN, nearest by date: "
            f"{listing}.")


def _ewb_cells(rows):
    r = rows[0]
    return (", ".join(sorted({str(e.get("ewbno") or "") for e in rows if e.get("ewbno")})),
            ", ".join(sorted({str(e.get("docno") or "") for e in rows})), fmt_date(r.get("docdate")),
            fmt_date(r.get("ewbdate")), round(sum(float(e.get("assess") or 0.0) for e in rows), 2))


def _value_note(rows, taxable):
    a = sum(float(e.get("assess") or 0.0) for e in rows)
    return "" if close(a, taxable) else f"EWB assessable {a:,.2f} differs from taxable {taxable:,.2f}"


def _finish(ref, title, header, rows, detail, missing, counts):
    """rows: [(status, sort_prio, sort_value, *cells)] -- worst first, biggest value first inside a status."""
    rows.sort(key=lambda r: (_ORDER[r[0]], r[1], -r[2]))
    tot = sum(counts.values())
    recon = " | ".join(f"{k}: {v}" for k, v in counts.items())
    detail += f" Reconciliation -- {recon} (= {tot} document(s) examined)."
    sev = eway.REVW if (missing or counts.get(POSS)) else eway.PASS
    return eway.F(ref, title, sev, detail, [header] + [r[3:] for r in rows])


def _skipped(ref, title, why):
    return eway.F(ref, title, eway.SKIP, "NOT TESTED: " + why, [])


def _dedupe_2a(rows):
    """Collapse the same document listed twice (party + number + date). -> (unique rows, n duplicates)."""
    seen, out, dup = set(), [], 0
    for x in rows:
        k = (norm_gstin(x["gstin"]), norm_no(x["invno"]), to_date(x.get("invdate")))
        if k in seen:
            dup += 1
            continue
        seen.add(k)
        out.append(x)
    return out, dup


def build(month, g1inv, einv_inv, einv_fy, r2a_data, ewb_out_all, ewb_in_all, self_gstin,
          ewb_out_supplied, ewb_in_supplied, einv_supplied):
    """The four Findings for one month.
    g1inv / einv_inv: this month's GSTR-1 / e-invoice invoices (invno -> dict).
    einv_fy: e-invoices of every processed month (e-invoice matching is year-wide).
    r2a_data: parse_r2a_excel() result. ewb_*_all: the FULL-YEAR e-way bill row lists."""
    own = (self_gstin or "")[:2]
    out = []
    r2a_ok = bool(r2a_data and r2a_data.get("available"))
    a2_raw = []
    if r2a_ok:
        for m in mpu.unit_months(month):
            a2_raw.extend((r2a_data.get("b2b") or {}).get(m, []))
    a2, n_dup = _dedupe_2a(a2_raw)
    dup_txt = f" {n_dup} duplicate 2A listing(s) counted once." if n_dup else ""

    # ---------------- #29 inward invoices vs inward EWB ----------------
    t29 = "GSTR-2A inward invoices vs inward e-way bills (invoice-wise)"
    if not r2a_ok:
        out.append(_skipped("#29", t29, "GSTR-2A was not supplied, so the inward invoice list is unavailable "
                                        "(see #12 / #13 for the GSTR-2B based equivalents)."))
    elif not ewb_in_supplied:
        out.append(_skipped("#29", t29, "no inward e-way bill file was supplied for this taxpayer/FY. Missing data "
                                        "is not evidence that an e-way bill was not generated."))
    elif not mpu.ewb_covered("in", month):
        out.append(_skipped("#29", t29, f"the inward e-way bill file covers {mpu.ewb_coverage_text('in')} only, so "
                                        f"{month} cannot be tested. Absence from the file is not evidence that no "
                                        f"e-way bill was raised."))
    else:
        idx = EwbIndex(ewb_in_all, "from_gstin")
        movers = {r["_party"] for r in idx.rows}
        rows, counts = [], {AVAIL: 0, POSS: 0, MISS: 0, CANC: 0}
        big = 0
        for x in a2:
            total = x["taxable"] + x["igst"] + x["cgst"] + x["sgst"]
            sup_state = eway.state_code(x["gstin"])
            supply = "Inter-state" if sup_state and own and sup_state != own else "Intra-state"
            day = to_date(x.get("invdate"))
            eno = edoc = eddt = edt = assess = how = evid = ""
            prio = 5
            if (x.get("cancel_date") or "").strip():
                status, rem = CANC, f"supplier cancelled this document on {x['cancel_date']}: no e-way bill expected"
            else:
                status, hit, how, note = match_ewb(idx, x["gstin"], x["invno"], day, x["taxable"], total)
                rem = note
                if hit:
                    eno, edoc, eddt, edt, assess = _ewb_cells(hit)
                    vn = _value_note(hit, x["taxable"])
                    rem = "; ".join(t for t in (rem, vn) if t)
                if status == MISS:
                    evid = evidence_for(idx, x["gstin"], day, "inward")
                    if total > THRESHOLD and norm_gstin(x["gstin"]) in movers and supply == "Inter-state":
                        rem, prio = "HIGH: inter-state, above Rs 50k and this supplier does send you e-way bills -- verify", 0
                        big += 1
                    elif total > THRESHOLD and norm_gstin(x["gstin"]) in movers:
                        rem, prio = ("Above Rs 50k, intra-state, and this supplier does send you e-way bills -- "
                                     "verify (intra-state e-way bill rules differ by state)"), 1
                        big += 1
                    elif total > THRESHOLD:
                        rem, prio = ("Above Rs 50k; no e-way bill from this supplier at all (service / not goods?) "
                                     "-- verify"), 1
                        big += 1
                    else:
                        rem, prio = "Rs 50k or below: e-way bill not mandatory by value", 2
                elif status == POSS:
                    prio = 3
                if (x.get("amend_type") or "").strip():
                    rem = "; ".join(t for t in (rem, f"amended document ({x['amend_type']})") if t)
            counts[status] += 1
            rows.append((status, prio, total, status, x["gstin"], x["supplier"], x["invno"], fmt_date(x.get("invdate")),
                         x["month"], round(x["taxable"], 2), round(x["igst"], 2), round(x["cgst"], 2),
                         round(x["sgst"], 2), round(total, 2), supply, eno, edoc, eddt, edt, assess, how, rem, evid))
        out.append(_finish("#29", t29, HDR_INWARD_EWB, rows,
                           f"{len(a2)} GSTR-2A invoice(s) for {month} against {len(idx.rows)} inward e-way bill(s) "
                           f"in the file ({big} MISSING above Rs 50,000). An e-way bill is needed only when goods "
                           f"move and the consignment exceeds Rs 50,000 (services / small invoices need none), so "
                           f"MISSING is a verify, not a proven breach. POSSIBLE MATCH rows need a manual look."
                           f"{dup_txt}", counts[MISS], counts))

    # ---------------- #30 outward invoices vs outward EWB ----------------
    t30 = "GSTR-1 outward invoices vs outward e-way bills (invoice-wise)"
    if not g1inv:
        out.append(_skipped("#30", t30, f"no GSTR-1 B2B invoices found for {month}."))
    elif not ewb_out_supplied:
        out.append(_skipped("#30", t30, "no outward e-way bill file was supplied for this taxpayer/FY. Missing data "
                                        "is not evidence that an e-way bill was not generated."))
    elif not mpu.ewb_covered("out", month):
        out.append(_skipped("#30", t30, f"the outward e-way bill file covers {mpu.ewb_coverage_text('out')} only, so "
                                        f"{month} cannot be tested. Absence from the file is not evidence that no "
                                        f"e-way bill was raised."))
    else:
        idx = EwbIndex(ewb_out_all, "to_gstin")
        by_doc = {}
        for r in idx.rows:
            by_doc.setdefault(r["_sep"], []).append(r)
        rows, counts = [], {AVAIL: 0, POSS: 0, MISS: 0, CANC: 0}
        big = 0
        for no, d in g1inv.items():
            if no in ("None", ""):
                continue
            total = d["taxable"] + d["igst"] + d["cgst"] + d["sgst"]
            pos_code = eway.state_code(d["pos"]) or eway.name_to_code(d["pos"])
            supply = "Inter-state" if pos_code and own and pos_code != own else "Intra-state"
            day = to_date(d.get("date"))
            status, hit, how, note = match_ewb(idx, d.get("gstin"), no, day, d["taxable"], total)
            if status == MISS and by_doc.get(norm_no(no)):
                # our own invoice series is unique to us: the number alone is strong evidence even if the
                # recipient GSTIN on the e-way bill differs (e.g. consignee vs buyer)
                cands = by_doc[norm_no(no)]
                best = _best_by_date(cands, day)
                gap = _date_gap(best["_date"], day)
                status = POSS if ((gap is not None and gap > DATE_GAP_DAYS) or not close(best["assess"], d["taxable"])) else AVAIL
                hit, how = [best], "invoice no (recipient GSTIN differs)"
                note = f"e-way bill is addressed to {best['_party'] or 'a blank GSTIN'}, invoice recipient is {norm_gstin(d.get('gstin'))}"
            rem, prio, eno = note, 5, ""
            edoc = eddt = edt = assess = evid = ""
            if hit:
                eno, edoc, eddt, edt, assess = _ewb_cells(hit)
                vn = _value_note(hit, d["taxable"])
                rem = "; ".join(t for t in (rem, vn) if t)
            if status == MISS:
                evid = evidence_for(idx, d.get("gstin"), day, "outward")
                if total > THRESHOLD and supply == "Inter-state":
                    rem, prio = "HIGH: inter-state and above Rs 50k -- verify goods movement", 0
                    big += 1
                elif total > THRESHOLD:
                    rem, prio = "Above Rs 50k, intra-state -- e-way bill needed if goods moved (state rules differ)", 1
                    big += 1
                else:
                    rem, prio = "Rs 50k or below: e-way bill not mandatory by value", 2
            elif status == POSS:
                prio = 3
            counts[status] += 1
            rows.append((status, prio, total, status, d.get("gstin", ""), no, fmt_date(d.get("date")), d["pos"],
                         round(d["taxable"], 2), round(d["igst"], 2), round(d["cgst"], 2), round(d["sgst"], 2),
                         round(total, 2), supply, eno, edoc, eddt, edt, assess, how, rem, evid))
        out.append(_finish("#30", t30, HDR_OUTWARD_EWB, rows,
                           f"{len(rows)} GSTR-1 invoice(s) for {month} against {len(idx.rows)} outward e-way bill(s) "
                           f"in the file ({big} MISSING above Rs 50,000). Job-work, service and delivery-challan "
                           f"supplies may legitimately have none; MISSING is a verify. POSSIBLE MATCH rows need a "
                           f"manual look.", counts[MISS], counts))

    # ---------------- #31 inward invoices > 50k vs e-invoice (IRN on 2A) ----------------
    t31 = "Inward invoices above Rs 50,000 vs e-invoice IRN (invoice-wise)"
    fy_2a = [x for v in ((r2a_data or {}).get("b2b") or {}).values() for x in v] if r2a_ok else []
    if not r2a_ok:
        out.append(_skipped("#31", t31, "GSTR-2A was not supplied. An e-invoice portal export only holds the "
                                        "taxpayer's own outward invoices, so the supplier's IRN on GSTR-2A is the "
                                        "only evidence for an inward invoice."))
    elif fy_2a and not any((x.get("irn") or (x.get("source") or "").strip()) for x in fy_2a):
        out.append(_skipped("#31", t31, "this GSTR-2A file carries no IRN / Source information for any invoice of "
                                        "the year, so e-invoicing of inward supplies cannot be assessed from it."))
    else:
        rows, counts = [], {AVAIL: 0, POSS: 0, MISS: 0, CANC: 0}
        for x in a2:
            total = x["taxable"] + x["igst"] + x["cgst"] + x["sgst"]
            if max(total, x.get("invval") or 0.0) <= THRESHOLD:
                continue
            if (x.get("cancel_date") or "").strip():
                status, rem = CANC, f"supplier cancelled this document on {x['cancel_date']}"
            elif x.get("irn") or (x.get("source") or "").strip().lower() == "e-invoice":
                status, rem = AVAIL, ""
            else:
                status = MISS
                rem = ("No IRN and source is not 'E-Invoice' on GSTR-2A -- verify the supplier's e-invoicing "
                       "applicability")
            counts[status] += 1
            rows.append((status, 0, total, status, x["gstin"], x["supplier"], x["invno"], fmt_date(x.get("invdate")),
                         x["month"], round(x["taxable"], 2), round(total, 2), x.get("source", ""),
                         x.get("irn", ""), x.get("irn_date", ""), rem))
        out.append(_finish("#31", t31, HDR_INWARD_EINV, rows,
                           f"{len(rows)} GSTR-2A invoice(s) above Rs 50,000 for {month}. " + EINV_NOTE + dup_txt,
                           counts[MISS], counts))

    # ---------------- #32 outward invoices > 50k vs e-invoice ----------------
    t32 = "Outward invoices above Rs 50,000 vs e-invoice (invoice-wise)"
    if not g1inv:
        out.append(_skipped("#32", t32, f"no GSTR-1 B2B invoices found for {month}."))
    elif not einv_supplied:
        out.append(_skipped("#32", t32, "no e-invoice file was supplied (or it does not cover this month), so the "
                                        "absence of an e-invoice cannot be assessed."))
    else:
        by_sep, by_flat = {}, {}
        for src in (einv_fy or {}, einv_inv or {}):
            for k, v in src.items():
                if k in ("None", ""):
                    continue
                by_sep.setdefault(norm_no(k), (k, v))
                by_flat.setdefault(norm_flat(k), (k, v))
        rows, counts = [], {AVAIL: 0, POSS: 0, MISS: 0, CANC: 0}
        for no, d in g1inv.items():
            if no in ("None", ""):
                continue
            total = d["taxable"] + d["igst"] + d["cgst"] + d["sgst"]
            if total <= THRESHOLD:
                continue
            hit = by_sep.get(norm_no(no))
            how = "invoice no"
            if not hit:
                hit, how = by_flat.get(norm_flat(no)), "invoice no (punctuation differs)"
            en = et = ev = ""
            if hit:
                en, e = hit
                et, ev = round(e["taxable"], 2), round(e["invval"], 2)
                status = AVAIL
                rem = "" if close(e["taxable"], d["taxable"]) else (
                    f"e-invoice taxable {e['taxable']:,.2f} differs from GSTR-1 taxable {d['taxable']:,.2f}")
            else:
                status, how = MISS, ""
                rem = "Not found in the e-invoice file -- verify applicability / IRN generation"
            counts[status] += 1
            rows.append((status, 0, total, status, d.get("gstin", ""), no, fmt_date(d.get("date")), d["pos"],
                         round(d["taxable"], 2), round(total, 2), en, et, ev, how, rem))
        out.append(_finish("#32", t32, HDR_OUTWARD_EINV, rows,
                           f"{len(rows)} GSTR-1 invoice(s) above Rs 50,000 for {month}. " + EINV_NOTE,
                           counts[MISS], counts))
    return out
