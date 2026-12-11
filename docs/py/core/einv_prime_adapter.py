#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GST PRIME E-INVOICE CANONICAL LAYER
===================================
Only this module knows what a raw 'GST-Prime: FORM GST-R1' Excel export looks like.

    raw Prime file(s) (many monthly files, one category)  --build_canonical(paths, kind)-->  canonical data
    canonical data                                         --write_canonical()-->  Canonical_EINVPRIME_<B2B|CDN>_<GSTIN>_<FY>.xlsx
    canonical .xlsx                                        --read_canonical() / get_data()-->  canonical data

Two categories are processed SEPARATELY (never mixed): 'b2b' (invoices) and 'cdn' (credit / debit notes).

What the real export contains (verified on the 23 sample files - see einv_prime_mapping.json):
  one sheet; row 1 title, row 2 'Total Records: N', row 3 headings, data from row 4;
  columns S.No | GSTIN of the Receiver Tax Payer | Invoice Number | Invoice Date | Reverse Charge | Tax Rate |
          Taxable Value | SGST | CGST | IGST | CESS.
  It has NO IRN, acknowledgement number/date, supplier GSTIN, cancellation status, note type, note number,
  note date or original-invoice reference. Those canonical fields are therefore always null (never invented).
  Invoice files carry an invoice number + date (so the month is the invoice-date month). Note files carry
  neither (blank cells) and all-negative amounts, so a note row has NO month of its own here: the month is
  assigned later, only where the row can be matched to a GSTR-1 note (see einv_prime_compare.py).

Rules enforced (spec Part 4): original values and signs are never altered; the original text of every
identifier is kept (an invoice number stored as a number in Excel cannot have lost leading zeros to us, but
was already numeric in the file); money is Decimal; a blank / non-numeric money cell REJECTS the row (reported,
never turned into 0); every source row ends with a status (PROCESSED / PROCESSED_FLAGGED / EXCLUDED_* /
REJECTED) and nothing is dropped silently; duplicates are reported, never deleted without a stated reason.
"""

import datetime as _dt
import hashlib
import os
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

import openpyxl

import canonical_common as cc
import gst_core as mpu

SCHEMA_VERSION = "EINVP-1.0"
ADAPTER_VERSION = "1.0.0"
SOURCE_NAME = "GST Prime"
_HERE = os.path.dirname(os.path.abspath(__file__))
_MAPPING_FILE = os.path.join(_HERE, "einv_prime_mapping.json")

KINDS = {"b2b": "PRIME_B2B", "cdn": "PRIME_CDN"}
KIND_LABEL = {"b2b": "B2B Invoices", "cdn": "Credit/Debit Notes"}

DT_INVOICE = "Invoice"
DT_CREDIT = "Credit Note"
DT_DEBIT = "Debit Note"
DT_UNIDENT = "Unidentified – Manual Verification Required"

LINE_COLS = ["src_file", "src_row", "s_no", "source_name", "kind", "doc_type", "doc_type_basis", "gstin", "invno",
             "invdate_src", "invdate", "rcm", "rate", "taxable", "sgst", "cgst", "igst", "cess", "total_tax",
             "abs_taxable", "abs_sgst", "abs_cgst", "abs_igst", "abs_cess", "period", "period_basis", "fy",
             "status", "flag", "extra"]
FILE_COLS = ["file", "sha256", "sheet", "kind", "records_declared", "rows_read", "rows_processed", "rows_flagged",
             "rows_excluded", "rows_rejected", "src_sum_taxable", "line_sum_taxable", "src_sum_tax", "line_sum_tax",
             "reconciliation", "status", "started", "finished", "note"]
EXC_COLS = ["id", "severity", "category", "file", "sheet", "src_row", "doc_no", "fy", "period", "field",
            "original_value", "expected_value", "processed_value", "message", "recommended_action", "status"]
MAP_COLS = ["canonical_field", "raw_header_found", "raw_column", "required", "status", "rows_filled", "rows_blank"]

_MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
_DATE_FORMATS = ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d/%m/%y", "%d.%m.%Y")
_CENT = Decimal("0.01")
_CONTEXT = {"gstin": None}
_WRITTEN = {}


def set_context(gstin=None):
    if gstin:
        _CONTEXT["gstin"] = gstin


def _mapping():
    return cc.load_json(_MAPPING_FILE)


def _fields():
    return _mapping()["fields"]


# ----------------------------------------------------------------------------------------
# small, deterministic helpers
# ----------------------------------------------------------------------------------------
def _dec(v):
    """Cell -> Decimal, or None when blank. Raises ValueError for text that is not a number."""
    if v is None:
        return None
    if isinstance(v, bool):
        raise ValueError(repr(v))
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).replace("\xa0", " ").strip().replace(",", "")
    if s in ("", "-", "–"):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        raise ValueError(repr(v)) from None


def _q(d):
    return float(d.quantize(_CENT, rounding=ROUND_HALF_UP))


def _text(v):
    """Identifier text exactly as stored, minus surrounding blanks (incl. non-breaking space)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).replace("\xa0", " ").strip()


def _to_date(v):
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    s = _text(v)
    if not s:
        return None
    for fmt in _DATE_FORMATS:
        try:
            return _dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def month_label(d):
    return f"{_MON[d.month - 1]}-{d.year % 100:02d}"


def fy_of(d):
    y = d.year if d.month >= 4 else d.year - 1
    return f"{y}-{(y + 1) % 100:02d}"


def sha256_of(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_invno(s):
    """Matching key ONLY (never stored over the original): case-folded, all whitespace removed."""
    return re.sub(r"\s+", "", str(s or "")).upper()


def _now():
    return _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ----------------------------------------------------------------------------------------
# reading one raw file
# ----------------------------------------------------------------------------------------
def _read_rows(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = list(wb.sheetnames)
        rows = [list(r) for r in wb[names[0]].iter_rows(values_only=True)]
    finally:
        wb.close()
    return names, rows


def _locate(rows):
    """-> (banner_text, header_idx, {field: col}, texts{col: heading}). banner_text '' when not Prime."""
    m = _mapping()
    banner = _text(rows[0][0]) if rows and rows[0] else ""
    best, hidx, cols = 0, None, {}
    for i in range(min(len(rows), m["header_row_scan"])):
        hm = {cc.clean(c): j for j, c in enumerate(rows[i]) if c not in (None, "")}
        found = {}
        for f, spec in m["fields"].items():
            for name in spec["exact"]:
                if cc.clean(name) in hm:
                    found[f] = hm[cc.clean(name)]
                    break
        if len(found) > best:
            best, hidx, cols = len(found), i, found
    return banner, hidx, cols


def is_prime_file(path):
    """True if `path` is an .xlsx whose title row says 'GST-Prime: FORM GST-R1'. Never raises."""
    try:
        if not str(path).lower().endswith((".xlsx", ".xlsm")):
            return False
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb[wb.sheetnames[0]]
            first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        finally:
            wb.close()
        t = _text(first[0]).lower() if first else ""
        return _mapping()["banner_contains"] in t and _mapping()["form_contains"] in t
    except Exception:  # noqa: BLE001
        return False


def detect_kind(path):
    """'b2b' when every data row has an invoice number, 'cdn' when none has one, else None (mixed/unreadable)."""
    try:
        _, rows = _read_rows(path)
        banner, hidx, cols = _locate(rows)
        if hidx is None or "invno" not in cols:
            return None
        flags = []
        for r in rows[hidx + 1:]:
            sn = r[cols["s_no"]] if "s_no" in cols and cols["s_no"] < len(r) else None
            if isinstance(sn, (int, float)) or (_text(sn).isdigit()):
                flags.append(bool(_text(r[cols["invno"]] if cols["invno"] < len(r) else None)))
        if not flags:
            return None
        if all(flags):
            return "b2b"
        if not any(flags):
            return "cdn"
        return None
    except Exception:  # noqa: BLE001
        return None


class _Log:
    def __init__(self):
        self.items = []

    def add(self, sev, cat, file, sheet, row, docno, field, orig, expected, processed, msg, action, status="OPEN",
            fy="", period=""):
        n = len(self.items) + 1
        self.items.append(dict(id=f"P{n:04d}", severity=sev, category=cat, file=file, sheet=sheet, src_row=row,
                               doc_no=docno, fy=fy, period=period, field=field, original_value=orig,
                               expected_value=expected, processed_value=processed, message=msg,
                               recommended_action=action, status=status))
        tag = {"Critical": "[error]", "High": "[error]", "Medium": "[warn]", "Low": "[info]"}[sev]
        print(f"{tag} GST Prime {file}" + (f" row {row}" if row else "") + f": {msg}")


def _classify_note(vals, rules):
    """-> (doc_type, basis). `vals` = Decimal taxable, sgst, cgst, igst, cess. Sign is taken from the amounts
    that are not zero: mixed signs, or all zero, are never guessed."""
    nz = [v for v in vals if v != 0]
    if not nz:
        return DT_UNIDENT, "all amounts are zero - note type cannot be derived (no note-type column in the Prime export)"
    neg = [v for v in nz if v < 0]
    if len(neg) == len(nz):
        if rules.get("negative_is_credit_note", True):
            return DT_CREDIT, ("sign-inferred: every non-zero amount is negative; the Prime export has no "
                               "note-type column (negative = Credit Note verified on the sample file set)")
        return DT_UNIDENT, "negative amounts but the negative-is-credit-note rule is switched off"
    if not neg:
        if rules.get("positive_is_debit_note_verified"):
            return DT_DEBIT, "sign-inferred: every non-zero amount is positive (positive = Debit Note verified)"
        return DT_UNIDENT, ("positive amounts in a note file: 'positive = Debit Note' is UNVERIFIED (no debit note "
                            "exists in the sample set) - manual verification required")
    return DT_UNIDENT, "amounts carry mixed signs - contradictory, manual verification required"


# ----------------------------------------------------------------------------------------
# build
# ----------------------------------------------------------------------------------------
def build_canonical(raw_paths, kind):
    """Convert the raw Prime file(s) of ONE category ('b2b' or 'cdn') into canonical data. A set of files of
    which none can be used raises PeriodParseError('[P5xx] ...')."""
    if kind not in KINDS:
        raise mpu.PeriodParseError(f"[P500] unknown GST Prime category {kind!r} (expected 'b2b' or 'cdn').")
    if isinstance(raw_paths, str):
        raw_paths = [raw_paths]
    log, files, lines = _Log(), [], []
    rules = _mapping()["note_sign_rules"]
    fields = _fields()
    seen_hash, seen_key = {}, {}
    fill = {f: [0, 0] for f in fields}
    map_report = {}
    for path in sorted(raw_paths, key=lambda p: os.path.basename(p).lower()):
        name = os.path.basename(path)
        rec = dict(file=name, sha256="", sheet="", kind=kind, records_declared=None, rows_read=0, rows_processed=0,
                   rows_flagged=0, rows_excluded=0, rows_rejected=0, src_sum_taxable=0.0, line_sum_taxable=0.0,
                   src_sum_tax=0.0, line_sum_tax=0.0, reconciliation="", status="", started=_now(), finished="",
                   note="")
        files.append(rec)
        try:
            rec["sha256"] = sha256_of(path)
            names, rows = _read_rows(path)
        except Exception as e:  # noqa: BLE001
            rec["status"] = "REJECTED - cannot be read"
            log.add("Critical", "Corrupted file", name, "", None, "", "file", "", "a readable .xlsx workbook", "",
                    f"cannot open the file ({type(e).__name__}: {e}). It may be corrupt, password-protected or not "
                    f"an Excel file.", "Re-download the file from GST Prime.", "REJECTED")
            rec["finished"] = _now()
            continue
        rec["sheet"] = names[0]
        if rec["sha256"] in seen_hash:
            rec["status"] = "EXCLUDED - byte-identical duplicate of " + seen_hash[rec["sha256"]]
            n = sum(1 for r in rows if r and any(c not in (None, "") for c in r))
            log.add("Medium", "Duplicate indicator", name, names[0], None, "", "file", rec["sha256"][:12], "",
                    "excluded", f"the file is byte-identical to '{seen_hash[rec['sha256']]}' (uploaded twice); its "
                    f"~{n} non-blank rows are counted once, from the first copy.", "Upload each monthly file once.",
                    "EXCLUDED")
            rec["rows_excluded"] = n
            rec["finished"] = _now()
            continue
        seen_hash[rec["sha256"]] = name
        banner, hidx, cols = _locate(rows)
        if not (_mapping()["banner_contains"] in banner.lower() and _mapping()["form_contains"] in banner.lower()):
            rec["status"] = "REJECTED - not a GST Prime FORM GST-R1 export"
            log.add("Critical", "Unsupported structure", name, names[0], 1, "", "title row", banner,
                    "'GST-Prime: FORM GST-R1'", "", "the first row is not the GST Prime 'FORM GST-R1' title, so this "
                    "does not look like a GST Prime export.", "Upload the file exactly as downloaded from GST Prime.",
                    "REJECTED")
            rec["finished"] = _now()
            continue
        missing = [fields[f]["label"] for f, s in fields.items() if s.get("required") and f not in cols]
        if hidx is None or missing:
            rec["status"] = "REJECTED - required column(s) missing"
            log.add("Critical", "Missing mandatory columns", name, names[0], None, "", "headings",
                    ", ".join(str(c) for c in (rows[hidx] if hidx is not None else [])[:12] if c),
                    ", ".join(fields[f]["label"] for f in fields if fields[f].get("required")), "",
                    f"required column(s) {missing} not found; no row of this file is read.",
                    "Supply the Prime export unchanged, or add the new heading to einv_prime_mapping.json.",
                    "REJECTED")
            rec["finished"] = _now()
            continue
        _has = [bool(_text(r[cols["invno"]] if cols["invno"] < len(r) else None)) for r in rows[hidx + 1:]
                if r and isinstance(r[cols["s_no"]] if cols["s_no"] < len(r) else None, (int, float))]
        _dk = "b2b" if _has and all(_has) else ("cdn" if _has and not any(_has) else None)
        if _dk and _dk != kind:
            log.add("High", "Incorrect classification", name, names[0], None, "", "Invoice Number",
                    "present in every row" if _dk == "b2b" else "blank in every row",
                    "present" if kind == "b2b" else "blank",
                    "", f"this file looks like a {KIND_LABEL[_dk]} file (invoice numbers are "
                    f"{'present in every row' if _dk == 'b2b' else 'blank in every row'}) but was supplied as "
                    f"{KIND_LABEL[kind]}. Its rows are kept and flagged, NOT silently re-classified.",
                    f"Upload it in the '{KIND_LABEL[_dk]}' field.", "OPEN")
        for f in fields:
            map_report.setdefault(f, [rows[hidx][cols[f]] if f in cols else "", cols.get(f), fields[f].get("required"),
                                      "OK" if f in cols else "MISSING_OPTIONAL"])
        mapped = set(cols.values())
        extras = {j: _text(c) for j, c in enumerate(rows[hidx]) if c not in (None, "") and j not in mapped}
        if extras:
            log.add("Low", "Unexpected columns", name, names[0], hidx + 1, "", "headings", "; ".join(extras.values()),
                    "", "kept in 'extra'", "column(s) not in the mapping are kept (as text) in the 'extra' field, "
                    "not used by any calculation.", "None needed unless they matter.", "NOTED")
        if len(names) > 1:
            log.add("Low", "Unexpected columns", name, "", None, "", "sheets", ", ".join(names[1:]), "", "ignored",
                    f"only the first sheet '{names[0]}' is read; other sheet(s) {names[1:]} are not used.",
                    "None needed unless they matter.", "NOTED")
        m = re.search(_mapping()["total_records_regex"], " ".join(_text(c) for c in (rows[1] if len(rows) > 1 else [])),
                      re.I)
        rec["records_declared"] = int(m.group(1)) if m else None
        src_sum_t = src_sum_x = Decimal(0)
        n_data = 0
        for ridx in range(hidx + 1, len(rows)):
            r = rows[ridx]
            if not r or not any(c not in (None, "") for c in r):
                continue
            xl_row = ridx + 1
            get = lambda f: (r[cols[f]] if f in cols and cols[f] < len(r) else None)  # noqa: E731
            sn = get("s_no")
            n_data += 1
            L = dict(src_file=name, src_row=xl_row, s_no=_text(sn), source_name=SOURCE_NAME, kind=kind,
                     doc_type="", doc_type_basis="", gstin=_text(get("gstin")), invno=_text(get("invno")),
                     invdate_src=_text(get("invdate")), invdate="", rcm=_text(get("rcm")), rate=None, taxable=None,
                     sgst=None, cgst=None, igst=None, cess=None, total_tax=None, abs_taxable=None, abs_sgst=None,
                     abs_cgst=None, abs_igst=None, abs_cess=None, period="", period_basis="", fy="", status="",
                     flag="", extra="; ".join(f"{t}={_text(r[j])}" for j, t in extras.items()
                                              if j < len(r) and r[j] not in (None, "")))
            lines.append(L)
            rec["rows_read"] += 1
            flags = []
            for f in fields:
                if f in cols:
                    fill[f][0 if get(f) not in (None, "") and _text(get(f)) != "" else 1] += 1
            if not (isinstance(sn, (int, float)) or _text(sn).isdigit()):
                L["status"] = "REJECTED"
                L["flag"] = "not a data row (S.No is not a number)"
                rec["rows_rejected"] += 1
                log.add("Medium", "Invalid format", name, names[0], xl_row, L["invno"], "S.No", _text(sn),
                        "a whole number", "", "row has no numeric S.No so it is not treated as a record (a total/"
                        "footer line?) - kept in the canonical file as REJECTED, not used.",
                        "Check the source row.", "REJECTED")
                continue
            # money - Decimal; blank / non-numeric rejects the row, never becomes 0
            vals, bad = {}, []
            for f in ("taxable", "sgst", "cgst", "igst", "cess", "rate"):
                if f not in cols:
                    if f in ("cess", "rate"):
                        vals[f] = None
                        continue
                    bad.append((f, "column missing"))
                    continue
                try:
                    d = _dec(get(f))
                except ValueError:
                    bad.append((f, f"not a number: {get(f)!r}"))
                    continue
                if d is None and f != "rate" and f != "cess":
                    bad.append((f, "blank"))
                    continue
                vals[f] = d
            if bad:
                L["status"] = "REJECTED"
                L["flag"] = "; ".join(f"{f}: {why}" for f, why in bad)
                rec["rows_rejected"] += 1
                for f, why in bad:
                    log.add("Medium", "Invalid format", name, names[0], xl_row, L["invno"], fields[f]["label"],
                            _text(get(f)), "a number", "", f"{why} - the row is REJECTED, a blank/invalid amount is "
                            "never replaced by 0.", "Correct the source file.", "REJECTED")
                continue
            if vals.get("cess") is None:
                vals["cess"] = Decimal(0)      # the Cess column is optional in this export; absent column = no cess
            L["rate"] = _q(vals["rate"]) if vals.get("rate") is not None else None
            for f in ("taxable", "sgst", "cgst", "igst", "cess"):
                L[f] = _q(vals[f])
                L["abs_" + f] = _q(abs(vals[f]))
            tax = vals["sgst"] + vals["cgst"] + vals["igst"] + vals["cess"]
            L["total_tax"] = _q(tax)
            src_sum_t += vals["taxable"]
            src_sum_x += tax
            # document type
            if kind == "b2b":
                if not L["invno"]:
                    L["doc_type"], L["doc_type_basis"] = DT_UNIDENT, "blank invoice number in an invoice file"
                    flags.append("blank invoice number")
                elif vals["taxable"] < 0:
                    L["doc_type"], L["doc_type_basis"] = DT_UNIDENT, "negative amount in an invoice file"
                    flags.append("negative amount in an invoice file (credit-note-like row in the B2B slot?)")
                else:
                    L["doc_type"], L["doc_type_basis"] = DT_INVOICE, "B2B invoice file (invoice number present, amount not negative)"
            else:
                L["doc_type"], L["doc_type_basis"] = _classify_note(
                    [vals["taxable"], vals["sgst"], vals["cgst"], vals["igst"], vals["cess"]], rules)
                if L["invno"]:
                    flags.append("document number present in a note file (is this an invoice file?)")
                if L["doc_type"] == DT_UNIDENT:
                    flags.append(L["doc_type_basis"])
            # date / period / FY
            d = _to_date(get("invdate"))
            if d:
                L["invdate"] = d.isoformat()
                L["fy"] = fy_of(d)
                if kind == "b2b":
                    L["period"], L["period_basis"] = month_label(d), "month of the invoice date (document date is never changed)"
            elif kind == "b2b":
                L["period_basis"] = "invoice date missing/unreadable - month unknown"
                flags.append("invoice date missing or unreadable")
                log.add("High", "Invalid format", name, names[0], xl_row, L["invno"], "Invoice Date",
                        L["invdate_src"], "a date (dd-mm-yyyy / yyyy-mm-dd / dd-Mon-yyyy)", "",
                        "invoice date is blank or not a recognised date, so the row cannot be placed in a month; it is "
                        "kept for the full-year view only.", "Check the source row.", "FLAGGED")
            else:
                L["period_basis"] = ("not in source - assigned later by matching the row to a GSTR-1 note "
                                     "(einv_prime_compare)")
            if not L["gstin"]:
                flags.append("receiver GSTIN blank")
                log.add("Medium", "Inconsistent values", name, names[0], xl_row, L["invno"], "GSTIN", "", "a GSTIN", "",
                        "receiver GSTIN is blank.", "Check the source row.", "FLAGGED")
            elif not re.fullmatch(r"[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]", L["gstin"].upper()):
                flags.append("receiver GSTIN is not a valid 15-character GSTIN")
                log.add("Medium", "Invalid format", name, names[0], xl_row, L["invno"], "GSTIN", L["gstin"],
                        "15-character GSTIN", "", "receiver GSTIN does not have the GSTIN pattern.",
                        "Check the source row.", "FLAGGED")
            if abs(vals["taxable"]) > 0 and vals.get("rate") is not None and vals["rate"] > 0:
                exp = (vals["taxable"] * vals["rate"] / 100).quantize(_CENT, rounding=ROUND_HALF_UP)
                if abs(exp - tax) > Decimal("1.00"):
                    flags.append(f"tax {tax} differs from taxable x rate = {exp}")
                    log.add("Medium", "Inconsistent values", name, names[0], xl_row, L["invno"], "Tax",
                            str(tax), str(exp), str(tax), f"total tax {tax} is not taxable {vals['taxable']} x rate "
                            f"{vals['rate']}% = {exp} (tolerance Rs 1).", "Verify the line.", "FLAGGED")
            # duplicate indicators (never deleted without a stated reason)
            key = (L["gstin"], norm_invno(L["invno"]), L["rate"], L["taxable"], L["igst"], L["cgst"], L["sgst"], L["cess"])
            if kind == "b2b" and L["invno"]:
                prev = seen_key.get(key)
                if prev and prev[0] != name:
                    L["status"] = "EXCLUDED_DUPLICATE_ROW"
                    L["flag"] = f"same invoice/GSTIN/rate/values already read from '{prev[0]}' row {prev[1]}"
                    rec["rows_excluded"] += 1
                    log.add("Medium", "Duplicate indicator", name, names[0], xl_row, L["invno"], "Invoice Number",
                            L["invno"], "", "excluded", "identical GSTIN + invoice number + rate + values already "
                            f"present in '{prev[0]}' row {prev[1]} (same invoice in two monthly files) - counted "
                            "once.", "Confirm the same invoice is not in two months.", "EXCLUDED")
                    continue
                if prev:
                    flags.append(f"identical line repeated in this file (row {prev[1]})")
                    log.add("Medium", "Duplicate indicator", name, names[0], xl_row, L["invno"], "Invoice Number",
                            L["invno"], "", "retained", f"identical line also at row {prev[1]} of the same file - "
                            "retained (a genuine second line cannot be ruled out).", "Verify.", "FLAGGED")
                else:
                    seen_key[key] = (name, xl_row)
            L["flag"] = "; ".join(flags)
            L["status"] = "PROCESSED_FLAGGED" if flags else "PROCESSED"
            rec["rows_flagged" if flags else "rows_processed"] += 1
        # independent reconciliation of this file's totals: re-read the SOURCE cells with a different code path
        s_t = s_x = rej_t = 0.0
        rejected_rows = {x["src_row"] for x in lines if x["src_file"] == name and x["status"] == "REJECTED"}
        for ridx in range(hidx + 1, len(rows)):
            r = rows[ridx]
            if not r or not isinstance(r[cols["s_no"]] if cols["s_no"] < len(r) else None, (int, float)):
                continue
            def cell(f):
                return cc.num(r[cols[f]]) if f in cols and cols[f] < len(r) else 0.0
            if ridx + 1 in rejected_rows:           # rejected rows are not in any total; their value is reported, not hidden
                rej_t += cell("taxable")
                continue
            s_t += cell("taxable")
            s_x += cell("sgst") + cell("cgst") + cell("igst") + cell("cess")
        mine = [x for x in lines if x["src_file"] == name and x["status"] != "REJECTED" and x["taxable"] is not None]
        rec["src_sum_taxable"], rec["src_sum_tax"] = round(s_t, 2), round(s_x, 2)
        rec["line_sum_taxable"] = round(sum(x["taxable"] for x in mine), 2)
        rec["line_sum_tax"] = round(sum(x["total_tax"] for x in mine), 2)
        ok_amt = (abs(rec["src_sum_taxable"] - rec["line_sum_taxable"]) <= 0.05 * max(1, rec["rows_read"])
                  and abs(rec["src_sum_tax"] - rec["line_sum_tax"]) <= 0.05 * max(1, rec["rows_read"]))
        rec["reconciliation"] = "MATCH" if ok_amt else "MISMATCH"
        if not ok_amt:
            log.add("Critical", "Major reconciliation failure", name, names[0], None, "", "Taxable/Tax totals",
                    f"{rec['src_sum_taxable']} / {rec['src_sum_tax']}", f"{rec['line_sum_taxable']} / {rec['line_sum_tax']}",
                    "", "the independently re-read source totals differ from the totals of the canonical lines "
                    "(rows rejected for invalid values are not in the canonical totals) - investigation required.",
                    "Check rejected rows for this file.", "OPEN")
        if rec["records_declared"] is not None and rec["records_declared"] != n_data:
            log.add("High", "Incomplete data ingestion", name, names[0], 2, "", "Total Records",
                    str(rec["records_declared"]), str(n_data), str(n_data), f"the file says {rec['records_declared']} "
                    f"records but {n_data} data rows were read.", "Re-download the file.", "OPEN")
        rec["note"] = (f"{rec['records_declared']} records declared" if rec["records_declared"] is not None else "no 'Total Records' line") + (
            f"; {rec['rows_rejected']} rejected row(s) with source taxable {round(rej_t, 2)} are NOT in any total" if rec["rows_rejected"] else "")
        rec["status"] = "PROCESSED" if (rec["rows_rejected"] == 0 and rec["reconciliation"] == "MATCH") else "PROCESSED WITH EXCEPTIONS"
        rec["finished"] = _now()

    usable = [f for f in files if f["status"].startswith("PROCESSED")]
    if not usable:
        msg = "; ".join(f"{x['file']}: {x['status']}" for x in files) or "no file supplied"
        raise mpu.PeriodParseError(f"[P501] GST Prime {KIND_LABEL[kind]}: no usable file ({msg}).")
    months, fys = [], set()
    for L in lines:
        if L["status"].startswith("PROCESSED"):
            if L["period"] and L["period"] not in months:
                months.append(L["period"])
            if L["fy"]:
                fys.add(L["fy"])
    months.sort(key=lambda m: (int(m[-2:]), _MON.index(m[:3])))
    if len(fys) > 1:
        log.add("Medium", "Inconsistent values", "", "", None, "", "Financial Year", ", ".join(sorted(fys)), "one FY",
                "", f"the files span more than one financial year ({sorted(fys)}).",
                "Check that every file belongs to the intended FY.", "NOTED")
    n_by = {s: sum(1 for L in lines if L["status"] == s) for s in
            ("PROCESSED", "PROCESSED_FLAGGED", "EXCLUDED_DUPLICATE_ROW", "REJECTED")}
    sev = {s: sum(1 for i in log.items if i["severity"] == s) for s in ("Critical", "High", "Medium", "Low")}
    status = ("OK_WITH_ERRORS" if (sev["Critical"] or sev["High"]) else
              "OK_WITH_WARNINGS" if sev["Medium"] else "OK")
    meta = [("schema_version", SCHEMA_VERSION), ("prime_kind", kind), ("prime_kind_label", KIND_LABEL[kind]),
            ("source_name", SOURCE_NAME), ("recipient_gstin", _CONTEXT["gstin"] or ""),
            ("fy", ", ".join(sorted(fys))), ("source_files", "; ".join(f["file"] for f in files)),
            ("files_received", len(files)), ("files_processed", len(usable)),
            ("rows_read", sum(f["rows_read"] for f in files)), ("rows_processed", n_by["PROCESSED"]),
            ("rows_processed_flagged", n_by["PROCESSED_FLAGGED"]), ("rows_excluded_duplicate", n_by["EXCLUDED_DUPLICATE_ROW"]),
            ("rows_rejected", n_by["REJECTED"]), ("months_present", ";".join(months)),
            ("adapter_version", ADAPTER_VERSION), ("created_on", _now()), ("status", status)]
    mapping = [dict(canonical_field=f, raw_header_found=map_report.get(f, ["", None, None, "MISSING_OPTIONAL"])[0],
                    raw_column=(openpyxl.utils.get_column_letter(map_report[f][1] + 1) if f in map_report and map_report[f][1] is not None else ""),
                    required=bool(fields[f].get("required")),
                    status=map_report.get(f, ["", None, None, "MISSING_OPTIONAL"])[3],
                    rows_filled=fill[f][0], rows_blank=fill[f][1]) for f in fields]
    return dict(meta=meta, files=files, lines=lines, mapping=mapping, issues=log.items)


# ----------------------------------------------------------------------------------------
# write / read the canonical workbook
# ----------------------------------------------------------------------------------------
def canonical_filename(data):
    m = dict(data["meta"])
    return cc.canonical_filename("EINVPRIME_" + m["prime_kind"].upper(), data["meta"])


def write_canonical(data, out_dir):
    name = canonical_filename(data)
    src = dict(data["meta"]).get("source_files")
    base, ext = os.path.splitext(name)
    n = 1
    while True:
        cand = os.path.join(out_dir, name)
        if _WRITTEN.get(os.path.abspath(cand), src) == src:
            break
        n += 1
        name = f"{base}_{n}{ext}"
    kind = dict(data["meta"])["prime_kind"]
    sheets = [("FILES", FILE_COLS, data["files"]), (KINDS[kind], LINE_COLS, data["lines"]),
              ("MAPPING_REPORT", MAP_COLS, data["mapping"]), ("ISSUES", EXC_COLS, data["issues"])]
    path = cc.write_workbook(out_dir, name, data["meta"], sheets, max_col_width=30)
    _WRITTEN[os.path.abspath(path)] = src
    return path


def canonical_kind(path):
    """'b2b' / 'cdn' for a canonical Prime workbook, else None. Never raises."""
    if not cc.is_canonical(path, "EINVP-", ("META", "FILES", "MAPPING_REPORT", "ISSUES")):
        return None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            meta = dict(cc.read_meta(wb))
        finally:
            wb.close()
        return meta.get("prime_kind") if meta.get("prime_kind") in KINDS else None
    except Exception:  # noqa: BLE001
        return None


def read_canonical(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        meta = cc.read_meta(wb)
        kind = dict(meta).get("prime_kind")
        return dict(meta=meta, files=cc.read_table(wb, "FILES", FILE_COLS),
                    lines=cc.read_table(wb, KINDS[kind], LINE_COLS),
                    mapping=cc.read_table(wb, "MAPPING_REPORT", MAP_COLS),
                    issues=cc.read_table(wb, "ISSUES", EXC_COLS))
    finally:
        wb.close()


def _index(data):
    return dict(meta=dict(data["meta"]), kind=dict(data["meta"])["prime_kind"])


_SRC = cc.CanonicalCache("GST Prime", lambda p: canonical_kind(p) is not None, read_canonical, None, write_canonical, _index)


def get_data(path):
    """Canonical Prime workbook -> data (cached). Raw files are converted by build_for_run(), not here."""
    return _SRC.get(path)


def clear_cache():
    _SRC.clear()
    _WRITTEN.clear()


def active_lines(path):
    """Lines that count in every total: PROCESSED and PROCESSED_FLAGGED (not duplicates, not rejected)."""
    return [L for L in get_data(path)["lines"] if str(L["status"]).startswith("PROCESSED")]


def build_for_run(raw_paths, out_dir, kind=None):
    """CLI path: convert raw Prime files found in a folder into canonical workbooks (one per category).
    `kind` None = detect per file by content. Returns {'b2b': path|None, 'cdn': path|None}; files whose
    category cannot be determined are reported and skipped (never guessed)."""
    groups = {"b2b": [], "cdn": []}
    for p in raw_paths:
        k = kind or detect_kind(p)
        if k is None:
            print(f"[error] GST Prime {os.path.basename(p)}: cannot tell whether this is an invoice file or a note "
                  f"file (invoice numbers are present in some rows only) - skipped; upload it through the "
                  f"matching GST Prime slot.")
            continue
        groups[k].append(p)
    out = {"b2b": None, "cdn": None}
    for k, ps in groups.items():
        if ps:
            try:
                data = build_canonical(ps, k)
            except mpu.PeriodParseError as e:
                print(f"[error] {e}")
                continue
            out[k] = write_canonical(data, out_dir)
    return out
