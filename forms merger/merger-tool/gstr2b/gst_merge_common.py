"""
Shared helpers for GSTR1 / GSTR3B / E-Invoice / GSTR2B merge scripts.  (v3)
Keep this file in the same folder as the merge_*.py scripts.

v2 adds two small defensive helpers (find_label_cell, dump_region) used by
merge_gstr3b.py to cope with GSTR-3B files whose header layout has shifted
away from the E5:E12 addresses the script originally assumed.

v3 adds support for the GST portal's "document-wise" GSTR-2B export. That
export drops the 'Read me' sheet (and the ITC-summary sheets) entirely and
keeps only whichever line-item sheets have data for the period (commonly
just B2B / B2B-CDNR) - so detect_file_type() didn't recognise it as GSTR2B
at all, and there was no header block left to read Tax Period/GSTIN from
even if it had. detect_file_type() now also matches this shape, and
meta_from_filename() recovers Tax Period/FY/GSTIN from the filename itself
(the portal encodes them there: <ts>_<MMYYYY>_<GSTIN>_GSTR2B_<DDMMYYYY>_<n>.xlsx),
since the file has nowhere else left to read them from.
"""
import copy
import glob
import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SEP_FILL = PatternFill("solid", fgColor="FFF2CC")
SEP_FONT = Font(bold=True, size=10)
HEADER_FONT = Font(bold=True)

MONTH_ORDER_IN_FY = {
    "apr": 1, "april": 1,
    "may": 2,
    "jun": 3, "june": 3,
    "jul": 4, "july": 4,
    "aug": 5, "august": 5,
    "sep": 6, "sept": 6, "september": 6,
    "oct": 7, "october": 7,
    "nov": 8, "november": 8,
    "dec": 9, "december": 9,
    "jan": 10, "january": 10,
    "feb": 11, "february": 11,
    "mar": 12, "march": 12,
}


def find_xlsx_files(folder="."):
    return sorted(glob.glob(os.path.join(folder, "*.xlsx")))


# Line-item sheets that can appear in a GSTR-2B workbook. A full/consolidated
# export always pairs these with 'Read me' + the ITC-summary sheets; the
# portal's "document-wise" export drops Read me/ITC entirely and ships only
# whichever of these have data for that period - see detect_file_type().
GSTR2B_LINE_ITEM_SHEETS = {
    "B2B", "B2BA", "B2B-CDNR", "B2B-CDNRA", "ISD", "ISDA",
    "IMPG", "IMPGA", "IMPGSEZ", "IMPGSEZA", "ECO", "ECOA",
    "B2B(Rejected)", "B2BA(Rejected)", "B2B-CDNR(Rejected)",
    "B2B-CDNRA(Rejected)", "ECO(Rejected)", "ECOA(Rejected)",
}


# The full export's summary sheets. A workbook that has these but has LOST its 'Read me'
# sheet (deleted, or dropped by a merge/convert step) is still a GSTR-2B.
GSTR2B_SUMMARY_SHEETS = {"ITC Available", "ITC not available", "ITC Rejected"}

_OTHER_FORM_TITLE_RE = re.compile(r"GSTR[\s-]*(2A|8A|1|3B)\b", re.I)


def _title_is_not_other_form(path):
    """True unless the form title in the first rows of the first line-item sheet says this is
    a different return (GSTR-2A / 8A / 1 / 3B) -- guards the no-'Read me' shape rule above
    against mislabelling a 2A or Table 8A file (both share B2B/B2BA sheet names)."""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return False
    try:
        for sn in ("B2B", "B2B-CDNR", "B2BA"):
            if sn not in wb.sheetnames:
                continue
            for row in wb[sn].iter_rows(min_row=1, max_row=4, values_only=True):
                for c in row:
                    if c and _OTHER_FORM_TITLE_RE.search(str(c)):
                        return False
            return True
    finally:
        wb.close()
    return True


def detect_file_type(path):
    """Return 'EINV', 'GSTR1', 'GSTR3B', 'GSTR2B', 'GSTR2B_DOCWISE', or None
    based on sheet-name signature."""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None
    names = set(wb.sheetnames)
    wb.close()
    if names == {"GSTR-3B"}:
        return "GSTR3B"
    if "Read me" in names and "ITC Available" in names:
        return "GSTR2B"
    if "Read me" in names and "b2cl" in names:
        return "GSTR1"
    if "Read me" in names and "b2b, sez, de" in names:
        return "EINV"
    if names and "Read me" not in names and names.issubset(GSTR2B_LINE_ITEM_SHEETS | GSTR2B_SUMMARY_SHEETS) \
            and names & {"B2B", "B2B-CDNR"} and _title_is_not_other_form(path):
        return "GSTR2B_DOCWISE"
    return None


def fy_start_year(fy_string):
    # "2022-23" -> 2022
    return int(str(fy_string).split("-")[0].strip())


def month_key(month_name):
    # Quarterly tax periods look like "Apr-Jun" / "Jan-Mar" -> use the start month
    raw = str(month_name).strip()
    first_token = raw.split("-")[0].strip().lower()[:9]
    for k, v in MONTH_ORDER_IN_FY.items():
        if first_token.startswith(k) or k.startswith(first_token):
            return v
    raise ValueError(f"Unrecognised month/tax-period value: {month_name!r}")


def einv_period_to_key(mmyyyy):
    # "042022" -> (fy_start_year, order_in_fy)
    mmyyyy = str(mmyyyy).strip()
    month, year = int(mmyyyy[:2]), int(mmyyyy[2:])
    if month >= 4:
        return (year, month - 3)
    return (year - 1, month + 9)


def warn_duplicates(records):
    """Print a warning if two records share the same sort key (same period)."""
    seen = {}
    for r in records:
        if r["key"] in seen:
            print(
                f"WARNING: duplicate Tax Period detected - '{r['meta']['tax_period']}' "
                f"appears in both {seen[r['key']]} and {r['path']}. "
                f"Both will be merged in as separate blocks."
            )
        else:
            seen[r["key"]] = r["path"]


def sheet_max_data_row(ws, min_row):
    """Last row index (1-based) that has at least one non-empty cell, from min_row onward."""
    last = min_row - 1
    for r in range(min_row, ws.max_row + 1):
        if any(c.value is not None and str(c.value).strip() != "" for c in ws[r]):
            last = r
    return last


def write_separator(ws_out, row_idx, text, n_cols):
    ws_out.cell(row=row_idx, column=1, value=text)
    for col in range(1, n_cols + 1):
        cell = ws_out.cell(row=row_idx, column=col)
        cell.font = SEP_FONT
        cell.fill = SEP_FILL
    if n_cols > 1:
        ws_out.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=n_cols)


def copy_sheet_full(src_ws, dst_wb, title):
    """Copy an entire worksheet (values, styles, merges, dimensions) into a new
    sheet of dst_wb. Used for GSTR-3B where each source file becomes one tab."""
    ws_out = dst_wb.create_sheet(title=title[:31])

    for row in src_ws.iter_rows():
        for cell in row:
            new_cell = ws_out.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy.copy(cell.font)
                new_cell.fill = copy.copy(cell.fill)
                new_cell.border = copy.copy(cell.border)
                new_cell.alignment = copy.copy(cell.alignment)
                new_cell.number_format = cell.number_format

    for merged_range in src_ws.merged_cells.ranges:
        ws_out.merge_cells(str(merged_range))

    for col_letter, dim in src_ws.column_dimensions.items():
        if dim.width:
            ws_out.column_dimensions[col_letter].width = dim.width
    for row_idx, dim in src_ws.row_dimensions.items():
        if dim.height:
            ws_out.row_dimensions[row_idx].height = dim.height

    return ws_out


def find_label_cell(ws, label, max_row=25, max_col=10):
    """Scan the top-left block of a worksheet for the first cell whose text
    matches `label` (case-insensitive, ignoring a trailing colon). Returns
    (row, col) of that cell, or None if not found. Used as a fallback when a
    fixed cell address (e.g. 'E6') no longer holds what we expect, because
    the source template's rows or columns have shifted."""
    target = label.strip().lower()
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None and str(v).strip().lower().rstrip(":").strip() == target:
                return r, c
    return None


def dump_region(ws, max_row=15, max_col=8):
    """Printable dump of a worksheet's top-left block, for diagnosing a file
    whose header layout doesn't match what the script expects."""
    lines = []
    for r in range(1, max_row + 1):
        row_vals = [ws.cell(row=r, column=c).value for c in range(1, max_col + 1)]
        lines.append(f"  row {r}: {row_vals}")
    return "\n".join(lines)


def value_after_label(ws, row, col):
    """Given a label cell's position, return the value that belongs to it -
    accounting for the label itself being merged across several columns
    (e.g. a template revision that widens the label column from B:D to
    B:F). openpyxl only stores a value in the top-left cell of a merged
    range, so the true value cell is the one immediately after wherever the
    label's own merge ends, not just 'one column to the right of the label
    cell' - that assumption breaks the moment the label merge gets wider."""
    end_col = col
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            end_col = rng.max_col
            break
    return ws.cell(row=row, column=end_col + 1).value


def label_lookup(ws, labels):
    """Try each label string in turn (first match wins) and return the
    value sitting next to whichever one is found in the sheet."""
    for label in labels:
        pos = find_label_cell(ws, label)
        if pos:
            r, c = pos
            return value_after_label(ws, r, c)
    return None


def robust_read_meta(ws, fixed_cells, label_fallbacks, path, key_validators=None):
    """Read a set of named fields from a worksheet's header block, in a way
    that survives the source template shifting rows or columns between
    filing periods (which the GST portal has done at least twice: a row
    shift on GSTR-3B, a column shift on GSTR-3B, and GSTR-2B's 'Read me'
    sheet uses the same label+merged-value layout so it's exposed to the
    same risk even though it hasn't broken yet).

    fixed_cells: {key: "A1"-style address} - the fast path, tried first,
        keeps this cheap for the common case where nothing has shifted.
    label_fallbacks: {key: [label strings to search for, in priority
        order]} - used whenever the fixed-cell value fails validation.
    key_validators: optional {key: callable(value) -> bool}. Keys listed
        here get their VALUE checked, not just "is it non-empty" - this
        catches a shifted-but-non-empty cell holding the wrong field
        entirely, not only a genuinely blank one. Keys without a validator
        are only checked for emptiness.

    Returns the meta dict, or None if any validated key still can't be
    found after both the fixed-cell and label-search attempts - in which
    case a dump of the sheet's header block is printed so the exact new
    layout can be identified from the printed output.
    """
    key_validators = key_validators or {}
    meta = {key: ws[cell].value for key, cell in fixed_cells.items()}

    for key in meta:
        validator = key_validators.get(key)
        ok = validator(meta[key]) if validator else meta[key] not in (None, "", "None")
        if not ok:
            meta[key] = label_lookup(ws, label_fallbacks.get(key, [key]))

    failed = [k for k, v in key_validators.items() if not v(meta.get(k))]
    if failed:
        print(f"\n[SKIP] {path}")
        print(f"  Could not find a valid value for: {failed}")
        print("  (checked the expected fixed cells, then scanned the sheet for")
        print("  the label text itself). This file's header layout differs from")
        print("  the others. Dump of its top-left block:")
        print(dump_region(ws))
        return None

    return meta


MONTH_NUM_TO_NAME = {
    1: "January", 2: "February", 3: "March", 4: "April", 5: "May", 6: "June",
    7: "July", 8: "August", 9: "September", 10: "October", 11: "November",
    12: "December",
}

# <timestamp>_<MM><YYYY>_<GSTIN>_GSTR2B_<DD><MM><YYYY>_<n>.xlsx
# e.g. 1788197629314_012024_05AAAFB8782C1ZO_GSTR2B_31082026_1.xlsx
# BUG FIX: the GST portal's own direct download of a document-wise GSTR-2B carries NO
# timestamp prefix at all -- e.g. '012024_05AAAFB8782C1ZO_GSTR2B_31082026_1.xlsx' (confirmed
# on a real taxpayer's full 12-month set of downloads). The old pattern required a literal
# '_' immediately BEFORE the MMYYYY token, which only exists when some upload tool has
# prepended a timestamp segment -- on a plain portal download the MMYYYY token sits at the
# very start of the filename with no leading underscore, so the old regex matched nothing
# and every single file in a folder like that was [SKIP]ped, silently producing NO merged
# output at all (confirmed: 12/12 real files skipped, 0 records, no output file written).
# '(?:^|_)' accepts the token at the start of the filename OR after an underscore, so both
# the bare portal filename and a timestamp-prefixed one still match.
FILENAME_META_RE = re.compile(
    r'(?:^|_)(\d{2})(\d{4})_([0-9A-Za-z]{15})_GSTR2B(Q?)_(\d{2})(\d{2})(\d{4})_(\d+)'
)


def meta_from_filename(path):
    """Fallback meta-reader for the GST portal's 'document-wise' GSTR-2B
    export (see GSTR2B_LINE_ITEM_SHEETS / detect_file_type): that export has
    no 'Read me' sheet, so there's no header block left to read Tax
    Period/GSTIN from. The portal still encodes them in the filename itself.
    Legal Name is not recoverable from the file or filename at all - callers
    should backfill it from a sibling record with the same GSTIN when one is
    available (e.g. a same-batch file that does have a Read me sheet).
    Returns None if the filename doesn't match the expected pattern.
    """
    m = FILENAME_META_RE.search(os.path.basename(path))
    if not m:
        return None
    mm, yyyy, gstin, quarterly, gd, gm, gy, part = m.groups()
    month, year = int(mm), int(yyyy)
    if quarterly:
        # GSTR2BQ: MMYYYY is the quarter END; part 1/2/3 is the quarter's 1st/2nd/3rd monthly statement.
        if month not in (3, 6, 9, 12) or part not in ("1", "2", "3"):
            return None
        month = month - 3 + int(part)
    if month not in MONTH_NUM_TO_NAME:
        return None
    fy_start = year if month >= 4 else year - 1
    return {
        "fy": f"{fy_start}-{str((fy_start + 1) % 100).zfill(2)}",
        "tax_period": MONTH_NUM_TO_NAME[month],
        "gstin": gstin,
        "legal_name": None,
        "generated_on": f"{gd}/{gm}/{gy}",
        "quarterly_part": bool(quarterly),
    }


_BANNER_FY_RE = re.compile(r"Financial Year:\s*(\d{4}\s*-\s*\d{2,4})")
_BANNER_TP_RE = re.compile(r"Tax Period:\s*([^|]+?)\s*(?:\||$)")
_BANNER_GEN_RE = re.compile(r"Date of Generation:\s*(\S+)")


def banner_periods(wb):
    """Periods stated INSIDE the workbook, as an ordered {(fy, tax_period, generated_on): n}
    where n is how many banner rows carry it. Banners are the 'Financial Year: .. | Tax
    Period: .. | Date of Generation: ..' separator rows this merge tool itself writes above
    every period's block, so a previously-merged workbook always has them.

    A RAW per-period portal download has none (its data starts straight after the header) --
    for those this returns {} and the period must come from 'Read me' or the filename.
    Scans the first line-item sheet found; only banner text is trusted, never invoice dates
    (an invoice can legitimately be reported in a later month's 2B than its own date)."""
    for sn in ("B2B", "B2B-CDNR", "B2BA", "B2B-CDNRA", "ITC Available"):
        if sn not in wb.sheetnames:
            continue
        found = {}
        for (v,) in wb[sn].iter_rows(min_col=1, max_col=1, values_only=True):
            if not isinstance(v, str) or "Tax Period:" not in v:
                continue
            fy, tp, gen = _BANNER_FY_RE.search(v), _BANNER_TP_RE.search(v), _BANNER_GEN_RE.search(v)
            if not (fy and tp):
                continue
            fy, tp = fy.group(1).replace(" ", ""), tp.group(1).strip()
            if not (looks_like_fy(fy) and looks_like_tax_period(tp)):
                continue
            key = (fy, tp, gen.group(1) if gen else "N/A")
            found[key] = found.get(key, 0) + 1
        if found:
            return found
    return {}


def looks_like_fy(v):
    return v is not None and re.match(r"^\s*\d{4}\s*-\s*\d{2,4}\s*$", str(v)) is not None


def looks_like_tax_period(v):
    if v is None or str(v).strip() == "":
        return False
    try:
        month_key(v)
        return True
    except ValueError:
        return False
