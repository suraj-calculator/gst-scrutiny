"""
Web adapters — the only new Python in this project's web port.

Every function here bridges "bytes the browser handed us" to the existing,
unmodified scripts in ../ewb, ../merge, ../pdf, ../extract_align, ../core —
by materialising those bytes into a real folder (in Pyodide's virtual
filesystem in the browser, or a plain temp folder under CPython for local
testing), calling the existing script's functions directly, and reading
whatever they wrote back out as bytes to hand back.

Every function here is written to run unchanged under plain CPython (for
fast local testing — see test_web_adapters.py) and under Pyodide in the
browser (see app.js). Nothing here is Pyodide-specific.
"""

import contextlib
import glob
import importlib
import io
import os
import re
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
# Only "ewb" and "core" are safe to leave permanently on sys.path: every
# module name in them is unique. "merge" is deliberately NOT added here —
# its 5 subfolders (gstr1/gstr2a/gstr2b/gstr3b/e invoice) each ship their
# own same-named gst_merge_common.py with real content differences between
# copies (see forms merger/README.md). Adding more than one of those
# folders to sys.path at once would let the first-imported copy silently
# shadow the others for the rest of the session. _use_merge_subfolder()
# below adds exactly one at a time and clears the import cache around it.
for _sub in ("ewb", "core"):
    _p = os.path.join(_HERE, _sub)
    if _p not in sys.path:
        sys.path.insert(0, _p)
for _sub in ("pdf",):
    _p = os.path.join(_HERE, _sub)
    if _p not in sys.path:
        sys.path.insert(0, _p)
for _sub in ("extract_align/extractor", "extract_align/alligner"):
    _p = os.path.join(_HERE, *_sub.split("/"))
    if _p not in sys.path:
        sys.path.insert(0, _p)

_MERGE_ROOT = os.path.join(_HERE, "merge")


def _read_bytes(path):
    with open(path, "rb") as f:
        return f.read()


def _use_merge_subfolder(subfolder, module_name):
    """
    Make exactly one forms-merger subfolder importable, guaranteeing a
    fresh import of both `module_name` and its sibling `gst_merge_common`
    even if a different subfolder's copies of those same two module names
    are still cached in sys.modules from an earlier call this session.
    Returns the imported module.
    """
    for mod in ("gst_merge_common", module_name):
        sys.modules.pop(mod, None)
    for p in list(sys.path):
        if p == _MERGE_ROOT or os.path.dirname(p) == _MERGE_ROOT:
            sys.path.remove(p)
    sys.path.insert(0, os.path.join(_MERGE_ROOT, subfolder))
    return importlib.import_module(module_name)


def process_ewb(inward_files, outward_files, work_dir):
    """
    inward_files / outward_files: list of (filename, bytes) tuples — the raw
    EWB_MIS_Report_Excel (N).xls downloads, one direction each.
    work_dir: an empty folder to do the work in (caller creates/cleans it).

    Returns a dict:
        {
          "inward":  {"rows": int, "output_name": str, "output_bytes": bytes} | None,
          "outward": {"rows": int, "output_name": str, "output_bytes": bytes} | None,
          "log": [str, ...],
        }
    "inward"/"outward" are None if that direction had no files.
    """
    import convert_ewb_files
    import auto_ewb_merger

    log = []
    failed = {"inward": [], "outward": []}
    inward_dir = os.path.join(work_dir, auto_ewb_merger.INWARD_FOLDER)
    outward_dir = os.path.join(work_dir, auto_ewb_merger.OUTWARD_FOLDER)
    os.makedirs(inward_dir, exist_ok=True)
    os.makedirs(outward_dir, exist_ok=True)

    for name, data in inward_files:
        with open(os.path.join(inward_dir, name), "wb") as f:
            f.write(data)
    for name, data in outward_files:
        with open(os.path.join(outward_dir, name), "wb") as f:
            f.write(data)

    prev_cwd = os.getcwd()
    os.chdir(work_dir)
    try:
        # Convert every raw .xls in both folders to real .xlsx first
        # (mirrors convert_ewb_files.main(), minus its input()/print noise).
        for direction, folder in (("inward", auto_ewb_merger.INWARD_FOLDER),
                                  ("outward", auto_ewb_merger.OUTWARD_FOLDER)):
            for path in glob.glob(os.path.join(folder, "*.xls")):
                ok = convert_ewb_files.convert_file(path)
                log.append(f"convert {os.path.basename(path)}: {'ok' if ok else 'FAILED'}")
                if not ok:
                    failed[direction].append(os.path.basename(path))

        auto_ewb_merger.merge_all_files()

        result = {"inward": None, "outward": None, "log": log}
        merge_dir = os.path.join(work_dir, auto_ewb_merger.MERGE_FOLDER)

        inward_out = os.path.join(merge_dir, "inward_eway_bill_merged.xlsx")
        if os.path.exists(inward_out):
            import openpyxl
            wb = openpyxl.load_workbook(inward_out, read_only=True)
            rows = wb.active.max_row - 1  # minus header
            wb.close()
            result["inward"] = {
                "rows": rows,
                "output_name": "inward_eway_bill_merged.xlsx",
                "output_bytes": _read_bytes(inward_out),
            }

        outward_out = os.path.join(merge_dir, "outward_eway_bill_merged.xlsx")
        if os.path.exists(outward_out):
            import openpyxl
            wb = openpyxl.load_workbook(outward_out, read_only=True)
            rows = wb.active.max_row - 1
            wb.close()
            result["outward"] = {
                "rows": rows,
                "output_name": "outward_eway_bill_merged.xlsx",
                "output_bytes": _read_bytes(outward_out),
            }

        for direction, names in failed.items():
            if result[direction] and names:
                result[direction]["skipped"] = sorted(names)
        return result
    finally:
        os.chdir(prev_cwd)


# kind -> (subfolder under docs/py/merge, module name, output filename)
MERGE_KINDS = {
    "gstr1": ("gstr1", "merge_gstr1", "GSTR1_Merged.xlsx"),
    "gstr2a": ("gstr2a", "merge_r2a", "R2A_Merged.xlsx"),
    "gstr2b": ("gstr2b", "merge_gstr2b", "GSTR2B_Merged.xlsx"),
    "gstr3b": ("gstr3b", "merge_gstr3b", "GSTR3B_Merged.xlsx"),
    "einv": ("e invoice", "merge_einv", "EINV_Merged.xlsx"),
}


def process_merge(kind, files, work_dir):
    """
    Runs one of the 5 forms-merger scripts (gstr1/gstr2a/gstr2b/gstr3b/einv)
    against a batch of uploaded per-period workbooks.

    files: list of (filename, bytes) — the raw per-period .xlsx exports.
    work_dir: an empty folder to do the work in (caller creates/cleans it).

    Returns {"output_name": str, "output_bytes": bytes} or None if the
    script found no files of its own type among what was uploaded (each
    script detects its type by workbook content, not filename, so this can
    happen even with files present if none of them actually match).
    """
    if kind not in MERGE_KINDS:
        raise ValueError(f"unknown merge kind: {kind!r}")
    subfolder, module_name, out_name = MERGE_KINDS[kind]
    module = _use_merge_subfolder(subfolder, module_name)

    os.makedirs(work_dir, exist_ok=True)
    for name, data in files:
        with open(os.path.join(work_dir, name), "wb") as f:
            f.write(data)

    prev_cwd = os.getcwd()
    os.chdir(work_dir)
    try:
        module.main(".")
        if not os.path.exists(out_name):
            return None
        return {"output_name": out_name, "output_bytes": _read_bytes(out_name)}
    finally:
        os.chdir(prev_cwd)


def process_gstr3b(files, work_dir):
    """
    GSTR-3B's real pipeline is two steps: extract the Excel files bundled
    inside each portal .zip download, then merge them. Accepts a mix of
    GSTR3B_<GSTIN>_<MMYYYY>.zip bundles and/or already-extracted .xlsx
    files (useful for local testing against fixtures either way).
    """
    import run as extractor_run  # extract_align/extractor/run.py

    zip_dir = os.path.join(work_dir, "zips")
    os.makedirs(zip_dir, exist_ok=True)
    direct_xlsx = []
    for name, data in files:
        if name.lower().endswith(".zip"):
            with open(os.path.join(zip_dir, name), "wb") as f:
                f.write(data)
        else:
            direct_xlsx.append((name, data))

    extractor_run.extract_excel_from_zips(zip_dir)
    extracted_dir = os.path.join(zip_dir, extractor_run.DEST_FOLDER_NAME)
    extracted = []
    if os.path.isdir(extracted_dir):
        for fname in os.listdir(extracted_dir):
            extracted.append((fname, _read_bytes(os.path.join(extracted_dir, fname))))

    all_xlsx = direct_xlsx + extracted
    return process_merge("gstr3b", all_xlsx, os.path.join(work_dir, "merge"))


def process_gstr2b(files, work_dir):
    """
    GSTR-2B's real pipeline is two steps: align every uploaded workbook to
    the same set of worksheets (files out/alligner, mutates in place), then
    merge (forms merger/gstr2b).
    """
    import complete_workbooks  # extract_align/alligner/complete_workbooks.py

    os.makedirs(work_dir, exist_ok=True)
    paths = []
    for name, data in files:
        p = os.path.join(work_dir, name)
        with open(p, "wb") as f:
            f.write(data)
        paths.append(p)

    master_order, reference_path = complete_workbooks.get_master_sheet_order(paths, None)
    for p in paths:
        complete_workbooks.complete_workbook(
            p, master_order, reference_path, complete_workbooks.DEFAULT_COPY_SHEETS
        )

    aligned = [(os.path.basename(p), _read_bytes(p)) for p in paths]
    log_buf = io.StringIO()
    with contextlib.redirect_stdout(log_buf):
        result = process_merge("gstr2b", aligned, os.path.join(work_dir, "merge"))
    print(log_buf.getvalue())
    if result:
        # a file the merger could not place in a period is left out: tell the page, don't only print it
        result["skipped"] = sorted({os.path.basename(x) for x in re.findall(r"^\[SKIP\] (.+)$", log_buf.getvalue(), re.M)})
    return result


# source key -> (canonical-layer module, plain-language label, extra build argument or None).
# Every source that has a canonical converter: the merge steps (einv, gstr1, gstr2a, gstr2b, gstr3b), the e-way bill
# merge (ewb), and the files dropped in as they are (the four ledger CSVs, the portal comparison, Table 8A, BO Profile,
# GSTR-9 and GSTR-9C). See the docs/*_CANONICAL_SPEC.md files.
CANONICAL_ADAPTERS = {
    "gstr1": ("gstr1_adapter", "GSTR-1", None),
    "gstr2a": ("gstr2a_adapter", "GSTR-2A", None),
    "gstr2b": ("gstr2b_adapter", "GSTR-2B", None),
    "gstr3b": ("gstr3b_adapter", "GSTR-3B", None),
    "einv": ("einv_adapter", "E-Invoice", None),
    "ewb": ("ewb_adapter", "E-Way Bill", None),
    "ledger_cash": ("ledger_adapter", "Cash Ledger", "cash"),
    "ledger_credit": ("ledger_adapter", "Credit Ledger", "credit"),
    "ledger_liability": ("ledger_adapter", "Liability Register", "liability"),
    "ledger_liability_demand": ("ledger_adapter", "Liability Ledger", "liability_demand"),
    "portal": ("portal_adapter", "Tax liability and ITC comparison", None),
    "table8a": ("table8a_adapter", "Table 8A", None),
    "bo": ("boprofile_adapter", "BO Profile", None),
    "gstr9": ("gstr9_adapter", "GSTR-9", "gstr9"),
    "gstr9c": ("gstr9_adapter", "GSTR-9C", "gstr9c"),
}


def process_canonical_preview(source, name, data, work_dir):
    """
    Converts ONE file (a merge step's output, or a file dropped in as it is) to its canonical form right away, so
    the upload step itself can show "converted OK" / the exact issues, instead of only finding out at the end of a
    full run.

    source: one of CANONICAL_ADAPTERS' keys.
    name, data: the file's own name and bytes.
    work_dir: an empty folder to do the work in (caller creates/cleans it).

    This is a PREVIEW, purely additive: it does NOT change what process_full_scrutiny is given (still the file as
    uploaded / merged, converted again there exactly as before) or anything in the canonical-layer code itself. It
    costs a few extra seconds of conversion at upload time in exchange for surfacing a mapping problem right away
    instead of at the end of a full run.

    Returns {"ok": True, "status": "OK"|"OK_WITH_WARNINGS"|"OK_WITH_ERRORS", "source_label": str,
             "canonical_name": str, "canonical_bytes": bytes,
             "issues": [{"id","severity","message"}, ...]}   (issues: ERROR/WARNING only)
    or {"ok": False, "source_label": str, "error": str} if the file cannot be converted at all
    (not really a file of that type, a required column missing, ...) -- never raises.
    """
    if source not in CANONICAL_ADAPTERS:
        raise ValueError(f"no canonical layer for {source!r}")
    module_name, label, extra = CANONICAL_ADAPTERS[source]
    adapter = importlib.import_module(module_name)

    os.makedirs(work_dir, exist_ok=True)
    src_path = os.path.join(work_dir, name)
    with open(src_path, "wb") as f:
        f.write(data)

    try:
        canon_data = adapter.build_canonical(src_path) if extra is None else adapter.build_canonical(src_path, extra)
    except Exception as e:  # noqa: BLE001 - a plain message either way, never a crash mid-upload
        return {"ok": False, "source_label": label, "error": str(e)}

    out_dir = os.path.join(work_dir, "_canonical")
    if source == "ewb":                     # the e-way bill canonical file is named after its source file
        out_path = adapter.write_canonical(canon_data, out_dir, source_path=src_path)
    else:
        out_path = adapter.write_canonical(canon_data, out_dir)
    issues = [{"id": i["id"], "severity": i["severity"], "message": i["message"]}
              for i in canon_data["issues"] if i["severity"] in ("ERROR", "WARNING")]
    status = dict(canon_data["meta"]).get("status", "OK")
    notes = []
    if source == "gstr3b":                  # a quarterly (QRMP) return: say so, and how the scrutiny will treat it
        try:
            units = adapter.quarter_units(src_path)
        except Exception:  # noqa: BLE001 - the note is a courtesy; never fail the upload over it
            units = {}
        if units:
            notes.append(
                f"Quarterly GSTR-3B detected ({len(units)} quarter{'s' if len(units) != 1 else ''}: "
                + ", ".join(f"{ms[0]} to {ms[-1]}" for ms in units.values())
                + "). The scrutiny will compare each quarter's whole sales and ITC (GSTR-1, E-Invoice, GSTR-2B) with that one return "
                  "- nothing is spread over months. Provide the GSTR-1 for the whole of each quarter (monthly or quarterly GSTR-1 both work).")
    return {"ok": True, "status": status, "source_label": label, "canonical_name": os.path.basename(out_path),
            "canonical_bytes": _read_bytes(out_path), "issues": issues, "notes": notes}


def _render_bs_pl_module(bs_pl_data):
    """
    master_build.py does a plain `import bs_pl_input` and reads its
    BS_PL_DATA module attribute (see main gst tool/bs_pl_input.py's own
    docstring) — there's no function call to hand data to directly. This
    renders a real bs_pl_input.py source file from the dict the browser's
    form collected, so that import picks it up. bs_pl_data values must
    already be numbers/None, not strings — the caller (app.js) is
    responsible for parsing the form's text inputs first.
    """
    import json

    lines = ["BS_PL_DATA = " + json.dumps(bs_pl_data, indent=4)]
    # JSON has no None-as-bare-identifier issue (json.dumps already emits
    # `null`), but Python needs `None`, not `null` — swap it back.
    return "\n".join(lines).replace("null", "None") + "\n"


def process_full_scrutiny(files, bs_pl_data, work_dir):
    """
    The final step: assemble every merged/collected file into one folder
    and run master_build.py's actual scrutiny engine against it, exactly
    as the CLI tool would if you dropped these files in a folder yourself.

    files: list of (filename, bytes) — every *_Merged.xlsx / annual EWB /
        ledger CSV / portal export / reference master collected so far.
        Only GSTR-1 and GSTR-3B are genuinely mandatory; master_build.py
        itself raises a clear RuntimeError naming what's missing if not.
    bs_pl_data: dict shaped like BS_PL_DATA (see bs_pl_input.py), or None/
        empty to skip the Balance Sheet/P&L checks (R0-R12) entirely.
    work_dir: an empty folder to do the work in (caller creates/cleans it).

    Returns {"output_name": str, "output_bytes": bytes, "log": str} — log
    is everything master_build.main() printed, for an honest run summary
    (months covered, finding counts, etc.) in the UI, not a fabricated one.
    Raises whatever master_build.main() raises (e.g. missing mandatory
    inputs) — the caller should catch and surface that message as-is, since
    it's already written to be a clear, actionable explanation.
    """
    # Fresh parser caches for every run. The parsers key their caches by (relative) path and the
    # module stays loaded between runs in the same tab, so without this a second run would silently
    # reuse the PREVIOUS run's parsed GSTR-2B / HSN data for a different file at the same path.
    try:
        import gst_parsers_returns as _pr
        for _cache in ("_2B_FILE_CACHE", "_HSN_ALL_MONTHS_CACHE"):
            getattr(_pr, _cache, {}).clear()
        import gstr2b_adapter as _ad
        _ad.clear_cache()
        import gstr3b_adapter as _ad3
        _ad3.clear_cache()
        import gstr1_adapter as _ad1
        _ad1.clear_cache()
        import einv_adapter as _ade
        _ade.clear_cache()
        import ewb_adapter as _adw
        _adw.clear_cache()
        import gstr2a_adapter as _ad2a
        _ad2a.clear_cache()
        import ledger_adapter as _adl
        _adl.clear_cache()
        import table8a_adapter as _ad8
        _ad8.clear_cache()
        import gstr9_adapter as _ad9
        _ad9.clear_cache()
        import portal_adapter as _adp
        _adp.clear_cache()
        import boprofile_adapter as _adbo
        _adbo.clear_cache()
        import einv_prime_adapter as _adpr
        _adpr.clear_cache()
    except ImportError:
        pass

    os.makedirs(work_dir, exist_ok=True)
    for name, data in files:
        with open(os.path.join(work_dir, name), "wb") as f:
            f.write(data)

    core_dir = os.path.join(_HERE, "core")
    bs_pl_path = os.path.join(core_dir, "bs_pl_input.py")
    sys.modules.pop("bs_pl_input", None)
    sys.modules.pop("master_build", None)
    if bs_pl_data:
        with open(bs_pl_path, "w") as f:
            f.write(_render_bs_pl_module(bs_pl_data))
    elif not os.path.exists(bs_pl_path):
        # No form data supplied and no template present in this vendored
        # copy: write an empty one so `import bs_pl_input` still succeeds
        # (master_build.py handles an empty/missing BS_PL_DATA gracefully —
        # it just skips R0-R12 — but the import itself must not fail).
        with open(bs_pl_path, "w") as f:
            f.write("BS_PL_DATA = {}\n")

    import master_build

    prev_cwd = os.getcwd()
    os.chdir(work_dir)
    log_buf = io.StringIO()
    # Observe (never alter) the BO Profile master_build parses, purely to read
    # the taxpayer's legal/trade name for the team-notification message.
    _bo_seen = {}
    _orig_safe_parse_bo = master_build._safe_parse_bo
    def _spy_safe_parse_bo(path):
        r = _orig_safe_parse_bo(path)
        _bo_seen["bo"] = r
        return r
    master_build._safe_parse_bo = _spy_safe_parse_bo
    # Likewise observe the folder classification (GSTIN / company name found in the uploaded returns).
    _res_seen = {}
    _orig_classify = master_build.classify_folder
    def _spy_classify(folder):
        r = _orig_classify(folder)
        _res_seen["res"] = r
        return r
    master_build.classify_folder = _spy_classify
    try:
        with contextlib.redirect_stdout(log_buf):
            outfile = master_build.main(".")
        _bo = _bo_seen.get("bo") or {}
        result = {
            "output_name": outfile,
            "output_bytes": _read_bytes(outfile),
            "log": log_buf.getvalue(),
            "month_log": [{k: r[k] for k in ("month", "status", "notes")} for r in master_build.LAST_MONTH_LOG],
            "taxpayer_name": (_bo.get("legal_name") or _bo.get("trade_name")
                              or (_res_seen.get("res") or {}).get("company_name") or None),
        }
        # GSTIN and FY: the output name is GST_MASTER_<GSTIN>_FY<yyyy-yy>.xlsx, so it always carries both
        # (the page's own GSTIN/FY fields may be blank).
        _m = re.match(r"GST_MASTER_([0-9A-Z]{15})_FY([0-9]{4}-[0-9]{2,4})", os.path.basename(outfile or ""))
        result["gstin"] = _m.group(1) if _m else ((_res_seen.get("res") or {}).get("self_gstin") or None)
        result["fy"] = _m.group(2) if _m else None
        # Canonical layers (docs/GSTR2B_CANONICAL_SPEC.md, docs/GSTR3B_CANONICAL_SPEC.md): hand back every
        # converted file and the warnings/errors found while converting, so the page can show and offer them.
        cdir = os.path.join(work_dir, "_canonical")
        result["canonical_files"], result["canonical_issues"] = [], []
        if os.path.isdir(cdir):
            for name in sorted(n for n in os.listdir(cdir) if n.endswith(".xlsx")):
                cpath = os.path.join(cdir, name)
                result["canonical_files"].append({"name": name, "bytes": _read_bytes(cpath)})
                try:
                    if name.startswith("Canonical_EINVPRIME_"):
                        import einv_prime_adapter as _pa
                        _sev = {"Critical": "ERROR", "High": "ERROR", "Medium": "WARNING"}
                        result["canonical_issues"] += [
                            {"source": "GST Prime", "id": i["id"], "severity": _sev[i["severity"]], "message": i["message"]}
                            for i in _pa.read_canonical(cpath)["issues"] if i["severity"] in _sev]
                        continue
                    if name.startswith("Canonical_GSTR3B_"):
                        import gstr3b_adapter as _ca
                        source = "GSTR-3B"
                    elif name.startswith("Canonical_GSTR1_"):
                        import gstr1_adapter as _ca
                        source = "GSTR-1"
                    elif name.startswith("Canonical_EINV_"):
                        import einv_adapter as _ca
                        source = "E-Invoice"
                    elif name.startswith("Canonical_EWB_"):
                        import ewb_adapter as _ca
                        source = "E-Way Bill"
                    elif name.startswith("Canonical_GSTR2A_"):
                        import gstr2a_adapter as _ca
                        source = "GSTR-2A"
                    elif name.startswith(("Canonical_GSTR9_", "Canonical_GSTR9C_")):
                        import gstr9_adapter as _ca
                        source = "GSTR-9C" if name.startswith("Canonical_GSTR9C_") else "GSTR-9"
                    elif name.startswith("Canonical_PORTALCOMPARISON_"):
                        import portal_adapter as _ca
                        source = "Portal comparison"
                    elif name.startswith("Canonical_TABLE8A_"):
                        import table8a_adapter as _ca
                        source = "Table 8A"
                    elif name.startswith("Canonical_BOPROFILE_"):
                        import boprofile_adapter as _ca
                        source = "BO Profile"
                    elif name.startswith(("Canonical_CASHLEDGER_", "Canonical_CREDITLEDGER_", "Canonical_LIABREGISTER_",
                                          "Canonical_LIABLEDGER_")):
                        import ledger_adapter as _ca
                        source = {"Canonical_CASHLEDGER_": "Cash Ledger", "Canonical_CREDITLEDGER_": "Credit Ledger",
                                  "Canonical_LIABREGISTER_": "Liability Register",
                                  "Canonical_LIABLEDGER_": "Liability Ledger"}[name.split("_")[0] + "_" + name.split("_")[1] + "_"]
                    else:
                        import gstr2b_adapter as _ca
                        source = "GSTR-2B"
                    result["canonical_issues"] += [
                        {"source": source, "id": i["id"], "severity": i["severity"], "message": i["message"]}
                        for i in _ca.read_canonical(cpath)["issues"] if i["severity"] in ("ERROR", "WARNING")]
                except Exception:  # noqa: BLE001 - notes are a nicety, never fail the run over them
                    pass
        return result
    finally:
        master_build._safe_parse_bo = _orig_safe_parse_bo
        os.chdir(prev_cwd)


def process_prime(kind, files, work_dir):
    """One GST Prime e-invoice upload field ('b2b' = B2B invoices, 'cdn' = credit/debit notes): every uploaded
    monthly file is validated and converted into ONE canonical workbook (einv_prime_adapter.py), which is what the
    full scrutiny later reads. Files are processed separately per category - never mixed.

    files: list of (filename, bytes). Returns {output_name, output_bytes, rows, canonical:{...}} in the same shape
    the merge steps return, so the page shows 'converted OK / here are the issues' the same way. A set of files none
    of which is usable raises ValueError with the plain-words reason (shown as-is on the page)."""
    import einv_prime_adapter as pa
    import gst_core
    os.makedirs(work_dir, exist_ok=True)
    src_dir = os.path.join(work_dir, "src")
    os.makedirs(src_dir, exist_ok=True)
    paths, seen = [], {}
    for name, data in files:
        base = os.path.basename(name)
        n = seen.get(base, 0)
        seen[base] = n + 1
        fn = base if n == 0 else f"{os.path.splitext(base)[0]} ({n}){os.path.splitext(base)[1]}"
        path = os.path.join(src_dir, fn)
        with open(path, "wb") as f:
            f.write(data)
        paths.append(path)
    pa.clear_cache()
    try:
        data = pa.build_canonical(paths, kind)
    except gst_core.PeriodParseError as e:
        raise ValueError(str(e)) from None
    out = pa.write_canonical(data, os.path.join(work_dir, "out"))
    meta = dict(data["meta"])
    blob = _read_bytes(out)
    sev = {"Critical": "ERROR", "High": "ERROR", "Medium": "WARNING", "Low": "INFO"}
    notes = [f"{meta['files_processed']} of {meta['files_received']} file(s) processed; {meta['rows_read']} rows read: "
             f"{meta['rows_processed']} processed, {meta['rows_processed_flagged']} processed with flags, "
             f"{meta['rows_excluded_duplicate']} excluded as duplicates, {meta['rows_rejected']} rejected."]
    if kind == "cdn":
        notes.append("The GST Prime note file has no note type, number or date. Negative amounts are classed as Credit "
                     "Notes (verified on the sample); anything else is held as 'Unidentified - Manual Verification "
                     "Required'. The month of a note is taken later from the GSTR-1 note it matches.")
    return {"output_name": os.path.basename(out), "output_bytes": blob, "rows": int(meta["rows_read"]),
            "canonical": {"ok": True, "status": "OK" if meta["status"] == "OK" else meta["status"],
                          "canonical_name": os.path.basename(out), "canonical_bytes": blob, "notes": notes,
                          "issues": [{"id": i["id"], "severity": sev[i["severity"]],
                                      "message": (f"{i['file']}" + (f" row {i['src_row']}" if i["src_row"] else "")
                                                  + f": {i['message']}")} for i in data["issues"]]}}


def process_pdf_to_excel(files, work_dir):
    """Converts GSTR-9 / GSTR-9C / BO Profile (and E-Way Bill analytics) PDFs
    to Excel workbooks using the converters in ../pdf. Document type is
    auto-detected from each PDF's own text. One bad PDF never fails the rest.

    files: list of (filename, pdf_bytes).
    Returns {"results": [{"name", "ok", "doc_type", "sheets", "output_name",
    "output_bytes", "error"}]}.
    """
    import gst_pdf_to_excel
    os.makedirs(work_dir, exist_ok=True)
    results = []
    for i, (name, data) in enumerate(files):
        base = os.path.splitext(os.path.basename(name))[0]
        in_path = os.path.join(work_dir, f"in_{i}.pdf")
        out_path = os.path.join(work_dir, f"out_{i}.xlsx")
        try:
            with open(in_path, "wb") as fh:
                fh.write(data)
            doc_type, titles = gst_pdf_to_excel.convert_one(in_path, out_path)
            with open(out_path, "rb") as fh:
                out_bytes = fh.read()
            results.append({"name": name, "ok": True, "doc_type": doc_type,
                            "sheets": len(titles), "output_name": base + ".xlsx",
                            "output_bytes": out_bytes, "error": None})
        except Exception as ex:  # noqa: BLE001 - report per file, keep going
            results.append({"name": name, "ok": False, "doc_type": None,
                            "sheets": 0, "output_name": None,
                            "output_bytes": None, "error": str(ex)})
    return {"results": results}
