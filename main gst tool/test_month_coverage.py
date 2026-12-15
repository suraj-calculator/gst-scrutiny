"""Regression tests: a month must never drop out of the monthly analysis because of its inputs.
Run: python test_month_coverage.py"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "forms merger", "merger-tool", "gstr2b"))
sys.path.insert(0, os.path.join(HERE, "..", "e_way bill"))

import convert_ewb_files
import gst_merge_common
import gst_parsers_returns as pr
import gstr2b_adapter

GSTIN = "05ABCDE1234F1Z5"


def test_missing_2b_is_not_available_instead_of_a_crash():
    summary = pr.summary_for_month(None, "Apr-23")
    assert summary["available"] is False and summary["ITC_all_other_IGST"] is None, summary


def test_quarterly_part_number_gives_the_statement_month():
    for quarter_end, expected in (("062023", ("April", "May", "June")), ("032024", ("January", "February", "March"))):
        for part, month in enumerate(expected, 1):
            name = f"{quarter_end}_{GSTIN}_GSTR2BQ_08102026_{part}.xlsx"
            assert gst_merge_common.meta_from_filename(name)["tax_period"] == month, name
            assert gstr2b_adapter._FILENAME_RE.search(name).group(4) == "Q"
    # a monthly download keeps its own MMYYYY, whatever its part number
    meta = gst_merge_common.meta_from_filename(f"062023_{GSTIN}_GSTR2B_08102026_1 (2).xlsx")
    assert meta["tax_period"] == "June" and meta["fy"] == "2023-24", meta
    # a quarterly name that is not at a quarter end is not guessed
    assert gst_merge_common.meta_from_filename(f"052023_{GSTIN}_GSTR2BQ_08102026_1.xlsx") is None


def test_web_page_wrapper_is_not_merged_as_eway_bills():
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "EWB_MIS_Report_Excel (29).xls")
        with open(path, "w") as f:
            f.write('<html>\n<head>\n<meta name="Excel Workbook Frameset">\n</head>\n</html>\n')
        assert convert_ewb_files.convert_file(path) is False
        assert not os.path.exists(path + "x")


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print(f"{name}: OK")
    print("ALL PASSED")
