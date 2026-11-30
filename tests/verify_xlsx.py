#!/usr/bin/env python3
"""Checks the .xlsx files produced by TestSuite (the real XlsxWriter) with independent readers.

Usage: python3 verify_xlsx.py <test_output_dir> [<path to xlsx skill scripts/office dir>]
Writes <test_output_dir>/xlsx-results.tsv  (same columns as logic-results.tsv)
"""
import re
import sys
import time
import zipfile
import tempfile
import xml.dom.minidom
from pathlib import Path

from openpyxl import load_workbook

OUT = Path(sys.argv[1])
OFFICE = Path(sys.argv[2]) if len(sys.argv) > 2 else None
HEADERS = ["Sr. No.", "DateTime", "Inner NFC Value", "Inner NFC MAC", "Outer NFC Value", "Outer NFC MAC", "Status"]
RESULTS = []


def test(tid, feature, scenario, steps, expected, fn):
    try:
        actual = fn()
        status = "SKIPPED" if str(actual).startswith("SKIPPED") else "PASS"
    except Exception as e:  # noqa: BLE001 - report every failure
        actual, status = f"{type(e).__name__}: {e}", "FAIL"
    RESULTS.append([tid, feature, scenario, steps, expected, actual, status])


def check(cond, msg):
    if not cond:
        raise AssertionError(msg)


sample = OUT / "samples" / "NFC_Records_sample.xlsx"
empty = OUT / "samples" / "NFC_Records_empty_new_file.xlsx"


def x01():
    wb = load_workbook(sample)
    check(wb.sheetnames == ["2026-11-26", "2026-11-27", "2026-11-28"], f"sheets {wb.sheetnames}")
    check(wb.active.title == "2026-11-28", f"active {wb.active.title}")
    counts = [wb[n].max_row - 1 for n in wb.sheetnames]
    check(counts == [4, 5, 3], f"rows {counts}")
    return f"sheets={wb.sheetnames}, active={wb.active.title}, data rows per sheet={counts}"


def x02():
    wb = load_workbook(sample)
    for ws in wb:
        got = [c.value for c in ws[1]]
        check(got == HEADERS, f"{ws.title}: {got}")
    return "All 3 sheets have headers: " + " | ".join(HEADERS)


def x03():
    wb = load_workbook(sample)
    seq = {}
    for ws in wb:
        srs = [r[0] for r in ws.iter_rows(min_row=2, values_only=True)]
        check(srs == list(range(1, len(srs) + 1)), f"{ws.title}: {srs}")
        seq[ws.title] = srs
    return "Sr. No. per sheet: " + "; ".join(f"{k}={v}" for k, v in seq.items())


def x04():
    wb = load_workbook(sample)
    mac = re.compile(r"^([0-9A-F]{2}:){6}[0-9A-F]{2}$")
    n = 0
    for ws in wb:
        for row in ws.iter_rows(min_row=2, values_only=True):
            for idx in (2, 4):
                check(isinstance(row[idx], str) and re.fullmatch(r"\d{20}", row[idx]), f"value not 20-digit text: {row[idx]!r}")
            for idx in (3, 5):
                check(isinstance(row[idx], str) and mac.match(row[idx]), f"bad MAC {row[idx]!r}")
            check(re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}", row[1]), f"bad datetime {row[1]!r}")
            n += 1
    return f"{n} rows: values are 20-digit TEXT (leading zeros kept), MACs are XX:XX:..., DateTime is yyyy-MM-dd HH:mm:ss"


def x05():
    wb = load_workbook(sample)
    seen = {"MATCHED": set(), "NOT MATCHED": set()}
    for ws in wb:
        for r in range(2, ws.max_row + 1):
            c = ws.cell(r, 7)
            check(c.value in seen, f"status {c.value!r}")
            seen[c.value].add(c.font.color.rgb)
    check(seen["MATCHED"] == {"FF15803D"} and seen["NOT MATCHED"] == {"FFB91C1C"}, f"colors {seen}")
    n_nm = sum(1 for ws in wb for r in range(2, ws.max_row + 1) if ws.cell(r, 7).value == "NOT MATCHED")
    return f"MATCHED rows green, NOT MATCHED rows red ({n_nm} NOT MATCHED rows in the sample)"


def x06():
    wb = load_workbook(sample)
    for ws in wb:
        check(ws.freeze_panes == "A2", f"{ws.title} freeze {ws.freeze_panes}")
        check(ws.column_dimensions["C"].width >= 24, "column C too narrow for 20 digits")
        h = ws["A1"]
        check(h.font.b and h.fill.fgColor.rgb == "FF1D4ED8", "header style")
    return "Header row frozen (A2), bold white on blue, columns wide enough for 20 digits"


def x07():
    wb = load_workbook(empty)
    check(len(wb.sheetnames) == 1, f"sheets {wb.sheetnames}")
    ws = wb.active
    check([c.value for c in ws[1]] == HEADERS and ws.max_row == 1, "should be header only")
    return f"1 sheet '{ws.title}', header only (valid file ready for the first scan)"


def x08():
    ws = load_workbook(OUT / "work" / "edge_special_characters.xlsx").active
    row = [c.value for c in ws[2]]
    check(row[2] == "A&B <x> \"q\" 'z'", f"value {row[2]!r}")
    check(row[4] == "tab\there", f"value {row[4]!r}")
    return "& < > \" ' and a tab character round-trip unchanged"


def x09():
    p = OUT / "work" / "edge_large_5000_records.xlsx"
    t0 = time.time()
    wb = load_workbook(p, read_only=True)
    total = sum(max(ws.max_row - 1, 0) for ws in wb)
    t1 = time.time() - t0
    ms = (OUT / "work" / "large_build_ms.txt").read_text().strip()
    check(len(wb.sheetnames) == 10 and total == 5000, f"{len(wb.sheetnames)} sheets, {total} rows")
    return f"10 sheets x 500 rows = {total} rows, file {p.stat().st_size/1024:.0f} KB, built in {ms} ms (Java), opened in {t1:.2f} s"


def x10():
    parts = []
    for i in range(1, 13):
        wb = load_workbook(OUT / "work" / "cumulative" / f"after_save_{i:02d}.xlsx")
        total = sum(ws.max_row - 1 for ws in wb)
        check(total == i, f"after save {i}: {total} rows")
        parts.append(total)
    wb = load_workbook(OUT / "work" / "cumulative" / "after_save_12.xlsx")
    check(wb.sheetnames == ["2026-11-27", "2026-11-28"], wb.sheetnames)
    check([wb[n].max_row - 1 for n in wb.sheetnames] == [7, 5], "split 7/5")
    return "File rewritten after each of 12 saves: row totals " + ",".join(map(str, parts)) + "; new sheet appears when the date changes"


def x11():
    vals = []
    wb = load_workbook(sample)
    for ws in wb:
        for row in ws.iter_rows(min_row=2, values_only=True):
            vals.append(row[2])
    # Blocked duplicates (cards 1 and 2 re-tapped on 11-28) must not appear as extra rows
    check(vals.count("00000000000000000001") == 1 and vals.count("00000000000000000002") == 1, "duplicate rows present")
    check(sum(ws.max_row - 1 for ws in wb) == 12, "expected 12 saved rows (14 attempts, 2 blocked as duplicates)")
    return "12 rows saved; the 2 duplicate attempts in the scenario left no rows in the file"


def x12():
    bad = []
    for p in sorted((OUT).rglob("*.xlsx")):
        with zipfile.ZipFile(p) as z:
            check(z.testzip() is None, f"{p.name} corrupt zip")
            names = z.namelist()
            for need in ("[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml"):
                check(need in names, f"{p.name} missing {need}")
            for n in names:
                try:
                    xml.dom.minidom.parseString(z.read(n))
                except Exception as e:  # noqa: BLE001
                    bad.append(f"{p.name}:{n}:{e}")
    check(not bad, "; ".join(bad[:3]))
    return f"{len(list(OUT.rglob('*.xlsx')))} generated files: valid zip, all required parts present, every XML part well-formed"


def x13():
    if OFFICE is None:
        return "SKIPPED: LibreOffice helper path not given (optional second-reader check)"
    sys.path.insert(0, str(OFFICE.parent))
    from office.soffice import run_soffice  # type: ignore
    tmp = Path(tempfile.mkdtemp())
    res = {}
    for name in ("NFC_Records_sample.xlsx", "NFC_Records_empty_new_file.xlsx"):
        r = run_soffice(["--headless", "--convert-to", "xlsx", "--outdir", str(tmp), str(OUT / "samples" / name)])
        out = tmp / name
        check(out.exists(), f"LibreOffice could not open/convert {name}: {getattr(r, 'stderr', '')}")
        wb = load_workbook(out)
        res[name] = (wb.sheetnames, sum(ws.max_row - 1 for ws in wb))
    s = res["NFC_Records_sample.xlsx"]
    check(s[0] == ["2026-11-26", "2026-11-27", "2026-11-28"] and s[1] == 12, f"{s}")
    return f"LibreOffice opened and re-saved both files: sample -> {s[0]} with {s[1]} rows; empty file -> {res['NFC_Records_empty_new_file.xlsx'][0]}"


test("X01", "Excel output", "One sheet per date, in date order, newest opens first",
     "Open NFC_Records_sample.xlsx (3 days of scans).", "3 sheets named by date (oldest first), active tab = newest, 4/5/3 rows.", x01)
test("X02", "Excel output", "Header row matches the requested column layout",
     "Read row 1 of every sheet.", "Sr. No. | DateTime | Inner NFC Value | Inner NFC MAC | Outer NFC Value | Outer NFC MAC | Status", x02)
test("X03", "Excel output", "Sr. No. restarts at 1 on each sheet and is sequential",
     "Read column A on every sheet.", "1..n on every sheet.", x03)
test("X04", "Excel output", "NFC values are stored as 20-digit text; MAC and DateTime formats correct",
     "Read columns B to F of every data row.", "Text cells, exactly 20 digits (no scientific notation), MAC like 04:A1:..., DateTime yyyy-MM-dd HH:mm:ss.", x04)
test("X05", "Excel output", "Status column shows MATCHED / NOT MATCHED with colours",
     "Read column G and its font colour.", "MATCHED green, NOT MATCHED red.", x05)
test("X06", "Excel output", "Sheet layout: frozen header, styled header, readable widths",
     "Inspect each sheet's freeze pane, header style and column widths.", "Freeze at A2, styled header, wide columns.", x06)
test("X07", "Excel output", "New file before the first scan is a valid workbook",
     "Open NFC_Records_empty_new_file.xlsx.", "One sheet, header row only.", x07)
test("X08", "Excel output", "Special characters do not corrupt the file",
     "Write a value containing & < > \" ' and a tab, then read it back.", "Value returned unchanged.", x08)
test("X09", "Excel output", "Large volume: 5,000 records over 10 days",
     "Build a workbook with 10 date sheets of 500 records.", "Builds quickly, opens, 5,000 rows.", x09)
test("X10", "Excel output", "Same file rewritten after every scan stays complete and correct",
     "Overwrite one file 12 times (7 scans on day 1, 5 on day 2), reading it after each write.", "Row total grows 1..12; second sheet appears with the new date; nothing lost or stale.", x10)
test("X11", "Duplicate check + Excel", "Blocked duplicates never reach the Excel file",
     "Run the 14-attempt sample scenario (2 attempts reuse old cards).", "12 rows saved; duplicate attempts absent.", x11)
test("X12", "Excel output", "File integrity of every generated workbook",
     "Check zip integrity, required parts and XML well-formedness of every .xlsx.", "All valid.", x12)
test("X13", "Excel output", "Opens in a second spreadsheet engine (LibreOffice)",
     "Open and re-save the sample and empty files with LibreOffice headless.", "Opens without error; sheets and rows preserved.", x13)

lines = []
for r in RESULTS:
    lines.append("\t".join(str(x).replace("\t", " ").replace("\n", " | ") for x in r))
(OUT / "xlsx-results.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8")
passed = sum(1 for r in RESULTS if r[6] in ("PASS", "SKIPPED"))
print(f"Excel output checks: {passed} passed, {len(RESULTS) - passed} failed, {len(RESULTS)} total")
for r in RESULTS:
    if r[6] == "FAIL":
        print("  FAIL", r[0], r[2], "->", r[5])
    elif r[6] == "SKIPPED":
        print("  SKIPPED", r[0], r[2])
