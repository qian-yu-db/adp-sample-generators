"""Generate synthetic Excel workbooks for the excel-workbook-processing pattern,
plus the expected profile and reader output the tests check against.

One auto claim and its underwriting context (CLM-2026-05101, invented values),
in every workbook shape the pattern handles:

| File | Case |
|---|---|
| 01_clean_ledger.xlsx | One table with a header row and a cached SUM total |
| 02_claim_summary_islands.xlsx | Merged title + three tables on one sheet ("data islands"); sheet name with spaces; hidden lookup sheet |
| 03_claim_intake_form.xlsx | Irregular form: two label/value blocks and a notes block (Markdown path) |
| 04_underwriting_model.xlsx | Financial model (row-labelled metrics by period) + an assumptions form |
| 05_estimate_with_visuals.xlsx | Table plus an image, a chart, and a text box (the visual-content gap: cells read, visuals not) |
| 06_formulas_not_calculated.xlsx | Formulas with no cached value (written by openpyxl, never opened in Excel) |
| 07_macro_enabled.xlsm | Macro-enabled extension (macros are never run) |
| 08_legacy_bordereau.xls | Old binary .xls: not profiled, read whole by the built-in reader |
| 09_payments.csv | CSV, read by the built-in CSV reader |
| 10_password_protected.xlsx | Encrypted workbook: kept, reported as encrypted |

Expected output is declared next to each file, by hand. Workbooks are written
with xlsxwriter, which stores cached formula results (openpyxl can't).

Run (from the adp-sample-generators folder):
    uv run --with xlsxwriter --with openpyxl --with xlwt --with msoffcrypto-tool \\
        python generators/generate_sample_workbooks.py

Outputs:
    excel-workbook-processing/sample_data/landing/...   (gitignored)
    excel-workbook-processing/sample_data/expected_output.json
"""

from __future__ import annotations

import io
import json
import shutil
import struct
import zlib
from datetime import datetime
from pathlib import Path

import openpyxl
import xlsxwriter
import xlwt
from msoffcrypto.format.ooxml import OOXMLFile

from _repo import REPO  # noqa: E402
OUT = REPO / "excel-workbook-processing" / "sample_data"
LANDING = OUT / "landing"
CLAIM = "CLM-2026-05101"

FILES: dict[str, bytes] = {}
EXPECTED: dict[str, dict] = {}


def region(sheet, address, kind, header_row, data_rows=None, header=None, no_cache=(), reader=None):
    """One expected region. ``data_rows`` is how many rows the reader returns for it."""
    r = {"sheet": sheet, "address": address, "kind": kind, "header_row": header_row,
         "read_with_reader": kind != "text_block" if reader is None else reader,
         "formulas_without_cache": sorted(no_cache)}
    if header is not None:
        r["header"] = header
    if data_rows is not None:
        r["data_rows"] = data_rows
    return r


def expect(name, data, *, sheets=None, regions=(), markdown_sheets=(), error=None, read="regions",
           whole_sheet_rows=None, checks=None):
    FILES[name] = data
    EXPECTED[name] = {
        "error": error,
        "read": read,  # "regions" (profiled), "whole_sheets" (.xls), "csv", or "none"
        "sheets": sheets or [],
        "regions": list(regions),
        "markdown_sheets": list(markdown_sheets),
        "whole_sheet_rows": whole_sheet_rows or {},
        # Exact values, as read back from the VARIANT row: VARIANT stores decimals without
        # trailing zeros, so the reader's decimal(22,2) 185.00 reads back as "185" (same number).
        "checks": checks or [],
    }


def xlsx(build, **opts) -> bytes:
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, **opts})
    build(wb)
    wb.close()
    return buf.getvalue()


def tiny_png() -> bytes:
    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))
    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(b"\x00\xc8\x20\x20")) + chunk(b"IEND", b"")


# --------------------------------------------------------------------------- 01 clean table


def b01(wb):
    ws = wb.add_worksheet("Ledger")
    money = wb.add_format({"num_format": "#,##0.00"})
    ws.write_row(0, 0, ["Posted", "Account", "Description", "Amount"])
    rows = [("2026-03-03", "Reserve", "Initial reserve", 2500.00),
            ("2026-03-12", "Payment", "Rental car", -380.00),
            ("2026-03-18", "Payment", "Ridgeview Auto Body", -1109.05),
            ("2026-03-18", "Payment", "Towing", -185.00)]
    for i, row in enumerate(rows, 1):
        ws.write_row(i, 0, row[:3])
        ws.write_number(i, 3, row[3], money)
    ws.write(5, 2, "Balance")
    ws.write_formula(5, 3, "=SUM(D2:D5)", money, 825.95)


expect("01_clean_ledger.xlsx", xlsx(b01),
       sheets=[{"name": "Ledger", "state": "visible"}],
       regions=[region("Ledger", "A1:D6", "table", True, data_rows=5, header=["Posted", "Account", "Description", "Amount"])],
       checks=[{"address": "Ledger!A1:D6", "column": "Amount", "row_where": {"Description": "Balance"}, "value": "825.95"}])

# --------------------------------------------------------------------------- 02 data islands


def b02(wb):
    ws = wb.add_worksheet("Claim Summary")
    ws.merge_range("A1:E1", f"Claim {CLAIM} summary", wb.add_format({"bold": True}))
    ws.write("A2", "Prepared 2026-03-20 by D. Whitlock")
    ws.write_row("A4", ["Line", "Item", "Amount"])
    for i, row in enumerate([(1, "Rear bumper cover", 612.40), (2, "Tail lamp, LH", 389.15), (3, "Refinish", 405.00)]):
        ws.write_row(4 + i, 0, row)
    ws.write_row("G4", ["Payee", "Paid"])
    ws.write_row("G5", ["Ridgeview Auto Body", 1109.05])
    ws.write_row("G6", ["Ridgeview Towing", 185.00])
    ws.write_row("A10", ["Party", "Role"])
    ws.write_row("A11", ["Marcus Okonjo", "Claimant"])
    ws.write_row("A12", ["Keystone Mutual", "Adverse carrier"])
    lk = wb.add_worksheet("Lookup")
    lk.write_row(0, 0, ["code", "label"])
    lk.write_row(1, 0, ["OPEN", "Open"])
    lk.write_row(2, 0, ["SUBRO", "In subrogation"])
    lk.hide()


expect("02_claim_summary_islands.xlsx", xlsx(b02),
       sheets=[{"name": "Claim Summary", "state": "visible"}, {"name": "Lookup", "state": "hidden"}],
       regions=[region("Claim Summary", "A1:E2", "text_block", False),
                region("Claim Summary", "A4:C7", "table", True, data_rows=3, header=["Line", "Item", "Amount"]),
                region("Claim Summary", "G4:H6", "table", True, data_rows=2, header=["Payee", "Paid"]),
                region("Claim Summary", "A10:B12", "table", True, data_rows=2, header=["Party", "Role"]),
                region("Lookup", "A1:B3", "table", True, data_rows=2, header=["code", "label"])],
       checks=[{"address": "Claim Summary!G4:H6", "column": "Paid", "row_where": {"Payee": "Ridgeview Towing"}, "value": "185"},
               {"address": "Claim Summary!A4:C7", "column": "Amount", "row_where": {"Item": "Tail lamp, LH"}, "value": "389.15"}])

# --------------------------------------------------------------------------- 03 irregular form


def b03(wb):
    ws = wb.add_worksheet("Intake")
    d = wb.add_format({"num_format": "yyyy-mm-dd"})
    ws.write("A1", "First Notice of Loss - intake form", wb.add_format({"bold": True}))
    labels = ["Claim number:", "Policy number:", "Date of loss:", "Reported by:", "Estimated damage:"]
    ws.write_column("A3", labels)
    ws.write("B3", CLAIM)
    ws.write("B4", "SRC-AU-883120")
    ws.write_datetime("B5", datetime(2026, 3, 2), d)
    ws.write("B6", "Marcus Okonjo")
    ws.write_number("B7", 1609.05)
    ws.write_column("D3", ["Vehicle:", "VIN:", "Drivable:"])
    ws.write("E3", "2023 Subaru Outback Premium")
    ws.write("E4", "4S4BTGPD0P3100001")
    ws.write_boolean("E5", True)
    ws.write("A10", "Notes")
    ws.write("A11", "Rear-ended at a red light on Route 9; police report on file.")


expect("03_claim_intake_form.xlsx", xlsx(b03),
       sheets=[{"name": "Intake", "state": "visible"}],
       regions=[region("Intake", "A1:A1", "text_block", False),
                region("Intake", "A3:B7", "key_value", False, data_rows=5),
                region("Intake", "D3:E5", "key_value", False, data_rows=3),
                region("Intake", "A10:A11", "text_block", False)],
       markdown_sheets=["Intake"])

# --------------------------------------------------------------------------- 04 financial model + assumptions


def b04(wb):
    ws = wb.add_worksheet("Model")
    pct = wb.add_format({"num_format": "0.0%"})
    ws.write_row(0, 0, ["Metric", "FY2024", "FY2025", "FY2026E"])
    ws.write_row(1, 0, ["Gross written premium", 1200.0, 1310.5, 1405.0])
    ws.write_row(2, 0, ["Net earned premium", 1105.0, 1212.0, 1300.0])
    ws.write("A4", "Loss ratio")
    for c, v in enumerate([0.62, 0.59, 0.60], 1):
        ws.write_number(3, c, v, pct)
    ws.write("A5", "Combined ratio")
    for c, (loss, expense) in enumerate([(0.62, 0.28), (0.59, 0.27), (0.60, 0.27)], 1):
        col = "BCD"[c - 1]
        ws.write_formula(4, c, f"={col}4+{expense}", pct, loss + expense)  # cached result stored
    ws.write_column("G1", ["Growth assumption:", "Cat load:", "Reviewed by:"])
    ws.write("H1", 0.07)
    ws.write("H2", 0.035)
    ws.write("H3", "P. Raman")


expect("04_underwriting_model.xlsx", xlsx(b04),
       sheets=[{"name": "Model", "state": "visible"}],
       regions=[region("Model", "A1:D5", "financial_model", True, data_rows=4, header=["Metric", "FY2024", "FY2025", "FY2026E"]),
                region("Model", "G1:H3", "key_value", False, data_rows=3)],
       markdown_sheets=["Model"],
       checks=[{"address": "Model!A1:D5", "column": "FY2025", "row_where": {"Metric": "Gross written premium"}, "value": "1310.5"}])

# --------------------------------------------------------------------------- 05 visuals (gap)


def b05(wb):
    ws = wb.add_worksheet("Estimate")
    ws.write_row(0, 0, ["Part", "Cost"])
    for i, (p, c) in enumerate([("Rear bumper cover", 612.40), ("Tail lamp, LH", 389.15), ("Refinish", 405.00)], 1):
        ws.write_row(i, 0, [p, c])
    ws.insert_image("E2", "damage.png", {"image_data": io.BytesIO(tiny_png()), "x_scale": 80, "y_scale": 50})
    ch = wb.add_chart({"type": "column"})
    ch.add_series({"name": "Cost", "categories": "=Estimate!$A$2:$A$4", "values": "=Estimate!$B$2:$B$4"})
    ch.set_title({"name": "Repair cost by part"})
    ws.insert_chart("E12", ch)
    ws.insert_textbox("A7", "Adjuster note: tail lamp is aftermarket.")


expect("05_estimate_with_visuals.xlsx", xlsx(b05),
       sheets=[{"name": "Estimate", "state": "visible"}],
       regions=[region("Estimate", "A1:B4", "table", True, data_rows=3, header=["Part", "Cost"])],
       checks=[{"address": "Estimate!A1:B4", "column": "Cost", "row_where": {"Part": "Refinish"}, "value": "405"}])

# --------------------------------------------------------------------------- 06 formulas without cached values


wb06 = openpyxl.Workbook()
ws06 = wb06.active
ws06.title = "Reserve Calc"
ws06.append(["Component", "Amount"])
ws06.append(["Indemnity", 1609.05])
ws06.append(["Expense", 240.0])
ws06.append(["Total reserve", "=SUM(B2:B3)"])
buf06 = io.BytesIO()
wb06.save(buf06)
expect("06_formulas_not_calculated.xlsx", buf06.getvalue(),
       sheets=[{"name": "Reserve Calc", "state": "visible"}],
       regions=[region("Reserve Calc", "A1:B4", "table", True, data_rows=3, header=["Component", "Amount"], no_cache=["B4"])],
       checks=[{"address": "Reserve Calc!A1:B4", "column": "Amount", "row_where": {"Component": "Total reserve"}, "value": ""}])

# --------------------------------------------------------------------------- 07 .xlsm


def b07(wb):
    ws = wb.add_worksheet("Bordereau")
    ws.write_row(0, 0, ["Claim", "Status", "Incurred"])
    ws.write_row(1, 0, [CLAIM, "Open", 1609.05])
    ws.write_row(2, 0, ["CLM-2026-05188", "Closed", 820.00])


expect("07_macro_enabled.xlsm", xlsx(b07),
       sheets=[{"name": "Bordereau", "state": "visible"}],
       regions=[region("Bordereau", "A1:C3", "table", True, data_rows=2, header=["Claim", "Status", "Incurred"])])

# --------------------------------------------------------------------------- 08 legacy .xls


xls = xlwt.Workbook()
s08 = xls.add_sheet("Bordereau Q1")
for c, v in enumerate(["Claim", "Status", "Incurred"]):
    s08.write(0, c, v)
for r, row in enumerate([(CLAIM, "Open", 1609.05), ("CLM-2026-05188", "Closed", 820.0), ("CLM-2026-05230", "Open", 4410.5)], 1):
    for c, v in enumerate(row):
        s08.write(r, c, v)
buf08 = io.BytesIO()
xls.save(buf08)
expect("08_legacy_bordereau.xls", buf08.getvalue(), read="whole_sheets",
       whole_sheet_rows={"Bordereau Q1": 3})

# --------------------------------------------------------------------------- 09 CSV


expect("09_payments.csv",
       (f"payment_id,claim,payee,amount\nP-1001,{CLAIM},Ridgeview Auto Body,1109.05\n"
        f"P-1002,{CLAIM},Ridgeview Towing,185.00\nP-1003,{CLAIM},Enterprise Rental,380.00\n").encode(),
       read="csv", whole_sheet_rows={"csv": 3})

# --------------------------------------------------------------------------- 10 encrypted


plain = io.BytesIO(xlsx(lambda wb: wb.add_worksheet("Confidential").write(0, 0, "SIU findings")))
enc = io.BytesIO()
OOXMLFile(plain).encrypt("not-a-real-password", enc)
expect("10_password_protected.xlsx", enc.getvalue(), error="encrypted", read="none")


def main() -> None:
    if LANDING.exists():
        shutil.rmtree(LANDING)
    LANDING.mkdir(parents=True)
    for name, data in FILES.items():
        (LANDING / name).write_bytes(data)
    (OUT / "expected_output.json").write_text(json.dumps(EXPECTED, indent=2) + "\n")
    print(f"wrote {len(FILES)} workbooks to {LANDING.relative_to(REPO)} and expected_output.json "
          f"({sum(len(v['regions']) for v in EXPECTED.values())} expected regions)")


if __name__ == "__main__":
    main()
