"""Runs the macros in LibreOffice and compares them with a separate calculation in Python.

Needs LibreOffice with its Python bridge (python3-uno), openpyxl, xlsxwriter and oletools.
This does not replace a run in Excel: see "Where it has been run" in the README.
"""

import datetime as dt
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest
import xlsxwriter
from oletools.olevba import VBA_Parser

ROOT = Path(__file__).resolve().parent.parent
BOOKS = ROOT / "workbooks"
sys.path.insert(0, str(ROOT / "tools"))
import make_sample  # noqa: E402

HEADERS = make_sample.HEADERS


def run(source, macro, target, times=1, *flags):
    subprocess.run(
        ["/usr/bin/python3", str(ROOT / "tests/run_macro.py"), str(source), macro, str(target),
         str(times), *flags], check=True, timeout=120)
    return openpyxl.load_workbook(target, data_only=True)


def rows_of(sheet, width):
    rows = [row[:width] for row in sheet.iter_rows(min_row=2, values_only=True)]
    return [row for row in rows if any(value not in (None, "") for value in row)]


def as_number(value):
    if isinstance(value, str):
        text = value.strip().replace("$", "").replace(",", "")
        return float(text) if re.fullmatch(r"-?\d+(\.\d+)?", text) else None
    return value


def expected(months):
    """The same rules as the macro, written separately and without looking at row order."""
    merged, checks, seen = [], [], set()
    for number, (tab, rows) in enumerate(months.items(), start=1):
        for position, row in enumerate(rows, start=2):
            if row is None:
                continue
            order, date, customer, product, qty, price, amount = row
            amount = as_number(amount)
            good = (order and order not in seen and isinstance(date, dt.date)
                    and date.month == number and customer and product and qty > 0
                    and amount is not None and abs(qty * price - amount) < 0.005)
            if good:
                seen.add(order)
                merged.append((tab, order, date, customer, product, qty, price, amount))
            else:
                checks.append((tab, position, order))
    return merged, checks


@pytest.fixture(scope="module")
def after(tmp_path_factory):
    target = tmp_path_factory.mktemp("after") / "out.xlsx"
    return run(BOOKS / "after.xlsm", "modMerge.MergeMonths", target, 2)


def test_workbook_holds_the_code_in_src():
    for name, module in (("before", "modConsolidate"), ("after", "modMerge")):
        parser = VBA_Parser(str(BOOKS / f"{name}.xlsm"))
        code = {vba.split(".")[0]: text for _, _, vba, text in parser.extract_macros()}[module]
        source = (ROOT / "src" / f"{name}.bas").read_text()
        clean = lambda text: [line for line in text.splitlines()
                              if line.strip() and not line.startswith("Attribute")]
        assert clean(code) == clean(source)


def test_every_row_lands_in_one_list_even_after_a_second_run(after):
    merged, checks = expected(make_sample.build_months())
    got = [(tab, order, date.date(), *rest) for tab, order, date, *rest in rows_of(after["Merged"], 8)]
    assert got == merged
    assert [row[:1] + row[3:4] for row in rows_of(after["Check"], 10)] == [
        (tab, order) for tab, _, order in checks]
    assert all(row[2] for row in rows_of(after["Check"], 10)), "every row has a reason"
    assert (len(merged), len(checks)) == (3827, 17)


def test_summary_adds_up(after):
    start = after["Start"]
    assert start["B4"].value == "3,827 of 3,844 rows merged. 17 rows need a check."
    table = [[cell.value for cell in row] for row in start["B10:F22"]]
    assert [row[0] for row in table] == [*make_sample.TABS, "Total"]
    for column in (1, 2, 3, 4):
        assert table[-1][column] == pytest.approx(sum(row[column] for row in table[:-1]))
    merged, _ = expected(make_sample.build_months())
    assert table[-1][4] == pytest.approx(sum(row[-1] for row in merged))


def test_monthly_tabs_are_not_changed(after):
    original = openpyxl.load_workbook(BOOKS / "after.xlsm", data_only=True)
    for tab in make_sample.TABS:
        assert ([row for row in after[tab].iter_rows(values_only=True)]
                == [row for row in original[tab].iter_rows(values_only=True)]), tab


def test_old_macro_loses_rows_without_saying_so(tmp_path):
    """With the 64-bit fault stubbed out, the other faults still give a wrong list."""
    once = rows_of(run(BOOKS / "before.xlsm", "modConsolidate.Consolidate", tmp_path / "1.xlsx",
                       1, "--stub-api")["All months"], 7)
    twice = rows_of(run(BOOKS / "before.xlsm", "modConsolidate.Consolidate", tmp_path / "2.xlsx",
                        2, "--stub-api")["All months"], 7)
    months = make_sample.build_months()
    orders = [row[0] for row in once]
    assert not {row[0] for row in months["Sept"][3:]} & set(orders), "September is missing"
    assert months["Nov"][-1][0] not in orders and months["Dec"][-1][0] not in orders
    assert orders.count("WO-10001") == 2, "January rows were copied in September's place"
    assert len(once) == 3749
    assert len(twice) > 2 * len(once) - 10, "a second run adds everything again"


def make_book(path, tabs):
    """A small workbook with the repaired macro in it. tabs = {name: rows including headers}."""
    vba = path.with_suffix(".bin")
    with zipfile.ZipFile(BOOKS / "after.xlsm") as archive:
        vba.write_bytes(archive.read("xl/vbaProject.bin"))
    book = xlsxwriter.Workbook(str(path))
    book.add_vba_project(str(vba))
    book.set_vba_name("ThisWorkbook")
    date = book.add_format({"num_format": "yyyy-mm-dd"})
    for number, (name, rows) in enumerate({"Start": [], "Merged": [], "Check": [], **tabs}.items(), 1):
        sheet = book.add_worksheet(name)
        sheet.set_vba_name(f"Sheet{number}")
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if isinstance(value, dt.date):
                    sheet.write_datetime(r, c, dt.datetime.combine(value, dt.time()), date)
                elif isinstance(value, str):
                    sheet.write_string(r, c, value)
                elif value is not None:
                    sheet.write_number(r, c, value)
    book.close()


def test_awkward_workbook(tmp_path):
    jan, feb = dt.date(2025, 1, 5), dt.date(2025, 2, 5)
    make_book(tmp_path / "in.xlsm", {
        # A title above the table, other names for two columns, columns in another order
        "January 2025": [
            ["Orders for January"], [],
            ["Customer", "Product", "Order number", "Date", "Quantity", "Unit price", "Total"],
            ["Fennel Road Deli", "Decaf", "00123", jan, 2, 10, 20],
            ["=1+1", "Decaf", "124", "2025-01-06", 1, "$1,250.00", " 1,250.00 "],
            ["O'Brien & Sons", "Decaf", "00123", jan, 2, 10, 20],
            ["Zephyr Gym", "Decaf", "125", jan, 1, "1.250,00", 1250],
            ["Zephyr Gym", "Decaf", "126", "2025-02-30", 1, 5, 5],
            ["Zephyr Gym", "Decaf", "127", 20250105, 1, 5, 5],
        ],
        "Feb": [HEADERS, ["200", feb, "A", "B", 1, 2, 2]],
        "Mar": [HEADERS],
        "It's a note": [["Call the printer"]],
        "Apr": [HEADERS[:-1], ["300", dt.date(2025, 4, 1), "A", "B", 1, 2]],
    })
    book = run(tmp_path / "in.xlsm", "modMerge.MergeMonths", tmp_path / "out.xlsx")
    merged, checks = rows_of(book["Merged"], 8), rows_of(book["Check"], 10)
    assert [row[1] for row in merged] == ["00123", "124", "200"]
    assert merged[1][3] == "=1+1" and merged[1][6:] == (1250, 1250)
    assert [row[2] for row in checks] == [
        "Order number is already on January 2025 row 4",
        'Unit price "1.250,00" is not a number',
        'Date "2025-02-30" doesn\'t exist',
        'Date "20250105" is a number, not a date',
    ]
    start = [[cell.value for cell in row] for row in book["Start"]["B10:F15"]]
    assert start[2][:4] == ["Mar", 0, 0, 0]
    assert start[3][1].startswith("Not merged: no column named")
    assert start[4][1] == 'Not merged: no column named "Amount"'
    assert start[5][:4] == ["Total", 7, 3, 4]
    assert book["Start"]["B4"].value == (
        "3 of 7 rows merged. 4 rows need a check. 2 tabs were not merged.")
