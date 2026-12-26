"""Build the sample workbooks: twelve monthly tabs of invented orders, with planted faults.

    python tools/make_sample.py [--vba-before before.bin --vba-after after.bin] --out workbooks

The rows come from a fixed seed, so every run gives the same orders. Without the two VBA
project files the script writes .xlsx workbooks, and the modules in src/ are imported by hand.
"""

import argparse
import calendar
import datetime as dt
import random
from pathlib import Path

import xlsxwriter

import theme

YEAR = 2025
HEADERS = ["Order no", "Date", "Customer", "Product", "Qty", "Unit price", "Amount"]
TABS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sept", "Oct", "Nov", "Dec"]
ROWS = [214, 198, 241, 226, 263, 278, 251, 239, 287, 342, 612, 688]

PRODUCTS = [
    ("House blend, 1 kg", 18.50), ("House blend, 5 kg", 84.00), ("Espresso, 1 kg", 21.00),
    ("Espresso, 5 kg", 96.50), ("Decaf, 1 kg", 22.75), ("Filter roast, 1 kg", 19.25),
    ("Single origin, 250 g", 9.80), ("Cold brew bags, box of 24", 38.40),
    ("Paper filters, 1,000", 14.60), ("Descaler, 1 L", 11.25),
]
CUSTOMERS = [
    "Larkspur Street Kitchen", "Halden & Rowe Bakery", "The Copper Spoon", "Pinecrest Lodge",
    "Marlow Office Services", "Quayside Bookshop", "Tern Island Ferries", "Oakhurst Dental",
    "Bramble & Fig", "Northlight Studios", "Saltmarsh Bistro", "Fennel Road Deli",
    "Wickham Community Centre", "Greyfriars Hotel", "Juniper Coworking", "Old Mill Garden Centre",
    "Harrow Lane Primary School, Staff Room and Parents' Association", "Zephyr Gym",
]


def build_months():
    """Return {tab: rows}. A row is a list in HEADERS order, and None is an empty line."""
    rng = random.Random(20250101)
    months, number = {}, 10001
    for month, (tab, count) in enumerate(zip(TABS, ROWS), start=1):
        days = sorted(rng.randint(1, calendar.monthrange(YEAR, month)[1]) for _ in range(count))
        rows = []
        for day in days:
            product, price = rng.choice(PRODUCTS)
            qty = rng.choice([1, 2, 2, 3, 4, 5, 6, 8, 10, 12, 15, 20, 24, 36])
            rows.append([f"WO-{number}", dt.date(YEAR, month, day), rng.choice(CUSTOMERS),
                         product, qty, price, round(qty * price, 2)])
            number += 1
        months[tab] = rows
    plant_faults(months)
    return months


def plant_faults(months):
    """Change single cells the way people do by hand. Row numbers are list positions."""
    order, date, customer, _, qty, price, amount = range(7)

    # Rows that should end up on the Check tab
    months["Feb"][57][customer] = None
    months["Mar"][30][date] = "03/04/2025"
    months["Apr"][0:0] = [list(months["Mar"][-2]), list(months["Mar"][-1])]
    months["May"][120][qty] = months["May"][120][qty] + 10
    months["Jun"][277][date] = dt.date(YEAR, 7, 2)
    months["Jul"][64][qty], months["Jul"][64][amount] = -2, -2 * months["Jul"][64][price]
    months["Aug"][101][amount] = None
    months["Sept"][0:0] = [list(row) for row in months["Aug"][-3:]]
    months["Oct"][208][amount] = "tbc"
    months["Nov"][533][amount] = round(months["Nov"][533][amount] * 10, 2)
    months["Nov"][560][date] = "11/12/2025"
    months["Dec"][12][order] = None
    months["Dec"][340][customer + 1] = None
    months["Dec"][687][date] = dt.date(YEAR + 1, 1, 2)

    # Numbers stored as text that can only be read one way: merged as numbers
    for tab, positions in {"Mar": (88, 151), "Jul": (12, 200), "Oct": (40, 41, 42)}.items():
        for i in positions:
            months[tab][i][amount] = f"{months[tab][i][amount]:,.2f}"
    for i in (505, 611):
        months["Nov"][i][amount] = f"${months['Nov'][i][amount]:,.2f}"

    # Empty lines
    months["Mar"].insert(100, None)
    months["Nov"][300:300] = [None, None]


def write_workbook(path, months, vba=None, repaired=True):
    book = xlsxwriter.Workbook(str(path))
    book.set_size(2400, 1400)
    book.formats[0].set_font_name(theme.FONT)
    book.formats[0].set_font_size(theme.BODY)
    if vba:
        book.add_vba_project(str(vba))
        book.set_vba_name("ThisWorkbook")

    def fmt(**props):
        return book.add_format({"font_name": theme.FONT, "font_size": theme.BODY,
                                "font_color": theme.INK, "valign": "vcenter", **props})

    head = {"bold": True, "font_color": theme.SURFACE, "bg_color": theme.ACCENT}
    formats = {
        "title": fmt(bold=True, font_size=theme.TITLE, font_color=theme.ACCENT),
        "result": fmt(font_size=theme.SECTION),
        "note": fmt(font_color=theme.MUTED),
        "head": fmt(**head), "head_right": fmt(align="right", **head),
        "head_after": fmt(indent=1, **head),
        "text": fmt(bottom=1, bottom_color=theme.RULE),
        "count": fmt(bottom=1, bottom_color=theme.RULE, num_format="#,##0", align="right"),
        "money": fmt(bottom=1, bottom_color=theme.RULE, num_format="#,##0.00", align="right"),
        "date": fmt(num_format="yyyy-mm-dd", align="left"), "plain": fmt(),
        "qty": fmt(num_format="#,##0"), "price": fmt(num_format="#,##0.00"),
    }

    start = book.add_worksheet("Start")
    sheets = [start]
    if repaired:
        sheets.append(write_list_tab(
            book, "Merged", ["Tab", *HEADERS], [8, 12, 12, 40, 27, 8, 11, 12], 5, formats))
        sheets.append(write_list_tab(
            book, "Check", ["Tab", "Row", "Reason", *HEADERS],
            [8, 7, 60, 11, 12, 31, 26, 7, 10, 11], 7, formats))
    else:
        sheets.append(write_list_tab(
            book, "All months", HEADERS, [12, 12, 40, 27, 8, 11, 12], 4, formats))
    for tab, rows in months.items():
        sheets.append(write_month(book, tab, rows, formats))
    write_start(start, formats, repaired, bool(vba))

    if vba:
        for number, sheet in enumerate(sheets, start=1):
            sheet.set_vba_name(f"Sheet{number}")
    for sheet in sheets:
        sheet.set_zoom(120)
    start.activate()
    book.close()


def write_start(sheet, formats, repaired, has_macro):
    sheet.hide_gridlines(2)
    sheet.set_column("A:A", 3)
    sheet.set_column("B:B", 14)
    sheet.set_column("C:E", 12)
    sheet.set_column("F:F", 17)
    sheet.set_row(1, 30)
    sheet.set_row(3, 24)
    sheet.write("B2", f"Wholesale orders {YEAR}", formats["title"])
    button = {"width": 190, "height": 34, "x_offset": 0, "y_offset": 2}
    if not repaired:
        sheet.write("B4", "Twelve monthly tabs into one list, \"All months\".", formats["result"])
        if has_macro:
            sheet.insert_button("B6", {**button, "macro": "Consolidate", "caption": "Consolidate"})
        return
    sheet.write("B4", "Not merged yet. The button builds the Merged and Check tabs.",
                formats["result"])
    if has_macro:
        sheet.insert_button(
            "B6", {**button, "macro": "MergeMonths", "caption": "Merge the months"})
    for col, name in enumerate(["Tab", "Rows", "Merged", "To check", "Amount merged"], start=1):
        sheet.write(8, col, name, formats["head_right" if col > 1 else "head"])
    for row in range(9, 9 + len(TABS) + 1):
        sheet.write_blank(row, 1, None, formats["text"])
        for col in (2, 3, 4):
            sheet.write_blank(row, col, None, formats["count"])
        sheet.write_blank(row, 5, None, formats["money"])


def write_list_tab(book, name, headers, widths, first_right, formats):
    sheet = book.add_worksheet(name)
    for col, (header, width) in enumerate(zip(headers, widths)):
        right = col >= first_right or header == "Row"
        sheet.set_column(col, col, width)
        style = "head_right" if right else "head_after" if header == "Reason" else "head"
        sheet.write(0, col, header, formats[style])
    sheet.freeze_panes(1, 0)
    return sheet


def write_month(book, tab, rows, formats):
    sheet = book.add_worksheet(tab)
    headers, widths = list(HEADERS), [12, 12, 40, 27, 8, 11, 12]
    # In August someone added a column in the middle.
    extra = 4 if tab == "Aug" else None
    if extra is not None:
        headers.insert(extra, "Rep")
        widths.insert(extra, 8)
    for col, (header, width) in enumerate(zip(headers, widths)):
        right = header in ("Qty", "Unit price", "Amount")
        sheet.set_column(col, col, width)
        sheet.write(0, col, header, formats["head_right" if right else "head"])
    styles = ["plain", "date", "plain", "plain", "qty", "price", "price"]
    for r, row in enumerate(rows, start=1):
        if row is None:
            continue
        cells, cell_styles = list(row), list(styles)
        if extra is not None:
            cells.insert(extra, "AM" if r % 3 else "JK")
            cell_styles.insert(extra, "plain")
        for col, (value, style) in enumerate(zip(cells, cell_styles)):
            if value is None:
                continue
            if isinstance(value, dt.date):
                sheet.write_datetime(r, col, dt.datetime.combine(value, dt.time()), formats[style])
            elif isinstance(value, str):
                sheet.write_string(r, col, value, formats[style])
            else:
                sheet.write_number(r, col, value, formats[style])
    sheet.freeze_panes(1, 0)
    return sheet


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--out", type=Path, default=Path("workbooks"))
    parser.add_argument("--vba-before", type=Path)
    parser.add_argument("--vba-after", type=Path)
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    months = build_months()
    for name, vba, repaired in (
        ("before", args.vba_before, False), ("after", args.vba_after, True),
    ):
        path = args.out / f"{name}{'.xlsm' if vba else '.xlsx'}"
        write_workbook(path, months, vba, repaired)
        print(path)


if __name__ == "__main__":
    main()
