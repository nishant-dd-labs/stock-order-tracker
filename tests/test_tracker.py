"""Recalculates the workbook in LibreOffice and compares it with tests/oracle.py.

Needs LibreOffice, openpyxl and xlsxwriter. It checks the formulas, not how Excel behaves
while someone types: see "Where it has been run" in the README.
"""

import datetime as dt
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT / "tools"), str(ROOT / "tests")]
import build_tracker  # noqa: E402
import oracle  # noqa: E402
import sample_data  # noqa: E402

DAY = dt.date(2026, 12, 28)
ORDERS, BUYS = sample_data.orders(), sample_data.purchases()
NEW_ORDER = ["SO-2074", DAY, "Penrose Commuter Club", "BRK-02", 12, dt.date(2027, 1, 4), "Open"]
NEW_BUY = ["PO-308", DAY, "BRK-02", 50, dt.date(2027, 1, 6), None]
RECEIVED = [*NEW_BUY[:5], dt.date(2026, 12, 28)]
SHIPPED = [*NEW_ORDER[:6], "Shipped"]


def bulk(count):
    """Items that all need something, with a very long name and a repeated SKU among them."""
    items = [(f"X-{n:03}", "Extra long item name " * 6 if n == 3 else f"Item {n}", "Supplier",
              n % 4, 5, 10, 1.5) for n in range(count)]
    items.append(items[0])
    orders = [[f"O-{n}", DAY, "Customer", f"X-{n:03}", 9, DAY - dt.timedelta(days=n + 1), "Open"]
              for n in range(12)]
    orders.append(["O-X", DAY, "Customer", "NOT-THERE", 1, DAY, "Open"])
    orders.append(["O-S", DAY, "Customer", "X-020", 50, DAY, "Shipped"])
    return items, orders, []


SCENARIOS = {
    "sample": (sample_data.ITEMS, ORDERS, BUYS),
    "order_added": (sample_data.ITEMS, [*ORDERS, NEW_ORDER], BUYS),
    "purchase_added": (sample_data.ITEMS, [*ORDERS, NEW_ORDER], [*BUYS, NEW_BUY]),
    "received_and_shipped": (sample_data.ITEMS, [*ORDERS, SHIPPED], [*BUYS, RECEIVED]),
    "all_fine": ([("A", "Only item", "S", 50, 5, 10, 2.0)], [], []),
    "many_problems": bulk(30),
}
SENTENCES = {
    "sample": "3 items to reorder, 1 short, 2 orders late.",
    "order_added": "4 items to reorder, 1 short, 2 orders late.",
    "purchase_added": "3 items to reorder, 1 short, 2 orders late.",
    "received_and_shipped": "3 items to reorder, 1 short, 2 orders late.",
    "all_fine": "Nothing to reorder and no late orders.",
    "empty": "Add your items on the Stock tab to start.",
}

RECALCULATE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry"
  xmlns:xs="http://www.w3.org/2001/XMLSchema"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load">
<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>"""


@pytest.fixture(scope="session")
def books(tmp_path_factory):
    folder = tmp_path_factory.mktemp("books")
    for name, data in SCENARIOS.items():
        build_tracker.build(folder / f"{name}.xlsx", *data, DAY)
    build_tracker.build(folder / "empty.xlsx", [], [], [], None)
    # LibreOffice shows the stored results of a file unless it is told to calculate them.
    settings = folder / "profile/user/registrymodifications.xcu"
    settings.parent.mkdir(parents=True)
    settings.write_text(RECALCULATE)
    out = folder / "out"
    subprocess.run(["soffice", f"-env:UserInstallation=file://{folder}/profile", "--headless",
                    "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out),
                    *map(str, sorted(folder.glob("*.xlsx")))],
                   check=True, timeout=110, capture_output=True)
    return {path.stem: openpyxl.load_workbook(path, data_only=True) for path in out.iterdir()}


def table(sheet, count):
    names = [cell.value for cell in sheet[4]]
    return [dict(zip(names, (cell.value for cell in row)))
            for row in sheet.iter_rows(min_row=5, max_row=4 + count)]


@pytest.mark.parametrize("name", SCENARIOS)
def test_stock_tab(books, name):
    items, orders, buys = SCENARIOS[name]
    stock, _, _ = oracle.calculate(items, orders, buys, DAY)
    fields = {"Received": "received", "Shipped": "shipped", "On hand": "on_hand",
              "Reserved": "reserved", "Available": "available", "On the way": "incoming",
              "Status": "status", "Order now": "order"}
    for got, want in zip(table(books[name]["Stock"], len(items)), stock, strict=True):
        assert {key: got[key] for key in fields} == {k: want[v] for k, v in fields.items()}, want


@pytest.mark.parametrize("name", SCENARIOS)
def test_dashboard(books, name):
    items, orders, buys = SCENARIOS[name]
    stock, alerts, late = oracle.calculate(items, orders, buys, DAY)
    sheet = books[name]["Dashboard"]
    rows = [[cell.value or "" if not isinstance(cell.value, (int, float)) else cell.value
             for cell in row] for row in sheet["B8:H17"]]
    want = [[a["item"], a["status"], a["available"], a["level"], a["incoming"], a["order"],
             a["supplier"]] for a in alerts[:10]]
    if want:
        assert rows[:len(want)] == want
        assert all(row == [""] * 7 for row in rows[len(want):])
    else:
        assert rows[0][0].startswith("None.")
    extra = len(alerts) - 10
    assert (sheet["B18"].value or "") == (f"{extra} more on the Stock tab" if extra > 0 else "")
    assert [row[0].value for row in sheet["C22:C27"] if row[0].value] == [o[0] for o in late[:6]]
    assert [row[0].value for row in sheet["E22:E27"] if row[0].value] == [
        (DAY - o[5]).days for o in late[:6]]
    assert sheet["K8"].value == pytest.approx(sum(row["value"] for row in stock))
    if name in SENTENCES:
        assert sheet["B4"].value == SENTENCES[name]


def test_empty_workbook_shows_no_errors(books):
    assert books["empty"]["Dashboard"]["B4"].value == SENTENCES["empty"]


@pytest.mark.parametrize("name", [*SCENARIOS, "empty"])
def test_no_error_values(books, name):
    for sheet in books[name]:
        for row in sheet.iter_rows(values_only=True):
            assert not [v for v in row if isinstance(v, str) and v.startswith("#")], sheet.title


def test_check_columns(books):
    orders = {row["Order no"]: row["Check"] for row in table(books["many_problems"]["Orders"], 14)}
    assert orders["O-0"] == "Late by 1 day" and orders["O-3"] == "Late by 4 days"
    assert orders["O-X"] == "SKU is not on the Stock tab"
    sample = {row["SKU"]: row["Check"] for row in table(books["sample"]["Orders"], len(ORDERS))}
    assert sample["CST-11"] == "Not enough stock"
    buys = {row["PO no"]: row["Check"] for row in table(books["sample"]["Purchases"], len(BUYS))}
    assert buys["PO-306"] == "Delivery late by 5 days" and not buys["PO-307"]


def test_weekly_units(books):
    sheet = books["sample"]["Dashboard"]
    for row in sheet["O8:P15"]:
        start = row[0].value.date()
        want = sum(o[4] for o in ORDERS
                   if start <= o[1] < start + dt.timedelta(days=7) and o[6] != "Cancelled")
        assert row[1].value == want
