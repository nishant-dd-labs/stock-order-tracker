"""Build stock_order_tracker.xlsx: stock, orders and purchases with alerts and a dashboard.

    python tools/build_tracker.py [--empty] [--out stock_order_tracker.xlsx]

Everything the workbook shows is a live formula. The script only lays it out and fills in the
sample data, so the finished file works without Python, macros or an add-in.
"""

import argparse
import datetime as dt
import re
from pathlib import Path

import xlsxwriter

import sample_data
import theme

HEADER_ROW = 3  # zero-based: the tables start on row 4, below a title and one line of help
ALERT_ROWS = 10
LATE_ROWS = 6
WEEKS = 8
STATUSES = ["Open", "Shipped", "Cancelled"]
PROBLEMS = ["Duplicate SKU", "Count is wrong", "Short", "Reorder"]

STOCK = [
    # header, width, format, formula (None = typed in by the user)
    ("SKU", 10, "text", None),
    ("Item", 27, "text", None),
    ("Supplier", 24, "text", None),
    ("Opening stock", 9, "count", None),
    ("Reorder level", 9, "count", None),
    ("Usual order", 8, "count", None),
    ("Unit cost", 9, "money", None),
    ("Received", 9, "dash", '=SUMIFS(Purchases[Qty],Purchases[SKU],[@SKU],Purchases[Received on],">0")'),
    ("Shipped", 9, "dash", '=SUMIFS(Orders[Qty],Orders[SKU],[@SKU],Orders[Status],"Shipped")'),
    ("On hand", 8, "calc", "=N([@[Opening stock]])+[@Received]-[@Shipped]"),
    ("Reserved", 9, "dash", '=SUMIFS(Orders[Qty],Orders[SKU],[@SKU],Orders[Status],"Open")'),
    ("Available", 9, "calc", "=[@[On hand]]-[@Reserved]"),
    ("On the way", 9, "dash", "=SUMIFS(Purchases[Qty],Purchases[SKU],[@SKU])-[@Received]"),
    ("Status", 16, "text_after",
     '=IF([@SKU]="","",IF(COUNTIF(Stock[SKU],[@SKU])>1,"Duplicate SKU",'
     'IF([@[On hand]]<0,"Count is wrong",IF([@Available]<0,"Short",'
     'IF([@Available]>[@[Reorder level]],"OK",'
     'IF([@Available]+[@[On the way]]>[@[Reorder level]],"On the way","Reorder"))))))'),
    ("Order now", 8, "dash",
     '=IF([@SKU]="",0,IF([@Available]+[@[On the way]]>[@[Reorder level]],0,'
     "MAX(N([@[Usual order]]),[@[Reorder level]]+1-[@Available]-[@[On the way]])))"),
    # Sorts the dashboard list: the kind of problem first, then the position on this tab.
    ("Alert order", 8, "calc",
     '=IF(OR([@Status]="Duplicate SKU",[@Status]="Count is wrong"),1,'
     'IF([@Status]="Short",2,IF([@Status]="Reorder",3,0)))*100000+ROW()'),
]
ORDERS = [
    ("Order no", 11, "text", None),
    ("Ordered on", 12, "date", None),
    ("Customer", 29, "text", None),
    ("SKU", 10, "text", None),
    ("Qty", 8, "count", None),
    ("Due", 13, "date_after", None),
    ("Status", 11, "text", None),
    ("Item", 27, "text",
     '=IF([@SKU]="","",IFERROR(INDEX(Stock[Item],MATCH([@SKU],Stock[SKU],0)),"Unknown SKU"))'),
    ("Check", 24, "text",
     '=IF([@SKU]="","",IF(ISNA(MATCH([@SKU],Stock[SKU],0)),"SKU is not on the Stock tab",'
     'IF([@Status]<>"Open","",IF(AND([@Due]>0,[@Due]<AsOf),"Late by "&(AsOf-[@Due])&IF(AsOf-[@Due]=1," day"," days"),'
     'IF(INDEX(Stock[Available],MATCH([@SKU],Stock[SKU],0))<0,"Not enough stock","")))))'),
    ("Late order", 8, "calc",
     '=IF(AND([@Status]="Open",[@Due]>0,[@Due]<AsOf),[@Due]+ROW()/100000,0)'),
]
PURCHASES = [
    ("PO no", 11, "text", None),
    ("Ordered on", 12, "date", None),
    ("SKU", 10, "text", None),
    ("Qty", 8, "count", None),
    ("Expected", 13, "date_after", None),
    ("Received on", 12, "date", None),
    ("Item", 27, "text",
     '=IF([@SKU]="","",IFERROR(INDEX(Stock[Item],MATCH([@SKU],Stock[SKU],0)),"Unknown SKU"))'),
    ("Check", 26, "text",
     '=IF([@SKU]="","",IF(ISNA(MATCH([@SKU],Stock[SKU],0)),"SKU is not on the Stock tab",'
     'IF(AND([@[Received on]]="",[@Expected]>0,[@Expected]<AsOf),"Delivery late by "&(AsOf-[@Expected])&IF(AsOf-[@Expected]=1," day"," days"),"")))'),
]


def build(path, items, orders, purchases, as_of):
    book = xlsxwriter.Workbook(str(path))
    book.set_calc_mode("auto")
    book.formats[0].set_font_name(theme.FONT)
    book.formats[0].set_font_size(theme.BODY)
    f = make_formats(book)
    dashboard = book.add_worksheet("Dashboard")
    stock = book.add_worksheet("Stock")
    order_tab = book.add_worksheet("Orders")
    purchase_tab = book.add_worksheet("Purchases")
    guide = book.add_worksheet("How it works")

    book.define_name("AsOf", "=Dashboard!$H$2")
    book.define_name("SKUs", "=Stock[SKU]")

    write_table(stock, "Stock", "Stock",
                "Type in the blue columns. Status and Order now follow from Orders and Purchases.",
                STOCK, items, f, freeze_cols=2)
    write_table(order_tab, "Orders", "Customer orders",
                "Add an order on the first empty row. Change Status to Shipped when it leaves.",
                ORDERS, orders, f)
    write_table(purchase_tab, "Purchases", "Purchases from suppliers",
                "Fill in Received on when a delivery arrives. The stock goes up by itself.",
                PURCHASES, purchases, f)

    last = 5000
    add_lists(order_tab, 3, 4, 6, last)
    add_lists(purchase_tab, 2, 3, None, last)
    highlight(stock, 13, f, last)
    for sheet, col in ((order_tab, 8), (purchase_tab, 7)):
        sheet.conditional_format(HEADER_ROW + 1, col, last, col, {
            "type": "text", "criteria": "begins with", "value": "SKU is not", "format": f["bad"]})
        sheet.conditional_format(HEADER_ROW + 1, col, last, col, {
            "type": "text", "criteria": "containing", "value": "ate by", "format": f["warn"]})
        sheet.conditional_format(HEADER_ROW + 1, col, last, col, {
            "type": "text", "criteria": "begins with", "value": "Not enough", "format": f["bad"]})
    stock.set_column(len(STOCK) - 1, len(STOCK) - 1, None, None, {"hidden": True})
    order_tab.set_column(len(ORDERS) - 1, len(ORDERS) - 1, None, None, {"hidden": True})

    write_dashboard(book, dashboard, f, as_of)
    write_guide(guide, f)
    for sheet in (dashboard, stock, order_tab, purchase_tab, guide):
        sheet.set_zoom(110)
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
    dashboard.activate()
    book.close()


def make_formats(book):
    def fmt(**props):
        return book.add_format({"font_name": theme.FONT, "font_size": theme.BODY,
                                "font_color": theme.INK, "valign": "vcenter", **props})
    line = {"bottom": 1, "bottom_color": theme.RULE}
    head = {"bold": True, "font_color": theme.SURFACE, "bg_color": theme.ACCENT,
            "text_wrap": True, "valign": "vcenter"}
    typed = {"font_color": theme.INPUT}
    return {
        "title": fmt(bold=True, font_size=theme.TITLE, font_color=theme.ACCENT),
        "section": fmt(bold=True, font_size=theme.SECTION),
        "answer": fmt(font_size=theme.SECTION), "help": fmt(font_color=theme.MUTED),
        "body": fmt(text_wrap=True, valign="top"), "bold": fmt(bold=True, valign="top"),
        "head": fmt(**head), "head_right": fmt(align="right", **head),
        "text": fmt(**line), "count": fmt(num_format="#,##0", **line),
        "money": fmt(num_format="#,##0.00", **line), "calc": fmt(num_format="#,##0", **line),
        "dash": fmt(num_format="#,##0;-#,##0;-", align="right", **line),
        "date": fmt(num_format="yyyy-mm-dd", align="left", **line),
        "text_after": fmt(indent=1, **line),
        "date_after_in": fmt(num_format="yyyy-mm-dd", align="left", indent=1, **typed, **line),
        "text_in": fmt(**typed, **line), "count_in": fmt(num_format="#,##0", **typed, **line),
        "money_in": fmt(num_format="#,##0.00", **typed, **line),
        "date_in": fmt(num_format="yyyy-mm-dd", align="left", **typed, **line),
        "as_of": fmt(num_format="yyyy-mm-dd", align="right", bold=True, **typed),
        "as_of_label": fmt(align="right", font_color=theme.MUTED),
        "total": fmt(bold=True, num_format="#,##0", align="right", **line),
        "total_money": fmt(bold=True, num_format="$#,##0", align="right", **line),
        "date_column": fmt(align="left"), "date_after_column": fmt(align="left", indent=1),
        "text_after_column": fmt(indent=1),
        "after": fmt(indent=1), "head_after": fmt(indent=1, **head),
        "line": book.add_format({"bottom": 1, "bottom_color": theme.RULE}),
        "bad": book.add_format({"font_color": theme.ALERT, "bg_color": theme.ALERT_TINT,
                                "bold": True}),
        "warn": book.add_format({"font_color": theme.CAUTION, "bg_color": theme.CAUTION_TINT,
                                 "bold": True}),
        "list": fmt(), "list_count": fmt(num_format="#,##0", align="right"),
        "list_date": fmt(num_format="yyyy-mm-dd", align="left"),
    }


def write_table(sheet, name, title, help_text, columns, rows, f, freeze_cols=1):
    sheet.hide_gridlines(2)
    sheet.set_row(0, 30)
    sheet.set_row(HEADER_ROW, 32)
    sheet.write(0, 0, title, f["title"])
    sheet.write(1, 0, help_text, f["help"])
    table_columns = []
    for col, (header, width, style, formula) in enumerate(columns):
        cell = f[style] if formula else f[f"{style}_in"]
        # A new table row takes its alignment from the column, not from the table's format.
        sheet.set_column(col, col, width, f.get(f"{style}_column"))
        right = style in ("count", "calc", "money", "dash")
        entry = {"header": header, "format": cell,
                 "header_format": f[
                     "head_right" if right else "head_after" if style.endswith("_after") else "head"]}
        if formula:
            entry["formula"] = this_row(name, formula)
        table_columns.append(entry)
    last_row = HEADER_ROW + max(len(rows), 1)
    sheet.add_table(HEADER_ROW, 0, last_row, len(columns) - 1, {
        "name": name, "columns": table_columns, "style": None,
        # Filter buttons would cover the right-aligned headers of the Stock tab.
        "autofilter": name != "Stock"})
    for r, row in enumerate(rows, start=HEADER_ROW + 1):
        typed = iter(row)
        for col, (_, _, style, formula) in enumerate(columns):
            if formula:
                continue
            value = next(typed)
            if value is None:
                sheet.write_blank(r, col, None, f[f"{style}_in"])
                continue
            if isinstance(value, dt.date):
                sheet.write_datetime(r, col, dt.datetime.combine(value, dt.time()), f[f"{style}_in"])
            elif isinstance(value, str):
                sheet.write_string(r, col, value, f[f"{style}_in"])
            else:
                sheet.write_number(r, col, value, f[f"{style}_in"])
    sheet.freeze_panes(HEADER_ROW + 1, freeze_cols)


def this_row(table, formula):
    """[@SKU] is how Excel shows it. In the file it is Stock[[#This Row],[SKU]]."""
    return re.sub(r"\[@\[?([^\[\]]+)\]?\]", rf"{table}[[#This Row],[\1]]", formula)


def add_lists(sheet, sku_col, qty_col, status_col, last):
    first = HEADER_ROW + 1
    sheet.data_validation(first, sku_col, last, sku_col, {
        "validate": "list", "source": "=SKUs", "error_title": "SKU not found",
        "error_message": "Pick a SKU from the list, or add it on the Stock tab first."})
    sheet.data_validation(first, qty_col, last, qty_col, {
        "validate": "integer", "criteria": ">", "value": 0, "error_title": "Check the quantity",
        "error_message": "The quantity has to be a whole number above 0."})
    if status_col is not None:
        sheet.data_validation(first, status_col, last, status_col, {
            "validate": "list", "source": STATUSES, "error_title": "Status not found",
            "error_message": "Choose Open, Shipped or Cancelled."})


def highlight(sheet, col, f, last):
    for status in PROBLEMS:
        sheet.conditional_format(HEADER_ROW + 1, col, last, col, {
            "type": "cell", "criteria": "==", "value": f'"{status}"', "format": f["bad"]})
    sheet.conditional_format(HEADER_ROW + 1, col, last, col, {
        "type": "cell", "criteria": "==", "value": '"On the way"', "format": f["warn"]})


def write_dashboard(book, sheet, f, as_of):
    sheet.hide_gridlines(2)
    for col, width in enumerate([3, 27, 15, 11, 13, 11, 11, 26, 4, 27, 12, 12, 12, 4, 14, 8]):
        sheet.set_column(col, col, width)
    sheet.set_row(1, 30)
    sheet.set_row(3, 24)
    sheet.write("B2", "Stock and orders", f["title"])
    sheet.write("G2", "As of", f["as_of_label"])
    if as_of:
        sheet.write_datetime("H2", dt.datetime.combine(as_of, dt.time()), f["as_of"])
    else:
        sheet.write_formula("H2", "=TODAY()", f["as_of"])

    count = lambda status: f'COUNTIF(Stock[Status],"{status}")'
    wrong = f'{count("Duplicate SKU")}+{count("Count is wrong")}'
    reorder, short, late = count("Reorder"), count("Short"), 'COUNTIF(Orders[Late order],">0")'
    # The first sentence answers the question people open this tab with.
    sheet.write_formula("B4", (
        f'=IF(COUNTA(Stock[SKU])=0,"Add your items on the Stock tab to start.",'
        f'IF({reorder}+{short}+{late}+{wrong}=0,"Nothing to reorder and no late orders.",'
        f'{reorder}&IF({reorder}=1," item"," items")&" to reorder, "&{short}&" short, "'
        f'&{late}&IF({late}=1," order"," orders")&" late."'
        f'&IF({wrong}>0," "&({wrong})&" on the Stock tab need a correction.","")))'), f["answer"])

    sheet.write("B6", "Needs action", f["section"])
    headers = ["Item", "Status", "Available", "Reorder level", "On the way", "Order now", "Supplier"]
    for col, header in enumerate(headers, start=1):
        sheet.write(6, col, header, f[
            "head_right" if 3 <= col <= 6 else "head_after" if col == 7 else "head"])
    alerts = 'COUNTIF(Stock[Alert order],">=100000")'
    fields = [("Item", "list"), ("Status", "list"), ("Available", "list_count"),
              ("Reorder level", "list_count"), ("On the way", "list_count"),
              ("Order now", "list_count"), ("Supplier", "after")]
    for n in range(1, ALERT_ROWS + 1):
        row = 6 + n
        # SMALL counts past the rows without an alert, which have the lowest numbers.
        pick = f'SMALL(Stock[Alert order],COUNTIF(Stock[Alert order],"<100000")+{n})'
        for col, (field, style) in enumerate(fields, start=1):
            empty = '"None."' if (
                n == 1 and col == 1) else '""'
            sheet.write_formula(row, col, (
                f"=IF({alerts}<{n},{empty},INDEX(Stock[{field}],"
                f"MATCH({pick},Stock[Alert order],0)))"), f[style])
    first_alert, last_alert = 7, 6 + ALERT_ROWS
    for status in PROBLEMS:
        sheet.conditional_format(first_alert, 2, last_alert, 2, {
            "type": "cell", "criteria": "==", "value": f'"{status}"', "format": f["bad"]})
    more = last_alert + 1
    sheet.write_formula(more, 1, (
        f'=IF({alerts}>{ALERT_ROWS},({alerts}-{ALERT_ROWS})&" more on the Stock tab","")'), f["help"])

    top = more + 2
    sheet.write(top, 1, "Late orders", f["section"])
    for col, header in enumerate(["Item", "Order no", "Due", "Days late", "Qty"], start=1):
        sheet.write(top + 1, col, header, f["head_right" if col >= 4 else "head"])
    sheet.merge_range(top + 1, 6, top + 1, 7, "Customer", f["head_after"])
    for n in range(1, LATE_ROWS + 1):
        row = top + 1 + n
        pick = f'SMALL(Orders[Late order],COUNTIF(Orders[Late order],0)+{n})'
        value = lambda field: f"INDEX(Orders[{field}],MATCH({pick},Orders[Late order],0))"
        cells = [(value("Item"), "list"), (value("Order no"), "list"),
                 (value("Due"), "list_date"), (f'AsOf-{value("Due")}', "list_count"),
                 (value("Qty"), "list_count")]
        for col, (formula, style) in enumerate(cells, start=1):
            empty = '"None."' if n == 1 and col == 1 else '""'
            sheet.write_formula(row, col, f"=IF({late}<{n},{empty},{formula})", f[style])
        sheet.merge_range(row, 6, row, 7, "", f["after"])
        sheet.write_formula(row, 6, f'=IF({late}<{n},"",{value("Customer")})', f["after"])
    more_late = top + 2 + LATE_ROWS
    sheet.write_formula(more_late, 1, (
        f'=IF({late}>{LATE_ROWS},({late}-{LATE_ROWS})&" more on the Orders tab","")'), f["help"])

    # A line under the rows in use, so an empty list doesn't look like a form to fill in.
    for first, count in ((first_alert, ALERT_ROWS), (top + 2, LATE_ROWS)):
        sheet.conditional_format(first, 1, first + count - 1, 7, {
            "type": "formula", "criteria": f'=$B{first + 1}<>""', "format": f["line"]})

    side = 9
    sheet.write(5, side, "Totals", f["section"])
    for n, (label, formula, style) in enumerate([
        ("Items tracked", "=COUNTA(Stock[SKU])", "total"),
        ("Stock on hand, at cost", "=SUMPRODUCT((Stock[On hand]>0)*Stock[On hand]*Stock[Unit cost])",
         "total_money"),
        ("Open customer orders", '=COUNTIF(Orders[Status],"Open")', "total"),
    ], start=6):
        sheet.write(n, side, label, f["text"])
        sheet.write_formula(n, side + 1, formula, f[style])

    sheet.write(10, side, "Units ordered per week, last 8 full weeks", f["section"])
    data = side + 5  # the chart reads these two columns, to the right of it
    sheet.write(5, data, "Chart data", f["help"])
    sheet.write(6, data, "Week starting", f["head"])
    sheet.write(6, data + 1, "Units", f["head_right"])
    for n in range(WEEKS):
        row = 7 + n
        back = 7 * (WEEKS - n)
        start = f"$O${row + 1}"
        sheet.write_formula(row, data, f"=AsOf-WEEKDAY(AsOf,2)+1-{back}", f["date"])
        sheet.write_formula(row, data + 1, (
            f'=SUMIFS(Orders[Qty],Orders[Ordered on],">="&{start},'
            f'Orders[Ordered on],"<"&{start}+7,Orders[Status],"<>Cancelled")'), f["calc"])
    chart = book.add_chart({"type": "column"})
    chart.add_series({
        "name": "Units ordered", "gap": 60,
        "categories": ["Dashboard", 7, data, 6 + WEEKS, data],
        "values": ["Dashboard", 7, data + 1, 6 + WEEKS, data + 1],
        "fill": {"color": theme.ACCENT}, "border": {"none": True},
        "data_labels": {"value": True, "font": {"name": theme.FONT, "size": 10, "color": theme.INK}},
    })
    font = {"name": theme.FONT, "size": 10, "color": theme.MUTED}
    chart.set_legend({"none": True})
    chart.set_title({"none": True})
    chart.set_x_axis({"num_font": font, "num_format": "d mmm", "text_axis": True,
                      "line": {"color": theme.RULE}, "major_tick_mark": "none"})
    chart.set_y_axis({"visible": False, "min": 0, "major_gridlines": {"visible": False}})
    chart.set_chartarea({"border": {"none": True}, "fill": {"color": theme.SURFACE}})
    chart.set_plotarea({"fill": {"color": theme.SURFACE}})
    chart.set_size({"width": 470, "height": 300})
    sheet.insert_chart(11, side, chart, {
        "y_offset": 6, "description": "Units ordered per week for the last eight weeks"})
    sheet.print_area(0, 0, more_late, side + 3)


def write_guide(sheet, f):
    sheet.hide_gridlines(2)
    sheet.set_column("A:A", 24)
    sheet.set_column("B:B", 92)
    sheet.set_row(0, 30)
    sheet.write("A1", "How it works", f["title"])
    row = 2
    for heading, lines in [
        ("Every day", [
            ("New customer order", "Orders tab, first empty row: order no, dates, customer, SKU from the list, quantity, Open."),
            ("Order leaves", "Change its Status to Shipped. The stock on hand goes down."),
            ("Order placed with a supplier", "Purchases tab, first empty row. Leave Received on empty."),
            ("Delivery arrives", "Fill in Received on. The stock on hand goes up. If only part of it came, split the row in two."),
        ]),
        ("What Status means on the Stock tab", [
            ("OK", "Available stock is above the reorder level."),
            ("On the way", "At or below the reorder level, but an open purchase brings it back above."),
            ("Reorder", "At or below the reorder level, and nothing that is on the way covers it. Order now says how many."),
            ("Short", "Open customer orders need more than there is on hand."),
            ("Count is wrong", "More was shipped than ever came in. Recount the item and correct Opening stock."),
            ("Duplicate SKU", "The same SKU is on two rows. Delete one of them."),
        ]),
        ("How the numbers are worked out", [
            ("On hand", "Opening stock + received purchases - shipped orders."),
            ("Available", "On hand - open orders."),
            ("Order now", "The usual order, or more if that would still leave the item at or below its level."),
            ("As of", "Dashboard, top right. The sample is fixed at 2026-12-28. Type =TODAY() there to follow the calendar."),
        ]),
        ("Your own data", [
            ("Start fresh", "Use stock_order_tracker_blank.xlsx, which is the same workbook without the sample rows."),
            ("Which cells to type in", "Blue text is typed in. Black text is a formula, so leave it as it is."),
            ("The sample", "The items, customers, suppliers and prices are made up."),
        ]),
    ]:
        sheet.write(row, 0, heading, f["section"])
        row += 1
        for label, text in lines:
            sheet.write(row, 0, label, f["bold"])
            sheet.write(row, 1, text, f["body"])
            row += 1
        row += 1


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--out", type=Path, default=Path("stock_order_tracker.xlsx"))
    parser.add_argument("--empty", action="store_true", help="leave out the sample rows")
    args = parser.parse_args()
    if args.empty:
        build(args.out, [], [], [], None)
    else:
        build(args.out, sample_data.ITEMS, sample_data.orders(), sample_data.purchases(),
              sample_data.AS_OF)
    print(args.out)


if __name__ == "__main__":
    main()
