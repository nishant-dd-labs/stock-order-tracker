# Stock and order tracker

An Excel workbook that says what to reorder, how many, and which orders are late. It uses formulas only, so there is no macro to enable and nothing to install.

![Dashboard built from the sample data](docs/dashboard.png)

## What it does

Three lists hold everything that is typed in: items, customer orders and purchases from suppliers. The rest follows from them.

- **Low-stock alerts.** An item turns red when the stock that isn't promised to a customer is at or below its reorder level. Next to it is how many to order.
- **No double ordering.** If a purchase on the way already covers the item, it says "On the way" and stays off the list.
- **Late orders.** Open orders past their due date are listed oldest first.
- **Typing mistakes.** SKUs and statuses come from a list. An unknown SKU, a repeated SKU or more stock shipped than ever came in is marked where it happened.

## Files

| File | Use |
| --- | --- |
| `stock_order_tracker.xlsx` | The sample: 24 items, 73 orders and 7 purchases of a made-up bike parts shop |
| `stock_order_tracker_blank.xlsx` | The same workbook, empty, for your own items |

Open the sample, go to **Orders**, and add an order for 12 pieces of `BRK-02` on the first empty row. On the **Stock** tab the item changes to Reorder, and the **Dashboard** goes from 3 items to 4.

The sample is fixed at 28 December 2026, so its late orders stay the same. In the blank file the date follows the calendar.

## Tabs

| Tab | Contents |
| --- | --- |
| Dashboard | One sentence with the state of things, items that need action, late orders, units ordered per week |
| Stock | Items with opening stock, reorder level and usual order. On hand, available, status and the number to order are formulas |
| Orders | Customer orders, with status Open, Shipped or Cancelled |
| Purchases | Orders placed with suppliers. A date under Received on adds them to the stock |
| How it works | What to type where, and what each status means |

Blue text is typed in, black text is a formula. New rows take over the formulas, because the lists are Excel tables.

## How the numbers are defined

- **On hand** is opening stock, plus received purchases, minus shipped orders.
- **Available** is on hand minus open orders.
- **Reorder** means that available plus what is on the way is at or below the reorder level.
- **Order now** is the usual order, or more if that would still leave the item at or below its level.

## Where it has been run

| | |
| --- | --- |
| LibreOffice 24.2 | Yes. All 577 formulas compared with a separate calculation in Python |
| Excel for Windows | Yes, version 16.0.20729 (Microsoft 365), on 26 December 2026. An order for 12 `BRK-02` took the dashboard from 3 items to 4, and a purchase of 50 took it back to 3 |

The formulas avoid functions that only Microsoft 365 has, such as `FILTER` and `XLOOKUP`.

## Limits

- One warehouse, and one unit per item.
- A purchase that arrives in two parts needs two rows.
- The dashboard shows the first 10 items and the first 6 late orders, and says how many more there are.

## Tests

```bash
python -m pytest tests
```

The tests build the workbook with six sets of data, recalculate it in LibreOffice and compare it with `tests/oracle.py`, which holds the same rules written in Python. The sets include the sample, a new order, a delivery, nothing wrong, and more than 10 problems at once. `tools/build_tracker.py` lays out the workbook.

All items, customers, suppliers and prices are made up.
