"""Invented data for a small bike parts shop. Nothing here comes from a real business."""

import datetime as dt
import random

AS_OF = dt.date(2026, 12, 28)

# SKU, item, supplier, opening stock, reorder level, usual order, unit cost
ITEMS = [
    ("BRK-01", "Brake pads, rim", "Kestrel Cycle Supply", 120, 30, 60, 3.10),
    ("BRK-02", "Brake pads, disc", "Kestrel Cycle Supply", 44, 25, 50, 6.40),
    ("BRK-03", "Brake cable, 2 m", "Kestrel Cycle Supply", 80, 20, 40, 1.85),
    ("CHN-09", "Chain, 9-speed", "Borealis Parts", 48, 15, 30, 14.20),
    ("CHN-11", "Chain, 11-speed", "Borealis Parts", 40, 12, 24, 22.50),
    ("CHN-LK", "Quick links, pair", "Borealis Parts", 150, 40, 100, 1.20),
    ("CST-09", "Cassette, 9-speed 11-32", "Borealis Parts", 18, 6, 12, 27.00),
    ("CST-11", "Cassette, 11-speed 11-34", "Borealis Parts", 16, 6, 12, 41.50),
    ("TUB-26", "Inner tube, 26 in", "Union Street Wholesale", 100, 30, 60, 2.60),
    ("TUB-28", "Inner tube, 28 in", "Union Street Wholesale", 160, 50, 100, 2.75),
    ("TUB-PT", "Puncture repair kit", "Union Street Wholesale", 90, 25, 50, 1.95),
    ("TYR-28", "Tyre, 700 x 28", "Union Street Wholesale", 44, 16, 24, 18.90),
    ("TYR-40", "Tyre, 700 x 40 gravel", "Union Street Wholesale", 30, 12, 24, 26.40),
    ("TYR-26", "Tyre, 26 x 2.1", "Union Street Wholesale", 46, 10, 20, 19.75),
    ("LGT-FR", "Front light, 400 lumen", "Harbour Electrics", 36, 12, 24, 16.80),
    ("LGT-RR", "Rear light, USB", "Harbour Electrics", 42, 12, 24, 9.90),
    ("LCK-U1", "U-lock, 230 mm", "Harbour Electrics", 22, 8, 12, 21.00),
    ("LUB-DR", "Chain lube, dry, 100 ml", "Kestrel Cycle Supply", 70, 20, 40, 3.60),
    ("LUB-WT", "Chain lube, wet, 100 ml", "Kestrel Cycle Supply", 66, 20, 40, 3.60),
    ("GRP-BK", "Handlebar grips, black", "Kestrel Cycle Supply", 52, 10, 20, 5.25),
    ("BTL-75", "Bottle, 750 ml", "Union Street Wholesale", 60, 15, 30, 3.40),
    ("CGE-AL", "Bottle cage, alloy", "Union Street Wholesale", 48, 12, 24, 4.10),
    ("PMP-FL", "Floor pump with gauge", "Harbour Electrics", 24, 5, 10, 19.30),
    ("MLT-14", "Multi-tool, 14 functions", "Harbour Electrics", 60, 10, 20, 11.60),
]
CUSTOMERS = [
    "Alder Lane Cycles", "Bayview Bike Hire", "Riverside Repair Co-op", "Summit Trail Outfitters",
    "Penrose Commuter Club", "Two Bridges Couriers", "Ashgrove College Bike Shed", "Lowtide Rentals",
]


def orders():
    """Order no, order date, customer, SKU, qty, due date, status."""
    rng = random.Random(41)
    rows = []
    first = AS_OF - dt.timedelta(days=55)
    for day in range(56):
        date = first + dt.timedelta(days=day)
        if date.weekday() == 6:
            continue
        for _ in range(rng.choice([1, 1, 2, 2])):
            sku, *_ = rng.choice(ITEMS)
            qty = rng.choice([2, 4, 5, 6, 8, 10, 12])
            due = date + dt.timedelta(days=rng.choice([3, 5, 7]))
            age = (AS_OF - date).days
            status = "Shipped" if age > 6 or rng.random() < 0.35 else "Open"
            if status == "Shipped" and rng.random() < 0.04:
                status = "Cancelled"
            rows.append([date, rng.choice(CUSTOMERS), sku, qty, due, status])
    d = dt.date
    for customer, sku, qty, date, due in [
        ("Riverside Repair Co-op", "BRK-01", 10, d(2026, 12, 21), d(2026, 12, 24)),
        ("Two Bridges Couriers", "CST-11", 4, d(2026, 12, 26), d(2026, 12, 31)),
        ("Bayview Bike Hire", "GRP-BK", 5, d(2026, 12, 28), d(2026, 12, 31)),
    ]:
        rows.append([date, customer, sku, qty, due, "Open"])
    rows.sort(key=lambda row: row[0])
    return [[f"SO-{number}", *row] for number, row in enumerate(rows, start=2001)]


def purchases():
    """PO no, ordered on, SKU, qty, expected, received on (None while it is on the way)."""
    d = dt.date
    return [
        ["PO-301", d(2026, 11, 9), "TUB-28", 100, d(2026, 11, 18), d(2026, 11, 17)],
        ["PO-302", d(2026, 11, 12), "CST-11", 12, d(2026, 11, 24), d(2026, 11, 26)],
        ["PO-303", d(2026, 11, 20), "PMP-FL", 10, d(2026, 12, 1), d(2026, 12, 1)],
        ["PO-304", d(2026, 11, 30), "CHN-09", 30, d(2026, 12, 9), d(2026, 12, 8)],
        ["PO-305", d(2026, 12, 7), "TYR-40", 24, d(2026, 12, 16), d(2026, 12, 18)],
        ["PO-306", d(2026, 12, 14), "LCK-U1", 12, d(2026, 12, 23), None],
        ["PO-307", d(2026, 12, 21), "TYR-26", 20, d(2027, 1, 5), None],
    ]
