"""The workbook's rules written again in Python, to compare with what the formulas give."""


def calculate(items, orders, purchases, as_of):
    skus = [item[0] for item in items]
    stock = []
    for sku, name, supplier, opening, level, usual, cost in items:
        received = sum(p[3] for p in purchases if p[2] == sku and p[5])
        incoming = sum(p[3] for p in purchases if p[2] == sku and not p[5])
        shipped = sum(o[4] for o in orders if o[3] == sku and o[6] == "Shipped")
        reserved = sum(o[4] for o in orders if o[3] == sku and o[6] == "Open")
        on_hand = opening + received - shipped
        available = on_hand - reserved
        covered = available + incoming > level
        if skus.count(sku) > 1:
            status = "Duplicate SKU"
        elif on_hand < 0:
            status = "Count is wrong"
        elif available < 0:
            status = "Short"
        elif available <= level:
            status = "On the way" if covered else "Reorder"
        else:
            status = "OK"
        stock.append({
            "sku": sku, "item": name, "supplier": supplier, "level": level, "received": received,
            "shipped": shipped, "on_hand": on_hand, "reserved": reserved, "available": available,
            "incoming": incoming, "status": status, "value": max(on_hand, 0) * cost,
            "order": 0 if covered else max(usual, level + 1 - available - incoming),
        })
    severity = {"Duplicate SKU": 1, "Count is wrong": 1, "Short": 2, "Reorder": 3}
    alerts = sorted((s for s in stock if s["status"] in severity),  # sorted() keeps ties in order
                    key=lambda s: severity[s["status"]])
    late = sorted((o for o in orders if o[6] == "Open" and o[5] < as_of),
                  key=lambda o: o[5])
    return stock, alerts, late
