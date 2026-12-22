"""Generate the synthetic sample dataset in this folder.

Everything here is invented: 10 stores ("Store 001"-"Store 010"), made-up device
models and SKUs, made-up vendors ("Vendor A".."Vendor E Inc.") and made-up prices.
Seeded, so re-running produces byte-identical CSVs.

Dates are stored as `days_ago` offsets so the demo can anchor them to the day it
runs (the pipeline's 30-day window filters need recent dates).

    python sample_data/generate_sample_data.py
"""
import csv
import json
import random
from pathlib import Path

HERE = Path(__file__).resolve().parent
rng = random.Random(2026)

# ── stores ─────────────────────────────────────────────────────────────────────
STORES = []
for i in range(1, 11):
    STORES.append(dict(
        store_id=i,
        store_name=f"Store {i:03d}",
        district=f"District {1 + (i - 1) // 4}",          # 4 / 4 / 2 stores
        sub_market="Sub Market 1" if i <= 6 else "Sub Market 2",
        market="Market North" if i <= 6 else "Market South",
        region="Region 1",
        tier="Tier 1" if i <= 5 else ("Tier 2" if i <= 8 else "Tier 3"),
        ship_to_uid=900000 + i,
    ))

# ── devices (synthetic models, SKUs and prices) ────────────────────────────────
DEVICES = [  # model, sku, type, frp, velocity (units / store / 30d)
    ("Phone A1 5G", "PHA1-BLK", "Device", 149.95, 6),
    ("Phone A2 5G", "PHA2-BLK", "Device", 179.95, 9),
    ("Phone B1 Pro", "PHB1P-SLV", "Device", 899.95, 3),
    ("Phone B1e", "PHB1E-WHT", "Device", 499.95, 2),
    ("Phone C1", "PHC1-BLU", "Device", 229.95, 5),
    ("Phone C2", "PHC2-BLU", "Device", 259.95, 4),
    ("Flip D1", "FLD1-GRN", "Device", 399.95, 1),
    ("Flip D1", "FLD1-PNK", "Device", 399.95, 2),
    ("Phone E1 Lite", "PHE1-GRY", "Device", 129.95, 2),
    ("Tablet T1", "TBT1-GRY", "Tablet", 199.95, 1),
    ("Watch W1", "WTW1-BLK", "Watch", 249.95, 1),
    ("Home Gateway G1", "HGG1-WHT", "Internet Gateway", 99.95, 2),
]
ACTIVATIONS = ["Add a Line Activation", "Device Upgrade", "New Activation", "Ported Activation"]


def write(name, rows, fields):
    with open(HERE / name, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    print(f"  {name}: {len(rows)} rows")


def main():
    write("stores.csv", STORES, list(STORES[0]))

    write("product_config.csv",
          [dict(SKU=s, Model=m, **{"Product Name": f"{m} {s.split('-')[1]}", "Status": "Active",
                                   "Type": t, "Cost": f"{p:.2f}"})
           for m, s, t, p, _ in DEVICES],
          ["SKU", "Model", "Product Name", "Status", "Type", "Cost"])

    # Activations (sales) export - includes rows the pipeline must filter OUT:
    # non-activation product names, blank IMEI1, and rows older than 30 days.
    activations, inv = [], 50000
    for st in STORES:
        for m, s, t, p, vel in DEVICES:
            for _ in range(rng.randint(max(0, vel - 2), vel + 2)):
                inv += 1
                activations.append({
                    "Invoice #": f"INV{inv}", "Store Name": st["store_name"],
                    "IMEI1": f"SYN-IMEI-{inv:06d}" if rng.random() > 0.04 else "",
                    "IMEI2": "", "Product Name": rng.choice(ACTIVATIONS + ["Accessory Sale"] * (1 if rng.random() < .08 else 0)),
                    "Related SKU": s, "Related Product": f"{m} {s.split('-')[1]}", "Type": t,
                    "Qty": 1, "days_ago": rng.randint(1, 34), "Related Cost": f"{p:.2f}"})
    write("activations_last30.csv", activations, list(activations[0]))

    # Aged inventory (one row per serialized unit). Phone C1 carries
    # a cost that differs from the Summary FRP on purpose (price-check demo).
    aged, ser = [], 0
    for st in STORES:
        for m, s, t, p, vel in DEVICES:
            n = max(0, vel + rng.randint(-3, 2)) if not (m == "Flip D1" and s.endswith("GRN") and st["store_id"] > 3) else 0
            for _ in range(n):
                ser += 1
                aged.append({"ID": st["store_id"], "Location Name": st["store_name"], "SKU": s,
                             "Product Name": f"{m} {s.split('-')[1]}", "Device": m, "Model": m,
                             "Status": "Available" if rng.random() > .05 else "Reserved",
                             "Cost": f"{p:.2f}", "Serial": f"SYN-SER-{ser:06d}",
                             "Days In Inventory": rng.randint(0, 120)})
    write("aged_inventory.csv", aged, list(aged[0]))

    # Purchase orders - device and accessory lines, mixed statuses and vendors.
    pos, req = [], 7000
    acc_skus = [("ACC-CGB-A1", "Vendor A", "Case + Glass Bundle", 18.0), ("ACC-GLS-A1", "Vendor A", "Screen Glass", 6.5),
                ("ACC-CHG-B1", "Vendor B", "Charger", 9.0), ("ACC-PWB-D1", "Vendor D", "Powerbank Standard", 14.0),
                ("HB-SPK-001", "Vendor E Inc.", "Speaker", 22.0), ("HB-SPK-002", "Vendor E Inc.", "Speaker", 31.0)]
    for st in STORES:
        for m, s, t, p, vel in DEVICES[:9]:
            if rng.random() < .35:
                req += 1
                pos.append({"Request Id": f"PO{req}", "ID": st["store_id"], "Location Name": st["store_name"],
                            "Product Category": "DEVICE", "Order Status": rng.choice(["IN_PROGRESS", "PARTIALLY_RECEIVED", "RECEIVED"]),
                            "Vendor Name": "Device Distributor", "SKU": s, "Product Name": f"{m} {s.split('-')[1]}",
                            "Device": m, "QTY": rng.randint(1, 4), "Catalog Cost": f"{p:.2f}"})
        for sku, vendor, typ, cost in acc_skus:
            if rng.random() < .3:
                req += 1
                pos.append({"Request Id": f"PO{req}", "ID": st["store_id"], "Location Name": st["store_name"],
                            "Product Category": "ACCESSORY", "Order Status": rng.choice(["IN_PROGRESS", "RECEIVED"]),
                            "Vendor Name": vendor, "SKU": sku, "Product Name": f"{typ} ({sku})",
                            "Device": "", "QTY": rng.randint(2, 12), "Catalog Cost": f"{cost:.2f}"})
    write("purchase_orders.csv", pos, list(pos[0]))

    # Sales By Product (accessories) - 30-day window, some rows 31+ days old.
    sales, sinv = [], 80000
    for st in STORES:
        for sku, vendor, typ, cost in acc_skus:
            for _ in range(rng.randint(0, 9)):
                sinv += 1
                sales.append({"Invoice #": f"S{sinv}", "Store Name": st["store_name"], "Product Type": "ACCESSORY",
                              "Vendor Name": vendor, "SKU": sku, "Product Name": f"{typ} ({sku})",
                              "Quantity": rng.randint(1, 2), "days_ago": rng.randint(0, 33)})
    write("sales_by_product_last30.csv", sales, list(sales[0]))

    # Inventory Listing (accessories). The demo treats this export as "not landed
    # yet" by default, to show the stale-tab guard.
    inventory = []
    for st in STORES:
        for sku, vendor, typ, cost in acc_skus:
            inventory.append({"Location": st["store_name"], "Product Category": "ACCESSORY", "Vendor": vendor, "SKU": sku,
                        "Product Name": f"{typ} ({sku})", "Quantity": rng.randint(0, 15),
                        "Inventory Status": rng.choice(["AVAILABLE"] * 4 + ["ON_ORDER"])})
    write("inventory_listing.csv", inventory, list(inventory[0]))

    # ── Accessory Forecasting Sheet (post-refresh workbook view) ──────────────
    # 'Screen Glass' is spelled 'Glass' in the Breakdown on purpose: the class
    # of fault check_order_logic.py was written to catch.
    types = [("Case + Glass Bundle", "ACC-CGB-A1", "Vendor A", 18.0, 5),
             ("Screen Glass", "ACC-GLS-A1", "Vendor A", 6.5, 7),
             ("Charger", "ACC-CHG-B1", "Vendor B", 9.0, 3),
             ("Powerbank Standard", "ACC-PWB-D1", "Vendor D", 14.0, 4)]
    models = ["Phone A1 5G", "Phone A2 5G", "Phone C1"]
    acc = []
    for st in STORES:
        devices_on_hand = rng.randint(8, 30)
        for mdl in models:
            for typ, vsku, vendor, cost, vel in types:
                s21 = max(0, rng.randint(vel - 4, vel + 3))
                stock = rng.choice([0, 0, 1, 2, 3, 5, 8, 14, 20]) if typ != "Powerbank Standard" else rng.randint(0, 3)
                v = s21 / 21.0
                doh = round(stock / v, 1) if v else ("#DIV/0!" if stock else 0)
                if stock == 0 and s21 > 0:
                    flag = "STOCKOUT-SELLING"
                elif s21 == 0 and stock > 0:
                    flag = "DEAD"
                elif v and stock / v > 42:
                    flag = "OVERSTOCK"
                elif s21 >= vel + 2:
                    flag = "RISING"
                else:
                    flag = "OK"
                order = 0 if typ == "Powerbank Standard" else max(0, round(21 * v) - stock)
                acc.append({"Store Name": st["store_name"], "District": st["district"], "Model": mdl, "Type": typ,
                            "Color": "Black", "Lookupcode": f"{mdl}|{typ}", "Devices on Hand": devices_on_hand,
                            "21 Day Sales": s21, "30 Day Sales": round(s21 * 30 / 21), "7 Day Sales": rng.randint(0, max(0, s21 // 3)),
                            "Total Stock": stock, "DOH 2": doh, "X": "",
                            "Minimum or Mix %": 0.25, "Order": order, "Vendor SKU": vsku,
                            "Vendor": vendor, "Unit Cost": f"{cost:.2f}",
                            "Product Name": f"{typ} for {mdl}", "Flag": flag})
    write("acc_forecasting_sheet.csv", acc, list(acc[0]))
    write("sku_ordering_breakdown.csv",
          [{"Combo": f"{m}|{t}", "Model": m, "Type": ("Glass" if t == "Screen Glass" else t)}
           for m in models for t, *_ in types if t != "Powerbank Standard"]
          + [{"Combo": f"{m}|Powerbank Standard", "Model": m, "Type": "Powerbank Standard"} for m in models],
          ["Combo", "Model", "Type"])
    write("sku_control.csv",
          [{"SKU": vs, "SKU Type": t} for t, vs, *_ in types] + [{"SKU": "ACC-GLS-A2", "SKU Type": "Screen Glass"}],
          ["SKU", "SKU Type"])

    # ── House-brand speaker sheet (distribution-gap analysis input) ───────────
    speakers = [(f"Speaker {c}", f"HB-SPK-{i:03d}", round(15 + i * 2.5, 2)) for i, c in
                enumerate(["Alpha", "Bravo", "Charlie", "Delta", "Echo", "Foxtrot", "Golf", "Hotel"], start=1)]
    non_sellers = {8, 9}                                  # these stores sell no speakers at all
    hb = []
    for st in STORES:
        for name, sku, cost in speakers:
            sells = st["store_id"] not in non_sellers and rng.random() < .65
            stock = rng.randint(0, 4) if sells or rng.random() < .5 else 0
            sales = rng.randint(1, 5) if sells and stock else 0
            seeded = st["store_id"] in non_sellers and stock == 0 and rng.random() < .5
            hb.append({"store": st["store_name"], "district": st["district"], "key": name, "pname": name,
                       "sku": sku, "vendor": "Vendor E Inc.", "sales": sales, "stock": stock,
                       "order": 1 if seeded else 0, "cost": f"{cost:.2f}", "min": 1 if seeded else 0})
    write("house_brand_sheet.csv", hb, list(hb[0]))

    # ── Device Summary FRPs (what the workbook shows) ─────────────────────────
    frp = {m: p for m, s, t, p, _ in DEVICES}
    frp["Phone C1"] = 209.95          # stale FRP: the carrier raised it, the sheet did not follow
    write("device_summary_frp.csv", [{"Model": m, "FRP": f"{p:.2f}"} for m, p in frp.items()], ["Model", "FRP"])

    # Destination tab layouts: data columns, then the 'x' separator, then helper
    # formula columns the refresh must never overwrite.
    tabs = {
        "Activations (Last 30 days)": ["Invoice #", "Store Name", "Product Name", "Related SKU", "Related Product",
                                         "Type", "Qty", "Sold On", "Related Cost", "x", "21 Days", "7 Days", "3 Days"],
        "In transit POs": ["Request Id", "ID", "Location Name", "Product Category", "Order Status", "Vendor Name",
                           "SKU", "Product Name", "Device", "QTY", "Catalog Cost", "x", "Store Key"],
        "Aged Inventory": ["ID", "Location Name", "SKU", "Product Name", "Device", "Model", "Status",
                                        "Cost", "Days In Inventory", "x", "Aged Bucket"],
        "Open POs (outstanding)": ["Request Id", "ID", "Location Name", "Product Category", "Order Status",
                                           "Vendor Name", "SKU", "Product Name", "QTY", "Catalog Cost", "x", "Combo"],
        "30 Day Sales": ["Invoice #", "Store Name", "Product Type", "Vendor Name", "SKU", "Product Name",
                         "Quantity", "Date Created", "x", "Combo"],
        "Inventory On Hand (available only)": ["Location", "Product Category", "Vendor", "SKU", "Product Name",
                                       "Quantity", "Inventory Status", "x", "Combo"],
    }
    (HERE / "workbook_tabs.json").write_text(json.dumps(tabs, indent=2), encoding="utf-8")
    print("  workbook_tabs.json")


if __name__ == "__main__":
    main()
