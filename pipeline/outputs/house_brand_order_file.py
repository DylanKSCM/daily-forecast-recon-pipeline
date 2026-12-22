"""Build a portal bulk-order upload file from the House Brand distribution gaps.

Format copied exactly from a previously accepted bulk-order upload file,
verified constant across every line (values below are synthetic):

    SHIP_TO_LOCATION_ID | VENDOR_ID | SKU | ORDER_QUANTITY | SHIP_VIA
                        | VENDOR_ACCOUNT_ID | VENDOR_ACCOUNT_EMAIL
    900001              | 9001      | HB-SPK-001 | 2       | FedEx Ground
                        | (blank)           | orders@example.com

WHAT GOES IN IT
---------------
One line per (store, model) the store does NOT stock and has never sold, where
the store sells speakers (>= QUALIFY_UNITS_30D in 30 days) and the model is
proven elsewhere - capped at MAX_NEW_MODELS per store. Thresholds are the
Director's, set 2026-09-29. See house_brand_gap_analysis.py for how they were chosen and
for the economics: at these settings the median line is ~250 days of stock
against the system's own 45-day max_doh, so this is a breadth decision, not a
demand forecast.

SHIP_TO_LOCATION_ID is the workbook's own Store Summary 'UID' column, which is
the ship-to id used on vendor POs - joined on Store Name, and the build FAILS
rather than emitting a line whose store could not be resolved. A wrong ship-to
sends stock to the wrong door.

    python pipeline/outputs/house_brand_order_file.py             # today
    python pipeline/outputs/house_brand_order_file.py 2026-09-29
"""
import collections
import csv
import datetime
import json
import pathlib
import shutil
import sys
from typing import Optional

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]   # repo root: summaries/, state and order_history/ live here
sys.path.insert(0, str(REPO_ROOT))

from pipeline.outputs import house_brand_gap_analysis as G
from pipeline.outputs import transfers_and_dashboard as A
from pipeline.refresh import refresh_tabs as R

# SKUs kept out of the upload, applied AFTER the per-store cap - so excluding
# one DROPS that line rather than freeing the slot for a third-choice model.
# That is deliberate: the cap picks the two best models for a store, and back-
# filling would add products the buyer has not looked at.
#
# HB-SPK-099 excluded 2026-09-29 (the Director): it ranked top only because
# scarcity is part of the ranking - only about a tenth of Tier 1-2 stores carry
# it - and as the most expensive speaker, selling well under one unit per store
# per month, it was most of the whole file's cost. Removing it leaves every
# other gap covered for a small fraction of the original total.
EXCLUDE_SKUS = {"HB-SPK-099"}

# An accessory order to a store must total at least this much (the Director,
# 2026-09-29). The workbook encodes it too: Store Summary carries a '$50 Min'
# banner and a Shipping Charge that is 0 at/above $50 and a flat fee below.
#
# This bites a seeding order hard. House Brand units are low-ticket, so one or
# two new models land well under the minimum: on 2026-09-29 nearly every store
# in the file was under it and only a handful cleared it. Under-minimum stores are therefore
# HELD OUT of the upload and written to their own CSV instead of being dropped
# silently - they are still real gaps, they just have to ride along with that
# store's next regular order to clear $50.
MIN_ORDER_TOTAL = 50.0
DROP_UNDER_MINIMUM = True     # --allow-under-minimum to emit them anyway

VENDOR_ID = 9001                 # synthetic vendor id
SHIP_VIA = "FedEx Ground"
VENDOR_ACCOUNT_ID = None
VENDOR_ACCOUNT_EMAIL = "orders@example.com"   # synthetic
HEADER = ["SHIP_TO_LOCATION_ID", "VENDOR_ID", "SKU", "ORDER_QUANTITY",
          "SHIP_VIA", "VENDOR_ACCOUNT_ID", "VENDOR_ACCOUNT_EMAIL"]

from pipeline import paths
OUT_DIR = paths.folder("accessory_orders")    # config-driven (recon_config.json)
SUMMARY_SHEET = "Store Summary"


def _store_uids(path: pathlib.Path, log: list) -> dict:
    """{store name -> ship-to UID} from the workbook's Store Summary.

    The header row is found by CONTENT, not by number: this sheet carries three
    banner rows above it today and row numbers move whenever that block is
    edited.
    """
    import win32com.client as win32
    import tempfile

    tmp = pathlib.Path(tempfile.gettempdir()) / f"mpuid_{path.stem}.xlsb"
    shutil.copy2(path, tmp)
    excel = pid = None
    try:
        excel, pid = R._spawn_excel(win32)
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(tmp), UpdateLinks=0)
        ws = wb.Sheets(SUMMARY_SHEET)
        block = ws.Range(ws.Cells(1, 1), ws.Cells(ws.UsedRange.Rows.Count, 20)).Value
        wb.Close(SaveChanges=False)
    finally:
        if excel is not None:
            R._teardown_excel(excel, pid, log)
        try:
            tmp.unlink()
        except OSError:
            pass

    hdr_i = name_c = uid_c = None
    for i, row in enumerate(block or []):
        cells = ["" if v is None else str(v).strip().lower() for v in row]
        if "store name" in cells and "uid" in cells:
            hdr_i, name_c, uid_c = i, cells.index("store name"), cells.index("uid")
            break
    if hdr_i is None:
        raise RuntimeError(f"{path.name}: no 'Store Name'/'UID' header in {SUMMARY_SHEET}")

    out = {}
    for row in block[hdr_i + 1:]:
        nm, uid = row[name_c], row[uid_c]
        if nm is None or uid is None:
            continue
        nm = str(nm).strip()
        try:
            uid = int(float(uid))
        except (TypeError, ValueError):
            continue
        if nm:
            out.setdefault(nm, uid)
    return out


def build(day: Optional[datetime.date] = None, log: Optional[list] = None) -> dict:
    day = day or datetime.date.today()
    out = log if log is not None else []
    state = json.loads((REPO_ROOT / "watchdog_state.json").read_text(encoding="utf-8"))[str(day)]

    lines, unresolved, stats = [], [], []
    for key, tier in G.TIERS:
        rec = state.get(key)
        if not rec or not rec.get("output_file"):
            out.append(f"  {tier}: not in state - skipped")
            continue
        path = pathlib.Path(rec["output_file"])
        if not path.exists():
            out.append(f"  {tier}: {path.name} missing - skipped")
            continue

        rows = G._read(path, out)
        res = G.analyse_tier(rows, tier)
        uids = _store_uids(path, out)
        out.append(f"  {tier}: {len(res['gaps'])} gap line(s), {len(uids)} store UIDs")

        dropped = 0
        for g in res["gaps"]:
            if str(g["sku"]).strip() in EXCLUDE_SKUS:
                dropped += 1
                continue
            uid = uids.get(g["store"].strip())
            if uid is None:
                unresolved.append((tier, g["store"], g["product"]))
                continue
            if not str(g["sku"]).strip():
                unresolved.append((tier, g["store"], f"{g['product']} (no SKU)"))
                continue
            lines.append(dict(
                SHIP_TO_LOCATION_ID=uid, VENDOR_ID=VENDOR_ID,
                SKU=str(g["sku"]).strip(), ORDER_QUANTITY=int(g["qty"]),
                SHIP_VIA=SHIP_VIA, VENDOR_ACCOUNT_ID=VENDOR_ACCOUNT_ID,
                VENDOR_ACCOUNT_EMAIL=VENDOR_ACCOUNT_EMAIL,
                _tier=tier, _store=g["store"], _product=g["product"],
                _cost=g["unit_cost"]))
        if dropped:
            out.append(f"  {tier}: dropped {dropped} line(s) for excluded SKU(s) "
                       f"{sorted(EXCLUDE_SKUS)}")
        stats.append(res["stats"])

    if unresolved:
        for tier, store, prod in unresolved[:20]:
            out.append(f"  UNRESOLVED {tier}: {store} / {prod}")
        raise RuntimeError(
            f"{len(unresolved)} line(s) could not be resolved to a ship-to id or SKU - "
            "refusing to write a partial upload file")
    if not lines:
        out.append("  nothing to order - no file written")
        return dict(lines=[], path=None, stats=stats)

    dupes = [k for k, n in collections.Counter(
        (l["SHIP_TO_LOCATION_ID"], l["SKU"]) for l in lines).items() if n > 1]
    if dupes:
        raise RuntimeError(f"duplicate store/SKU rows: {dupes[:5]} - refusing to write")
    bad = [l for l in lines if int(l["ORDER_QUANTITY"]) < 1]
    if bad:
        raise RuntimeError(f"{len(bad)} line(s) with qty < 1 - refusing to write")

    # --- $50 minimum, per store -------------------------------------------
    by_store = collections.defaultdict(list)
    for l in lines:
        by_store[l["SHIP_TO_LOCATION_ID"]].append(l)
    totals = {uid: sum(x["_cost"] * x["ORDER_QUANTITY"] for x in ls)
              for uid, ls in by_store.items()}
    under = {uid for uid, t in totals.items() if t < MIN_ORDER_TOTAL}
    held = [l for l in lines if l["SHIP_TO_LOCATION_ID"] in under]

    if under:
        short = sum(MIN_ORDER_TOTAL - totals[u] for u in under)
        out.append(
            f"  ${MIN_ORDER_TOTAL:.0f} minimum: {len(under)} of {len(by_store)} store(s) "
            f"below it ({len(held)} line(s), "
            f"${sum(totals[u] for u in under):,.0f}); short by ${short:,.0f} in total")
        p = OUT_DIR / f"House Brand Gap Order {day:%m-%d-%y} HELD under ${MIN_ORDER_TOTAL:.0f}.csv"
        with open(p, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["SHIP_TO_LOCATION_ID", "STORE", "SKU", "PRODUCT",
                        "ORDER_QUANTITY", "UNIT_COST", "STORE_ORDER_TOTAL",
                        "SHORT_BY", "TIER"])
            for l in sorted(held, key=lambda l: (l["SHIP_TO_LOCATION_ID"], l["SKU"])):
                uid = l["SHIP_TO_LOCATION_ID"]
                w.writerow([uid, l["_store"], l["SKU"], l["_product"],
                            l["ORDER_QUANTITY"], f"{l['_cost']:.2f}",
                            f"{totals[uid]:.2f}",
                            f"{MIN_ORDER_TOTAL - totals[uid]:.2f}", l["_tier"]])
        out.append(f"  held-back lines -> {p}")

    if DROP_UNDER_MINIMUM and under:
        lines = [l for l in lines if l["SHIP_TO_LOCATION_ID"] not in under]
        out.append(f"  holding them out of the upload; {len(lines)} line(s) remain "
                   f"across {len({l['SHIP_TO_LOCATION_ID'] for l in lines})} store(s)")
    if not lines:
        out.append(f"  every store is under the ${MIN_ORDER_TOTAL:.0f} minimum "
                   "- no upload file written")
        return dict(lines=[], path=None, stats=stats, held=held)

    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(HEADER)
    for l in sorted(lines, key=lambda l: (l["SHIP_TO_LOCATION_ID"], l["SKU"])):
        ws.append([l[h] for h in HEADER])
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"House Brand Gap Order {day:%m-%d-%y}.xlsx"
    wb.save(path)

    cost = sum(l["_cost"] * l["ORDER_QUANTITY"] for l in lines)
    out.append(f"  WROTE {len(lines)} line(s), {sum(l['ORDER_QUANTITY'] for l in lines)} "
               f"unit(s), ${cost:,.0f} at cost -> {path}")
    return dict(lines=lines, path=path, stats=stats, cost=cost, held=held)


if __name__ == "__main__":
    argv = [a for a in sys.argv[1:]]
    if "--allow-under-minimum" in argv:
        DROP_UNDER_MINIMUM = False
        argv.remove("--allow-under-minimum")
    d = datetime.date.fromisoformat(argv[0]) if argv else None
    lines = []
    try:
        res = build(d, lines)
    finally:
        for line in lines:
            print(line.encode("ascii", "replace").decode("ascii"))
    ls = res["lines"]
    if ls:
        print(f"\n  stores: {len({l['SHIP_TO_LOCATION_ID'] for l in ls}):,} | "
              f"skus: {len({l['SKU'] for l in ls}):,}")
        by = collections.Counter(l["_product"] for l in ls)
        print("\n  units by product:")
        for k, v in by.most_common():
            c = next(l["_cost"] for l in ls if l["_product"] == k)
            print(f"    {str(k)[:38]:<40}{v:>5}  @ ${c:>7,.2f} = ${v*c:>10,.0f}")
