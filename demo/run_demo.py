"""Run the pipeline's core transforms end to end on the synthetic sample data.

No Excel, no portal, no network. Works on any OS with Python 3.10+ and openpyxl.

What runs here is the production code, imported from the repo - this script only
supplies inputs (built from sample_data/*.csv) and collects outputs:

  1. file_exports   files portal exports by their internal "Date:" banner
  2. refresh_tabs   header-mapped ETL: build_col_mapping, _build_active_filters,
                        _row_passes - the exact filter logic each workbook tab uses
  3. run_daily_refresh  stale-tab guard, overall verdict, summary + alert files
  4. transfers_and_dashboard  transfer suggestions + the HTML ordering dashboard
  5. house_brand_gap_analysis  mis-seeded units and distribution gaps (house brand)
  6. check_order_logic   order-logic health check (catches a vocabulary mismatch
                        planted in the sample data)
  7. check_device_prices  Summary FRP vs portal cost (catches a stale FRP)
  8. promo_prices       which promo price set is in force today

What does NOT run here (needs Windows, desktop Excel and the live portal exports):
writing into .xlsb workbooks over COM, the Stockouts tab, Product Config cost sync,
the device master Summary, the scheduler and the watchdog's process checks.

    python demo/run_demo.py              # inventory export "not landed yet" -> shows the stale guard
    python demo/run_demo.py --with-inventory   # every export present -> all green
"""
import argparse
import collections
import csv
import json
import shutil
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO))

import openpyxl                                        # noqa: E402

from pipeline import paths                              # noqa: E402
from pipeline.refresh import refresh_tabs as R          # noqa: E402
from pipeline import run_daily_refresh as D             # noqa: E402
from pipeline.outputs import transfers_and_dashboard as A     # noqa: E402
from pipeline.outputs import house_brand_gap_analysis as G    # noqa: E402
from pipeline.checks import check_order_logic as H      # noqa: E402
from pipeline.checks import check_device_prices as P    # noqa: E402
from pipeline.outputs import promo_prices               # noqa: E402
from pipeline.ingest import file_exports as F           # noqa: E402

SAMPLE = REPO / "sample_data"
OUT = REPO / "demo_output"
WORKSPACE = REPO / "workspace"
MARKER = ".demo_workspace"
DEMO_REPORTS = ("device_tier_1", "accessory_vendor_a")

EXPORTS = [  # (csv, export file name, sheet, header row, date column to materialise)
    ("aged_inventory.csv", "Aged_Inventory_Export.xlsx", "Export Data1", 2, None),
    ("purchase_orders.csv", "PO_Product_Export ALL STORES.xlsx", "Export Data1", 3, None),
    ("activations_last30.csv", "Activations_Export_Last30Days ALL STORES.xlsx", "Export Data1", 2, "Sold On"),
    ("sales_by_product_last30.csv", "Product_Sales_Export_Last30Days.xlsx", "Export_Data", 2, "Date Created"),
    ("inventory_listing.csv", "Inventory_Listing_Export.xlsx", "Export Data1", 3, None),
]


def read_csv(name):
    with open(SAMPLE / name, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return v


def say(lines, msg=""):
    print(msg)
    lines.append(msg)


# ── 0. workspace ───────────────────────────────────────────────────────────────

def reset_workspace():
    if paths.base_dir() != WORKSPACE.resolve():
        sys.exit(f"config/recon_config.json base_dir points at {paths.base_dir()}; the demo only runs "
                 f"against the bundled workspace ({WORKSPACE}). Set base_dir back to \"workspace\".")
    if WORKSPACE.exists():
        if not (WORKSPACE / MARKER).exists():
            sys.exit(f"{WORKSPACE} exists but was not created by the demo - refusing to touch it.")
        shutil.rmtree(WORKSPACE)
    for name in ("phone_files", "acc_forecasting", "portal_filed_exports"):
        paths.folder(name).mkdir(parents=True, exist_ok=True)
    (WORKSPACE / MARKER).write_text("created by demo/run_demo.py\n", encoding="utf-8")
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir()


def write_exports(today: date, with_inventory: bool) -> Path:
    """Portal-style .xlsx exports: a 'Date:' banner on row 1, headers on the
    configured row, data below - into a downloads folder, unfiled."""
    downloads = WORKSPACE / "Downloads"
    downloads.mkdir()
    stamp = datetime.combine(today, datetime.min.time()).replace(hour=9)
    for csv_name, fname, sheet, hdr_row, date_col in EXPORTS:
        if fname.startswith("Inventory_Listing") and not with_inventory:
            continue
        rows = read_csv(csv_name)
        headers = [h for h in rows[0] if h != "days_ago"] + ([date_col] if date_col else [])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet
        ws.cell(1, 1, f"Date: {stamp:%d-%b-%Y %I:%M %p}")
        if hdr_row == 3:
            ws.cell(2, 1, fname.split(".")[0].replace("_", " "))
        for j, h in enumerate(headers, 1):
            ws.cell(hdr_row, j, h)
        for i, r in enumerate(rows, hdr_row + 1):
            vals = [num(r[h]) if h in ("Qty", "QTY", "Quantity", "ID", "Cost", "Catalog Cost", "Related Cost")
                    else r[h] for h in headers if h != date_col]
            if date_col == "Sold On":            # activations export: text 'MM/DD/YYYY-HH:MM:SS'
                d = stamp - timedelta(days=int(r["days_ago"]))
                vals.append(d.strftime("%m/%d/%Y-%H:%M:%S"))
            elif date_col:                       # sales export: a real datetime
                vals.append(stamp - timedelta(days=int(r["days_ago"])))
            for j, v in enumerate(vals, 1):
                ws.cell(i, j, v if v != "" else None)
        wb.save(downloads / fname)
    return downloads


# ── 2. header-mapped ETL for one report ───────────────────────────────────────

def etl_report(key: str, cfg: dict, portal_dir: Path, today: date, log: list, out: list) -> dict:
    tabs_layout = json.loads((SAMPLE / "workbook_tabs.json").read_text(encoding="utf-8"))
    tabs = [t for t in cfg["update_rules"]["portal_refresh"]["tabs"] if t.get("tab_type") != "device_inventory"]
    result = {"report": cfg["name"], "status": "pending", "source_files": [], "sheets_refreshed": [],
              "rows_processed": 0, "output_file": f"demo_output/{key}", "validation": {}, "errors": [],
              "warnings": [], "tabs_expected": len(tabs)}
    (OUT / key).mkdir(exist_ok=True)
    say(out, f"  {cfg['name']}")
    for tab in tabs:
        sheet = tab["workbook_sheet"]
        src = R.find_portal_file(portal_dir, tab["portal_file_pattern"])
        if src is None:
            msg = f"no export matching '{tab['portal_file_pattern']}' - tab keeps the previous refresh"
            result["sheets_refreshed"].append({"sheet": sheet, "rows_written": 0, "error": msg, "stale": True})
            say(out, f"    {sheet:<36} STALE  ({msg})")
            continue
        ws = openpyxl.load_workbook(src, read_only=True, data_only=True)[tab["portal_sheet"]]
        all_rows = list(ws.iter_rows(values_only=True))
        portal_headers = R._trim_trailing_blanks(list(all_rows[tab["portal_header_row"] - 1]))
        wb_headers = tabs_layout[sheet]
        mapping = R.build_col_mapping(portal_headers, wb_headers)
        n_data = wb_headers.index("x") if "x" in wb_headers else len(wb_headers)
        active = R._build_active_filters(tab.get("row_filter"), portal_headers, today, log)
        src_rows = [r for r in all_rows[tab["portal_header_row"]:] if r and any(v not in (None, "") for v in r)]
        kept = [r for r in src_rows if R._row_passes(r, active, today)]
        with open(OUT / key / f"{sheet}.csv", "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(wb_headers[:n_data])
            for r in kept:
                row = [None] * n_data
                for wb_i, portal_i in mapping.items():
                    if wb_i < n_data and portal_i < len(r):
                        row[wb_i] = r[portal_i]
                w.writerow(row)
        result["sheets_refreshed"].append({"sheet": sheet, "rows_written": len(kept)})
        result["rows_processed"] += len(kept)
        dropped = [h for h in portal_headers if h and str(h).strip().lower() not in
                   {str(x).strip().lower() for x in wb_headers[:n_data]}]
        say(out, f"    {sheet:<36} {len(src_rows):>4} source rows -> {len(kept):>4} kept "
                 f"({len(active)} filter(s); not mapped: {', '.join(map(str, dropped)) or '-'})")
    no_data, expected = D.count_no_data_tabs(result)
    result["tabs_no_data"] = no_data
    if no_data:
        result["status"] = "stale"
        result["warnings"].append(f"{no_data} of {expected} portal tab(s) had no fresh data (0 rows / STALE) - "
                                  "workbook is carrying the previous refresh's data.")
    else:
        result["status"] = "success"
    return result


# ── 4. transfers + dashboard ───────────────────────────────────────────────────

def acc_rows():
    """Forecasting Sheet rows in the shape transfers_and_dashboard.read_rows returns."""
    out = []
    for i, r in enumerate(read_csv("acc_forecasting_sheet.csv"), start=2):
        sales = float(r["21 Day Sales"])
        out.append(dict(row=i, store=r["Store Name"], district=r["District"], key=r["Lookupcode"],
                        sales=sales, sales7=float(r["7 Day Sales"]), stock=float(r["Total Stock"]),
                        doh=num(r["DOH 2"]), order=float(r["Order"]), sku=r["Vendor SKU"],
                        vendor=r["Vendor"], cost=float(r["Unit Cost"]), pname=r["Product Name"],
                        flag=r["Flag"], vel=sales / A.ACC_COLS["vel_div"]))
    return out


def dashboard(today: date, out: list) -> Path:
    rows = acc_rows()
    transfers = A.build_transfers(rows, 21, 42)          # target / max days on hand, as in find_workbooks
    # The aggregation below is the same as transfers_and_dashboard.run() does per workbook.
    hot, dead, dead_units, dead_value = {}, {}, 0.0, 0.0
    for x in rows:
        if x["flag"] == "STOCKOUT-SELLING":
            e = hot.setdefault(x["store"], {"n": 0, "wk": 0.0})
            e["n"] += 1
            e["wk"] += 7 * x["vel"]
        if x["flag"] == "DEAD" and x["stock"] > 0:
            e = dead.setdefault(x["district"] or "(none)", {"units": 0.0, "value": 0.0})
            e["units"] += x["stock"]
            e["value"] += x["stock"] * x["cost"]
            dead_units += x["stock"]
            dead_value += x["stock"] * x["cost"]
    ordered = [x for x in rows if x["order"] > 0]
    stats = dict(order_lines=len(ordered), order_units=sum(x["order"] for x in ordered),
                 order_cost=sum(x["order"] * x["cost"] for x in ordered),
                 stockouts=sum(1 for x in rows if x["flag"] == "STOCKOUT-SELLING"),
                 stockout_wk=sum(7 * x["vel"] for x in rows if x["flag"] == "STOCKOUT-SELLING"),
                 transfers=len(transfers), transfer_value=sum(t["value"] for t in transfers),
                 dead_units=dead_units, dead_value=dead_value,
                 rising=sum(1 for x in rows if x["flag"] == "RISING"))
    sections = [dict(label="Acc Vendor A (synthetic)", stats=stats, transfers=transfers,
                     hotlist=sorted(hot.items(), key=lambda kv: -kv[1]["wk"]),
                     dead=sorted(dead.items(), key=lambda kv: -kv[1]["value"]))]
    html_path = OUT / "Acc Ordering Daily Dashboard.html"
    html_path.write_text(A.dashboard_html(today, sections), encoding="utf-8")
    with open(OUT / "rebalance_transfers.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(transfers[0]) if transfers else ["none"])
        w.writeheader()
        w.writerows(transfers)
    same = sum(1 for t in transfers if t["same_district"])
    say(out, f"  {len(transfers)} transfer suggestion(s), {same} within the same district; "
             f"{stats['stockouts']} stockout-selling lines; {stats['dead_units']:.0f} idle units")
    say(out, f"  dashboard -> {html_path.relative_to(REPO)}")
    return html_path


# ── main ───────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--with-inventory", action="store_true", help="include the Inventory Listing export")
    args = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    today = date.today()
    out, log = [], []

    reset_workspace()
    say(out, f"DEMO RUN {today} - synthetic data only\n")

    say(out, "1. Filing portal exports by their internal Date: banner (file_exports)")
    downloads = write_exports(today, args.with_inventory)
    argv = sys.argv
    sys.argv = ["file_exports.py", str(downloads), "--apply"]
    try:
        import contextlib
        import io
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            F.main()
        say(out, "  " + buf.getvalue().strip().splitlines()[-1].lstrip("- "))
    finally:
        sys.argv = argv
    portal_dir = R.portal_daily_dir(paths.base_dir(), today)
    say(out, f"  today's export folder -> {portal_dir.relative_to(REPO) if portal_dir else 'NONE'}\n")

    say(out, "2. Header-mapped ETL with the production row filters (refresh_tabs)")
    cfg = D.load_config()
    results = [etl_report(k, cfg["reports"][k], portal_dir, today, log, out) for k in DEMO_REPORTS]

    say(out, "\n3. Stale guard and overall verdict (run_daily_refresh)")
    overall = D.compute_overall(results)
    say(out, f"  Overall: {overall['message']}")
    spath = D.write_summary(results, today, log)
    D.write_alert_file(results, overall, today)
    say(out, f"  summary -> {spath.relative_to(REPO)}")

    say(out, "\n4. Transfer suggestions and ordering dashboard (transfers_and_dashboard)")
    dashboard(today, out)

    say(out, "\n5. House-brand distribution gaps (house_brand_gap_analysis.analyse_tier)")
    hb = [dict(r, sales=float(r["sales"]), stock=float(r["stock"]), order=float(r["order"]),
               cost=float(r["cost"]), min=float(r["min"])) for r in read_csv("house_brand_sheet.csv")]
    res = G.analyse_tier(hb, "House Brand (synthetic)")
    s = res["stats"]
    say(out, f"  {s['qualifying']}/{s['stores']} stores sell speakers; {s['misseed_units']} unit(s) "
             f"mis-seeded into non-sellers; {s['gap_units']} gap unit(s) proposed across "
             f"{s['gap_stores']} store(s) (max {G.MAX_NEW_MODELS} new models per store)")
    for name in ("gaps", "misseeds"):
        if res[name]:
            with open(OUT / f"house_brand_{name}.csv", "w", newline="", encoding="utf-8") as fh:
                w = csv.DictWriter(fh, fieldnames=list(res[name][0]))
                w.writeheader()
                w.writerows(res[name])

    say(out, "\n6. Accessory order-logic health check (check_order_logic.check_file)")
    fs = read_csv("acc_forecasting_sheet.csv")
    header = tuple(fs[0].keys())
    data = dict(header=header, rows=[tuple(num(r[h]) for h in header) for r in fs],
                combos={r["Combo"]: r["Type"] for r in read_csv("sku_ordering_breakdown.csv")},
                master=collections.Counter(r["SKU Type"] for r in read_csv("sku_control.csv")))
    for sev, code, msg, samples in H.check_file("accessory_vendor_a", data):
        say(out, f"  [{sev:<4}] {code}: {msg}")
        for smp in samples[:3]:
            say(out, f"           - {smp}")

    say(out, "\n7. Device price check (check_device_prices.check)")
    model_of = {r["SKU"]: P._norm(r["Model"]) for r in read_csv("product_config.csv")}
    costs = collections.defaultdict(collections.Counter)
    for r in read_csv("aged_inventory.csv"):
        if r["Status"] == "Available" and r["SKU"] in model_of:
            costs[model_of[r["SKU"]]][round(float(r["Cost"]), 2)] += 1
    frps = collections.defaultdict(set)
    for r in read_csv("device_summary_frp.csv"):
        frps[r["Model"]].add(round(float(r["FRP"]), 2))
    priced = set(promo_prices.active_models(promo_prices.load_config(), today)[0])
    found = P.check(dict(frps=frps, costs=costs))
    if not found:
        say(out, "  every Summary FRP matches the portal cost")
    for m in found:
        say(out, f"  [FAIL] {m['model']}: Summary ${m['frp']:,.2f} vs portal ${m['portal']:,.2f} "
                 f"({m['units']} units)\n         fix: {P._fix(m['model'], m['portal'], priced)}")

    say(out, "\n8. Promo price set in force (promo_prices.active_models)")
    models, label = promo_prices.active_models(promo_prices.load_config(), today)
    say(out, f"  in force: {label}")
    for k in ("phone a2 5g", "phone b1e", "phone c1"):
        p = models.get(k, {})
        say(out, f"    {k:<14} ports {p.get('ports')}  new lines {p.get('new_lines')}  "
                 f"upgrades {p.get('upgrades')}  FRP {p.get('frp')}")

    (OUT / "demo_report.txt").write_text("\n".join(out) + "\n", encoding="utf-8")
    print(f"\nAll outputs are in {OUT.relative_to(REPO)}{'/'} and summaries/.")


if __name__ == "__main__":
    main()
