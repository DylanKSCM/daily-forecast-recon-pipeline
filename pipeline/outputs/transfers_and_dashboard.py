"""Post-refresh ordering analytics.

Runs after the daily forecasting refresh (called by run_daily_refresh, or
standalone: python pipeline/outputs/transfers_and_dashboard.py [YYYY-MM-DD]). For the current
day's Acc Forecasting + House Brand files it:

  1. Computes overstock/dead -> stockout TRANSFER suggestions per SKU
     (same district preferred) and writes them to a "Rebalance" sheet
     in each workbook.
  2. Ranks DEAD-stock value (units x unit cost) by district/store.
  3. Appends today's order lines to order_history\\acc_orders.csv —
     the raw material for the future order-effectiveness feedback loop.
  4. Generates the self-contained "Acc Ordering Daily Dashboard.html"
     next to the forecasting files.

Read-mostly: the only workbook change is the Rebalance sheet.
"""
import csv
import html as H
import sys
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

_REPO_ROOT = Path(__file__).resolve().parents[2]   # so `pipeline` imports work when run as a script
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

# reuse the zombie-proof Excel lifecycle helpers (single source of truth)
from pipeline.refresh.refresh_tabs import (_spawn_excel, _teardown_excel, _save_with_retry,
                              disable_autosave, restore_autosave)

from pipeline import paths
ACC_DIR = paths.folder("acc_forecasting")        # config-driven (recon_config.json)
HIST_DIR = paths.REPO / "order_history"
CSS_PATH = paths.REPO / "assets" / "dashboard.css"

MONTH_DIR_FMT = "%B %y"          # "July 26"
ACC_NAME_FMT = "Acc Forecasting %m-%d-26.xlsb"
# One accessory workbook per vendor since 2026-11-12 (see find_workbooks).
ACC_VENDORS = ("Vendor A", "Vendor B", "Vendor C")


def month_dir(day: date) -> Path:
    return ACC_DIR / day.strftime("%B %y")


def find_workbooks(day: date):
    """Return [(label, path, cols, target_doh, max_doh), ...] to analyse.

    Accessory Forecasting was split into Tier 1-2 / Tier 3-4-5 on 2026-08-19 and
    the combined file retired, so this looked for a file that no longer gets
    built and silently skipped the whole accessory side (observed 2026-08-20:
    "Acc Forecasting 08-20-26.xlsb not found — skipped", no Rebalance sheets and
    no accessory data on the dashboard).

    The tier files are structurally identical to the old combined file — same
    sheets, same Forecasting Sheet columns — so ACC_COLS applies unchanged; only
    the store list differs. Falls back to the combined file when the tier files
    aren't present, so re-running an older day still works.

    On 2026-11-12 the Director dropped the accessory tier split for one workbook
    per vendor (ACC_VENDORS). Those carry the tier files' Forecasting Sheet
    headers exactly (verified 11-12), so ACC_COLS applies to them too. They
    are preferred over the tier files: 11-12 itself has both (the 11:00 pass
    built tier files, the 1 PM pass the vendor files), and analysing both
    would put two copies of the same stores on the dashboard.
    """
    d = month_dir(day)
    stamp = day.strftime("%m-%d-%y")
    out = []

    # Each family: candidate file groups in order of preference. The first
    # group with ANY file present is analysed and the rest are skipped, so
    # re-running an older day still analyses whatever existed then. Labels are
    # unchanged for the older layouts: acc_orders.csv de-dupes on them.
    acc_vendor = [(f"Acc {v}", d / f"Acc Forecasting {stamp} {v}.xlsb") for v in ACC_VENDORS]
    for cols, tgt, mx, groups in [
        (ACC_COLS, 21, 42, [                                           # Accessory
            acc_vendor,
            [(f"Acc Tier {t}", d / f"Acc Forecasting {stamp} Tier {t}.xlsb")
             for t in ("1-2", "3-4-5")],
            [("Acc Forecasting", d / f"Acc Forecasting {stamp}.xlsb")],
        ]),
        (HOUSE_BRAND_COLS, 21, 45, [                                            # House Brand
            [(f"House Brand Tier {t}", d / f"Acc Forecasting {stamp} House Brand Tier {t}.xlsb")
             for t in ("1-2", "3-4-5")],
            [("House Brand", d / f"Acc Forecasting {stamp} House Brand.xlsb")],
        ]),
    ]:
        for group in groups:
            found = [(lbl, p) for lbl, p in group if p.exists()]
            if found:
                out.extend((lbl, p, cols, tgt, mx) for lbl, p in found)
                break
    return out


# Column maps (1-based) per workbook flavor
# Verified against live headers 2026-10-20. The 10-15 template dropped the
# '21D Forecast' column, moving everything from 'Order' onward left by one;
# order/sku/vendor/cost/pname/flag were corrected 2026-10-27 (order had been
# landing on the TEXT 'Vendor SKU', which num() reads as 0 and zeroed every Acc
# metric for twelve days). sales=11 ('21 Day Sales', paired with vel_div=21.0)
# and doh=20 ('DOH 2') are intentional - do not "align" them to House Brand's.
ACC_COLS = dict(store=2, district=3, model=4, type=5, color=6, key=8, sales=11,
                sales7=12, instock=17, pos=18, stock=19, doh=20, order=26,
                sku=27, vendor=28, cost=29, pname=40, flag=41, vel_div=21.0)
HOUSE_BRAND_COLS = dict(store=2, district=3, model=4, type=4, color=5, key=7, sales=8,
               sales7=9, vel=17, instock=12, pos=13, stock=14, doh=11, order=21,
               sku=22, vendor=23, cost=24, pname=35, flag=38, vel_div=30.0)


def _last_filled_row(ws, col: int) -> int:
    """Last non-empty row in a column, IGNORING any AutoFilter.

    This used xlUp (End(-4162)), which stops at the last VISIBLE row. Acc
    Forecasting Tier 1-2 carries a saved AutoFilter, so on 2026-09-10 it
    returned only the visible rows, and the Rebalance sheet, order history and
    dashboard for that tier silently skipped over a third of the sheet.
    Verified 2026-09-11 on a copy: xlUp stopped short, this function did not.

    Range.Value returns hidden rows too, so read the column down to the
    UsedRange bottom and scan in Python. Deliberately NOT ShowAllData(): that
    would clear the user's saved filter when the workbook is saved.
    """
    ur = ws.UsedRange
    bottom = ur.Row + ur.Rows.Count - 1
    vals = ws.Range(ws.Cells(1, col), ws.Cells(bottom, col)).Value
    if not isinstance(vals, tuple):
        return 1 if vals not in (None, "") else 0
    for i in range(len(vals) - 1, -1, -1):
        if vals[i][0] not in (None, ""):
            return i + 1
    return 0


def read_rows(excel, wb, cols, last_row):
    ws = wb.Sheets("Forecasting Sheet")
    maxc = max(v for k, v in cols.items() if isinstance(v, int))
    rows = []
    r = 2
    while r <= last_row:
        r2 = min(r + 20_000 - 1, last_row)
        block = ws.Range(ws.Cells(r, 1), ws.Cells(r2, maxc)).Value
        for j, raw in enumerate(block):
            if raw[0] in (None, ""):
                continue
            g = lambda name: raw[cols[name] - 1] if isinstance(cols.get(name), int) else None
            # COM marshals currency-formatted cells as Decimal — accept it
            num = lambda v: float(v) if isinstance(v, (int, float, Decimal)) else 0.0
            vel = num(g("vel")) if "vel" in cols else num(g("sales")) / cols["vel_div"]
            rows.append(dict(
                row=r + j, store=str(g("store") or ""), district=str(g("district") or ""),
                key=str(g("key") or ""), sales=num(g("sales")), sales7=num(g("sales7")),
                stock=num(g("stock")), doh=g("doh"), order=num(g("order")),
                sku=str(g("sku") or ""), vendor=str(g("vendor") or ""), cost=num(g("cost")),
                pname=str(g("pname") or ""), flag=str(g("flag") or ""), vel=vel,
            ))
        r = r2 + 1
    return rows


def build_transfers(rows, target_doh, max_doh):
    """Greedy same-district-first matching of donors to stockout receivers."""
    by_key = {}
    for x in rows:
        by_key.setdefault(x["key"], []).append(x)
    transfers = []
    for key, group in by_key.items():
        receivers = [x for x in group if x["flag"] == "STOCKOUT-SELLING"]
        if not receivers:
            continue
        donors = []
        for x in group:
            if x["flag"] == "OVERSTOCK":
                keep = round(max_doh * max(x["vel"], 0.02))
                excess = int(x["stock"] - keep)
            elif x["flag"] == "DEAD" and x["stock"] > 1:
                excess = int(x["stock"] - 1)   # leave 1 presentation unit
            else:
                continue
            if excess >= 1:
                donors.append({**x, "excess": excess})
        if not donors:
            continue
        receivers.sort(key=lambda x: -x["vel"])
        for rec in receivers:
            need = max(1, round(target_doh * max(rec["vel"], 0.02)))
            for same_district in (True, False):
                if need <= 0:
                    break
                pool = [d for d in donors if d["excess"] > 0 and
                        (d["district"] == rec["district"]) == same_district]
                pool.sort(key=lambda d: (-int(d["flag"] == "DEAD"), -d["excess"]))
                for d in pool:
                    if need <= 0:
                        break
                    qty = min(d["excess"], need)
                    d["excess"] -= qty
                    need -= qty
                    transfers.append(dict(
                        key=key, pname=rec["pname"] or d["pname"], sku=d["sku"],
                        from_store=d["store"], from_district=d["district"], from_flag=d["flag"],
                        from_doh=d["doh"], to_store=rec["store"], to_district=rec["district"],
                        qty=qty, value=round(qty * d["cost"], 2),
                        rec_weekly=round(7 * rec["vel"], 1),
                        same_district=same_district,
                    ))
    transfers.sort(key=lambda t: -t["rec_weekly"])
    return transfers


def write_rebalance_sheet(excel, wb, transfers, day):
    names = [wb.Sheets(i + 1).Name for i in range(wb.Sheets.Count)]
    if "Rebalance" in names:
        ws = wb.Sheets("Rebalance")
        ws.Cells.ClearContents()
    else:
        ws = wb.Sheets.Add(After=wb.Sheets("Forecasting Sheet"))
        ws.Name = "Rebalance"
    hdr = ["Product", "SKU", "Combo", "From Store", "From District", "Donor Type",
           "Donor DoH", "To Store", "To District", "Qty", "Value $", "Receiver u/wk",
           "Same District"]
    ws.Range(ws.Cells(1, 1), ws.Cells(1, len(hdr))).Value = [hdr]
    ws.Cells(1, len(hdr) + 2).Value = f"Generated {day} — transfers cover stockout-selling stores from overstock/dead stock"
    if transfers:
        data = [[t["pname"], t["sku"], t["key"], t["from_store"], t["from_district"],
                 t["from_flag"], t["from_doh"] if isinstance(t["from_doh"], (int, float)) else str(t["from_doh"]),
                 t["to_store"], t["to_district"], t["qty"], t["value"], t["rec_weekly"],
                 "YES" if t["same_district"] else ""] for t in transfers]
        ws.Range(ws.Cells(2, 1), ws.Cells(1 + len(data), len(hdr))).Value = data
    ws.Rows(1).Font.Bold = True
    return len(transfers)


def append_history(day, label, rows):
    HIST_DIR.mkdir(exist_ok=True)
    f = HIST_DIR / "acc_orders.csv"
    exists = f.exists()
    kept = []
    if exists:
        with open(f, newline="", encoding="utf-8") as fh:
            rd = list(csv.reader(fh))
        kept = [r for r in rd[1:] if not (r and r[0] == str(day) and r[1] == label)]
    with open(f, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["date", "workbook", "store", "district", "combo", "vendor",
                    "sku", "sales_window", "velocity_per_day", "stock", "order_units",
                    "unit_cost", "flag"])
        w.writerows(kept)
        for x in rows:
            if x["order"] > 0:
                w.writerow([day, label, x["store"], x["district"], x["key"], x["vendor"],
                            x["sku"], x["sales"], round(x["vel"], 4), x["stock"],
                            x["order"], x["cost"], x["flag"]])
    return sum(1 for x in rows if x["order"] > 0)


def esc(s):
    return H.escape(str(s), quote=True)


def dashboard_html(day, sections):
    css = CSS_PATH.read_text(encoding="utf-8")
    body = ""
    for sec in sections:
        s = sec["stats"]
        body += f"""
<div class="stit">📁 {esc(sec['label'])}</div>
<div class="kg" style="grid-template-columns:repeat(6,1fr)">
  <div class="cd kc kg1"><div class="kl">Order Units</div><div class="kv">{s['order_units']:,.0f}</div><div class="ks">{s['order_lines']:,} lines</div></div>
  <div class="cd kc kg1"><div class="kl">Order Cost</div><div class="kv">${s['order_cost']:,.0f}</div><div class="ks">today's buy</div></div>
  <div class="cd kc kg2"><div class="kl">Stockout-Selling</div><div class="kv">{s['stockouts']:,}</div><div class="ks">~{s['stockout_wk']:,.0f} u/wk demand</div></div>
  <div class="cd kc kg2"><div class="kl">Transfers Suggested</div><div class="kv">{s['transfers']:,}</div><div class="ks">${s['transfer_value']:,.0f} moved from overstock</div></div>
  <div class="cd kc kg3"><div class="kl">Dead Stock</div><div class="kv">${s['dead_value']:,.0f}</div><div class="ks">{s['dead_units']:,.0f} units idle</div></div>
  <div class="cd kc kg4"><div class="kl">Rising SKUs</div><div class="kv">{s['rising']:,}</div><div class="ks">accelerating lines</div></div>
</div>"""
        def table(title, headers, rows_html, note=""):
            return (f'<div class="stit" style="font-size:.95rem">{title}</div>'
                    f'{f"<p style=\'font-size:.72rem;color:var(--txt2);margin:-6px 0 6px\'>{note}</p>" if note else ""}'
                    f'<div class="cd tw"><table><thead><tr>'
                    + "".join(f"<th>{h}</th>" for h in headers)
                    + f"</tr></thead><tbody>{rows_html}</tbody></table></div>")
        rows_html = "".join(
            f'<tr><td class="nc">{esc(t["pname"])}</td><td>{esc(t["sku"])}</td>'
            f'<td>{esc(t["from_store"])}</td><td>{esc(t["from_flag"])}</td>'
            f'<td>{esc(t["to_store"])}</td><td class="ar">{t["qty"]}</td>'
            f'<td class="ar">${t["value"]:,.0f}</td><td class="ar">{t["rec_weekly"]}</td>'
            f'<td>{"✔" if t["same_district"] else "cross-district"}</td></tr>'
            for t in sec["transfers"][:250])
        body += table(f"🔄 Transfer suggestions — {esc(sec['label'])}",
                      ["Product", "SKU", "From", "Donor", "To (stockout)", "Qty", "Value", "Rcvr u/wk", "District"],
                      rows_html, "Overstock/dead stock moved to stores currently selling with empty shelves. Full list on the workbook's Rebalance tab.")
        rows_html = "".join(
            f'<tr><td class="nc">{esc(st)}</td><td class="ar">{c["n"]}</td><td class="ar">{c["wk"]:,.0f}</td></tr>'
            for st, c in sec["hotlist"][:40])
        body += table(f"🔥 Stockout hotlist — {esc(sec['label'])}",
                      ["Store", "SKUs out while selling", "Est units/wk at risk"], rows_html)
        rows_html = "".join(
            f'<tr><td class="nc">{esc(d)}</td><td class="ar">{v["units"]:,.0f}</td><td class="ar">${v["value"]:,.0f}</td></tr>'
            for d, v in sec["dead"][:40])
        body += table(f"🪦 Dead stock by district — {esc(sec['label'])}",
                      ["District", "Idle units", "Idle value"], rows_html,
                      "Stock with zero sales in the window. Transfer, markdown, or RTV candidates.")
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Accessory Ordering Daily Dashboard</title><style>{css}</style></head><body>
<div class="ctr">
<div class="hdr"><div class="hdr-l"><div class="hdr-t">
<h1>Accessory Ordering Daily Dashboard</h1>
<p>Data as of {day} · generated {datetime.now():%Y-%m-%d %H:%M} · from the daily forecasting refresh</p>
</div></div>
<div class="hdr-r"><button class="tb" onclick="var e=document.documentElement;e.setAttribute('data-theme',e.getAttribute('data-theme')==='dark'?'':'dark')">🌙 Theme</button></div></div>
{body}
</div></body></html>"""


def run(day: date, log=None, skip_paths=None):
    """skip_paths: workbooks whose data refresh did NOT persist to disk.

    Analytics opens each workbook and SAVES a Rebalance sheet into it. If the
    upstream refresh failed to save, doing that writes a Rebalance sheet over a
    workbook holding stale/partial portal data — and bumps its mtime, so the file
    looks freshly updated when it isn't. That happened on 2026-08-24: both
    accessory tier files saved at 12:09 by analytics while two of their portal tabs
    were empty on disk. Skip those workbooks entirely.
    """
    import win32com.client as win32   # Windows + Excel only; imported here so the
                                      # pure helpers above import anywhere
    out = log if log is not None else []
    targets = find_workbooks(day)
    excel, excel_pid = _spawn_excel(win32)  # tracked pid for guaranteed teardown
    excel.Visible = False
    excel.DisplayAlerts = False
    sections = []
    try:
        skip = {str(Path(p)).lower() for p in (skip_paths or [])}
        for label, path, cols, tgt, mx in targets:
            if not path.exists():
                out.append(f"  Analytics: {path.name} not found — skipped")
                continue
            if str(path).lower() in skip:
                out.append(f"  Analytics {label}: SKIPPED — its refresh did not persist to disk; "
                           f"refusing to write a Rebalance sheet over stale/partial data")
                continue
            wb = excel.Workbooks.Open(str(path), ReadOnly=False, UpdateLinks=0)
            autosave_was_on = disable_autosave(wb)   # explicit saves only (2026-11-23)
            # Derive the Forecasting Sheet extent instead of hardcoding it: the
            # tier files are very different sizes (Tier 1-2 is several times
            # Tier 3-4-5) and the old fixed constants would over-read one and
            # risk truncating the other. Must be FILTER-proof, not just gap-proof:
            # see _last_filled_row.
            _ws = wb.Sheets("Forecasting Sheet")
            try:
                last_row = _last_filled_row(_ws, 1)
            except Exception:
                last_row = 100_000   # fallback ceiling if the extent scan fails
            if last_row < 2:
                last_row = 2
            out.append(f"  Analytics {label}: Forecasting Sheet rows 2..{last_row:,}")
            rows = read_rows(excel, wb, cols, last_row)
            transfers = build_transfers(rows, tgt, mx)
            n_tr = write_rebalance_sheet(excel, wb, transfers, day)
            if not _save_with_retry(wb, out):
                out.append(f"  Analytics {label}: Rebalance sheet NOT saved (file busy) — retried and gave up")
            restore_autosave(wb, autosave_was_on)
            wb.Close(SaveChanges=False)
            n_hist = append_history(day, label, rows)

            hot = {}
            for x in rows:
                if x["flag"] == "STOCKOUT-SELLING":
                    e = hot.setdefault(x["store"], {"n": 0, "wk": 0.0})
                    e["n"] += 1
                    e["wk"] += 7 * x["vel"]
            hotlist = sorted(hot.items(), key=lambda kv: -kv[1]["wk"])
            dead = {}
            dead_units = dead_value = 0.0
            for x in rows:
                if x["flag"] == "DEAD" and x["stock"] > 0:
                    e = dead.setdefault(x["district"] or "(none)", {"units": 0.0, "value": 0.0})
                    e["units"] += x["stock"]
                    e["value"] += x["stock"] * x["cost"]
                    dead_units += x["stock"]
                    dead_value += x["stock"] * x["cost"]
            stats = dict(
                order_lines=sum(1 for x in rows if x["order"] > 0),
                order_units=sum(x["order"] for x in rows if x["order"] > 0),
                order_cost=sum(x["order"] * x["cost"] for x in rows if x["order"] > 0),
                stockouts=sum(1 for x in rows if x["flag"] == "STOCKOUT-SELLING"),
                stockout_wk=sum(7 * x["vel"] for x in rows if x["flag"] == "STOCKOUT-SELLING"),
                transfers=n_tr, transfer_value=sum(t["value"] for t in transfers),
                dead_units=dead_units, dead_value=dead_value,
                rising=sum(1 for x in rows if x["flag"] == "RISING"),
            )
            sections.append(dict(label=label, stats=stats, transfers=transfers,
                                 hotlist=hotlist,
                                 dead=sorted(dead.items(), key=lambda kv: -kv[1]["value"])))
            out.append(f"  Analytics {label}: {n_tr:,} transfers (${stats['transfer_value']:,.0f}), "
                       f"{stats['stockouts']:,} stockouts, dead ${dead_value:,.0f}, {n_hist:,} order lines logged")
    finally:
        _teardown_excel(excel, excel_pid, out)  # Quit + force-kill lingering pid
    if sections:
        html_path = ACC_DIR / "Acc Ordering Daily Dashboard.html"
        html = dashboard_html(day, sections)
        # (Production also applied an optional in-house visual skin here; it is
        # a separate project and not included. The dashboard renders without it.)
        html_path.write_text(html, encoding="utf-8")
        out.append(f"  Dashboard: {html_path}")
    return out


if __name__ == "__main__":
    day = date.fromisoformat(sys.argv[1]) if len(sys.argv) > 1 else date.today()
    for line in run(day):
        print(line)
