"""House Brand distribution gap analysis.

WHY THIS EXISTS
---------------
House Brand orders are driven by two things: velocity (target_doh x units/day) and
the workbook's "Minimum or Mix %" column, which seeds a store that holds none of
a product with 1 unit. Neither catches the case the user cares about - a store
that SHOULD carry a model and doesn't - and the minimum rule actively works
against it.

Measured on 2026-09-29, Tier 1-2:
  * About half of all stores sold ZERO speakers in 30 days, yet already carry
    about half of the models. They are not short of stock; they do not sell.
  * Roughly two thirds of the units the minimum rule seeded went into those
    zero-selling stores.
  * It is set on under a third of the products, and inconsistently: of two
    colourways of one speaker, the SEEDED one sells fewer units than the
    unseeded one.
  * Tier 3-4-5 has the minimum set on NO product at all.

So this reports two things the pipeline is blind to:
  MISSEEDS - minimum-rule units aimed at stores below the speaker-selling bar.
             Waste, and the quickest money.
  GAPS     - a model missing from a store that DOES sell speakers, where the
             model is proven to sell elsewhere. Capped per store, because
             "all stores don't need all models" (the Director, 2026-09-29).

DELIBERATELY READ-ONLY. It writes a CSV and returns rows; it never edits an
order quantity, a workbook or the Minimum column. Seeding is a buying decision.

Thresholds are the Director's, set 2026-09-29. They are the whole design - at
QUALIFY=1 this proposes hundreds of units, at 3 it proposes tens.
"""
import collections
import csv
import datetime
import pathlib
import sys
from typing import Optional

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]   # repo root: summaries/, state and order_history/ live here
sys.path.insert(0, str(REPO_ROOT))

from pipeline.outputs import transfers_and_dashboard as A
from pipeline.refresh import refresh_tabs as R

MIN_COL = 18                 # "Minimum or Mix %" on the Forecasting Sheet
QUALIFY_UNITS_30D = 1        # a store selling >=1 speaker/30d is a speaker seller
MAX_NEW_MODELS = 2           # never propose more than this many new models a store
MIN_SELLERS_PROVEN = 5       # a model must sell in >=5 stores to count as proven
SEED_QTY = 1                 # match the existing minimum rule's unit
OUT_DIR = REPO_ROOT / "order_history"

TIERS = (("house_brand_tier_1_2", "House Brand Tier 1-2"),
         ("house_brand_tier_3_4_5", "House Brand Tier 3-4-5"))


def _read(path: pathlib.Path, log: list):
    """Forecasting Sheet rows plus the Minimum column, from a workbook COPY.

    A copy because read-only COM against a cloud-synced .xlsb returns
    'Call was rejected by callee' and strands Excel.
    """
    import win32com.client as win32
    import shutil
    import tempfile

    tmp = pathlib.Path(tempfile.gettempdir()) / f"mpgap_{path.stem}.xlsb"
    shutil.copy2(path, tmp)
    excel = pid = None
    try:
        excel, pid = R._spawn_excel(win32)
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(tmp), UpdateLinks=0)
        ws = wb.Sheets("Forecasting Sheet")
        last = A._last_filled_row(ws, 1)
        rows = A.read_rows(excel, wb, A.HOUSE_BRAND_COLS, last)
        raw = []
        r = 2
        while r <= last:
            r2 = min(r + 20_000 - 1, last)
            raw.extend(ws.Range(ws.Cells(r, 1), ws.Cells(r2, 40)).Value)
            r = r2 + 1
        wb.Close(SaveChanges=False)
    finally:
        if excel is not None:
            R._teardown_excel(excel, pid, log)
        try:
            tmp.unlink()
        except OSError:
            pass

    out = []
    for x, rw in zip(rows, raw):
        if not x["store"] or not x["key"]:
            continue
        m = rw[MIN_COL - 1]
        x["min"] = float(m) if isinstance(m, (int, float)) else 0.0
        out.append(x)
    return out


def analyse_tier(rows: list, tier: str) -> dict:
    """Return {misseeds, gaps, stats} for one tier. Pure; no I/O."""
    units = collections.defaultdict(float)      # store -> 30d speaker units
    for x in rows:
        units[x["store"]] += x["sales"]
    stores = set(units)
    qualifying = {s for s, u in units.items() if u >= QUALIFY_UNITS_30D}

    per = collections.defaultdict(list)
    for x in rows:
        per[x["key"]].append(x)
    carriers = {k: [x for x in g if x["stock"] > 0] for k, g in per.items()}
    sellers = {k: [x for x in g if x["sales"] > 0] for k, g in per.items()}
    tot_units = {k: sum(x["sales"] for x in g) for k, g in per.items()}
    # Expected units/30d for a store that does not yet carry it: what the
    # average CARRYING store sells. Carrying stores may have been chosen well,
    # so treat this as an upper bound, not a forecast.
    exp_per_store = {k: (tot_units[k] / len(carriers[k]) if carriers[k] else 0.0)
                     for k in per}

    # --- 1. mis-seeded: the minimum rule aiming at a non-seller ---------------
    misseeds = []
    for x in rows:
        if x["stock"] > 0 or x["sales"] > 0 or x["order"] <= 0:
            continue
        if units[x["store"]] >= QUALIFY_UNITS_30D:
            continue
        misseeds.append(dict(
            tier=tier, store=x["store"], district=x["district"],
            product=x["pname"] or x["key"], sku=x["sku"], vendor=x["vendor"],
            qty=int(x["order"]), unit_cost=round(x["cost"], 2),
            value=round(x["order"] * x["cost"], 2),
            store_units_30d=round(units[x["store"]], 1),
            reason="minimum-rule seed into a store with no speaker sales"))
    misseeds.sort(key=lambda m: -m["value"])

    # --- 2. gaps: proven model missing from a qualifying store ---------------
    cand = collections.defaultdict(list)
    for x in rows:
        if x["stock"] > 0 or x["sales"] > 0:
            continue                                  # only dark cells
        if x["store"] not in qualifying:
            continue                                  # not a speaker seller
        k = x["key"]
        if len(sellers[k]) < MIN_SELLERS_PROVEN:
            continue                                  # not proven
        if x["order"] > 0:
            continue                                  # already being ordered
        cand[x["store"]].append(dict(
            tier=tier, store=x["store"], district=x["district"],
            product=x["pname"] or k, key=k, sku=x["sku"], vendor=x["vendor"],
            unit_cost=round(x["cost"], 2), qty=SEED_QTY,
            carriers=len(carriers[k]), sellers=len(sellers[k]),
            product_units_30d=round(tot_units[k], 1),
            exp_units_30d=round(exp_per_store[k], 2),
            store_units_30d=round(units[x["store"]], 1)))

    gaps = []
    for store, lst in cand.items():
        # Best first: the model a carrying store sells most of. Tie-break on
        # scarcity, so a model almost nobody carries is preferred over one
        # already everywhere.
        lst.sort(key=lambda c: (-c["exp_units_30d"], c["carriers"]))
        for rank, c in enumerate(lst[:MAX_NEW_MODELS], 1):
            c["rank_in_store"] = rank
            gaps.append(c)
    gaps.sort(key=lambda c: -c["exp_units_30d"])

    stats = dict(
        tier=tier, stores=len(stores), qualifying=len(qualifying),
        non_sellers=len(stores) - len(qualifying),
        products=len(per), cells=len(rows),
        misseed_units=sum(m["qty"] for m in misseeds),
        misseed_value=round(sum(m["value"] for m in misseeds), 2),
        gap_units=sum(g["qty"] for g in gaps),
        gap_value=round(sum(g["qty"] * g["unit_cost"] for g in gaps), 2),
        gap_stores=len({g["store"] for g in gaps}),
        capped_out=sum(max(0, len(v) - MAX_NEW_MODELS) for v in cand.values()),
        exp_units_30d=round(sum(g["exp_units_30d"] for g in gaps), 1),
    )
    return dict(misseeds=misseeds, gaps=gaps, stats=stats)


def run(day: Optional[datetime.date] = None, log: Optional[list] = None) -> dict:
    """Analyse both House Brand tiers for `day`. Writes two CSVs, edits nothing."""
    import json

    day = day or datetime.date.today()
    out = log if log is not None else []
    state_path = REPO_ROOT / "watchdog_state.json"
    try:
        state = json.loads(state_path.read_text(encoding="utf-8"))[str(day)]
    except Exception as exc:
        out.append(f"  House-brand gap: no state for {day} ({exc}) - skipped")
        return {}

    all_gaps, all_miss, all_stats = [], [], []
    for key, tier in TIERS:
        rec = state.get(key)
        if not rec or not rec.get("output_file"):
            out.append(f"  House-brand gap: {key} not in state - skipped")
            continue
        path = pathlib.Path(rec["output_file"])
        if not path.exists():
            out.append(f"  House-brand gap: {path.name} not found - skipped")
            continue
        try:
            rows = _read(path, out)
        except Exception as exc:
            out.append(f"  House-brand gap: {tier} unreadable ({exc}) - skipped")
            continue
        res = analyse_tier(rows, tier)
        all_gaps += res["gaps"]
        all_miss += res["misseeds"]
        all_stats.append(res["stats"])
        s = res["stats"]
        out.append(
            f"  House-brand gap {tier}: {s['qualifying']}/{s['stores']} stores qualify "
            f"(>={QUALIFY_UNITS_30D}u/30d) | {s['gap_units']} unit(s) proposed "
            f"across {s['gap_stores']} store(s), ~{s['exp_units_30d']:.0f}u/30d "
            f"upside | {s['misseed_units']} mis-seeded unit(s) "
            f"(${s['misseed_value']:,.0f}) into non-sellers")

    OUT_DIR.mkdir(exist_ok=True)
    if all_gaps:
        p = OUT_DIR / f"house_brand_gap_{day}.csv"
        cols = ["tier", "store", "district", "product", "sku", "vendor", "qty",
                "unit_cost", "carriers", "sellers", "product_units_30d",
                "exp_units_30d", "store_units_30d", "rank_in_store"]
        with open(p, "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=cols, extrasaction="ignore")
            w.writeheader()
            w.writerows(all_gaps)
        out.append(f"  House-brand gap: {p}")
    if all_miss:
        p = OUT_DIR / f"house_brand_misseeded_{day}.csv"
        cols = ["tier", "store", "district", "product", "sku", "vendor", "qty",
                "unit_cost", "value", "store_units_30d", "reason"]
        with open(p, "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=cols, extrasaction="ignore")
            w.writeheader()
            w.writerows(all_miss)
        out.append(f"  House-brand misseeds: {p}")
    return dict(gaps=all_gaps, misseeds=all_miss, stats=all_stats)


if __name__ == "__main__":
    d = datetime.date.fromisoformat(sys.argv[1]) if len(sys.argv) > 1 else None
    lines = []
    res = run(d, lines)
    for line in lines:
        print(line.encode("ascii", "replace").decode("ascii"))
    for s in res.get("stats", []):
        print(f"\n--- {s['tier']} ---")
        for k, v in s.items():
            if k != "tier":
                print(f"    {k:18} {v:,}" if isinstance(v, (int, float)) else f"    {k:18} {v}")
