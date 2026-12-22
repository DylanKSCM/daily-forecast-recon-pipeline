"""Accessory ordering health check - does the ORDER LOGIC still produce sane output?

WHY THIS EXISTS
---------------
The recon pipeline validates that DATA ARRIVED: tabs fresh, row counts sane,
nothing stale. It never validated that the ordering maths downstream produces
anything. Three faults found on 2026-10-15 had each been live for an unknown
period while every pass reported success, because each produced a ZERO rather
than an error:

  1. 'Sku Ordering Breakdown' spelled the Type differently from the Forecasting
     Sheet ('Bundle' vs 'Case + Glass Bundle', 'Glass' vs 'Screen Glass'). The
     Vendor SKU VLOOKUP missed, the X flag fired, and two of three accessory
     categories ordered exactly nothing - thousands of units of 30-day demand.
  2. 'Device OH Suppress Threshold' = 28 suppressed every in-stock line at any
     store holding more than that many phones, so the busiest doors ordered least.
  3. The tier files disagreed on vocabulary, so Screen Glass worked in one file
     and not the other.

COLUMNS ARE RESOLVED BY HEADER, NEVER BY POSITION
-------------------------------------------------
The first version of this file hardcoded column indices. On 2026-10-15 the
Forecasting Sheet lost its '21D Forecast' column and everything after it moved
one place left (Order AA->Z, Vendor SKU AB->AA). The checker then read the
Vendor SKU text as the order quantity, scored every row as zero, and raised 8
FAILs against files that were ordering perfectly well - including "Case + Glass
Bundle: <thousands> sold, 0 ordered" an hour after that very category was fixed.

A checker that mis-reads its input is worse than none: it cries wolf on healthy
files and would pass a broken one just as readily. So columns are found by
header name, and a sheet missing a column this needs raises a finding rather
than being guessed at. That matches the rest of the codebase - stockout_tab
finds its legend by name, promo_prices keys on model rather than row.

STRICTLY READ-ONLY. It opens copies and writes a text report. It cannot change
an order quantity.

    python pipeline/checks/check_order_logic.py              # today
    python pipeline/checks/check_order_logic.py 2026-10-15
"""
import collections
import datetime
import json
import pathlib
import shutil
import sys
import tempfile
from decimal import Decimal
from typing import Optional

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]   # repo root: summaries/, state and order_history/ live here
sys.path.insert(0, str(REPO_ROOT))

from pipeline.outputs import transfers_and_dashboard as A
from pipeline.refresh import refresh_tabs as R

REPORT_DIR = REPO_ROOT / "summaries"

WANTED = {
    "store": ("Store Name",),
    "model": ("Model",),
    "type": ("Type",),
    "lookup": ("Lookupcode",),
    "devices": ("Devices on Hand",),
    "sales30": ("30 Day Sales", "30D Sales"),
    "stock": ("Total Stock",),
    "xflag": ("X",),
    "mix": ("Minimum or Mix %",),
    "order": ("Order", "Order Qty"),
    "vsku": ("Vendor SKU",),
    "cost": ("Unit Cost",),
}
# 'model' is NOT required: House Brand has no Model column at all - its Type is
# the speaker - and the attach checks gate on devices/stock/mix/xflag anyway.
REQUIRED = ("store", "type", "lookup", "order", "vsku")
ATTACH_COLS = ("devices", "stock", "mix", "xflag")

DEAD_CATEGORY_SALES = 50        # a Type selling this much must order SOMETHING
SAMPLE = 6

# Types deliberately NOT reordered, with the reason. These are excluded from
# every FAIL and reported as INFO instead - a check that flags an intentional
# decision every day teaches you to ignore it, but hiding it entirely means
# nobody can see that a SELLING product is unstocked on purpose.
# Two kinds live here. W62 and W10 are STANDING decisions. Powerbank Standard is
# TEMPORARY - sold out at the vendor (the Director, 2026-10-16) - and must come off
# this list when stock returns, or a product selling hundreds of units a month
# across both tier files stays silently unordered. Same discipline as FREE_SHIP_ONLY in
# stockout_tab.py: "clear this list when the vendor list shows real stock again".
NOT_ORDERED = {
    "W62": "request only - premium mid-tier watch",
    "W10": "sell-through / liquidation - Vendor D kids watch, not reordering",
    "Powerbank Standard": "TEMPORARY - sold out at the vendor; REMOVE when back in stock",
}
REQUEST_ONLY = set(NOT_ORDERED)        # kept for the BREAKDOWN_ORPHAN check

# Only the accessory tiers are still a PAIR to compare - House Brand was merged
# into one file on 2026-10-16 and its tier reports are disabled.
# On 2026-11-12 the accessory tiers were replaced by one workbook per vendor,
# all built from the same template (same combos, same Type vocabulary), so
# each vendor file is compared with Vendor A the way Tier 3-4-5 was compared
# with Tier 1-2. The tier pair stays so re-running an older day still works;
# a key with no file for the day is simply skipped.
PAIRS = (("accessory_tier_1_2", "accessory_tier_3_4_5"),
         ("accessory_vendor_a", "accessory_vendor_b"),
         ("accessory_vendor_a", "accessory_vendor_c"))
ALL_KEYS = list(dict.fromkeys(k for p in PAIRS for k in p)) + ["house_brand_forecasting", "vendor_d"]

# Upper bound on Forecasting Sheet rows read. Was 60,000; a vendor file holds
# every store x every combo, which was already within a few percent of that cap
# on 2026-11-12, so a handful of new stores would have silently truncated the
# check.
MAX_FS_ROWS = 150000


def _a(s) -> str:
    return "" if s is None else str(s).encode("ascii", "replace").decode("ascii")


def _n(v) -> float:
    # COM marshals currency cells as Decimal; without this every cost reads 0.
    return float(v) if isinstance(v, (int, float, Decimal)) else 0.0


def resolve_columns(header) -> dict:
    norm = [_a(h).strip() for h in header]
    cols = {}
    for key, names in WANTED.items():
        for i, h in enumerate(norm):
            if h in names:
                cols[key] = i
                break
    return cols


def _load(path: pathlib.Path, log: list) -> Optional[dict]:
    """Forecasting Sheet header+rows and the Breakdown combos, from a COPY.

    A copy because read-only COM against a cloud-synced .xlsb returns
    'Call was rejected by callee' and strands Excel.
    """
    import win32com.client as win32

    tmp = pathlib.Path(tempfile.gettempdir()) / f"health_{path.stem}.xlsb"
    shutil.copy2(path, tmp)
    excel = pid = None
    try:
        excel, pid = R._spawn_excel(win32)
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(tmp.resolve()), UpdateLinks=0)
        if "Forecasting Sheet" not in [s.Name for s in wb.Sheets]:
            wb.Close(SaveChanges=False)
            return None
        fs = wb.Sheets("Forecasting Sheet")
        last = A._last_filled_row(fs, 1)
        width = max(int(fs.UsedRange.Columns.Count), 31)
        header = fs.Range(fs.Cells(1, 1), fs.Cells(1, width)).Value[0]
        if last > MAX_FS_ROWS:
            log.append(f"  Acc health: {path.name} Forecasting Sheet has {last:,} rows - "
                       f"only the first {MAX_FS_ROWS:,} are checked")
        rows = fs.Range(fs.Cells(2, 1), fs.Cells(min(last, MAX_FS_ROWS), width)).Value

        # SKU CONTROL is the master every file is built from (the Director, 2026-10-16),
        # so its 'SKU Type' vocabulary is the authority on what a Type is called.
        master = {}
        if "SKU CONTROL" in [s.Name for s in wb.Sheets]:
            sc = wb.Sheets("SKU CONTROL")
            m = min(int(sc.UsedRange.Rows.Count), 6000)
            mb = sc.Range(sc.Cells(1, 1), sc.Cells(m, 12)).Value
            mh = [_a(c).strip() for c in mb[0]]
            if "SKU Type" in mh:
                ti = mh.index("SKU Type")
                for r in mb[1:]:
                    t = _a(r[ti]).strip()
                    if t:
                        master[t] = master.get(t, 0) + 1

        combos = {}
        if "Sku Ordering Breakdown" in [s.Name for s in wb.Sheets]:
            sob = wb.Sheets("Sku Ordering Breakdown")
            n = sob.UsedRange.Rows.Count
            # Resolve by HEADER, never by position - the layouts differ BETWEEN
            # workbooks. Tier 1-2 / Tier 3-4-5 / Vendor D run
            #   Combo, Model, Type, Color, ...   -> Type is column 3
            # while House Brand runs
            #   Combo, Type, Color, Category, ... -> Type is column 2
            # Reading column 3 everywhere made House Brand report its COLOURS as
            # Types. That produced a false BREAKDOWN_TYPE_NOT_IN_MASTER (Black,
            # Blue, Brown, Green, Grey, LED) and a false MASTER_TYPE_UNORDERABLE
            # against every real speaker Type, every run since 2026-10-16 - while
            # all four flagged speakers were ordering normally (dozens of units
            # each on 11-05). Exactly the fault this module's own docstring warns
            # about, in this module.
            WIDE = 12
            head_row = sob.Range(sob.Cells(1, 1), sob.Cells(1, WIDE)).Value
            head = [_a(x).strip() for x in (head_row[0] if head_row else [])]
            # No positional fallback. A fallback would silently land on the
            # wrong column for any future layout and reproduce this exact bug
            # with the same invisible symptom - a healthy-looking wrong answer.
            # The call site wraps this in a bare except, so raising degrades to
            # a warning and can never fail a run or change an order. Being
            # strict here costs nothing and failing loudly is the whole point.
            if "Combo" not in head or "Type" not in head:
                raise KeyError(
                    "Sku Ordering Breakdown has no 'Combo'/'Type' header in the "
                    f"first {WIDE} columns (saw: {[h for h in head if h]}). "
                    "Refusing to guess a position - guessing is the bug this "
                    "check replaced.")
            ci, ti = head.index("Combo"), head.index("Type")
            for r in sob.Range(sob.Cells(2, 1), sob.Cells(n, WIDE)).Value:
                if r[ci]:
                    combos[_a(r[ci]).strip()] = _a(r[ti]).strip()
        wb.Close(SaveChanges=False)
    finally:
        if excel is not None:
            R._teardown_excel(excel, pid, log)
        try:
            tmp.unlink()
        except OSError:
            pass
    return dict(rows=rows, combos=combos, header=header, master=master)


def check_file(label: str, data: dict) -> list:
    out = []
    cols = resolve_columns(data["header"])
    missing = [k for k in REQUIRED if k not in cols]
    if missing:
        return [("FAIL", "COLUMNS_MISSING",
                 f"Forecasting Sheet has no column for {', '.join(missing)} - "
                 f"cannot judge this file",
                 [f"headers seen: {', '.join(_a(h) for h in data['header'] if h)[:200]}"])]

    g = lambda r, k: r[cols[k]] if k in cols else None
    combos = data["combos"]
    rows = [r for r in data["rows"] if _a(g(r, "type")).strip()]
    if not rows:
        return [("FAIL", "NO_ROWS", "Forecasting Sheet has no usable rows", [])]
    # Universal stock (Model 'None') still has a Lookupcode, SKU, sales and an
    # order, so it belongs in the lookup / SKU / dead-category tests. Only the
    # attach tests need a device.
    dev_rows = [r for r in rows
                if g(r, "model") and _a(g(r, "model")) != "None"]
    attach_ok = all(k in cols for k in ATTACH_COLS) and dev_rows

    # 1 ---- lookup integrity -------------------------------------------------
    if combos:
        miss = collections.Counter()
        for r in rows:
            lc = _a(g(r, "lookup")).strip()
            if lc and lc not in combos and _a(g(r, "type")).strip() not in NOT_ORDERED:
                miss[_a(g(r, "type"))] += 1
        if miss:
            out.append(("FAIL", "LOOKUP_MISS",
                        f"{sum(miss.values()):,} row(s) have a Lookupcode absent from "
                        f"'Sku Ordering Breakdown' - those lines can never order",
                        [f"{t or '(blank)'}: {n:,} rows"
                         for t, n in miss.most_common(SAMPLE)]))

    # 2/3 -- per-Type SKU coverage and dead categories ------------------------
    per = collections.defaultdict(lambda: [0, 0, 0.0, 0.0])
    for r in rows:
        e = per[_a(g(r, "type"))]
        e[0] += 1
        if _a(g(r, "vsku")).strip():
            e[1] += 1
        e[2] += _n(g(r, "sales30"))
        e[3] += _n(g(r, "order"))
    nosku = [(t, v) for t, v in per.items()
             if v[1] == 0 and t not in NOT_ORDERED]
    if nosku:
        out.append(("FAIL", "NO_VENDOR_SKU",
                    f"{len(nosku)} Type(s) have NO vendor SKU on any row",
                    [f"{t}: {v[0]:,} rows, {v[2]:,.0f} sold/30d, {v[3]:,.0f} ordered"
                     for t, v in sorted(nosku, key=lambda kv: -kv[1][2])[:SAMPLE]]))
    dead = [(t, v) for t, v in per.items()
            if v[2] >= DEAD_CATEGORY_SALES and v[3] == 0 and v[1] > 0
            and t not in NOT_ORDERED]
    if dead:
        out.append(("FAIL", "DEAD_CATEGORY",
                    f"{len(dead)} Type(s) have a SKU and sell, but order nothing",
                    [f"{t}: {v[2]:,.0f} sold/30d, 0 ordered"
                     for t, v in sorted(dead, key=lambda kv: -kv[1][2])[:SAMPLE]]))
    partial = [(t, v) for t, v in per.items() if 0 < v[1] < v[0]]
    if partial:
        out.append(("WARN", "PARTIAL_SKU",
                    f"{len(partial)} Type(s) have rows missing a vendor SKU",
                    [f"{t}: {v[0]-v[1]:,} of {v[0]:,} rows blank"
                     for t, v in sorted(partial,
                                        key=lambda kv: kv[1][1] - kv[1][0])[:SAMPLE]]))

    # 4/5 -- attach-based checks (device files only) --------------------------
    if attach_ok:
        by_store = collections.defaultdict(lambda: [0, 0])
        for r in dev_rows:
            e = by_store[_a(g(r, "store")).strip()]
            e[0] += 1
            if _a(g(r, "xflag")).strip() == "X":
                e[1] += 1
        blocked = [(s, v) for s, v in by_store.items() if v[0] and v[1] == v[0]]
        if blocked:
            out.append(("FAIL", "STORE_FULLY_SUPPRESSED",
                        f"{len(blocked)} store(s) have every device line suppressed",
                        [f"{s}: {v[0]:,} rows all X-flagged" for s, v in blocked[:SAMPLE]]))

        agg = collections.defaultdict(lambda: [0.0, 0.0])
        for r in dev_rows:
            e = agg[_a(g(r, "store")).strip()]
            e[0] += _n(g(r, "stock"))
            e[1] += _n(g(r, "devices")) * _n(g(r, "mix"))
        short = sorted(((s, v[0], v[1], v[0] / v[1])
                        for s, v in agg.items() if v[1] > 0), key=lambda t: t[3])
        worst = [t for t in short if t[3] < 0.5]
        if worst:
            out.append(("INFO", "ATTACH_SHORTFALL",
                        f"{len(worst)} store(s) hold under half their attach target",
                        [f"{s}: {st:,.0f} of {tg:,.0f} ({r:.0%})"
                         for s, st, tg, r in worst[:SAMPLE]]))

    # 5a --- validate both sheets against SKU CONTROL -------------------------
    master = data.get("master") or {}
    if master:
        fs_types = {_a(g(r, "type")).strip() for r in rows}
        fs_types.discard("")
        stray = sorted(t for t in fs_types
                       if t not in master and t not in NOT_ORDERED)
        if stray:
            out.append(("FAIL", "TYPE_NOT_IN_MASTER",
                        f"{len(stray)} Forecasting Sheet Type(s) do not exist in "
                        f"SKU CONTROL - the name is wrong on this sheet",
                        [f"{t}: {per.get(t,[0,0,0,0])[0]:,} rows, "
                         f"{per.get(t,[0,0,0,0])[2]:,.0f} sold/30d, "
                         f"{per.get(t,[0,0,0,0])[3]:,.0f} ordered" for t in stray[:SAMPLE]]))

        sb_types = {t for t in combos.values() if t}
        stray_sb = sorted(t for t in sb_types
                          if t not in master and t not in NOT_ORDERED)
        if stray_sb:
            out.append(("FAIL", "BREAKDOWN_TYPE_NOT_IN_MASTER",
                        f"{len(stray_sb)} 'Sku Ordering Breakdown' Type(s) do not "
                        f"exist in SKU CONTROL",
                        [f"{t}" for t in stray_sb[:SAMPLE]]))

        # a master Type that sells here but has no Breakdown row can never order
        sellers = {t: v for t, v in per.items()
                   if t in master and v[2] >= DEAD_CATEGORY_SALES
                   and t not in NOT_ORDERED}
        unorderable = sorted((t for t, v in sellers.items()
                              if t not in sb_types),
                             key=lambda t: -per[t][2])
        if unorderable:
            out.append(("FAIL", "MASTER_TYPE_UNORDERABLE",
                        f"{len(unorderable)} Type(s) exist in SKU CONTROL and sell "
                        f"here, but have no 'Sku Ordering Breakdown' row",
                        [f"{t}: {per[t][2]:,.0f} sold/30d, {master[t]} SKU(s) in "
                         f"the master, 0 ordered" for t in unorderable[:SAMPLE]]))

    # 5b --- deliberately not ordered, shown so the decision stays visible ----
    declared = [(t, v) for t, v in per.items() if t in NOT_ORDERED]
    if declared:
        out.append(("INFO", "NOT_ORDERED_BY_DESIGN",
                    f"{len(declared)} Type(s) are intentionally not reordered",
                    [f"{t}: {v[2]:,.0f} sold/30d, {v[3]:,.0f} ordered "
                     f"- {NOT_ORDERED[t]}"
                     for t, v in sorted(declared, key=lambda kv: -kv[1][2])]))

    # 6 ---- priced but never forecast ----------------------------------------
    if combos:
        have = {_a(g(r, "lookup")).strip() for r in rows}
        orphan = [(c, t) for c, t in combos.items()
                  if c not in have and t not in REQUEST_ONLY]
        if orphan:
            out.append(("WARN", "BREAKDOWN_ORPHAN",
                        f"{len(orphan)} combo(s) are priced in 'Sku Ordering Breakdown' "
                        f"but have no Forecasting Sheet rows",
                        [f"{t or '(no type)'}: {c}" for c, t in orphan[:SAMPLE]]))
    return out


def check_pair(a_lbl, a_data, b_lbl, b_data) -> list:
    """Tier files must agree on vocabulary - a mismatch breaks one file silently."""
    out = []
    ca, cb = resolve_columns(a_data["header"]), resolve_columns(b_data["header"])
    for key, name in (("type", "Type"), ("model", "Model")):
        if key not in ca or key not in cb:
            continue
        va = {_a(r[ca[key]]) for r in a_data["rows"] if _a(r[ca["type"]]).strip()}
        vb = {_a(r[cb[key]]) for r in b_data["rows"] if _a(r[cb["type"]]).strip()}
        only_a, only_b = sorted(va - vb), sorted(vb - va)
        if only_a or only_b:
            out.append(("WARN", f"TIER_DIVERGENCE_{name.upper()}",
                        f"{name} vocabulary differs between the tier files",
                        [f"only in {a_lbl}: {', '.join(only_a)[:140] or '-'}",
                         f"only in {b_lbl}: {', '.join(only_b)[:140] or '-'}"]))
    sa, sb = set(a_data["combos"]), set(b_data["combos"])
    if sa and sb and sa != sb:
        out.append(("WARN", "TIER_DIVERGENCE_COMBOS",
                    f"'Sku Ordering Breakdown' combos differ "
                    f"({len(sa - sb)} only in {a_lbl}, {len(sb - sa)} only in {b_lbl})",
                    [f"e.g. only in {a_lbl}: {', '.join(sorted(sa - sb)[:3]) or '-'}",
                     f"e.g. only in {b_lbl}: {', '.join(sorted(sb - sa)[:3]) or '-'}"]))
    return out


def run(day: Optional[datetime.date] = None, log: Optional[list] = None) -> dict:
    day = day or datetime.date.today()
    out = log if log is not None else []
    try:
        state = json.loads((REPO_ROOT / "watchdog_state.json")
                           .read_text(encoding="utf-8"))[str(day)]
    except Exception as exc:
        out.append(f"  Acc health: no state for {day} ({exc}) - skipped")
        return {}

    loaded, findings = {}, []
    for key in ALL_KEYS:
        rec = state.get(key)
        if not rec or not rec.get("output_file"):
            continue
        p = pathlib.Path(rec["output_file"])
        if not p.exists():
            continue
        try:
            d = _load(p, out)
        except Exception as exc:
            out.append(f"  Acc health: {p.name} unreadable ({exc})")
            continue
        if not d:
            continue
        loaded[key] = d
        for sev, code, msg, samples in check_file(key, d):
            findings.append(dict(file=key, severity=sev, code=code,
                                 message=msg, samples=samples))

    for a_key, b_key in PAIRS:
        if a_key in loaded and b_key in loaded:
            for sev, code, msg, samples in check_pair(a_key, loaded[a_key],
                                                      b_key, loaded[b_key]):
                findings.append(dict(file=f"{a_key} vs {b_key}", severity=sev,
                                     code=code, message=msg, samples=samples))

    rank = {"FAIL": 0, "WARN": 1, "INFO": 2}
    findings.sort(key=lambda f: (rank.get(f["severity"], 3), f["file"]))
    fails = sum(1 for f in findings if f["severity"] == "FAIL")

    lines = [f"ACCESSORY ORDER HEALTH - {day}", "=" * 72,
             f"  files checked: {', '.join(loaded) or 'none'}", ""]
    if not findings:
        lines.append("  no findings - ordering logic looks healthy")
    for f in findings:
        lines.append(f"[{f['severity']:<4}] {f['code']}  ({f['file']})")
        lines.append(f"        {f['message']}")
        for s in f["samples"]:
            lines.append(f"          - {s}")
        lines.append("")
    REPORT_DIR.mkdir(exist_ok=True)
    path = REPORT_DIR / f"acc_order_health_{day}.txt"
    path.write_text("\n".join(lines), encoding="utf-8")

    out.append(f"  Acc health: {len(findings)} finding(s), {fails} FAIL -> {path}")
    return dict(findings=findings, fails=fails, path=path)


if __name__ == "__main__":
    d = datetime.date.fromisoformat(sys.argv[1]) if len(sys.argv) > 1 else None
    lines = []
    res = run(d, lines)
    for line in lines:
        print(_a(line))
    for f in res.get("findings", []):
        print(f"\n[{f['severity']}] {f['code']}  ({f['file']})")
        print(f"    {f['message']}")
        for s in f["samples"]:
            print(f"      - {_a(s)}")
