"""Stockouts tab for the Device Forecasting workbook.

DEVICE FILE ONLY — deliberately not added to the accessory / tier / House Brand
files (user, 2026-08-19).

STOCKOUT: a store has sold out of a CURRENT device that is being ordered, so it
could use an extra order:

    model is in the Summary sheet's lineup      -> a current, orderable model
    AND not flagged Sell Through / OUT OF STOCK -> can actually be reordered
    AND not on the NO_REPLENISH list            -> deliberately not reordered
    AND Type <> Watch                           -> Watches are never ordered
    AND Type <> Internet Gateway                -> home internet has its own daily file
    AND Total Stock = 0                         -> sold out (includes transit)
    AND 30D Sales > 0                           -> it actually sells there

Why the Summary lineup rather than the per-row 'X' suppression flag: that flag
marks roughly two thirds of all rows and leaves only the handful already ordered
today, which hides every store that actually needs an extra order.

Why colours: the workbook records model status by CELL FORMATTING against a
legend in Summary column A, not by list membership. Reading the fills keeps this
in sync with whatever is flagged in the sheet — verified 2026-08-19: it exactly
reproduced the user's own sell-through list, and picked up two models flagged
OUT OF STOCK mid-session with no code change.

Hierarchy columns come from the workbook's own masterlist fields on Store
Forecasting (AK Region, AO Market, AM Sub Market, AN District), mirroring ML.
The tab is written as a NEW sheet, so Store Forecasting's AutoFilter
visible-cells-only write trap does not apply.
"""
from datetime import date, datetime
from pathlib import Path
from typing import Optional

TAB = "Stockouts"

# Fallback only — used if the colour legend cannot be read (e.g. it was renamed).
SELL_THROUGH_FALLBACK = [
    "Phone E1 Lite", "Phone F1", "Phone F2 Air", "Phone G1 Power", "Phone G2 Edge",
]

# The Summary legend is located by CONTENT, not by row number. A legend row is
# any cell in column A whose text reads like a category name and whose fill is
# not white — the row is painted the colour it names, so it defines that colour.
#
# It used to be read from the fixed rows A31:A33. That was off by one: the real
# legend sits at A30:A32, so "Sell Through - NO Replenish - EOL" (colour
# 8503551) was never picked up, and every model painted with it (six end-of-life
# models) fell through as orderable and filled the tab with rows for devices
# that are deliberately not reordered (found 2026-08-25). Row numbers move when
# the Summary block is edited; category names don't.
LEGEND_KEYWORDS = ("sell through", "no replenish", "out of stock",
                   "direct fulfillment", "focus device")
# A model whose legend category matches any of these cannot be reordered.
# "Focus Devices for Promo" is deliberately absent — those ARE orderable.
EXCLUDE_CATS = ("sell through", "no replenish", "eol", "out of stock",
                "direct fulfillment")
WHITE = 16777215
SCAN_LAST = 260          # Summary blocks repeat per tier; scan past all of them

# Models the user has said are not being replenished, applied ALWAYS as a
# backstop to the legend (user, 2026-08-25). With the legend read correctly the
# workbook already flags all of these, so each entry should be redundant — the
# build logs any entry the legend does NOT flag, so if this list ever becomes
# the only thing suppressing a model, that shows up instead of going silent.
NO_REPLENISH = [
    "Phone E1 Lite",
    "Phone F2 Air",
    "Phone G1 Power",
    "Phone G2 Edge",
    "Phone F1",
]
NO_REPLENISH_CAT = "Not replenished (by request)"

# Models that ARE available but only by direct fulfilment / free ship, so no
# store order can be placed against them. Kept separate from NO_REPLENISH
# because the reason is temporary stock status, not an EOL decision — clear this
# list when the vendor list shows real stock again.
#
# A flagship model was added 2026-08-26: the vendor list moved all of its
# colourways to FREE SHIP. It stays painted "Focus Devices for Promo" in the
# Summary on purpose — the promo flag is still true, it just cannot be
# store-replenished, and suppressing it here rather than repainting keeps that
# distinction (the Director's call, 2026-08-26). It was carrying almost every
# needs-order row in both tier files. It was removed 2026-09-08 (all colourways
# back to IN STOCK), and the current entry added the same day.
#
# The current entry is the lead device on the promo rundown, so its Summary row
# is painted "Focus Devices for Promo" — which REPLACES the OUT OF STOCK colour
# it used to carry. Its actual stock is FREE SHIP or Out of Stock in every
# colourway, i.e. nothing a store can order. Without this entry the repaint
# would silently turn a promo hero with no stock into order recommendations.
# Remove it when the vendor list shows real stock.
FREE_SHIP_ONLY = [
    "Phone B1e",
]

# Models with no sellable stock at all - sold out everywhere, not EOL and not
# free-ship. Separate from both other lists because the reason is temporary and
# the fix is different: clear these the moment the vendor list shows stock.
#
# Two flagship models added 2026-10-13 (the Director: both "are sold out"). One
# was ORDERABLE in all three device files and unpriced, so it was generating
# order recommendations for a phone nobody can get. The other had been on
# FREE_SHIP_ONLY since 09-28, when its colourways were split between FREE SHIP
# and Out of Stock; it is now simply sold out, so it moves here and the
# Stockouts tab stops giving a stale reason.
SOLD_OUT = [
    "Phone B2 Pro",
    "Phone B2 Pro Max",
]
SOLD_OUT_CAT = "Sold out - no stock to order"
FREE_SHIP_CAT = "FREE SHIP only - no store order"

# Models carried in more than one colourway where only ONE colourway has a
# Store Forecasting row. That sheet is keyed by SKU, so the other colourways'
# stock and sales were invisible here: on 2026-10-27 a flip phone's row covered
# one colourway only, while most of that model's stock sat in the second
# colourway - so most of the stores this tab called "out" of the model were
# holding one, and stores that sell the second colourway and had none were
# never flagged. For a model listed here a store is a stockout only when EVERY
# colourway is at zero (the Director, 2026-10-27: make sure both colours are
# taken into account in terms of stocking out).
#
# The colourways come from Product Config's Model column, so a new colour is
# picked up with no code change. Deliberately an explicit list, not every model:
# "Tablet T1" and "Data Plan" also share a Model across SKUs, but those are
# different products (two tablet sizes, two hotspot models), not colours.
# Product types this tab never lists. Watches are never ordered. Internet
# Gateways are home internet: they are X'd out of these files and ordered from
# their own daily home-internet summary + order file (a separate automation),
# so listing them here would only repeat that file as "NEEDS ORDER" rows
# (the Director, 2026-10-29: drop home-internet stockouts here, since a separate
# daily file already catches that data). Matched on Store Forecasting's Type
# column, so a new gateway SKU is covered without a code change.
EXCLUDED_TYPES = ("watch", "internet gateway")

COUNT_ALL_COLOURS = [
    "Flip D1",
]
# The roll-up recomputes the sheet's own formulas from the raw tabs. It is only
# trusted when that reproduces the sheet for the colourway that DOES have a row;
# below this share of rows it is skipped, loudly, and the tab counts per row.
ROLLUP_MIN_AGREEMENT = 0.95
_NO_EXTRA = dict(onhand=0.0, po=0.0, s30=0.0, s21=0.0, s7=0.0, qty=0.0, label="")

SRC = {"id": "A", "store": "B", "pname": "C", "device": "D", "type": "E", "sku": "F",
       "s30": "H", "s21": "I", "s7": "J", "avg": "M", "onhand": "N", "po": "O", "stock": "P",
       "qty": "AA", "tier": "AH", "region": "AK", "submkt": "AM", "district": "AN",
       "market": "AO"}
HDR = ["Region", "Market", "Sub Market", "District", "Store ID", "Store", "Tier",
       "Device", "Product Name", "SKU",
       "On Hand", "In Transit", "Total Stock", "30D Sales", "7D Sales", "Avg/Day",
       "Wk Units at Risk", "Ordered Today", "Status"]
WIDTHS = [18, 20, 20, 18, 9, 22, 8, 18, 34, 11, 9, 10, 11, 10, 9, 9, 15, 13, 15]


def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return 0.0
    s = str(v).strip().replace("$", "").replace(",", "")
    if s in ("", "-", "--"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _txt(v):
    return "" if v is None else str(v).strip()


def _norm(v):
    """Match key for model names: case- and whitespace-insensitive.

    The workbook is inconsistent about capitalisation ("Phone g2 edge" on
    Store Forecasting vs "Phone G2 Edge" on Summary), so exact matching
    would silently miss.
    """
    return " ".join(str(v).split()).lower()


def _read_lineup(sm, log):
    """Return (orderable_model_set_normalised, {model: excluded_category})."""
    # Pass 1 — find the legend by name, wherever it sits.
    legend = {}
    for r in range(1, SCAN_LAST + 1):
        c = sm.Cells(r, 1)
        v = _txt(c.Value)
        if not v:
            continue
        if any(k in v.lower() for k in LEGEND_KEYWORDS):
            col = int(c.Interior.Color)
            if col != WHITE:
                legend[col] = v
    labels = {_norm(v) for v in legend.values()}

    # Pass 2 — classify every model. The Summary repeats the model list once per
    # tier block; a model flagged in ANY block is treated as flagged everywhere,
    # so an un-painted duplicate can't quietly re-enable it.
    lineup, flagged, names = set(), {}, {}
    for r in range(1, SCAN_LAST + 1):
        c = sm.Cells(r, 1)
        v = _txt(c.Value)
        if not v or v.lower() in ("model", "total", "grand total"):
            continue
        if v.lower().startswith("tier") or v[:1].isdigit() or "2026-" in v:
            continue
        if _norm(v) in labels:
            continue
        n = _norm(v)
        names.setdefault(n, v)
        cat = legend.get(int(c.Interior.Color), "")
        if any(k in cat.lower() for k in EXCLUDE_CATS):
            flagged[n] = cat
        else:
            lineup.add(n)
    for n in flagged:
        lineup.discard(n)
    excluded = {names[n]: cat for n, cat in flagged.items()}

    if not legend:
        log.append("    Stockouts: WARNING no legend row matched a known category name — "
                   "the legend may have been renamed; falling back to the hardcoded "
                   "sell-through list")
        for m in SELL_THROUGH_FALLBACK:
            n = _norm(m)
            lineup.discard(n)
            excluded.setdefault(names.get(n, m), "Sell Through (fallback list)")

    # Manual backstop — applied on top of the legend, always.
    missing, manual_only = [], []
    for models, cat in ((NO_REPLENISH, NO_REPLENISH_CAT),
                        (FREE_SHIP_ONLY, FREE_SHIP_CAT),
                        (SOLD_OUT, SOLD_OUT_CAT)):
        for m in models:
            n = _norm(m)
            if n in lineup:
                lineup.discard(n)
                excluded[names.get(n, m)] = cat
                manual_only.append(m)
            elif n not in names:
                missing.append(m)
    if manual_only:
        log.append("    Stockouts: NOTE no-replenish model(s) NOT flagged in the Summary "
                   "legend — suppressed by the hardcoded list only: " + ", ".join(manual_only))
    if missing:
        log.append("    Stockouts: NOTE no-replenish model(s) not in the Summary lineup "
                   "(renamed or retired?): " + ", ".join(missing))
    return lineup, excluded


def _sid(v):
    """Store ID as a match key: 100.0 and "100" are the same store."""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return _txt(v)


def _read_tab(ws, names, key):
    """{header: [values]} for the named columns of a tab. The header row is found
    by NAME in the first rows, never by column letter (the 10-15 template drift
    zeroed analytics for six days by shifting hard-coded columns). Reads down to
    the last filled row of `key`, ignoring any AutoFilter."""
    from pipeline.outputs.transfers_and_dashboard import _last_filled_row
    top = ws.Range(ws.Cells(1, 1), ws.Cells(6, 80)).Value
    for h, row in enumerate(top, start=1):
        hdr = [_txt(v) for v in row]
        if all(n in hdr for n in names):
            break
    else:
        raise ValueError(f"'{ws.Name}' has no header row with: {', '.join(names)}")
    col = {n: hdr.index(n) + 1 for n in names}
    last = _last_filled_row(ws, col[key])
    out = {}
    for n, c in col.items():
        if last <= h:
            out[n] = []
            continue
        vals = ws.Range(ws.Cells(h + 1, c), ws.Cells(last, c)).Value
        out[n] = [v[0] for v in vals] if isinstance(vals, tuple) else [vals]
    return out


def _colour_rollup(wb, d, n, log):
    """For COUNT_ALL_COLOURS models, fold every other colourway into the model's
    first row at each store, so a store is a stockout only when ALL are at zero.

    Returns (extra, absorbed, models): extra = {row: amounts to ADD to that row},
    absorbed = rows already counted inside another row of the same model. Never
    raises - on any doubt it returns nothing and the tab counts per row as
    before, with the reason logged.
    """
    targets = {_norm(m) for m in COUNT_ALL_COLOURS}
    rows = [i for i in range(n) if _norm(d["device"][i][0]) in targets]
    if not rows:
        return {}, set(), []
    try:
        pc = _read_tab(wb.Sheets("Product Config"), ("Product Name", "Status", "SKU", "Model"), "SKU")
        colours = {}
        for name, status, sku, model in zip(pc["Product Name"], pc["Status"], pc["SKU"], pc["Model"]):
            m, s = _norm(model or ""), _txt(sku)
            if m in targets and s and "demo" not in _txt(status).lower():
                colours.setdefault(m, {})[s] = _txt(name)
        has_row = {}
        for i in rows:
            has_row.setdefault(_norm(d["device"][i][0]), set()).add(_txt(d["sku"][i][0]))
        no_row = {m: {s: nm for s, nm in colours.get(m, {}).items() if s not in has_row[m]}
                  for m in has_row}
        multi = {}
        for i in rows:
            multi.setdefault((_sid(d["id"][i][0]), _norm(d["device"][i][0])), []).append(i)
        if not any(no_row.values()) and all(len(v) == 1 for v in multi.values()):
            log.append("    Stockouts: colour roll-up - every colourway already has its own row")
            return {}, set(), []
        want = {s for m in has_row for s in has_row[m]} | {s for m in no_row for s in no_row[m]}

        # The sheet's own formulas, recomputed for these SKUs only:
        #   On Hand    COUNTIFS(ASI: ID = store ID, SKU, Status = "Available")
        #   In Transit SUMIFS(In transit POs QTY: ID = store ID, SKU)
        #   30/21/7D   SUMIFS(Activations Qty: Store Name, Related SKU, Type,
        #                     [21 Days / 7 Days = "Yes"])
        onhand, po = {}, {}
        asi = _read_tab(wb.Sheets("Aged Inventory"), ("SKU", "Status", "ID"), "SKU")
        for sku, st, sid in zip(asi["SKU"], asi["Status"], asi["ID"]):
            s = _txt(sku)
            if s in want and _txt(st).lower() == "available":
                k = (_sid(sid), s)
                onhand[k] = onhand.get(k, 0.0) + 1.0
        tp = _read_tab(wb.Sheets("In transit POs"), ("SKU", "ID", "QTY"), "SKU")
        for sku, sid, q in zip(tp["SKU"], tp["ID"], tp["QTY"]):
            s = _txt(sku)
            if s in want:
                k = (_sid(sid), s)
                po[k] = po.get(k, 0.0) + _num(q)
        s30, s21, s7 = {}, {}, {}
        vr = _read_tab(wb.Sheets("Activations (Last 30 days)"),
                       ("Qty", "Related SKU", "Store Name", "21 Days", "7 Days", "Type"), "Related SKU")
        for q, sku, store, d21, d7, typ in zip(vr["Qty"], vr["Related SKU"], vr["Store Name"],
                                               vr["21 Days"], vr["7 Days"], vr["Type"]):
            s = _txt(sku)
            if s not in want:
                continue
            k, q = (str(store or "").lower(), s, _txt(typ).lower()), _num(q)
            s30[k] = s30.get(k, 0.0) + q
            if _txt(d21).lower() == "yes":
                s21[k] = s21.get(k, 0.0) + q
            if _txt(d7).lower() == "yes":
                s7[k] = s7.get(k, 0.0) + q

        def calc(i, s):
            e = _txt(d["type"][i][0]).lower()
            k = (str(d["store"][i][0] or "").lower(), s, "device" if e == "watch" else e)
            sid = (_sid(d["id"][i][0]), s)
            return (onhand.get(sid, 0.0), po.get(sid, 0.0),
                    s30.get(k, 0.0), s21.get(k, 0.0), s7.get(k, 0.0))

        # Self-check, decided PER NUMBER from the sheet itself: does the row count
        # this colourway alone (so the others must be added), or the whole model
        # already (add nothing - adding would double count)? The three device
        # templates differ: on 2026-10-27 Tier 3-4-5 keyed In Transit on Device,
        # i.e. every colour already summed, where Tier 1 and Tier 2 key it on SKU.
        # A number that matches neither means the raw tabs no longer match the
        # formulas, and the roll-up is skipped rather than guessed.
        metrics = ("onhand", "po", "s30", "s21", "s7")
        every = {m: has_row[m] | set(no_row.get(m, {})) for m in has_row}
        mode, checks = {}, []
        for k, c in enumerate(metrics):
            alone = whole = 0
            for i in rows:
                sheet = _num(d[c][i][0])
                if abs(calc(i, _txt(d["sku"][i][0]))[k] - sheet) < 1e-6:
                    alone += 1
                if abs(sum(calc(i, s)[k] for s in every[_norm(d["device"][i][0])]) - sheet) < 1e-6:
                    whole += 1
            if alone >= ROLLUP_MIN_AGREEMENT * len(rows):
                mode[c] = "add"
            elif whole >= ROLLUP_MIN_AGREEMENT * len(rows):
                mode[c] = "included"
            else:
                log.append(f"    Stockouts: WARNING colour roll-up SKIPPED - '{c}' reproduces the "
                           f"sheet on only {alone}/{len(rows)} rows per colour and {whole}/{len(rows)} "
                           "per model, so the raw tabs no longer match its formulas; counted per "
                           "row (other colourways NOT included)")
                return {}, set(), []
            checks.append(f"{c} {max(alone, whole)}/{len(rows)}")
        agree = ", ".join(checks)

        extra, absorbed, add = {}, set(), {}
        for (sid, m), idxs in multi.items():
            lead, others = idxs[0], idxs[1:]
            lead_name = _txt(d["pname"][lead][0])
            x = dict(_NO_EXTRA)
            names = []
            for j in others:
                x["qty"] += _num(d["qty"][j][0])
                for c in metrics:
                    if mode[c] == "add":
                        x[c] += _num(d[c][j][0])
                names.append(_txt(d["pname"][j][0]))
                absorbed.add(j)
            for s, nm in no_row.get(m, {}).items():
                for c, v in zip(metrics, calc(lead, s)):
                    if mode[c] == "add":
                        x[c] += v
                names.append(nm)
            if not names:
                continue
            short = []
            for nm in names:
                p = ""
                for a, b in zip(lead_name, nm):
                    if a != b:
                        break
                    p += a
                p = p[:p.rfind(" ") + 1] if " " in p else ""
                short.append(nm[len(p):].strip() or nm)
            x["label"] = " (+ " + ", ".join(short) + ")"
            extra[lead] = x
            for c in ("onhand", "po", "s30"):
                add[(m, c)] = add.get((m, c), 0.0) + x[c]
        models = sorted({_txt(d["device"][i][0]) for i in extra})
        shown = {_norm(v): v for v in models}
        already = [c for c in metrics if mode[c] == "included"]
        for m in sorted({k[0] for k in add}):
            sk = ", ".join(f"{s} {nm}" for s, nm in sorted(no_row.get(m, {}).items()))
            log.append(f"    Stockouts: counted every colourway for {shown.get(m, m)} (+ {sk}) - "
                       f"self-check {agree}; added {add[(m, 'onhand')]:,.0f} on hand, "
                       f"{add[(m, 'po')]:,.0f} in transit, {add[(m, 's30')]:,.0f} sold 30D"
                       + (f"; already per model in this file: {', '.join(already)}" if already else ""))
        return extra, absorbed, models
    except Exception as exc:
        log.append(f"    Stockouts: WARNING colour roll-up failed ({exc}) - counted per row "
                   "(other colourways NOT included)")
        return {}, set(), []


def build(workbook_path: Path, today: date, log: list) -> Optional[dict]:
    """Rebuild the Stockouts tab. Returns a stats dict, or None if skipped.

    Never raises: a failure here must not fail the day's data refresh, so
    problems are logged and reported as None.
    """
    from pipeline.refresh import refresh_tabs as R
    try:
        import win32com.client as win32
    except ImportError:
        log.append("    Stockouts: pywin32 unavailable — skipped")
        return None

    if not workbook_path.exists():
        log.append(f"    Stockouts: {workbook_path.name} not found — skipped")
        return None
    try:
        with open(workbook_path, "r+b"):
            pass
    except PermissionError:
        log.append("    Stockouts: workbook open in Excel — tab NOT rebuilt (left stale)")
        return None

    excel = pid = None
    try:
        excel, pid = R._spawn_excel(win32)
        excel.Visible = False
        excel.DisplayAlerts = False
        f = excel.WorksheetFunction
        wb = excel.Workbooks.Open(str(workbook_path), UpdateLinks=0)
        autosave_was_on = R.disable_autosave(wb, log)   # explicit saves only (2026-11-23)

        lineup, excluded = _read_lineup(wb.Sheets("Summary"), log)
        for cat in sorted(set(excluded.values())):
            ms = sorted(m for m, c in excluded.items() if c == cat)
            log.append(f"    Stockouts: excluded [{cat}] {len(ms)}: {', '.join(ms)}")

        fs = wb.Sheets("Store Forecasting")
        last = 3 + int(f.CountA(fs.Range("A4:A100000")))
        d = {k: fs.Range(f"{c}4:{c}{last}").Value for k, c in SRC.items()}

        extra, absorbed, rolled = _colour_rollup(wb, d, last - 3, log)

        rows = []
        for i in range(last - 3):
            if i in absorbed:
                continue
            if _norm(d["device"][i][0]) not in lineup:
                continue
            if _txt(d["type"][i][0]).lower() in EXCLUDED_TYPES:
                continue
            x = extra.get(i, _NO_EXTRA)
            if _num(d["stock"][i][0]) + x["onhand"] + x["po"] > 0:
                continue
            s30 = _num(d["s30"][i][0]) + x["s30"]
            if s30 <= 0:
                continue
            qty = _num(d["qty"][i][0]) + x["qty"]
            avg = _num(d["avg"][i][0]) + x["s21"] / 30.0     # the sheet's Avg/day = 21D / 30
            rows.append([_txt(d["region"][i][0]), _txt(d["market"][i][0]),
                         _txt(d["submkt"][i][0]), _txt(d["district"][i][0]),
                         _txt(d["id"][i][0]), _txt(d["store"][i][0]), _txt(d["tier"][i][0]),
                         _txt(d["device"][i][0]), _txt(d["pname"][i][0]) + x["label"],
                         _txt(d["sku"][i][0]),
                         _num(d["onhand"][i][0]) + x["onhand"], _num(d["po"][i][0]) + x["po"],
                         0.0, s30, _num(d["s7"][i][0]) + x["s7"], round(avg, 3),
                         round(avg * 7, 2), qty,
                         "Ordered today" if qty > 0 else "NEEDS ORDER"])

        rows.sort(key=lambda r: (r[0], r[3], r[5], -r[16]))
        need = [r for r in rows if r[18] == "NEEDS ORDER"]
        stores = {(r[4], r[5]) for r in rows}
        risk = sum(r[16] for r in need)

        for s in list(wb.Sheets):
            if s.Name == TAB:
                s.Delete()
        ws = wb.Sheets.Add(After=wb.Sheets(wb.Sheets.Count))
        ws.Name = TAB
        ws.Range("A1").Value = ("STOCKOUTS — sold out of a current orderable device   |   "
                                "generated " + datetime.now().strftime("%Y-%m-%d %H:%M"))
        ws.Range("A1").Font.Bold = True
        ws.Range("A2").Value = (
            "{:,} store-device stockouts across {:,} stores.  NEEDS ORDER: {:,} "
            "({:,.0f} units/wk of demand at risk).  Already ordered today: {:,}.  "
            "Total Stock = 0, model is in the Summary order lineup, sold in last 30 days.  "
            "Excludes Watches, home-internet gateways (own daily file), "
            "models flagged Sell Through / OUT OF STOCK in the Summary "
            "colour legend, and models set to not replenish or free-ship only: {}.{}"
        ).format(len(rows), len(stores), len(need), risk, len(rows) - len(need),
                 ", ".join(sorted(excluded)) if excluded else "none",
                 ("  Counted across every colourway (out only when all are at zero): "
                  + ", ".join(rolled) + ".") if rolled else "")
        ws.Range(ws.Cells(4, 1), ws.Cells(4, len(HDR))).Value = [HDR]
        ws.Range(ws.Cells(4, 1), ws.Cells(4, len(HDR))).Font.Bold = True
        if rows:
            ws.Range(ws.Cells(5, 1), ws.Cells(4 + len(rows), len(HDR))).Value = rows
            ws.Range(ws.Cells(4, 1), ws.Cells(4 + len(rows), len(HDR))).AutoFilter(1)
        for c, w in enumerate(WIDTHS, start=1):
            ws.Columns(c).ColumnWidth = w
        ws.Range(ws.Cells(5, 16), ws.Cells(4 + max(len(rows), 1), 17)).NumberFormat = "0.00"

        if not R._save_with_retry(wb, log):
            log.append("    Stockouts: save failed — tab NOT persisted")
            wb.Close(SaveChanges=False)
            return None
        R.restore_autosave(wb, autosave_was_on, log)
        wb.Close(SaveChanges=False)
        log.append("    Stockouts: {:,} stockouts / {:,} stores / {:,} NEEDS ORDER "
                   "({:,.0f} u/wk at risk)".format(len(rows), len(stores), len(need), risk))
        return {"rows": len(rows), "stores": len(stores), "need": len(need),
                "risk": risk, "excluded": excluded, "rolled": rolled}
    except Exception as exc:
        log.append("    Stockouts: FAILED ({}) — tab not rebuilt".format(exc))
        return None
    finally:
        if excel is not None:
            try:
                R._teardown_excel(excel, pid, log)
            except Exception:
                pass
