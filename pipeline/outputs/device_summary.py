"""Device Forecasting master Summary: all tiers, all stores, all devices, in one sheet.

A regional leader asked (via the Director, 2026-11-11) for one Summary in the same
format as the tier files' Summary tab, covering every store and every device. The
Director's choices:
  * the 20 forecast models, then a block below for every other device model in stock,
    on order or sold (sales + inventory only; Demo, BYOD kits and nano SIMs left out)
  * Order Qty / Order Total kept, summed from the three tier files
  * a small Summary-only workbook, rebuilt after every recon pass

Sources, all read as cached values with pyxlsb from local copies (no Excel on the
live books):
  * per-tier Summary sections: Tier 1 (Tier 1 file), Tier 2 (Tier 2 file), Tier 3/4/5
    (Tier 3-4-5 file). All Tiers is their sum, so it always agrees with the tier files.
  * each file's Store Forecasting rows: its stores and the (store, product) pairs its
    Summary counts.
  * each file's own portal data tabs (Aged Inventory, In transit POs, Activations),
    read for that file's stores only. Each file's Activations 'Store Name' helper is
    filled only for its own tier's stores, so one file's tabs can't stand in for all.
    Whatever a file's Summary doesn't count goes to the "other devices" block.

Formatting is copied from the Tier 1 Summary with Excel; the workbook is saved to a
local temp file and moved into place with os.replace, so the live file is never
half-written and its cloud share link survives.
"""
import collections
import os
import pathlib
import shutil
import sys
import tempfile
import time
from datetime import date, datetime

from pyxlsb import open_workbook

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]   # so `pipeline` imports work when run as a script
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from pipeline import paths
PHONE_DIR = paths.folder("phone_files")    # config-driven (recon_config.json)
MASTER_NAME = "Device Forecasting Report Master File - All Tiers & All Devices.xlsb"
TIER_FILES = ["Tier 1", "Tier 2", "Tier 3-4-5"]
TIER_SECTIONS = {"Tier 1": ["Tier 1"], "Tier 2": ["Tier 2"], "Tier 3-4-5": ["Tier 3", "Tier 4", "Tier 5"]}
SECTION_ORDER = ["Tier 1", "Tier 2", "Tier 3", "Tier 4", "Tier 5"]
LEFT_OUT = {"byod": "BYOD kits", "demo": "Demo", "nano sim": "Nano SIM"}
NOT_A_MODEL = {"", "none", "0", "0x2a", "0x7", "0x17", "0xf"}
DEVICE_TYPES = {"Device", "Internet Gateway"}       # Activations 'Type' values that are devices
NCOL = 29                                           # Summary columns A..AC

# 0-based Summary columns
B, C, D, E, F, G, H, I, J, K, L, M, N, O, P, Q, R, S, T, U, V, W, X, Y, Z, AA, AB, AC = range(1, 29)
ADDITIVE = [B, C, D, E, F, G, H, N, Q, U, V, AA, AB, AC]
OTHER_COLS = (0, B, C, D, E, F, G, H, I, J, K, L, AA, AB, AC)   # what the other-devices rows fill


def num(v):
    return v if isinstance(v, (int, float)) else 0.0


def norm(v):
    return str(v).strip().lower() if v is not None else ""


def sid(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


def is_apple(model):
    m = model.lower()
    return "iphone" in m or "apple" in m


# ── reading ────────────────────────────────────────────────────────────────────

def _copy(src: pathlib.Path, dst_dir: pathlib.Path) -> pathlib.Path:
    """Copy a live book locally, retrying while the recon or the sync client holds it."""
    dst = dst_dir / src.name
    for i in range(6):
        try:
            shutil.copyfile(src, dst)
            return dst
        except PermissionError:
            if i == 5:
                raise
            time.sleep(10 * (i + 1))
    return dst


def _rows(wb, sheet, stop_blank=None):
    """Cached values of a tab. Data tabs carry helper formulas down to row 1,000,000,
    so with stop_blank the read ends after that many consecutive rows with empty col A."""
    out, blank = [], 0
    with wb.get_sheet(sheet) as sh:
        for r in sh.rows():
            vals = [c.v for c in r]
            out.append(vals)
            if stop_blank and len(out) > 10:
                if not vals or vals[0] in (None, ""):
                    blank += 1
                    if blank >= stop_blank:
                        break
                else:
                    blank = 0
    while out and (not out[-1] or out[-1][0] in (None, "")):
        out.pop()
    return out


def _header(rows, must, prefer_last=()):
    """Header row index and {name: col} for the first row (of 6) holding `must`."""
    for i, r in enumerate(rows[:6]):
        names = [str(x).strip() if x is not None else "" for x in r]
        if must in names:
            cols = {}
            for j, nm in enumerate(names):
                if nm and (nm not in cols or nm in prefer_last):
                    cols[nm] = j
            return i, cols
    raise RuntimeError(f"header '{must}' not found")


def _cell(r, j):
    return r[j] if j < len(r) else None


def read_summary_sections(rows):
    """Every block of the Summary: label ('TOTAL' for the first), model rows, footers."""
    sections, i = [], 0
    while i < len(rows):
        r = rows[i]
        if r and r[0] == "Model":
            label = "TOTAL"
            if sections:
                for back in (1, 2):
                    prev = rows[i - back] if i - back >= 0 else []
                    if prev and isinstance(prev[0], str) and prev[0].startswith("Tier"):
                        label = prev[0].strip()
                        break
            models, j = [], i + 1
            while j < len(rows):
                rr = list(rows[j]) + [None] * (NCOL - len(rows[j]))
                if rr[0] is None or str(rr[0]).startswith("Sell Through"):
                    break
                models.append([str(rr[0]).strip()] + rr[1:NCOL])
                j += 1
            foot = {}
            for k in range(j, min(j + 6, len(rows))):
                rr = list(rows[k]) + [None] * (NCOL + 4 - len(rows[k]))
                a, b = str(rr[0] or ""), str(rr[1] or "")
                if a.startswith("Sell Through"):
                    foot["sell"] = rr
                elif a.startswith("Focus"):
                    foot["focus"] = rr
                elif a.startswith("OUT OF STOCK"):
                    foot["oos"] = rr
                elif b == "Iphones":
                    foot["iph"] = rr
            sections.append({"label": label, "models": models, "foot": foot})
            i = j
        i += 1
    return sections


def read_tier(path: pathlib.Path, other_tier_ids=None):
    """One tier file: its Summary sections, stores, and what its Summary doesn't count."""
    t0 = time.time()
    with open_workbook(str(path)) as wb:
        summ = _rows(wb, "Summary")
        sf = _rows(wb, "Store Forecasting", stop_blank=50)
        pc = _rows(wb, "Product Config", stop_blank=50)
        sections = read_summary_sections(summ)

        hi, sc = _header(sf, "Product Name")
        for nm, j in (("ID", 0), ("Location", 1), ("Product Name", 2), ("Device", 3), ("Type", 4), ("SKU", 5), ("POs", 14), ("Profile", 33)):
            if sc.get(nm) != j:
                raise RuntimeError(f"{path.name}: Store Forecasting column '{nm}' moved (expected {j}, found {sc.get(nm)})")
        sf_rows = [r for r in sf[hi + 1:] if r and sid(r[0]) is not None]
        stores = collections.defaultdict(set)
        for r in sf_rows:
            stores[str(_cell(r, 33) or "?").strip()].add(sid(r[0]))

        summary_models = {norm(m[0]) for s in sections for m in s["models"]}
        counted = [r for r in sf_rows if norm(r[3]) in summary_models]
        stock_keys = {(sid(r[0]), norm(r[2])) for r in counted}
        sale_keys = {(norm(r[1]), norm(r[5]), "device" if norm(r[4]) == "watch" else norm(r[4])) for r in counted}
        store_ids = {sid(r[0]) for r in sf_rows}
        store_names = {norm(r[1]) for r in sf_rows}
        all_store_ids = (store_ids | set(other_tier_ids)) if other_tier_ids is not None else None

        ph, pcol = _header(pc, "Model")
        sku_model = {}
        for r in pc[ph + 1:]:
            sku, mdl = _cell(r, pcol.get("SKU", 4)), _cell(r, pcol["Model"])
            if sku and mdl and norm(mdl) not in NOT_A_MODEL:
                sku_model[norm(sku)] = str(mdl).strip()

        def model_of(sku, fallback, product):
            if "(demo)" in norm(product):
                return "Demo"
            m = sku_model.get(norm(sku))
            if not m and fallback and norm(fallback) not in NOT_A_MODEL:
                m = str(fallback).strip()
            return m or (str(product).strip() if product else "Unknown")

        extra = collections.defaultdict(lambda: [0.0] * NCOL)   # model -> summary-shaped row
        outside = collections.defaultdict(lambda: [0.0] * NCOL)
        checks = collections.Counter()

        ag = _rows(wb, "Aged Inventory", stop_blank=300)
        ah, a = _header(ag, "Location Name", prefer_last=("ID", "Device", "Model"))
        for r in ag[ah + 1:]:
            if norm(_cell(r, a["Status"])) != "available":
                continue
            store = sid(_cell(r, a["ID"]))
            product = _cell(r, a["Device"]) or _cell(r, a["Product Name"])
            mdl = model_of(_cell(r, a["SKU"]), _cell(r, a["Model"]), _cell(r, a["Product Name"]))
            if store in store_ids:
                checks["aged_available"] += 1
                if (store, norm(product)) in stock_keys:
                    checks["aged_counted"] += 1
                    continue
                row = extra[mdl]
            elif all_store_ids is not None and store not in all_store_ids:
                row = outside[mdl]
            else:
                continue
            row[F] += 1
            row[AC] += num(_cell(r, a["Cost"]))
        del ag

        # In transit: Tier 1/2 count it by (store, SKU); the Tier 3-4-5 template by (store, model),
        # which gives every colour row of a model the whole model's units. Follow whichever rule
        # this file's cached POs column matches, so nothing lands in both the Summary and "other".
        it = _rows(wb, "In transit POs", stop_blank=300)
        th, t = _header(it, "Request Id", prefer_last=("ID", "QTY", "Device Name", "Device"))
        units, by_sku, by_model = [], collections.Counter(), collections.Counter()
        for r in it[th + 1:]:
            q = num(_cell(r, t["QTY"]))
            store = sid(_cell(r, t["ID"]))
            if not q or store not in store_ids:
                continue
            sku = norm(_cell(r, t["SKU"]))
            mdl = norm(_cell(r, t["Device"])) if "Device" in t else ""
            if not mdl or mdl in NOT_A_MODEL:
                mdl = norm(sku_model.get(sku, ""))
            by_sku[(store, sku)] += q
            by_model[(store, mdl)] += q
            units.append((store, sku, mdl, q, r))
        sku_hits = sum(1 for r in sf_rows if num(r[14]) == by_sku[(sid(r[0]), norm(r[5]))])
        model_hits = sum(1 for r in sf_rows if num(r[14]) == by_model[(sid(r[0]), norm(r[3]))])
        mode = "model" if model_hits > sku_hits else "sku"
        checks["transit_mode"] = mode
        checks["transit_rows_off"] = len(sf_rows) - max(sku_hits, model_hits)
        keys = ({(sid(r[0]), norm(r[3])) for r in counted} if mode == "model"
                else {(sid(r[0]), norm(r[5])) for r in counted})
        for store, sku, mdl, q, r in units:
            checks["transit_units"] += q
            if ((store, mdl) if mode == "model" else (store, sku)) in keys:
                checks["transit_counted"] += q
                continue
            row = extra[model_of(_cell(r, t["SKU"]), None, _cell(r, t["Product Name"]))]
            row[G] += q
            row[AB] += q * num(_cell(r, t["Catalog Cost"]))
        del it, units

        vr = _rows(wb, "Activations (Last 30 days)", stop_blank=300)
        vh, v = _header(vr, "Invoice #", prefer_last=("Store Name", "Type", "Model", "21 Days", "7 Days", "3 Days"))
        for r in vr[vh + 1:]:
            store = norm(_cell(r, v["Store Name"]))
            typ = str(_cell(r, v["Type"]) or "").strip()
            if not store or store not in store_names or typ not in DEVICE_TYPES:
                continue
            q = num(_cell(r, v["Qty"]))
            checks["sales_30d"] += q
            if (store, norm(_cell(r, v["Related SKU"])), typ.lower()) in sale_keys:
                checks["sales_counted"] += q
                continue
            row = extra[model_of(_cell(r, v["Related SKU"]), _cell(r, v["Model"]), _cell(r, v["Related Product"]))]
            row[B] += q
            if norm(_cell(r, v["21 Days"])) == "yes":
                row[C] += q
            if norm(_cell(r, v["7 Days"])) == "yes":
                row[D] += q
                row[AA] += q * num(_cell(r, v["Related Cost"]))
            if norm(_cell(r, v["3 Days"])) == "yes":
                row[E] += q
        del vr

    return {"sections": sections, "stores": {k: len(s) for k, s in stores.items()},
            "store_ids": store_ids, "extra": dict(extra), "outside": dict(outside),
            "checks": dict(checks), "secs": time.time() - t0}


# ── combining ──────────────────────────────────────────────────────────────────

def ratios(r, stores):
    b, d, f, h, u = (num(r[c]) for c in (B, D, F, H, U))
    r[I] = d / 7
    r[J] = f / b * 30 if b else 0
    r[K] = h / b * 30 if b else 0
    r[L] = h / stores if stores else 0
    r[M] = (h + u) / b * 30 if b else 0


def tier_store_count(tiers, lab):
    for f, labs in TIER_SECTIONS.items():
        if lab in labs:
            return tiers[f]["stores"].get(lab, 0)
    return 0


def combine(tiers):
    """All Tiers rows from the five per-tier sections."""
    secs = {}
    for fkey, labels in TIER_SECTIONS.items():
        for s in tiers[fkey]["sections"]:
            if s["label"] in labels:
                secs[s["label"]] = s
    missing = [x for x in SECTION_ORDER if x not in secs]
    if missing:
        raise RuntimeError(f"tier Summary section(s) not found: {missing}")

    order = [m[0] for m in tiers["Tier 1"]["sections"][0]["models"]]
    for lab in SECTION_ORDER:
        for m in secs[lab]["models"]:
            if norm(m[0]) not in {norm(x) for x in order}:
                order.append(m[0])
    stores = sum(tier_store_count(tiers, lab) for lab in SECTION_ORDER)

    by = {lab: {norm(m[0]): m for m in secs[lab]["models"]} for lab in SECTION_ORDER}
    blank = [None] * NCOL
    rows = []
    for name in order:
        k = norm(name)
        row = [name] + [None] * (NCOL - 1)
        for c in ADDITIVE:
            row[c] = sum(num(by[lab].get(k, blank)[c]) for lab in SECTION_ORDER)
        zero = [lab for lab in SECTION_ORDER if norm(by[lab].get(k, blank)[T]) == "x"]
        if len(zero) == len(SECTION_ORDER):
            row[T] = "X"
        elif zero:
            row[T] = "X: " + ", ".join(z.replace("Tier ", "T") for z in zero)
        src = next((by[lab][k] for lab in SECTION_ORDER if k in by[lab]), blank)
        for c in (W, X, Y, Z):
            row[c] = src[c]
        rows.append(row)
    d_tot = sum(r[D] for r in rows)
    q_tot = sum(r[Q] for r in rows)
    for r in rows:
        ratios(r, stores)
        r[O] = r[D] / d_tot if d_tot else 0
        r[P] = r[Q] / q_tot if q_tot else 0
        r[R] = r[Q] - r[H]
    return secs, rows, stores


def other_rows(tiers, forecast_models, stores):
    """Other devices: what no tier Summary counts, by model, plus the left-out totals."""
    fm = {norm(m): m for m in forecast_models}
    acc = collections.defaultdict(lambda: [0.0] * NCOL)
    left_out = collections.Counter()
    for t in tiers.values():
        for mdl, v in t["extra"].items():
            k = norm(mdl)
            if k in LEFT_OUT:
                left_out[LEFT_OUT[k]] += v[F]
                continue
            if k in NOT_A_MODEL or k.startswith("0x"):
                k, mdl = "unknown", "Unknown model"
            lab = f"{fm[k]} (SKUs not in the forecast)" if k in fm else mdl
            row = acc[lab]
            for c in (B, C, D, E, F, G, AA, AB, AC):
                row[c] += v[c]
    rows = []
    for lab, v in acc.items():
        v[0] = lab
        v[H] = v[F] + v[G]
        if v[B] or v[H]:
            ratios(v, stores)
            rows.append(v)
    rows.sort(key=lambda v: (-(v[B] + v[H]), v[0]))

    outside = [0.0] * NCOL
    for mdl, v in tiers["Tier 1"]["outside"].items():
        k = norm(mdl)
        if k in LEFT_OUT:
            continue
        outside[F] += v[F]
        outside[AC] += v[AC]
    outside[H] = outside[F]
    outside[0] = "Not in any tier (DC, new or closed stores)"
    return rows, outside, left_out


# ── writing ────────────────────────────────────────────────────────────────────

def footer(model_rows, stores, byod, ship):
    """Footer figures for a block, computed the way the tier Summary computes them,
    except Androids/iPhones split over every model (Apple = iPhones + Apple Watch)."""
    sell = ["Sell Through - NO Replenish - EOL"] + [None] * (NCOL - 1)
    for c in ADDITIVE + [O, P]:
        sell[c] = sum(num(r[c]) for r in model_rows)
    sell[R] = sell[Q] - sell[H]
    ratios(sell, stores)
    andr = sum(num(r[O]) for r in model_rows if not is_apple(r[0]))
    iph = sum(num(r[O]) for r in model_rows if is_apple(r[0]))
    return {"sell": sell, "byod": byod, "andr": andr, "iph": iph, "ship": ship,
            "per_unit": ship / sell[U] if sell[U] else 0}


def write_master(t1_copy: pathlib.Path, plan, log):
    """Lay the sheet out in a fresh Excel from the Tier 1 Summary's formatting."""
    import win32com.client as win32
    from pipeline.refresh import refresh_tabs as R

    total_rows, secs, tiers = plan["total_rows"], plan["secs"], plan["tiers"]
    app, pid = R._spawn_excel(win32)
    try:
        app.Visible = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        src_wb = app.Workbooks.Open(str(t1_copy), 0, True)
        app.Calculation = -4135
        src = src_wb.Worksheets("Summary")
        hdr = next(r for r in range(1, 15) if src.Cells(r, 1).Value2 == "Model")
        n = len(total_rows)
        # Tier 1's own model count. It can differ from n: the All Tiers list is every model on
        # any tier, and a tier can drop one (a watch model left Tier 1/2 but not Tier 3-4-5
        # on 11-16). The copied block is grown or shrunk to n rows below.
        sell_row = next((r for r in range(hdr + 1, hdr + 80)
                         if str(src.Cells(r, 1).Value2 or "").startswith("Sell Through")), None)
        if sell_row is None or sell_row - hdr - 1 < 2:
            raise RuntimeError("Tier 1 Summary layout changed: Sell Through row not found under the header")
        n_src = sell_row - hdr - 1
        src_last = hdr + n_src + 5                              # header .. TOTAL row in Tier 1
        blk_last = hdr + n + 5                                  # the same block at n model rows
        label_row = next(r for r in range(src_last + 1, src_last + 12)
                         if str(src.Cells(r, 1).Value2 or "").startswith("Tier"))

        src.Copy()                                              # new book holding a copy of the sheet
        wb = app.ActiveWorkbook
        ws = wb.Worksheets(1)
        ws.Name = "Summary"
        used = ws.UsedRange
        used.Copy()
        used.PasteSpecial(-4163)                                # values only: no links back to T1
        app.CutCopyMode = False
        last = used.Row + used.Rows.Count
        ws.Rows(f"{src_last + 1}:{max(last, src_last + 2)}").Delete()
        if ws.AutoFilterMode:
            ws.AutoFilterMode = False
        if n > n_src:                                           # extra model rows, Tier 1 model-row format
            ws.Rows(f"{hdr + n_src + 1}:{hdr + n}").Insert()
            ws.Rows(hdr + n_src).Copy(ws.Rows(f"{hdr + n_src + 1}:{hdr + n}"))
        elif n < n_src:
            ws.Rows(f"{hdr + n + 1}:{hdr + n_src}").Delete()

        def rng(r1, c1, r2, c2):
            return ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))

        def put_block(top, model_rows, ft, title=None):
            """First block's formatting at `top` (header row), then our values."""
            if top != hdr:
                ws.Rows(f"{hdr}:{blk_last}").Copy(ws.Rows(top))
            if title:
                src.Rows(label_row).Copy(ws.Rows(top - 1))
                rng(top - 1, 1, top - 1, NCOL + 4).ClearContents()
                ws.Cells(top - 1, 1).Value2 = title
                ws.Cells(top - 1, 1).HorizontalAlignment = LEFT
            rng(top + 1, 1, top + n + 5, NCOL + 4).ClearContents()
            rng(top + 1, 1, top + n, NCOL).Value2 = [list(r[:NCOL]) for r in model_rows]
            f0 = top + n + 1
            rng(f0, 1, f0, NCOL).Value2 = [ft["sell"][:NCOL]]
            ws.Cells(f0 + 1, 1).Value2 = "Focus Devices for Promo"
            rng(f0 + 1, 20, f0 + 1, 21).Value2 = [["BYOD", ft["byod"]]]
            ws.Cells(f0 + 2, 1).Value2 = "OUT OF STOCK/ Direct Fulfillment Only"
            rng(f0 + 2, 2, f0 + 2, 5).Value2 = [["Androids", ft["andr"], "Approx Shipping", ft["ship"]]]
            rng(f0 + 3, 2, f0 + 3, 5).Value2 = [["Iphones", ft["iph"], "Per Unit", ft["per_unit"]]]
            rng(f0 + 4, 2, f0 + 4, 3).Value2 = [["TOTAL", ft["andr"] + ft["iph"]]]
            return f0 + 4

        LEFT = -4131
        ws.Columns(1).ColumnWidth = 44
        ws.Columns(T + 1).ColumnWidth = 12

        # rows above the header: title + provenance
        rng(1, 1, hdr - 1, NCOL + 4).ClearContents()
        rng(1, 1, hdr - 1, 1).HorizontalAlignment = LEFT
        ws.Cells(1, 1).Value2 = "Device Summary - All Tiers, All Stores, All Devices"
        ws.Cells(1, 1).Font.Bold = True
        ws.Cells(1, 1).Font.Size = 14
        for k, line in enumerate(plan["info"][: hdr - 2]):
            ws.Cells(2 + k, 1).Value2 = line
            ws.Cells(2 + k, 1).Font.Bold = False
            ws.Cells(2 + k, 1).Font.Size = 10

        # All Tiers block where Tier 1's Total block already sits; BYOD and shipping are the
        # five tier blocks' own figures added up, so the sheet agrees with itself
        byod = sum(num(secs[lab]["foot"].get("focus", [None] * 30)[U]) for lab in SECTION_ORDER)
        ship = sum(num(secs[lab]["foot"].get("oos", [None] * 30)[E]) for lab in SECTION_ORDER)
        end = put_block(hdr, total_rows, footer(total_rows, plan["stores"], byod, ship))

        # other devices
        others, outside, left_out = plan["other_rows"], plan["outside"], plan["left_out"]
        top = end + 3
        src.Rows(label_row).Copy(ws.Rows(top - 1))
        rng(top - 1, 1, top - 1, NCOL + 4).ClearContents()
        ws.Cells(top - 1, 1).Value2 = "Other devices: in stock, in transit or sold at our stores but not on any tier's forecast (sales + inventory only)"
        ws.Cells(top - 1, 1).HorizontalAlignment = LEFT
        src.Rows(hdr).Copy(ws.Rows(top))
        body = others + ([outside] if outside[F] else [])
        if body:
            for k in range(len(body)):
                src.Rows(hdr + 2).Copy(ws.Rows(top + 1 + k))
            b = rng(top + 1, 1, top + len(body), NCOL + 4)
            b.ClearContents()
            b.ClearComments()
            col_a = rng(top + 1, 1, top + len(body), 1)
            col_a.Interior.Pattern = -4142
            col_a.Font.Bold = False
            col_a.HorizontalAlignment = LEFT
            rng(top + 1, 1, top + len(body), NCOL).Value2 = [
                [r[c] if c in OTHER_COLS else None for c in range(NCOL)] for r in body]
            tot = [None] * NCOL
            tot[0] = "Other devices total"
            for c in (B, C, D, E, F, G, H, AA, AB, AC):
                tot[c] = sum(num(r[c]) for r in body)
            ratios(tot, plan["stores"])
            tr = top + len(body) + 1
            src.Rows(hdr + n_src + 1).Copy(ws.Rows(tr))
            rng(tr, 1, tr, NCOL + 4).ClearContents()
            rng(tr, 1, tr, NCOL).Value2 = [[tot[c] if c in OTHER_COLS else None for c in range(NCOL)]]
            end = tr
        else:
            end = top
        if left_out:
            note = "Left out (not phones): " + ", ".join(f"{k} {int(v):,}" for k, v in left_out.most_common()) + " units in stock at tier stores."
            ws.Cells(end + 1, 1).Value2 = note
            ws.Cells(end + 1, 1).Font.Italic = True
            ws.Cells(end + 1, 1).HorizontalAlignment = LEFT
            end += 1

        # one block per tier, as each tier file shows it
        for lab in SECTION_ORDER:
            s = secs[lab]
            top = end + 4
            by = {norm(m[0]): m for m in s["models"]}
            body = [list(by.get(norm(r[0]), [r[0]] + [None] * (NCOL - 1))) for r in total_rows]
            st = tier_store_count(tiers, lab)
            ft = footer(body, st, num(s["foot"].get("focus", [None] * 30)[U]), num(s["foot"].get("oos", [None] * 30)[E]))
            ft["sell"] = list(s["foot"]["sell"][:NCOL]) if s["foot"].get("sell") else ft["sell"]
            end = put_block(top, body, ft, title=f"{lab}  ({st} stores)")

        links = wb.LinkSources(1)
        if links:
            for lk in links:
                wb.BreakLink(lk, 1)
            log.append(f"  broke {len(links)} leftover link(s)")
        try:
            app.PrintCommunication = False
            ps = ws.PageSetup
            ps.Orientation = 2
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = False
            app.PrintCommunication = True
        except Exception:
            pass
        app.ScreenUpdating = True
        ws.Activate()
        app.ActiveWindow.ScrollRow = 1
        app.ActiveWindow.ScrollColumn = 1
        ws.Cells(1, 1).Select()
        tmp = pathlib.Path(tempfile.gettempdir()) / f"master_summary_{os.getpid()}_{int(time.time())}.xlsb"
        wb.SaveAs(str(tmp), FileFormat=50)
        wb.Close(False)
        src_wb.Close(False)
    finally:
        R._teardown_excel(app, pid)
    return tmp


# ── main ───────────────────────────────────────────────────────────────────────

def plan_from(copies, paths, day, log):
    """Read the three tier copies and work out every number on the sheet."""
    tiers = {k: read_tier(copies[k]) for k in ("Tier 2", "Tier 3-4-5")}
    # the Tier 1 read also tallies stock at locations outside every tier
    tiers["Tier 1"] = read_tier(copies["Tier 1"], other_tier_ids=set().union(*(t["store_ids"] for t in tiers.values())))
    tiers = {k: tiers[k] for k in TIER_FILES}
    secs, total_rows, stores = combine(tiers)
    others, outside, left_out = other_rows(tiers, [r[0] for r in total_rows], stores)
    per_tier = ", ".join(f"{lab} {tier_store_count(tiers, lab)}" for lab in SECTION_ORDER)
    saved = ", ".join(f"{k} {datetime.fromtimestamp(p.stat().st_mtime):%m-%d %I:%M %p}" for k, p in paths.items())
    info = [f"Built {datetime.now():%m-%d-%Y %I:%M %p} from the {day:%m-%d-%Y} tier files (saved {saved}).",
            f"{stores} stores ({per_tier}). All Tiers = the five tier blocks below added together; per-day, DOH and per-store columns recomputed over all {stores} stores.",
            "Other devices = units and sales the tier Summaries don't count: models no tier forecasts, and SKUs of forecast models missing from the forecast."]
    return {"tiers": tiers, "secs": secs, "total_rows": total_rows, "stores": stores,
            "other_rows": others, "outside": outside, "left_out": left_out, "info": info}


def warnings(plan):
    """Things in the tier files worth telling the Director about; they don't stop the build."""
    out = []
    for k, t in plan["tiers"].items():
        ck = t["checks"]
        g = num(t["sections"][0]["foot"]["sell"][G])
        if ck.get("transit_mode") == "model":
            out.append(f"{k}: In Transit is counted by model, so a store with several colour rows of one "
                       f"model counts its units once per row - Summary {g:,.0f} vs {ck.get('transit_counted', 0):,.0f} units actually in transit")
        if ck.get("transit_rows_off"):
            out.append(f"{k}: {ck['transit_rows_off']} Store Forecasting row(s) whose POs value matches neither counting rule "
                       f"(formula pointing at another row, or stale)")
    return out


def validate(plan):
    """Totals that must hold before the sheet replaces anything."""
    problems = []
    tiers = plan["tiers"]
    for c, nm in ((B, "30D"), (F, "In Stock"), (G, "In Transit"), (U, "Order Qty"), (V, "Order Total")):
        comb = sum(num(r[c]) for r in plan["total_rows"])
        files = sum(num(t["sections"][0]["foot"]["sell"][c]) for t in tiers.values())
        if abs(comb - files) > 0.01:
            problems.append(f"All Tiers {nm} {comb:,.2f} != tier files {files:,.2f}")
    for k, t in tiers.items():
        ck = t["checks"]
        f_sum = num(t["sections"][0]["foot"]["sell"][F])
        if abs(ck.get("aged_counted", 0) - f_sum) > 0.5:
            problems.append(f"{k}: Summary In Stock {f_sum:,.0f} but {ck.get('aged_counted', 0):,.0f} Available units match its forecast rows")
        b_sum = num(t["sections"][0]["foot"]["sell"][B])
        if abs(ck.get("sales_counted", 0) - b_sum) > 0.5:
            problems.append(f"{k}: Summary 30D {b_sum:,.0f} but {ck.get('sales_counted', 0):,.0f} sales match its forecast rows")
    return problems


def find_folder(day: date) -> pathlib.Path:
    """The month folder holding that day's tier files (the recon tries several spellings)."""
    hits = sorted(PHONE_DIR.glob(f"*/Device Forecasting Report {day:%m-%d-%Y} Tier 1.xlsb"))
    if not hits:
        raise FileNotFoundError(f"no Tier 1 device file for {day:%m-%d-%Y} under {PHONE_DIR}")
    return hits[0].parent


def build(day: date, out_dir: pathlib.Path = None, source_dir: pathlib.Path = None, log=None):
    """Build the master for `day` and move it into `out_dir` (default: the tier files' folder)."""
    log = log if log is not None else []
    folder = source_dir or find_folder(day)
    paths = {k: folder / f"Device Forecasting Report {day:%m-%d-%Y} {k}.xlsb" for k in TIER_FILES}
    missing = [p.name for p in paths.values() if not p.exists()]
    if missing:
        raise FileNotFoundError(f"tier file(s) missing: {missing}")
    work = pathlib.Path(tempfile.mkdtemp(prefix="master_summary_"))
    try:
        copies = {k: _copy(p, work) for k, p in paths.items()}
        plan = plan_from(copies, paths, day, log)
        problems = validate(plan)
        if problems:
            raise RuntimeError("master summary failed its checks: " + "; ".join(problems))
        for w in warnings(plan):
            log.append(f"  Master WARN: {w}")
        tmp = write_master(copies["Tier 1"], plan, log)
        dest = (out_dir or folder) / MASTER_NAME
        try:
            for i in range(5):
                try:
                    os.replace(tmp, dest)
                    break
                except PermissionError:
                    if i == 4:
                        raise PermissionError(f"{dest.name} is open or locked - left as it was; the next pass will try again")
                    time.sleep(15)
        finally:
            if tmp.exists():
                tmp.unlink()
        tot = plan["total_rows"]
        log.append(f"  Master   : {dest.name} - {plan['stores']} stores, {len(tot)} forecast models + "
                   f"{len(plan['other_rows'])} other devices; 30D {sum(num(r[B]) for r in tot):,.0f}, "
                   f"in stock {sum(num(r[F]) for r in tot):,.0f}, order {sum(num(r[U]) for r in tot):,.0f} units")
        plan["dest"] = dest
        return plan
    finally:
        shutil.rmtree(work, ignore_errors=True)


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="Build the all-tiers device master Summary.")
    ap.add_argument("day", nargs="?", help="YYYY-MM-DD (default today)")
    ap.add_argument("--dir", help="folder holding the day's tier files (default: found under the phone_files folder)")
    ap.add_argument("--out", help="folder to write the master into (default: the tier files' folder)")
    a = ap.parse_args(argv)
    day = datetime.strptime(a.day, "%Y-%m-%d").date() if a.day else date.today()
    lg = []
    try:
        build(day, pathlib.Path(a.out) if a.out else None, pathlib.Path(a.dir) if a.dir else None, lg)
    except Exception as exc:
        lg.append(f"  Master   : NOT rebuilt - {exc}")
        print(chr(10).join(lg))
        return 1
    print(chr(10).join(lg))
    return 0


if __name__ == "__main__":
    sys.exit(main())
