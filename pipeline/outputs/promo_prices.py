"""Write current promo pricing into the device workbooks' Summary sheet.

DEVICE FILES ONLY. Columns W Ports / X New Lines / Y Upgrades / Z FRP, sourced
from promo_prices.json, which is transcribed from the carrier's latest
promo rundown deck.

WHY THIS IS DRIVEN BY MODEL NAME, NOT ROW NUMBER
------------------------------------------------
Those four columns were hardcoded constants while the model list in column A
kept changing. On 2026-09-09 the list had gained "Home Internet Gateway" and lost the
seven excluded models, but the price constants had not moved with it, so every
price sat one row above the device it belonged to:

    row 13 "Phone A2"   held the pricing of the model one row up
    row 14 "Tablet T1"  held the pricing of the model one row up
    row 16 "Phone B1e"  held the pricing of the model one row up
    row 21 "Phone C2"   held the pricing of the model one row up

Four exact four-of-four matches one row down - not a coincidence. So this
module never addresses a row by number. It reads column A, and wherever it
finds a model that promo_prices.json knows about, it writes that model's
prices on THAT row. Rows can be inserted, removed or reordered and the prices
follow the names. The Summary repeats its model block once per tier, and every
occurrence gets written, so the blocks cannot drift apart either.

Models absent from the JSON are left untouched on purpose - Home Internet Gateway and
Watch W1 are not priced by the rundown in a comparable
switcher/new-line/upgrade form. Data Plan is listed with an FRP only, so its
other price columns are left untouched the same way.

PRODUCT CONFIG COST
-------------------
The same pass also fills Product Config's Cost from the Aged Inventory tab the
refresh just wrote. Cost was typed by hand and carried forward by template
lineage, so it missed every carrier price change: by 2026-10-30 several models
sat 10-30% below portal's cost. It feeds Unit Cost, Order Total and the Summary's
COGS / In Transit / In Stock, which read materially low on stock value and a
few percent low on the day's order. Order QTY never uses it, so
this changes dollars and cannot change a unit.

Never raises: a pricing problem must not cost the day's data refresh.
"""
import collections
import json
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Optional

CONFIG = Path(__file__).resolve().parents[2] / "config" / "promo_prices.json"
SHEET = "Summary"
COST_SHEET = "Product Config"
AGED_SHEET = "Aged Inventory"
SCAN_LAST = 260          # Summary repeats its block once per tier; cover them all
FIELDS = ("ports", "new_lines", "upgrades", "frp")
XL_AUTOMATIC, XL_MANUAL = -4105, -4135


def _norm(v) -> str:
    return " ".join(str(v).split()).lower()


_NOISE = ("legend", "model", "total", "sell through", "focus devices",
          "out of stock", "tier", "grand total")


def _looks_like_noise(key: str) -> bool:
    """True for column-A cells that are not device names.

    Column A mixes the model list with block captions, store counts and a data
    date, so a plain "not in config" test reported things like '42.0' and
    '2026-09-09 00:00:00+00:00' as unpriced devices.
    """
    if any(k in key for k in _NOISE):
        return True
    if not key or key[0].isdigit():
        return True
    try:
        float(key)
        return True
    except ValueError:
        return False


def _as_date(v):
    try:
        return date.fromisoformat(str(v)) if v else None
    except Exception:
        return None


def active_models(cfg: dict, today: date):
    """The price set in force on `today`, plus the label naming it.

    A promo deck lands weeks before it starts - the Q4 set arrived 2026-09-22 to
    take effect 2026-10-02 - so future sets are staged in "schedule" and this
    picks the one whose window contains today. Writing them early would put Q4
    prices in front of stores during a Q3 promo that runs to 10/1.

    Each entry OVERLAYS the base "models" rather than replacing it, field by
    field. A deck prices only what it promotes, and an interim promo bulletin
    gives no FRP at all, so anything an entry omits keeps its base value instead of silently
    losing its price.

    With no schedule, or none in force, the base set comes back unchanged -
    exactly what this module did before scheduling existed.
    """
    base = cfg.get("models", {})
    best = None
    for entry in cfg.get("schedule", []):
        eff, exp = _as_date(entry.get("effective")), _as_date(entry.get("expires"))
        if eff is None or today < eff:
            continue
        if exp is not None and today > exp:
            continue
        if best is None or eff > best[0]:
            best = (eff, entry)

    merged = {_norm(k): dict(v) for k, v in base.items()}
    if best is None:
        return merged, cfg.get("_effective", "?")

    eff, entry = best
    for name, spec in entry.get("models", {}).items():
        merged.setdefault(_norm(name), {}).update(
            {f: v for f, v in spec.items() if not f.startswith("_")})
    return merged, entry.get("label") or str(eff)


def load_config(path: Path = CONFIG) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def _portal_costs(wb) -> dict:
    """The most common portal Cost per SKU, from the Aged Inventory tab.

    Portal reprices every on-hand unit on a price change's effective date, so a SKU
    normally carries one cost. The most common one guards against a stray row.
    Zero costs are ignored: the SIM kit reads 0.00 in portal, which is not a price.
    """
    ws = wb.Sheets(AGED_SHEET)
    top = ws.Range(ws.Cells(1, 1), ws.Cells(5, 30)).Value
    for h, row in enumerate(top, 1):
        names = [str(c).strip().lower() if c is not None else "" for c in row]
        if "sku" in names and "cost" in names:
            sku_col, cost_col = names.index("sku") + 1, names.index("cost") + 1
            break
    else:
        raise ValueError(f"no SKU and Cost header on '{AGED_SHEET}'")

    # Read by column to the UsedRange bottom, never xlUp: xlUp stops at the last
    # visible row on a sheet with a saved filter.
    ur = ws.UsedRange
    bottom = ur.Row + ur.Rows.Count - 1
    skus = ws.Range(ws.Cells(h + 1, sku_col), ws.Cells(bottom, sku_col)).Value
    last = next((i for i in range(len(skus) - 1, -1, -1) if skus[i][0] not in (None, "")), -1)
    if last < 0:
        return {}
    vals = ws.Range(ws.Cells(h + 1, cost_col), ws.Cells(h + 1 + last, cost_col)).Value

    seen = collections.defaultdict(collections.Counter)
    for s, c in zip(skus[:last + 1], vals):
        # Currency cells marshal as Decimal over COM.
        if s[0] not in (None, "") and isinstance(c[0], (int, float, Decimal)) and c[0] > 0:
            seen[str(s[0]).strip()][round(float(c[0]), 2)] += 1
    return {sku: counts.most_common(1)[0][0] for sku, counts in seen.items()}


def sync_product_config_cost(excel, wb, log: list) -> int:
    """Fill Product Config's Cost from portal. Returns how many SKUs changed.

    Both Cost columns are covered, found by header. The second is normally =C<row>
    and follows on its own, but it holds typed values on some rows (five in Tier 1
    on 2026-10-30), and it is the one Store Forecasting's Unit Cost reads.

    A SKU with no portal stock is left alone, since there is nothing to read. Writes
    are cell by cell because a bulk write skips rows hidden by a filter.
    """
    names = [s.Name for s in wb.Sheets]
    if COST_SHEET not in names or AGED_SHEET not in names:
        log.append(f"    Product Config cost: '{COST_SHEET}' or '{AGED_SHEET}' missing - skipped")
        return 0
    costs = _portal_costs(wb)
    if not costs:
        log.append("    Product Config cost: no portal costs on the Aged tab - left as-is")
        return 0

    ws = wb.Sheets(COST_SHEET)
    ur = ws.UsedRange
    block = ws.Range(ws.Cells(1, 1), ws.Cells(ur.Row + ur.Rows.Count - 1, ur.Columns.Count)).Formula
    header = [str(c).strip().lower() for c in block[0]]
    if "sku" not in header or "cost" not in header:
        log.append(f"    Product Config cost: no SKU or Cost header on '{COST_SHEET}' - skipped")
        return 0
    sku_i = header.index("sku")
    cost_is = [i for i, h in enumerate(header) if h == "cost"]

    writes, changes = [], {}
    for r, row in enumerate(block[1:], 2):
        sku = str(row[sku_i]).strip()
        new = costs.get(sku)
        if new is None:
            continue
        for c in cost_is:
            cur = str(row[c])
            if cur.startswith("="):
                continue
            try:
                old = float(cur)
            except ValueError:
                old = None
            if old is None or abs(old - new) >= 0.005:
                writes.append((r, c + 1, new))
                if c == cost_is[0]:
                    changes[sku] = (old, new)
    if not writes:
        log.append(f"    Product Config cost: all {len(costs)} stocked SKU(s) already match portal")
        return 0

    # Manual while writing so each cell does not recalculate Store Forecasting.
    excel.Calculation = XL_MANUAL
    try:
        for r, c, new in writes:
            ws.Cells(r, c).Value = new
    finally:
        excel.Calculation = XL_AUTOMATIC
    excel.Calculate()

    sample = ", ".join(f"{s} {o}->{n}" for s, (o, n) in sorted(changes.items())[:60])
    log.append(f"    Product Config cost: {len(changes)} SKU(s) updated from portal: {sample}")
    return len(changes)


def build(workbook_path: Path, today: date, log: list) -> Optional[dict]:
    """Apply promo prices to one device workbook. Returns stats, or None."""
    from pipeline.refresh import refresh_tabs as R
    try:
        import win32com.client as win32
    except ImportError:
        log.append("    Promo prices: pywin32 unavailable - skipped")
        return None

    if not workbook_path.exists():
        log.append(f"    Promo prices: {workbook_path.name} not found - skipped")
        return None
    try:
        cfg = load_config()
    except Exception as exc:
        log.append(f"    Promo prices: cannot read promo_prices.json ({exc}) - skipped")
        return None

    models, effective = active_models(cfg, today)
    cols = cfg.get("_columns", {})
    if not models or not cols:
        log.append("    Promo prices: config has no models/columns - skipped")
        return None

    try:
        with open(workbook_path, "r+b"):
            pass
    except PermissionError:
        log.append("    Promo prices: workbook open in Excel - NOT updated (left as-is)")
        return None

    excel = pid = None
    try:
        excel, pid = R._spawn_excel(win32)
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(workbook_path), UpdateLinks=0)
        autosave_was_on = R.disable_autosave(wb, log)   # explicit saves only (2026-11-23)
        if SHEET not in [s.Name for s in wb.Sheets]:
            log.append(f"    Promo prices: no '{SHEET}' sheet - skipped")
            R.restore_autosave(wb, autosave_was_on, log)
            wb.Close(SaveChanges=False)
            return None
        ws = wb.Sheets(SHEET)

        # Read column A and the price block in ONE round trip each. Doing this
        # cell-by-cell took 8.5 minutes per workbook (measured 2026-09-09);
        # block reads plus one write per matched row bring it under a minute.
        names_block = ws.Range(ws.Cells(1, 1), ws.Cells(SCAN_LAST, 1)).Value
        c_lo = min(cols[f] for f in FIELDS if f in cols)
        c_hi = max(cols[f] for f in FIELDS if f in cols)
        cur = ws.Range(ws.Cells(1, c_lo), ws.Cells(SCAN_LAST, c_hi)).Value

        written, changed, seen, unpriced = 0, 0, set(), set()
        for i, row in enumerate(names_block or []):
            raw = row[0]
            if raw is None or not str(raw).strip():
                continue
            name = str(raw).strip()
            key = _norm(name)
            spec = models.get(key)
            if spec is None:
                # Track only things that look like device rows. Column A also
                # carries store counts, dates and legend captions.
                if isinstance(raw, str) and not _looks_like_noise(key):
                    unpriced.add(name)
                continue
            seen.add(name)
            r = i + 1
            vals = list(cur[i])
            for f in FIELDS:
                c = cols.get(f)
                if c is None or f not in spec:
                    continue
                nv = float(spec[f])
                ov = vals[c - c_lo]
                if not (isinstance(ov, (int, float)) and abs(float(ov) - nv) < 0.005):
                    changed += 1
                vals[c - c_lo] = nv
                written += 1
            ws.Range(ws.Cells(r, c_lo), ws.Cells(r, c_hi)).Value = [vals]

        if written == 0:
            log.append("    Promo prices: no matching models found in Summary - nothing written")
            R.restore_autosave(wb, autosave_was_on, log)
            wb.Close(SaveChanges=False)
            return None

        # Guarded on its own so a cost problem cannot cost the prices above.
        cost_changed = 0
        try:
            cost_changed = sync_product_config_cost(excel, wb, log)
        except Exception as exc:
            log.append(f"    Product Config cost: FAILED ({exc}) - left as-is")

        if not R._save_with_retry(wb, log):
            log.append("    Promo prices: save failed - NOT persisted")
            wb.Close(SaveChanges=False)
            return None
        R.restore_autosave(wb, autosave_was_on, log)
        wb.Close(SaveChanges=False)

        log.append("    Promo prices: {} model(s) priced, {} cell(s) written, {} changed "
                   "(rundown {})".format(len(seen), written, changed, effective))
        if unpriced:
            log.append("    Promo prices: no rundown entry for: " + ", ".join(sorted(unpriced)))
        return {"models": len(seen), "written": written, "changed": changed,
                "unpriced": sorted(unpriced), "effective": effective,
                "cost_changed": cost_changed}
    except Exception as exc:
        log.append(f"    Promo prices: FAILED ({exc}) - prices not updated")
        return None
    finally:
        if excel is not None:
            try:
                R._teardown_excel(excel, pid, log)
            except Exception:
                pass
