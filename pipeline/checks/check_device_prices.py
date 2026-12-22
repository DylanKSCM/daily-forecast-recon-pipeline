"""Device price check - does each Summary FRP still match what the portal charges?

WHY THIS EXISTS
---------------
The carrier changes device prices by email, mid-quarter, separately from the
promo decks. The 9/18 and 10/2 changes never reached promo_prices.json, and four
models showed the old FRP for four weeks (found 2026-10-30) while every pass
reported success. The file was waiting on a Q4 rundown that never reached the
shared reference folder.

Portal's Aged Inventory Cost equals the FRP on a device. On 2026-10-29 it matched
every correctly priced Summary row, and portal moves it on the effective date. So
this compares the two on every pass and only speaks up when they part.

WHAT COUNTS AS A MISMATCH
-------------------------
A Summary row can cover SKUs at different prices. A watch sold in two case
sizes has two costs, split roughly half and half by units, and its FRP is the
smaller size's. So an FRP passes if it matches at least MIN_SHARE of the model's
units. A hand-typed FRP that matched almost none of a model's units on
2026-10-29 did not pass. A
model with no portal stock cannot be judged and is skipped rather than flagged.

ALERTS ON CHANGE ONLY
---------------------
A new mismatch gets one toast and one ALERTS.md entry carrying its fix. The ledger
then keeps it quiet on later passes until it clears. See the routine health board
for why: well over a hundred alerts in under two weeks taught everyone to swipe
them away unread. A pass
that could not read every file clears nothing, since it cannot tell.

COLUMNS ARE RESOLVED BY HEADER, as in check_order_logic.py. READ-ONLY on the
workbooks: it reads copies with pyxlsb and never starts Excel.

    python pipeline/checks/check_device_prices.py              # today, report only
    python pipeline/checks/check_device_prices.py 2026-10-30   # no ledger, no toast, no ALERTS.md
"""
import collections
import datetime
import json
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile
from typing import Optional

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]   # repo root: summaries/, state and order_history/ live here
sys.path.insert(0, str(REPO_ROOT))

from pipeline.outputs import promo_prices

REPORT_DIR = REPO_ROOT / "summaries"
LEDGER = REPO_ROOT / "device_price_check_state.json"
ALERTS_MD = REPO_ROOT.parent / "routine_health" / "ALERTS.md"
ALERTS_HEAD_LINES = 4       # collect_routine_health.ps1 splices under the same 4 lines

SUMMARY = "Summary"
COST_SHEET = "Product Config"
AGED_SHEET = "Aged Inventory"
MIN_SHARE = 0.25
END_AFTER_BLANKS = 500      # the Aged tab's helper formulas run to row 1,000,000


def _norm(v) -> str:
    return " ".join(str(v).split()).lower()


def _rows(wb, name):
    with wb.get_sheet(name) as ws:
        for row in ws.rows(sparse=True):
            yield {c.c: c.v for c in row if c.v not in (None, "")}


def _col(row: dict, name: str) -> Optional[int]:
    return next((c for c, v in row.items() if _norm(v) == name), None)


def _read(path: pathlib.Path) -> dict:
    """Each model's Summary FRPs and its portal costs by unit, from a copy."""
    from pyxlsb import open_workbook

    tmp = pathlib.Path(tempfile.gettempdir()) / f"pricecheck_{path.stem}.xlsb"
    shutil.copy2(path, tmp)
    try:
        with open_workbook(str(tmp)) as wb:
            # Summary repeats its block once per tier, each with its own header.
            frps = collections.defaultdict(set)
            frp_col = None
            for r in _rows(wb, SUMMARY):
                a = r.get(0)
                if not isinstance(a, str):
                    continue
                if _norm(a) == "model":
                    frp_col = _col(r, "frp")
                elif frp_col is not None and isinstance(r.get(frp_col), (int, float)):
                    frps[a.strip()].add(round(float(r[frp_col]), 2))
            if not frps:
                raise ValueError(f"no Model / FRP block on '{SUMMARY}'")

            model_of = {}
            sku_i = model_i = None
            for r in _rows(wb, COST_SHEET):
                if sku_i is None:
                    sku_i, model_i = _col(r, "sku"), _col(r, "model")
                    if sku_i is None or model_i is None:
                        raise ValueError(f"no SKU or Model header on '{COST_SHEET}'")
                elif r.get(sku_i) and r.get(model_i):
                    model_of[str(r[sku_i]).strip()] = _norm(r[model_i])

            costs = collections.defaultdict(collections.Counter)
            sku_i = cost_i = None
            blanks = 0
            for r in _rows(wb, AGED_SHEET):
                if sku_i is None:
                    sku_i, cost_i = _col(r, "sku"), _col(r, "cost")
                    if cost_i is None:
                        sku_i = None
                    continue
                sku, cost = r.get(sku_i), r.get(cost_i)
                if not sku:
                    blanks += 1
                    if blanks > END_AFTER_BLANKS:
                        break
                    continue
                blanks = 0
                model = model_of.get(str(sku).strip())
                if model and isinstance(cost, (int, float)) and cost > 0:
                    costs[model][round(float(cost), 2)] += 1
            if sku_i is None:
                raise ValueError(f"no SKU and Cost header on '{AGED_SHEET}'")
    finally:
        try:
            tmp.unlink()
        except OSError:
            pass
    return dict(frps=frps, costs=costs)


def check(data: dict) -> list:
    """Mismatches in one file, as dicts of model, frp, portal and units."""
    out = []
    for model, frps in data["frps"].items():
        costs = data["costs"].get(_norm(model))
        if not costs:
            continue
        units = sum(costs.values())
        for frp in sorted(frps):
            held = sum(n for c, n in costs.items() if abs(c - frp) < 0.005)
            if held / units < MIN_SHARE:
                out.append(dict(model=model, frp=frp, portal=costs.most_common(1)[0][0], units=units))
    return out


def _fix(model: str, portal: float, priced: set) -> str:
    confirm = f"Confirm ${portal:,.2f} against the carrier price-change email or the latest rundown"
    if _norm(model) in priced:
        return (f'{confirm}, then set "frp": {portal} for "{model}" under "models" in '
                r"config/promo_prices.json. The next pass writes it to every device file.")
    return (f'{confirm}. "{model}" is not in config/promo_prices.json, so its row is hand-typed: add it under '
            f'"models" with "frp": {portal}, or correct Summary column Z in the newest device file.')


def _device_files(day: datetime.date) -> list:
    """(report name, path) for today's device workbooks, from the shared recon state."""
    reports = json.loads((REPO_ROOT / "config" / "recon_config.json").read_text(encoding="utf-8"))["reports"]
    state = json.loads((REPO_ROOT / "watchdog_state.json").read_text(encoding="utf-8")).get(str(day), {})
    files = []
    for key, cfg in reports.items():
        if cfg.get("promo_prices") and cfg.get("enabled", True):
            out = (state.get(key) or {}).get("output_file")
            if out and pathlib.Path(out).exists():
                files.append((cfg.get("name", key), pathlib.Path(out)))
    return files


def _toast(title: str, body: str) -> None:
    """Same toast the routine health collector shows. No console window: a visible
    one under InteractiveToken is what killed the recon passes in September."""
    script = r"""
[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
[void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom, ContentType = WindowsRuntime]
$esc = { param($s) $s -replace '&','&amp;' -replace '<','&lt;' -replace '>','&gt;' }
$xml = '<toast><visual><binding template="ToastGeneric"><text>' + (& $esc $env:PRICE_TOAST_TITLE) +
       '</text><text>' + (& $esc $env:PRICE_TOAST_BODY) + '</text></binding></visual></toast>'
$doc = New-Object Windows.Data.Xml.Dom.XmlDocument
$doc.LoadXml($xml)
$t = New-Object Windows.UI.Notifications.ToastNotification $doc
[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe').Show($t)
"""
    subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
                   env=dict(os.environ, PRICE_TOAST_TITLE=title, PRICE_TOAST_BODY=body),
                   creationflags=subprocess.CREATE_NO_WINDOW, capture_output=True, timeout=60, check=True)


def _append_alert(md: pathlib.Path, now: datetime.datetime, new: list) -> None:
    """Newest first, under the heading, in the routine health collector's format."""
    entry = []
    for m in new:
        entry += [f"## {now:%Y-%m-%d %H:%M} - Device FRP check: {m['model']}", "",
                  f"**What happened:** Summary FRP is ${m['frp']:,.2f} but portal's cost is ${m['portal']:,.2f} "
                  f"across {m['units']:,} units.",
                  f"**Files:** {', '.join(m['files'])}", "",
                  f"**Fix:** {m['fix']}", ""]
    old = md.read_text(encoding="utf-8-sig").splitlines()
    lines = old[:ALERTS_HEAD_LINES] + entry + old[ALERTS_HEAD_LINES:]
    md.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")


def run(day: Optional[datetime.date] = None, log: Optional[list] = None, notify: bool = False,
        files: Optional[list] = None, ledger: pathlib.Path = LEDGER,
        alerts_md: pathlib.Path = ALERTS_MD, report_dir: pathlib.Path = REPORT_DIR,
        toast=_toast) -> dict:
    """Check every device file. Only notify=True touches the ledger or alerts anyone."""
    day = day or datetime.date.today()
    out = log if log is not None else []
    try:
        files = files if files is not None else _device_files(day)
    except Exception as exc:
        out.append(f"  FRP check: no device files for {day} ({exc}) - skipped")
        return {}
    if not files:
        out.append(f"  FRP check: no device files for {day} - skipped")
        return {}

    cfg = promo_prices.load_config()
    priced = set(promo_prices.active_models(cfg, day)[0])

    merged, read_ok, failed = {}, [], []
    for name, path in files:
        try:
            found = check(_read(path))
        except Exception as exc:
            failed.append(name)
            out.append(f"  FRP check: {path.name} unreadable ({exc})")
            continue
        read_ok.append(name)
        for m in found:
            k = f"{_norm(m['model'])}|{m['frp']:.2f}|{m['portal']:.2f}"
            merged.setdefault(k, dict(m, files=[], fix=_fix(m["model"], m["portal"], priced)))["files"].append(name)

    new, cleared = list(merged), []
    if notify:
        try:
            state = json.loads(ledger.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            state = {}
        opened = state.get("open", {})
        new = [k for k in merged if k not in opened]
        cleared = [] if failed else [k for k in opened if k not in merged]
        fresh = [merged[k] for k in new]
        if fresh:
            _append_alert(alerts_md, datetime.datetime.now(), fresh)
            try:
                if len(fresh) == 1:
                    m = fresh[0]
                    toast(f"Device FRP out of date: {m['model']}",
                          f"Summary ${m['frp']:,.2f}, portal ${m['portal']:,.2f}. FIX: {m['fix'].split('. ')[0]}.")
                else:
                    toast(f"{len(fresh)} device FRPs out of date",
                          f"{', '.join(sorted({m['model'] for m in fresh}))}. Fixes are in ALERTS.md.")
            except Exception as exc:
                out.append(f"  FRP check: toast failed ({exc}) - the ALERTS.md entry still stands")
        stamp = datetime.datetime.now().isoformat(timespec="seconds")
        kept = {k: v for k, v in opened.items() if k not in cleared}
        kept.update({k: stamp for k in new})
        ledger.write_text(json.dumps({"open": kept}, indent=2), encoding="utf-8")

    lines = [f"DEVICE PRICE CHECK - {day}", "=" * 72,
             f"  files checked: {', '.join(read_ok) or 'none'}"]
    if failed:
        lines.append(f"  files NOT read: {', '.join(failed)}")
    lines.append("")
    if not merged:
        lines.append("  every Summary FRP matches portal")
    for k, m in merged.items():
        lines += [f"[FAIL] {m['model']}: Summary ${m['frp']:,.2f}, portal ${m['portal']:,.2f} ({m['units']:,} units)",
                  f"        files: {', '.join(m['files'])}",
                  f"        fix: {m['fix']}", ""]
    report_dir.mkdir(exist_ok=True)
    path = report_dir / f"device_price_check_{day}.txt"
    path.write_text("\n".join(lines), encoding="utf-8")

    out.append(f"  FRP check: {len(read_ok)} file(s), {len(merged)} mismatch(es), "
               f"{len(new)} new, {len(cleared)} cleared -> {path}")
    for k in new:
        m = merged[k]
        out.append(f"  !! FRP {m['model']}: Summary ${m['frp']:,.2f}, portal ${m['portal']:,.2f}. FIX: {m['fix']}")
    return dict(mismatches=list(merged.values()), new=new, cleared=cleared, failed=failed, path=path)


if __name__ == "__main__":
    target = datetime.date.fromisoformat(sys.argv[1]) if len(sys.argv) > 1 else None
    report = []
    run(target, report)
    for line in report:
        print(line)
