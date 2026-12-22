"""Self-healing wrapper around the daily recon pass.

WHY THIS EXISTS
---------------
The 'Daily Recon' scheduled task is terminated mid-run (exit
3221225786 = 0xC000013A) on most days: observed 2026-08-25, 08-26, 09-08
(11:00 and 15:00) and 09-09. The signature is always the same — it gets
through the first report or two in ~3 minutes, then dies, leaving no summary
and no files for the rest of the day. The user then works out of YESTERDAY'S
workbooks, which is the actual business cost.

ROOT CAUSE (found 2026-09-09): the task executed python.exe directly under
LogonType=InteractiveToken, which puts a visible console window on the desktop.
Closing it sends CTRL_CLOSE_EVENT and the process exits 0xC000013A. Both tasks
now launch through a no-window launcher, so there is no window to close.

This wrapper is still worth keeping. It does not depend on knowing the cause -
it makes ANY interrupted pass survivable:
each pass runs ONLY the reports that are not already complete for today, so
a later trigger finishes whatever an earlier killed one left behind. On a
healthy day it exits in seconds having done nothing.

HOW COMPLETION IS TRACKED
-------------------------
A report counts as done for today when watchdog_state.json records it with
tabs_no_data == 0 AND the output file still exists with today's date. The
state file is the authority rather than the workbook, because verifying tabs
means opening each .xlsb in Excel (~40s each, 6 files) — far too slow to run
on every trigger, and it would fight the user for file locks.

A killed pass leaves no state, so the next watchdog run simply redoes those
reports. Re-running is safe: the pipeline refreshes today's file in place and
its 0-row abort guard refuses to clear a destination when the source export
yields nothing.

USAGE
    python pipeline/self_heal/watchdog.py            # heal today
    python pipeline/self_heal/watchdog.py --force    # ignore state, run every enabled report
    python pipeline/self_heal/watchdog.py --dry-run  # report what it would do, run nothing
    python pipeline/self_heal/watchdog.py --date 2026-09-09
"""
import argparse
import json
import sys
import time
import traceback
from datetime import date, datetime
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]     # repo root: state and logs live here
sys.path.insert(0, str(REPO_ROOT))

from pipeline import run_daily_refresh as D
from pipeline.refresh import refresh_tabs as R
from pipeline.self_heal import run_state

STATE_PATH = REPO_ROOT / "watchdog_state.json"
LOG_PATH = REPO_ROOT / "logs" / "watchdog.log"
RETRIES = 1          # one retry per report; a second failure is a real problem
ORPHAN_AGE_MIN = 20  # never below this: a live refresh's Excel looks identical
                     # to an orphan (headless, no window). Reaping one mid-run
                     # kills it with 'RPC server is unavailable' — done by hand
                     # on 2026-09-08 and it cost three tabs.


def _load_state() -> dict:
    try:
        return json.loads(STATE_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_state(state: dict) -> None:
    try:
        STATE_PATH.write_text(json.dumps(state, indent=2), encoding="utf-8")
    except Exception as exc:
        _log(f"WARN could not write state file: {exc}")


_lines = []


def _log(msg: str) -> None:
    stamp = datetime.now().strftime("%H:%M:%S")
    line = f"[{stamp}] {msg}"
    print(line, flush=True)
    _lines.append(line)


def _flush_log(day: date) -> None:
    try:
        LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
        with open(LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"\n===== watchdog {day} {datetime.now():%Y-%m-%d %H:%M:%S} =====\n")
            fh.write("\n".join(_lines) + "\n")
    except Exception:
        pass


def _output_path(cfg: dict, base_dir: Path, day: date) -> Path:
    """Best-effort expected output path. Reports emit .xlsb even though the
    config names .xlsx, so check both."""
    p = D.build_output_path(cfg, base_dir, day, source_ext=".xlsb")
    if p.exists():
        return p
    alt = D.build_output_path(cfg, base_dir, day, source_ext=".xlsx")
    return alt if alt.exists() else p


def _is_done(key: str, cfg: dict, base_dir: Path, day: date, state: dict) -> bool:
    """Delegates to run_state: records from the main pass and the day's
    summary count, not just this watchdog's own work, and after 17:00 only a
    post-17:00 refresh counts (the ~4 PM re-export)."""
    return run_state.is_done(day, key, cfg.get("name", key))


def _full_results(results: list, reports: dict, day: date) -> list:
    """This pass's results plus a stub for every other enabled report, taken
    from the shared state or the existing summary, so a heal-written summary
    lists the whole day instead of a misleading subset."""
    have = {r.get("report") for r in results}
    state = run_state.load().get(str(day), {})
    evidence = run_state.summary_evidence(day)
    full = list(results)
    for key, cfg in reports.items():
        name = cfg.get("name", key)
        if name in have:
            continue
        rec = state.get(key, {})
        ev = evidence.get(name, {})
        when = (rec.get("at") or "")[11:16] or (ev["at"].strftime("%H:%M") if ev else "")
        src = rec.get("source")
        who = f"the {src} pass" if src else "an earlier pass"
        full.append({
            "report": name, "status": "success",
            "output_file": rec.get("output_file") or ev.get("output_file") or None,
            "tabs_expected": 0, "tabs_no_data": 0,
            "warnings": [f"completed by {who}" + (f" at {when}" if when else "")
                         + " - per-tab detail is in that pass's log"],
        })
    return full


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--date")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    day = date.fromisoformat(args.date) if args.date else date.today()
    cfg_all = D.load_config()
    from pipeline import paths
    base_dir = paths.base_dir()   # config-driven; relative paths resolve from the repo
    reports = {k: v for k, v in cfg_all.get("reports", {}).items() if v.get("enabled")}

    # Nothing published today (weekend/holiday) means nothing to heal. Without
    # this the watchdog burned all five triggers each weekend day retrying six
    # reports against a folder that was never going to exist.
    try:
        if R.portal_daily_dir(base_dir, day) is None:
            _log(f"no portal exports published for {day} - nothing due")
            _flush_log(day)
            return 0
    except Exception as exc:
        _log(f"WARN export-folder check failed ({exc}) - continuing")

    state = _load_state()
    day_key = str(day)
    state.setdefault(day_key, {})

    todo = []
    for key, r_cfg in reports.items():
        if args.force or not _is_done(key, r_cfg, base_dir, day, state):
            todo.append(key)

    _log(f"watchdog {day}: {len(reports)} enabled, {len(todo)} need work"
         + (f" -> {', '.join(todo)}" if todo else " -> nothing to do"))
    if not todo:
        _flush_log(day)
        return 0
    others = run_state.in_flight()
    for o in others:
        if o["hung"]:
            _log(f"HUNG recon process ignored: {o['script']} (pid {o['pid']}, "
                 f"{o['age_min']:.0f} min old, past {run_state.HUNG_AFTER_MIN} min) "
                 f"- reap it manually; it may hold a workbook lock")
    busy = [o for o in others if not o["hung"]]
    if busy:
        _log("recon pass already in flight - standing down: "
             + ", ".join(f"{o['script']} (pid {o['pid']}, {o['age_min']:.0f} min)" for o in busy))
        _flush_log(day)
        return 0

    if args.dry_run:
        _log("--dry-run: stopping without running anything")
        _flush_log(day)
        return 0

    # Safe here: nothing of ours is running yet this pass.
    sweep_log = []
    try:
        R.sweep_orphan_excel(sweep_log, min_age_minutes=ORPHAN_AGE_MIN)
        for line in sweep_log:
            _log("  " + line.strip())
    except Exception as exc:
        _log(f"WARN orphan sweep failed: {exc}")

    results = []
    for key in todo:
        r_cfg = reports[key]
        for attempt in range(RETRIES + 1):
            log = []
            t0 = time.time()
            try:
                result = D.process_report(key, r_cfg, base_dir, day, log)
            except Exception:
                _log(f"  {key}: EXCEPTION\n{traceback.format_exc()}")
                result = {"report": r_cfg.get("name", key), "status": "error",
                          "sheets_refreshed": [], "rows_processed": 0,
                          "output_file": None, "validation": {},
                          "errors": ["watchdog caught exception"], "warnings": []}
            # Same post-step main() runs, so a watchdog-built file is identical.
            try:
                D.run_stockout_hook(key, r_cfg, result, day, log, quiet=True)
            except Exception as exc:
                _log(f"  {key}: stockout hook failed: {exc}")
            try:
                D.run_promo_prices_hook(key, r_cfg, result, day, log, quiet=True)
            except Exception as exc:
                _log(f"  {key}: promo prices hook failed: {exc}")
            try:
                D.run_transit_check_hook(key, r_cfg, result, day, log, quiet=True)
                for c in result.get("checks_failed", []):
                    _log(f"  {key}: !! {c}")
            except Exception as exc:
                _log(f"  {key}: transit check failed: {exc}")

            no_data, expected = D.count_no_data_tabs(result)
            status = result.get("status")
            _log(f"  {key}: {status} ({no_data}/{expected} tabs no-data) "
                 f"{time.time()-t0:,.0f}s")

            # Record every outcome, not only success, so the main pass and the
            # watchdog share one view of the day (run_state.py).
            try:
                run_state.record(day, key, status, no_data,
                                   result.get("output_file"), source="watchdog")
            except Exception as exc:
                _log(f"  {key}: WARN could not record state: {exc}")
            if status == "success" and no_data == 0:
                results.append(result)
                break

            # 'open in Excel' is the user working in the file — retrying just
            # loses time and fights them for the lock. Leave it for next pass.
            if any("open in Excel" in str(w) for w in result.get("warnings", [])):
                _log(f"  {key}: open in Excel — leaving for the next pass")
                results.append(result)
                break

            if attempt < RETRIES:
                _log(f"  {key}: retrying once")
                time.sleep(10)
            else:
                results.append(result)

    # Same post-pass step main() runs: rebuild the all-tiers device master when a
    # device report was healed here. Own process, time-limited, never fatal.
    try:
        mlog = []
        D.run_master_summary_hook(results, day, mlog, quiet=True)
        for line in mlog:
            if line.strip() and not line.lstrip("\n").startswith("="):
                _log(line.strip("\n").rstrip())
    except Exception as exc:
        _log(f"WARN master summary hook failed: {exc}")

    # Summary. The day is complete once every enabled report is done - by this
    # pass, the main pass, or an earlier one. (Re)write the day's summary only
    # when that cannot lose information: this pass ran every report, there is
    # no summary yet (the main pass died before writing one), or the existing
    # one is not a clean all-OK (e.g. it lists STALE reports healed since).
    # Reports this pass did not run are listed from the shared state, so the
    # file is never a subset headed "ALL REPORTS UPDATED SUCCESSFULLY".
    remaining = [k for k in reports if not _is_done(k, reports[k], base_dir, day, state)]
    if remaining:
        _log(f"still incomplete: {', '.join(remaining)} - summary deferred")
    elif results:
        spath = D.SUMMARY_DIR / f"recon_summary_{day:%Y-%m-%d}.txt"
        existing_ok = False
        if spath.exists():
            head = spath.read_text(encoding="utf-8", errors="replace")[:2000]
            existing_ok = "Overall: ALL REPORTS UPDATED SUCCESSFULLY" in head
        ran_all = ({r.get("report") for r in results}
                   >= {c.get("name", k) for k, c in reports.items()})
        if ran_all or not spath.exists() or not existing_ok:
            full = _full_results(results, reports, day)
            try:
                path = D.write_summary(full, day, list(_lines))
                D.write_alert_file(full, D.compute_overall(full), day)
                _log(f"day complete - summary written: {path}")
            except Exception as exc:
                _log(f"WARN summary write failed: {exc}")
        else:
            _log("day complete - existing all-OK summary left as-is")
    else:
        _log("day complete - nothing needed running this pass")

    _flush_log(day)
    return 0 if not remaining else 1


if __name__ == "__main__":
    sys.exit(main())
