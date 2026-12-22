"""
Daily Recon File Updater
House Brand Forecasting / Accessory Forecasting / Device Forecasting

Usage:
  python pipeline/run_daily_refresh.py                  # run all enabled reports
  python pipeline/run_daily_refresh.py house_brand_forecasting device_forecasting
"""

import json
import os
import re
import shutil
import sys
import traceback
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

try:
    import openpyxl
    from openpyxl import load_workbook
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

REPO_ROOT = Path(__file__).resolve().parents[1]     # summaries/, logs/ and run state live at the repo root
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
CONFIG_PATH = REPO_ROOT / "config" / "recon_config.json"
LOG_DIR = REPO_ROOT / "logs"
SUMMARY_DIR = REPO_ROOT / "summaries"

MONTH_FOLDER_TRIALS = [
    "%B %y",    # June 26       (Acc Forecasting standard)
    "%B %Y",    # April 2026    (Acc Forecasting April anomaly)
    "%b - %Y",  # Jun - 2026    (Device Forecasting standard)
    "%B - %Y",  # June - 2026   (Device Forecasting June)
    "%B-%Y",    # June-2026
    "%b-%Y",    # Jun-2026
    "%b %Y",    # Jun 2026
    "%b %y",    # Jun 26
]


# ── Config ─────────────────────────────────────────────────────────────────────

def load_config() -> dict:
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        raw = f.read()
    # strip _comment keys before parsing
    raw = re.sub(r'"_comment"\s*:\s*"[^"]*"\s*,?\s*', "", raw)
    raw = re.sub(r',\s*}', "}", raw)
    return json.loads(raw)


# ── Month-folder resolution ────────────────────────────────────────────────────

def resolve_output_dir(parent: Path, report_cfg: dict, today: date) -> Path:
    fmt = report_cfg.get("output_subdir_format", "")
    if not fmt:
        return parent

    # Try each common format to find an existing folder first
    for trial_fmt in MONTH_FOLDER_TRIALS:
        candidate = parent / today.strftime(trial_fmt)
        if candidate.exists():
            return candidate

    # None existed — create with the configured format
    folder_name = today.strftime(fmt)
    new_dir = parent / folder_name
    new_dir.mkdir(parents=True, exist_ok=True)
    return new_dir


# ── File discovery ─────────────────────────────────────────────────────────────

def _file_date(path: Path, date_regex: str, date_fmt: str) -> Optional[date]:
    """Extract a date from a filename using regex + strptime. Returns None on failure."""
    try:
        m = re.search(date_regex, path.stem)
        if m:
            return datetime.strptime(m.group(1), date_fmt).date()
    except (ValueError, IndexError):
        pass
    return None


def find_latest_file(search_dir: Path, pattern: str,
                     name_excludes: Optional[list] = None,
                     filename_date_regex: str = "",
                     filename_date_format: str = "",
                     exclude_today: bool = True) -> Optional[Path]:
    """Most recently DATED file matching pattern, searching subdirs one level deep.
    Sorts by date parsed from the filename (reliable on a cloud-synced folder) rather than mtime.
    Falls back to mtime if date parsing fails for all files.
    If pattern ends in .xlsx, also searches for .xlsb.
    name_excludes= skips files whose stem contains any of those strings.
    exclude_today= (default True) skips any file whose filename date == today."""
    matches: list[Path] = []
    patterns = [pattern]
    if pattern.endswith(".xlsx"):
        patterns.append(pattern[:-5] + ".xlsb")

    if search_dir.exists():
        for pat in patterns:
            matches.extend(search_dir.glob(pat))
        for sub in search_dir.iterdir():
            if sub.is_dir():
                for pat in patterns:
                    matches.extend(sub.glob(pat))

    if name_excludes:
        matches = [m for m in matches
                   if not any(ex.lower() in m.stem.lower() for ex in name_excludes)]

    if not matches:
        return None

    # Parse dates from filenames (stable against sync-client mtime drift)
    today = date.today()
    if filename_date_regex and filename_date_format:
        dated = [(m, _file_date(m, filename_date_regex, filename_date_format)) for m in matches]
        if exclude_today:
            dated = [(m, d) for m, d in dated if d != today]
        with_dates = [(m, d) for m, d in dated if d is not None]
        if with_dates:
            return max(with_dates, key=lambda t: t[1])[0]

    # Fallback: sort by mtime (excluding files touched today)
    return max(matches, key=lambda p: p.stat().st_mtime)


def build_output_path(report_cfg: dict, base_dir: Path, today: date, source_ext: str = ".xlsx") -> Path:
    out_parent = base_dir / report_cfg["output_dir"]
    out_dir = resolve_output_dir(out_parent, report_cfg, today)
    date_str = today.strftime(report_cfg["date_format"])
    filename = report_cfg["output_naming"].replace("{date}", date_str)
    # Preserve source extension when config uses .xlsx but source is .xlsb
    if source_ext == ".xlsb" and filename.endswith(".xlsx"):
        filename = filename[:-5] + ".xlsb"
    return out_dir / filename


# ── Source file checks ─────────────────────────────────────────────────────────

def check_source_files(source_files: list, base_dir: Path) -> list:
    results = []
    for sf in source_files:
        raw_path = sf.get("path", "")
        if not raw_path or "REPLACE" in raw_path or "PLACEHOLDER" in raw_path:
            continue  # skip unconfigured placeholders silently
        p = Path(raw_path) if Path(raw_path).is_absolute() else base_dir / raw_path
        entry = {
            "name": sf.get("name", p.name),
            "path": str(p),
            "optional": sf.get("optional", False),
            "exists": p.exists(),
            "locked": False,
            "error": None,
        }
        if p.exists():
            try:
                with open(p, "rb") as fh:
                    fh.read(512)
            except PermissionError:
                entry["locked"] = True
                entry["error"] = "Locked by another process."
            except Exception as exc:
                entry["error"] = str(exc)
        else:
            entry["error"] = "File not found."
        results.append(entry)
    return results


# ── Workbook helpers ───────────────────────────────────────────────────────────

def open_wb(path: Path, data_only: bool = False):
    try:
        return load_workbook(str(path), data_only=data_only, keep_vba=False), None
    except Exception as exc:
        return None, str(exc)


def data_row_count(ws, data_start: int, key_col_idx: int) -> int:
    count = 0
    for row in ws.iter_rows(min_row=data_start, min_col=key_col_idx, max_col=key_col_idx):
        if row[0].value not in (None, ""):
            count += 1
    return count


def missing_columns(ws, required: list, header_row: int) -> list:
    headers = {str(c.value).strip() for c in ws[header_row] if c.value}
    return [col for col in required if col not in headers]


def duplicate_count(ws, key_col_idx: int, data_start: int) -> int:
    seen: dict = {}
    for row in ws.iter_rows(min_row=data_start, min_col=key_col_idx, max_col=key_col_idx):
        v = row[0].value
        if v not in (None, ""):
            seen[v] = seen.get(v, 0) + 1
    return sum(1 for v in seen.values() if v > 1)


# ── Sheet refresh ──────────────────────────────────────────────────────────────

def refresh_sheet(target_wb, rule: dict, base_dir: Path) -> dict:
    """Copy data from a source file/sheet into target workbook sheet."""
    result = {"sheet": rule["sheet"], "rows_written": 0, "error": None}
    src_path_raw = rule.get("source_file", "")
    src_path = Path(src_path_raw) if Path(src_path_raw).is_absolute() else base_dir / src_path_raw

    if not src_path.exists():
        result["error"] = f"Source not found: {src_path}"
        return result

    src_wb, err = open_wb(src_path)
    if err:
        result["error"] = f"Cannot open source: {err}"
        return result

    src_sheet = rule.get("source_sheet", rule["sheet"])
    if src_sheet not in src_wb.sheetnames:
        result["error"] = f"Sheet '{src_sheet}' missing from source."
        return result
    if rule["sheet"] not in target_wb.sheetnames:
        result["error"] = f"Sheet '{rule['sheet']}' missing from target."
        return result

    src_ws = src_wb[src_sheet]
    tgt_ws = target_wb[rule["sheet"]]
    data_start = rule.get("data_start_row", 2)
    col_map: dict = rule.get("column_map", {})

    # Clear target range
    clear_to = rule.get("clear_end_row", tgt_ws.max_row)
    for row in tgt_ws.iter_rows(min_row=data_start, max_row=clear_to):
        for cell in row:
            if not col_map or cell.column_letter in col_map:
                cell.value = None

    # Write from source
    for i, src_row in enumerate(src_ws.iter_rows(min_row=data_start, values_only=True)):
        tgt_r = data_start + i
        if col_map:
            for tgt_col, src_col in col_map.items():
                idx = openpyxl.utils.column_index_from_string(src_col) - 1
                tgt_ws[f"{tgt_col}{tgt_r}"] = src_row[idx] if idx < len(src_row) else None
        else:
            for j, val in enumerate(src_row):
                tgt_ws.cell(row=tgt_r, column=j + 1, value=val)
        result["rows_written"] += 1

    return result


# ── Validation ────────────────────────────────────────────────────────────────

def run_validation(wb, report_cfg: dict, prior_counts: dict) -> dict:
    passed, failed, warnings = [], [], []
    sheets_cfg = report_cfg.get("validation", {}).get("sheets_to_check", [])

    for sc in sheets_cfg:
        sname = sc.get("sheet", "")
        if not sname or sname not in wb.sheetnames:
            failed.append(f"Sheet '{sname}' not found in workbook.")
            continue

        ws = wb[sname]
        data_start = sc.get("data_start_row", 2)
        key_idx = openpyxl.utils.column_index_from_string(sc.get("key_column", "A"))
        row_count = data_row_count(ws, data_start, key_idx)
        min_rows = sc.get("min_row_count", 1)
        prior = prior_counts.get(sname, 0)

        if row_count < min_rows:
            failed.append(f"[{sname}] {row_count} rows — below minimum {min_rows}.")
        else:
            passed.append(f"[{sname}] Row count: {row_count:,}")

        if prior > 0:
            pct = abs(row_count - prior) / prior * 100
            tol = sc.get("row_count_tolerance_pct", 30)
            if pct > tol:
                warnings.append(f"[{sname}] Row count shifted {pct:.1f}% ({prior:,} → {row_count:,}).")

        req = sc.get("required_columns", [])
        if req:
            missing = missing_columns(ws, req, sc.get("header_row", 1))
            if missing:
                failed.append(f"[{sname}] Missing columns: {missing}")
            else:
                passed.append(f"[{sname}] All required columns present.")

        for ct in sc.get("control_totals", []):
            val = ws[ct["cell"]].value
            label = ct.get("label", ct["cell"])
            exp_min = ct.get("expected_min")
            if val is None:
                warnings.append(f"[{sname}] {label} is empty.")
            elif exp_min is not None and val < exp_min:
                failed.append(f"[{sname}] {label} = {val} — below minimum {exp_min}.")
            else:
                passed.append(f"[{sname}] {label} = {val}")

        if sc.get("check_duplicates", False):
            dupes = duplicate_count(ws, key_idx, data_start)
            if dupes:
                warnings.append(f"[{sname}] {dupes} duplicate key(s) found.")
            else:
                passed.append(f"[{sname}] No duplicate keys.")

    return {"passed": passed, "failed": failed, "warnings": warnings}


# ── Report processor ───────────────────────────────────────────────────────────

def process_report(key: str, cfg: dict, base_dir: Path, today: date, log: list) -> dict:
    result: dict = {
        "report": cfg["name"],
        "status": "pending",
        "source_files": [],
        "sheets_refreshed": [],
        "rows_processed": 0,
        "output_file": None,
        "validation": {},
        "errors": [],
        "warnings": [],
    }

    def _log(msg: str):
        log.append(msg)

    _log(f"\n{'='*60}")
    _log(f"  {cfg['name']}")
    _log(f"{'='*60}")

    # 1 — Find template: most recent file dated BEFORE today
    tpl_dir = base_dir / cfg["template_dir"]
    tpl_file = find_latest_file(tpl_dir, cfg.get("template_pattern", "*.xlsx"),
                                 name_excludes=cfg.get("template_name_excludes"),
                                 filename_date_regex=cfg.get("filename_date_regex", ""),
                                 filename_date_format=cfg.get("filename_date_format", ""),
                                 exclude_today=True)
    if tpl_file is None:
        msg = f"No template found in '{tpl_dir}' matching '{cfg.get('template_pattern')}'"
        result["errors"].append(msg)
        result["status"] = "error"
        _log(f"  ERROR: {msg}")
        return result
    _log(f"  Template : {tpl_file.name}")
    src_ext = tpl_file.suffix.lower()
    is_xlsb = src_ext == ".xlsb"
    if is_xlsb:
        _log("  Format   : .xlsb (binary) — sheet refresh and validation via openpyxl skipped.")

    # 2 — Build output path preserving source extension
    out_path = build_output_path(cfg, base_dir, today, source_ext=src_ext)
    _log(f"  Output   : {out_path}")
    if out_path.exists():
        # Check if today's file is currently open/locked — if so, skip gracefully
        try:
            with open(out_path, "r+b"):
                pass
        except PermissionError:
            # File is open in Excel, so NOTHING can be refreshed. Report it as
            # stale, never as success (fixed 2026-08-07).
            #
            # This used to set status="success" and return before tabs_expected
            # was populated. Two consequences: the report showed up under
            # "ALL REPORTS UPDATED SUCCESSFULLY" with only a soft warning, and
            # count_no_data_tabs() saw expected=0 so it counted no stale tabs.
            # A workbook left open all morning therefore reported clean while
            # silently sitting on the previous day's data (observed on Device
            # 08-06 and 08-07). "Open in Excel" is exactly as stale as a 0-row
            # tab, and now rolls up the same way.
            n_tabs = len((cfg.get("update_rules", {}).get("portal_refresh") or {}).get("tabs", []))
            result["output_file"] = str(out_path)
            result["status"] = "stale"
            result["tabs_expected"] = n_tabs
            # Set explicitly: this early return never reaches the stale guard
            # below that normally populates tabs_no_data, and compute_overall()
            # sums this key — leaving it unset reported "0 of N tabs stale".
            result["tabs_no_data"] = n_tabs
            msg = (f"NOT REFRESHED — today's file is open in Excel; all {n_tabs} portal tab(s) "
                   f"still hold the previous refresh's data. Close it and re-run.")
            result["warnings"].append(msg)
            _log(f"  SKIP     : {msg}")
            return result
        # Today's file already exists and is NOT open: refresh it IN PLACE
        # rather than overwriting with yesterday's template. Same-day re-runs
        # must never discard work done in today's file after the first run —
        # manual adjustments, or formula upgrades applied intraday
        # (2026-07-07: a re-run would have wiped the new ordering formulas by
        # copying the pre-upgrade 07-06 template over them).
        result["warnings"].append("Today's file already exists — refreshed in place (no template copy).")
        _log("  NOTE     : Today's file already exists — refreshing in place, no template copy.")
        skip_template_copy = True
    else:
        skip_template_copy = False

    # 3 — Check source files
    src_check = check_source_files(cfg.get("source_files", []), base_dir)
    result["source_files"] = src_check
    blocking = [s for s in src_check if s["error"] and not s["optional"]]
    for s in src_check:
        status_tag = "MISSING" if s["error"] else "OK"
        _log(f"  Source [{status_tag}] {s['name']}")
    if blocking:
        for s in blocking:
            result["errors"].append(f"Source '{s['name']}': {s['error']}")
        result["status"] = "error"
        _log("  Aborting — required source file(s) unavailable.")
        return result

    # 4 — Copy template (skipped when refreshing today's existing file in place)
    if not skip_template_copy:
        try:
            shutil.copy2(str(tpl_file), str(out_path))
            _log(f"  Copied   : OK")
        except Exception as exc:
            result["errors"].append(f"Copy failed: {exc}")
            result["status"] = "error"
            _log(f"  ERROR copying: {exc}")
            return result

    # 5a — portal tab refresh (Phase 2 — Excel COM, works for .xlsb and .xlsx)
    portal_cfg = cfg.get("update_rules", {}).get("portal_refresh")
    if portal_cfg:
        # Remember how many tabs SHOULD have refreshed so the summary can tell
        # "all 3 tabs stale" apart from "the whole portal step never ran" (which
        # would leave tabs_refreshed empty).
        result["tabs_expected"] = len(portal_cfg.get("tabs", []))
        _log("  Portal Refresh: starting...")
        try:
            from pipeline.refresh.refresh_tabs import refresh_portal_data
            portal_result = refresh_portal_data(out_path, portal_cfg, base_dir, today, log)
            # Always record the per-tab results (even on a top-level portal error)
            # so downstream stale/no-data detection sees the real row counts.
            result["rows_processed"] += portal_result.get("rows_written", 0)
            for tab_r in portal_result.get("tabs_refreshed", []):
                result["sheets_refreshed"].append(tab_r)
            if portal_result.get("error"):
                result["warnings"].append(f"Portal refresh: {portal_result['error']}")
                _log(f"  Portal Refresh WARNING: {portal_result['error']}")
                # A SAVE failure means the refreshed data never reached disk: the
                # workbook still holds the previous refresh, or a partial write.
                # This used to roll up as SUCCESS with only a soft warning —
                # observed 2026-08-24, when both accessory tier files reported
                # success while '30 Day Sales' and 'Inventory On Hand' sat at 0 rows on
                # disk. Flag it so the stale guard below can never call it good.
                err = str(portal_result["error"]).lower()
                if "save failed" in err or "not persisted" in err:
                    result["portal_not_persisted"] = True
        except ImportError:
            result["warnings"].append("refresh_tabs.py not found — portal refresh skipped.")
            _log("  WARNING: refresh_tabs.py not found.")
        except Exception as exc:
            result["warnings"].append(f"Portal refresh failed: {exc}")
            _log(f"  Portal Refresh ERROR: {exc}")

    # 5b — openpyxl sheet refreshes (legacy / .xlsx only)
    sheet_refreshes: list = cfg.get("update_rules", {}).get("sheet_refreshes", [])
    prior_counts: dict = {}

    if sheet_refreshes:
        if is_xlsb:
            result["warnings"].append("Sheet refresh not supported for .xlsb files — copy only.")
            _log("  Refresh  : Skipped (.xlsb format).")
        elif not OPENPYXL_OK:
            result["warnings"].append("openpyxl not installed — sheet refresh skipped.")
            _log("  WARNING  : openpyxl missing, skipping data refresh.")
        else:
            wb, err = open_wb(out_path, data_only=False)
            if err:
                result["errors"].append(f"Cannot open output: {err}")
                result["status"] = "error"
                out_path.unlink(missing_ok=True)
                return result

            for rule in sheet_refreshes:
                _log(f"  Refresh  : '{rule['sheet']}' ...")
                r = refresh_sheet(wb, rule, base_dir)
                if r["error"]:
                    result["warnings"].append(f"Sheet '{r['sheet']}': {r['error']}")
                    _log(f"    WARN: {r['error']}")
                else:
                    result["rows_processed"] += r["rows_written"]
                    result["sheets_refreshed"].append(r)
                    prior_counts[r["sheet"]] = r["rows_written"]
                    _log(f"    Wrote {r['rows_written']:,} rows.")

            try:
                wb.save(str(out_path))
                _log("  Saved    : OK")
            except Exception as exc:
                result["errors"].append(f"Save failed: {exc}")
                result["status"] = "error"
                out_path.unlink(missing_ok=True)
                _log(f"  ERROR saving: {exc}")
                return result
    else:
        _log("  Refresh  : No sheet rules defined — saved as versioned copy.")

    # 6 — Validate
    val_cfg = cfg.get("validation", {})
    if val_cfg.get("sheets_to_check") and OPENPYXL_OK and not is_xlsb:
        val_wb, err = open_wb(out_path, data_only=True)
        if err:
            result["warnings"].append(f"Validation open failed: {err}")
        else:
            val = run_validation(val_wb, cfg, prior_counts)
            result["validation"] = val
            for m in val["passed"]:
                _log(f"    [PASS] {m}")
            for m in val["warnings"]:
                _log(f"    [WARN] {m}")
                result["warnings"].append(m)
            for m in val["failed"]:
                _log(f"    [FAIL] {m}")
                result["errors"].append(m)

            if val["failed"] and val_cfg.get("fail_on_error", True):
                result["status"] = "validation_failed"
                _log("  Validation FAILED — file saved but flagged.")
                result["output_file"] = str(out_path)
                return result

    result["output_file"] = str(out_path)

    # ── Stale / no-data guard ─────────────────────────────────────────────────
    # A copied/saved file is NOT the same as a refreshed file. If any expected
    # Portal tab came back with 0 rows or was explicitly flagged STALE (source
    # export missing), the workbook is still carrying the PREVIOUS day's data.
    # Flag that as "stale" so the summary header warns instead of reporting
    # SUCCESS on a total data-refresh failure (observed 2026-07-08).
    no_data, expected = count_no_data_tabs(result)
    result["tabs_no_data"] = no_data
    if result.get("portal_not_persisted"):
        # Nothing on disk can be trusted: treat every expected tab as no-data.
        result["status"] = "stale"
        result["tabs_no_data"] = expected or no_data
        result["warnings"].append(
            "NOT PERSISTED — the refresh could not save; the workbook on disk still holds the "
            "previous refresh or a partial write. Re-run this report before using it.")
        _log(f"  STALE    : save failed, data NOT on disk — {out_path.name}")
    elif no_data > 0:
        result["status"] = "stale"
        result["warnings"].append(
            f"{no_data} of {expected} portal tab(s) had no fresh data (0 rows / STALE) — "
            "workbook is carrying the previous refresh's data."
        )
        _log(f"  STALE    : {no_data} of {expected} tab(s) had no fresh data — {out_path.name}")
    else:
        result["status"] = "success"
        _log(f"  SUCCESS  : {out_path.name}")
    return result


def count_no_data_tabs(result: dict) -> tuple:
    """Return (tabs_with_no_fresh_data, tabs_expected) for a report result.

    A tab counts as 'no fresh data' if it was flagged STALE (source export
    missing) or wrote 0 rows. Tabs that were expected but never appeared in
    sheets_refreshed at all (e.g. the whole portal folder was missing, so the
    refresh returned early) are counted as no-data too."""
    tabs = result.get("sheets_refreshed", [])
    expected = result.get("tabs_expected", len(tabs))
    # empty_ok = cleared on purpose (healthy export, nothing matches) - not stale.
    no_data = sum(1 for t in tabs if t.get("stale")
                  or (t.get("rows_written", 0) == 0 and not t.get("empty_ok")))
    missing = max(0, expected - len(tabs))  # expected tabs that never reported
    return no_data + missing, expected


# ── Overall status ───────────────────────────────────────────────────────────

def compute_overall(results: list) -> dict:
    """Roll per-report results up into a single at-a-glance verdict.

    Returns {ok, message, no_data, total_tabs}. The message is what the summary
    header and the alert file both display, so the two never disagree."""
    problems = [r for r in results if r.get("status") != "success"]
    no_data = sum(r.get("tabs_no_data", 0) for r in results)
    total_tabs = sum(r.get("tabs_expected", 0) for r in results)
    # Data checks (e.g. the device in-transit check) fail the day without
    # changing a report's status - see run_transit_check_hook.
    flagged = [r for r in results if r.get("checks_failed")]
    check_msg = (f"{len(flagged)} report(s) failed a data check ("
                 + ", ".join(r.get("report", "?") for r in flagged) + ")") if flagged else ""

    # A tab that wrote no fresh data is a failure even when every report's own
    # status came back "success" — that combination is exactly how House Brand's
    # emptied '30 Day Sales' tab reported ALL REPORTS UPDATED SUCCESSFULLY on
    # 2026-07-30. Never report success while any tab is stale.
    if not problems and no_data == 0 and not flagged:
        return {"ok": True, "message": "ALL REPORTS UPDATED SUCCESSFULLY",
                "no_data": 0, "total_tabs": total_tabs}
    if not problems and no_data == 0:
        return {"ok": False, "no_data": 0, "total_tabs": total_tabs,
                "message": f"DATA CHECK FAILED — {check_msg}"}
    if not problems:
        return {"ok": False, "no_data": no_data, "total_tabs": total_tabs,
                "message": f"STALE / INCOMPLETE — {no_data} of {total_tabs} tabs had no fresh data"
                           + (f"; {check_msg}" if flagged else "")}

    parts = []
    if no_data > 0:
        parts.append(f"{no_data} of {total_tabs} tabs had no fresh data")
    hard = [r for r in problems if r.get("status") in ("error", "validation_failed")]
    if hard:
        parts.append(f"{len(hard)} report(s) failed to update")
    if flagged:
        parts.append(check_msg)
    if not parts:
        parts.append(f"{len(problems)} report(s) had issues")

    return {"ok": False, "message": "STALE / INCOMPLETE — " + "; ".join(parts),
            "no_data": no_data, "total_tabs": total_tabs}


# ── Summary writer ─────────────────────────────────────────────────────────────

def write_summary(results: list, today: date, log: list) -> Path:
    SUMMARY_DIR.mkdir(parents=True, exist_ok=True)
    path = SUMMARY_DIR / f"recon_summary_{today.strftime('%Y-%m-%d')}.txt"

    STATUS_TAG = {
        "success": "[  OK  ]",
        "stale": "[STALE ]",
        "error": "[ ERR  ]",
        "validation_failed": "[ FAIL ]",
        "pending": "[ SKIP ]",
    }

    lines = [
        "",
        "=" * 70,
        "  DAILY RECON UPDATER — SUMMARY REPORT",
        f"  {today.strftime('%A, %B %d, %Y')}",
        "=" * 70,
        "",
    ]

    overall = compute_overall(results)
    prefix = "" if overall["ok"] else "⚠ "  # ⚠ warning sign
    lines.append(f"  Overall: {prefix}{overall['message']}")
    lines.append("")

    for r in results:
        tag = STATUS_TAG.get(r["status"], "[  ?   ]")
        if r.get("checks_failed") and r["status"] == "success":
            tag = "[CHECK!]"
        lines.append(f"  {tag}  {r['report']}")
        if r.get("output_file"):
            out = Path(r["output_file"])
            lines.append(f"           File     : {out.name}")
            lines.append(f"           Location : {out.parent}")
        if r.get("source_files"):
            for sf in r["source_files"]:
                icon = "OK" if not sf["error"] else "!!"
                lines.append(f"           Source [{icon}] {sf['name']}")
        if r.get("sheets_refreshed"):
            for sr in r["sheets_refreshed"]:
                rows = sr.get("rows_written", 0)
                if sr.get("empty_ok"):
                    flag = "   (cleared - healthy export, nothing matches)"
                else:
                    flag = "   <-- STALE / NO FRESH DATA" if (sr.get("stale") or rows == 0) else ""
                lines.append(f"           Sheet   : {sr['sheet']} — {rows:,} rows{flag}")
        if r.get("rows_processed", 0):
            lines.append(f"           Rows    : {r['rows_processed']:,} total processed")
        if r.get("validation"):
            v = r["validation"]
            total = len(v.get("passed", [])) + len(v.get("failed", []))
            lines.append(f"           Checks  : {len(v.get('passed',[]))}/{total} passed")
        for c in r.get("checks_failed", []):
            lines.append(f"           !! CHECK: {c}")
        for e in r.get("errors", []):
            lines.append(f"           !! ERROR: {e}")
        for w in r.get("warnings", []):
            lines.append(f"           ~~ WARN : {w}")
        lines.append("")

    lines += ["=" * 70, "  PROCESS LOG", "=" * 70]
    lines.extend(log)
    lines.append("")

    path.write_text("\n".join(lines), encoding="utf-8")
    return path


# ── Main ───────────────────────────────────────────────────────────────────────

def run_stockout_hook(key: str, r_cfg: dict, result: dict, today: date, log: list,
                      quiet: bool = False) -> Optional[dict]:
    """Rebuild the Stockouts tab for a report configured with "stockout_tab": true.

    Device Forecasting only today. Runs AFTER the portal tabs are refreshed so it
    reads current stock and sales. Config-driven rather than keyed on the report
    name, so renaming a report can't silently stop it. Never fatal — build()
    swallows its own errors and returns None, so a bad tab can't cost you the
    day's data refresh.

    Lives here rather than inline in main() so that anything driving a single
    report through process_report() gets the identical post-step. It used to be
    inline, and a helper that called process_report() directly silently skipped
    it — the device files then carried a Stockouts tab built on the PREVIOUS
    refresh's stock levels while every row count looked correct (2026-08-25).

    Returns the stats dict from stockout_tab.build(), or None when the hook did
    not apply, was skipped, or failed.
    """
    if not r_cfg.get("stockout_tab"):
        return None
    if result.get("status") not in ("success", "stale"):
        return None
    out_file = result.get("output_file")
    if not out_file:
        return None
    try:
        from pipeline.outputs.stockout_tab import build as build_stockouts
        stats = build_stockouts(Path(out_file), today, log)
        if stats and not quiet:
            print(f"       ~~ Stockouts tab: {stats['need']:,} NEEDS ORDER "
                  f"of {stats['rows']:,} across {stats['stores']:,} stores")
        return stats
    except Exception as exc:
        log.append(f"  Stockouts hook failed for '{key}': {exc}")
        return None


def run_promo_prices_hook(key: str, r_cfg: dict, result: dict, today: date, log: list,
                          quiet: bool = False) -> Optional[dict]:
    """Refresh Summary promo pricing for a report configured "promo_prices": true.

    Device files only. Writes Ports / New Lines / Upgrades / FRP from
    promo_prices.json, which holds the latest PROMOrundown numbers. Keyed on the
    model name in column A rather than row position - the price constants had
    drifted one row out of step with the model list by 2026-09-09, so every
    device carried its neighbour's pricing.

    Same shape and guarantees as run_stockout_hook: config-driven, never fatal.
    """
    if not r_cfg.get("promo_prices"):
        return None
    if result.get("status") not in ("success", "stale"):
        return None
    out_file = result.get("output_file")
    if not out_file:
        return None
    try:
        from pipeline.outputs.promo_prices import build as apply_prices
        stats = apply_prices(Path(out_file), today, log)
        if stats and not quiet:
            print(f"       ~~ Promo prices: {stats['changed']:,} cell(s) changed "
                  f"across {stats['models']:,} model(s) (rundown {stats['effective']})")
            if stats.get("cost_changed"):
                print(f"       ~~ Product Config cost: {stats['cost_changed']:,} SKU(s) updated from portal")
        return stats
    except Exception as exc:
        log.append(f"  Promo prices hook failed for '{key}': {exc}")
        return None


TRANSIT_TOLERANCE_UNITS = 2


def _transit_key(v) -> str:
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return "" if v is None else str(v).strip()


def run_transit_check_hook(key: str, r_cfg: dict, result: dict, today: date, log: list,
                           quiet: bool = False) -> Optional[dict]:
    """Device files: Store Forecasting 'POs' (col O) must equal the units actually
    in 'In transit POs' for the same store + SKU. For reports configured
    "transit_check": true.

    Tier 3-4-5 used to key In Transit on the MODEL, so every colour row of a model
    got the model's whole in-transit and its orders were held down. Fixed
    2026-11-19, it silently reverted that afternoon and stayed wrong through 11-23
    (the column showed more than double the real in-transit units) while every
    pass said OK; only the master's log line noticed. Adds result["checks_failed"], which prints [!!], marks the
    summary and alert, and makes the run exit 1. It does NOT change the status:
    a re-run cannot fix a formula, so the watchdog must not loop on it.
    Read-only (pyxlsb on the saved file). Never fatal. Added 2026-11-23."""
    if not r_cfg.get("transit_check"):
        return None
    if result.get("status") not in ("success", "stale"):
        return None
    out_file = result.get("output_file")
    if not out_file:
        return None
    name = result.get("report", key)
    try:
        from pyxlsb import open_workbook
        with open_workbook(str(out_file)) as wb:
            with wb.get_sheet("Store Forecasting") as ws:
                sf = [[c.v for c in r] for r in ws.rows()]
            with wb.get_sheet("In transit POs") as ws:
                it = [[c.v for c in r] for r in ws.rows()]
        # Fixed positions, confirmed by the row-3 headers; a layout change skips
        # the check rather than raising a false alarm.
        want = [(sf, 5, "SKU"), (sf, 14, "POs"), (it, 13, "SKU"), (it, 27, "ID"), (it, 30, "QTY")]
        for rows, col, hdr in want:
            got = rows[2][col] if len(rows) > 2 and len(rows[2]) > col else None
            if str(got).strip() != hdr:
                log.append(f"  Transit check ({name}): skipped - expected '{hdr}' in row 3 "
                           f"col {col + 1}, found {got!r}")
                return None
        data = [r for r in sf[3:] if len(r) > 14 and r[0] not in (None, "")]
        shown = sum(r[14] for r in data if isinstance(r[14], (int, float)))
        keys = {(_transit_key(r[0]), _transit_key(r[5])) for r in data}
        real = sum(r[30] for r in it[3:]
                   if len(r) > 30 and isinstance(r[30], (int, float))
                   and (_transit_key(r[27]), _transit_key(r[13])) in keys)
        stats = {"shown": shown, "real": real}
        if abs(shown - real) > max(TRANSIT_TOLERANCE_UNITS, 0.005 * real):
            msg = (f"IN TRANSIT MISMATCH: Store Forecasting 'POs' totals {shown:,.0f} but "
                   f"{real:,.0f} units are actually in transit for those stores + SKUs - "
                   f"col O must key on store + SKU like Tier 1; orders are "
                   f"{'held down' if shown > real else 'inflated'} until it is fixed")
            result.setdefault("checks_failed", []).append(msg)
            log.append(f"  Transit check ({name}): FAILED - {msg}")
        else:
            log.append(f"  Transit check ({name}): OK - {shown:,.0f} shown = {real:,.0f} in transit")
        return stats
    except Exception as exc:
        log.append(f"  Transit check failed to run for '{key}': {exc}")
        return None


MASTER_TIMEOUT_S = 900


def run_master_summary_hook(results: list, today: date, log: list,
                            quiet: bool = False) -> Optional[int]:
    """Rebuild the all-tiers device master Summary after a device file refreshed.

    A regional leader's ask via the Director (2026-11-11): one Summary across every
    tier, store and device, in Phone File\\<month>\\Device Forecasting Report Master
    File - All Tiers & All Devices.xlsb. device_summary.py reads COPIES of the three
    device files and never writes to them, checks its totals against theirs, and
    moves the finished sheet into place in one step (os.replace keeps the share
    link). It runs in its own process with a time limit, so a stuck Excel can't
    hold the pass up, and it never changes the run's status. If the master is
    open in Excel it is left as it was and the next pass tries again.

    Returns the builder's exit code, or None when no device report refreshed.
    """
    if not any(r.get("status") in ("success", "stale")
               and str(r.get("report", "")).startswith("Device Forecasting")
               for r in results):
        return None
    import subprocess
    rc = 1
    try:
        env = dict(os.environ, PYTHONIOENCODING="utf-8")
        proc = subprocess.run(
            [sys.executable, "-u", str(REPO_ROOT / "pipeline" / "outputs" / "device_summary.py"), today.isoformat()],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=MASTER_TIMEOUT_S, cwd=str(REPO_ROOT), env=env,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        rc = proc.returncode
        lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
        if rc and not lines:
            err = (proc.stderr or "").strip().splitlines() or ["no output"]
            lines = [f"  Master   : NOT rebuilt - {err[-1]}"]
    except subprocess.TimeoutExpired:
        lines = [f"  Master   : NOT rebuilt - timed out after {MASTER_TIMEOUT_S // 60} min; left as it was"]
    except Exception as exc:
        lines = [f"  Master   : NOT rebuilt - {exc}"]
    log.append("\n" + "=" * 60 + "\n  Device Master Summary\n" + "=" * 60)
    for line in lines:
        log.append(line)
        if not quiet:
            print(line)
    return rc


def _record_state(key: str, result: dict, today: date) -> None:
    """Tell the watchdog what this pass finished (run_state.py). Never fatal.

    Without this the watchdog only knew about its own work: on 2026-09-10 it
    re-ran all six reports at 11:20 while this pass was still running them.
    """
    try:
        from pipeline.self_heal import run_state
        no_data, _ = count_no_data_tabs(result)
        run_state.record(today, key, result.get("status"), no_data,
                           result.get("output_file"), source="main")
    except Exception:
        pass


def main():
    today = date.today()
    LOG_DIR.mkdir(parents=True, exist_ok=True)

    print(f"\nDaily Recon Updater")
    print(f"Date: {today.strftime('%Y-%m-%d')}")
    print("=" * 50)

    if not OPENPYXL_OK:
        print("WARNING: openpyxl not installed.")
        print("         Run: pip install openpyxl")
        print("         Running in copy-only mode.\n")

    cfg = load_config()
    from pipeline import paths
    base_dir = paths.base_dir()   # config-driven; relative paths resolve from the repo
    all_reports = cfg.get("reports", {})

    target_keys = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not target_keys:
        target_keys = list(all_reports.keys())

    log: list[str] = []
    results: list[dict] = []

    # Portal publishes nothing on weekends and holidays. Without this the pass
    # refreshed all six reports against a missing folder and reported every tab
    # stale, so latest_status.txt sat red all weekend.
    try:
        from pipeline.refresh.refresh_tabs import portal_daily_dir
        _portal = next((r.get("update_rules", {}).get("portal_refresh", {}).get("portal_folder")
                     for r in all_reports.values()
                     if r.get("update_rules", {}).get("portal_refresh", {}).get("portal_folder")),
                    "Portal Export Folder")
        if portal_daily_dir(base_dir, today, _portal) is None:
            msg = f"No portal exports published for {today} - nothing due, skipping all reports."
            print(f"  {msg}")
            log.append(f"  {msg}")
            write_no_exports_status(today, f"{base_dir / _portal} and the Filed Exports fallback")
            return 0
    except Exception as exc:
        print(f"  (export-folder check failed: {exc} - continuing)")

    # Stand down if another recon pass is already working (the watchdog healing,
    # or a manual run). Two processes driving Excel against the same workbooks
    # collide on file locks. A process older than run_state.HUNG_AFTER_MIN is
    # hung, not busy: it is reported but ignored, so an orphan left by a killed
    # run cannot block every later pass.
    try:
        from pipeline.self_heal import run_state
        others = run_state.in_flight()
        for o in others:
            if o["hung"]:
                print(f"  NOTE: ignoring hung recon process {o['script']} "
                      f"(pid {o['pid']}, {o['age_min']:.0f} min old) - reap it manually")
        busy = [o for o in others if not o["hung"]]
        if busy:
            print("  Another recon pass is already running - standing down: "
                  + ", ".join(f"{o['script']} (pid {o['pid']})" for o in busy))
            return 0
    except Exception as exc:
        print(f"  (in-flight check failed: {exc} - continuing)")

    # Clear Excel instances stranded by a previously TERMINATED run before we
    # start. Those keep workbook file locks open, which made later runs fail on
    # the lock — one killed run was poisoning every run after it (2026-08-11:
    # orphans from 11:07 and 13:00 locked both accessory files, and the 15:00
    # run failed because of it). Never touches an Excel with a visible window.
    try:
        from pipeline.refresh.refresh_tabs import sweep_orphan_excel
        swept = sweep_orphan_excel(log)
        if swept:
            print(f"  Cleared {swept} orphaned Excel process(es) left by an earlier run.")
    except Exception as exc:
        log.append(f"  Sweep    : startup sweep failed ({exc}) — continuing")

    for key in target_keys:
        if key not in all_reports:
            print(f"  Unknown report key: '{key}' — skipping.")
            continue
        r_cfg = all_reports[key]
        if not r_cfg.get("enabled", True):
            print(f"  Skipping disabled: {r_cfg['name']}")
            continue
        try:
            result = process_report(key, r_cfg, base_dir, today, log)
        except Exception:
            tb = traceback.format_exc()
            result = {
                "report": r_cfg.get("name", key),
                "status": "error",
                "source_files": [],
                "sheets_refreshed": [],
                "rows_processed": 0,
                "output_file": None,
                "validation": {},
                "errors": [f"Unhandled exception:\n{tb}"],
                "warnings": [],
            }
            log.append(f"UNHANDLED EXCEPTION in '{key}':\n{tb}")

        run_stockout_hook(key, r_cfg, result, today, log)
        run_promo_prices_hook(key, r_cfg, result, today, log)
        run_transit_check_hook(key, r_cfg, result, today, log)
        _record_state(key, result, today)

        results.append(result)
        checks_failed = result.get("checks_failed", [])
        icon = "OK" if result["status"] == "success" and not checks_failed else "!!"
        label = result["status"].upper() + (" - DATA CHECK FAILED" if checks_failed else "")
        print(f"  [{icon}] {result['report']} — {label}")
        for c in checks_failed:
            print(f"       !! {c}")
        for e in result.get("errors", []):
            print(f"       !! {e}")
        for w in result.get("warnings", []):
            print(f"       ~~ {w}")

    # ── Post-refresh ordering analytics (rebalance, dead stock, dashboard) ────
    # Guarded: an analytics failure must never fail the recon run itself.
    try:
        from pipeline.outputs import transfers_and_dashboard
        log.append("\n" + "=" * 60 + "\n  Ordering Analytics\n" + "=" * 60)
        # Don't let analytics save a Rebalance sheet into a workbook whose data
        # refresh never reached disk — that overwrites stale/partial data and
        # refreshes its mtime, hiding the failure (2026-08-24).
        not_persisted = [r["output_file"] for r in results
                         if r.get("portal_not_persisted") and r.get("output_file")]
        if not_persisted:
            log.append(f"  Analytics will SKIP {len(not_persisted)} workbook(s) whose refresh did not persist")
        for line in transfers_and_dashboard.run(today, log=[], skip_paths=not_persisted):
            log.append(line)
            print(line)
    except Exception as exc:
        log.append(f"  WARNING: post-refresh analytics failed (reports unaffected): {exc}")
        print(f"  ~~ analytics failed: {exc}")

    # ── Accessory ordering health check ──────────────────────────────────
    # Validates the ORDER LOGIC, not just that data arrived. Three faults found
    # on 2026-10-15 had each been live for an unknown period while every pass
    # reported success, because they produced a zero rather than an error.
    # Read-only and guarded: it can never change an order or fail the run.
    try:
        from pipeline.checks import check_order_logic
        hlog = []
        hres = check_order_logic.run(today, hlog)
        if hlog:
            log.append("\n" + "=" * 60 + "\n  Accessory Order Health\n" + "=" * 60)
        for line in hlog:
            log.append(line)
            print(line)
        for f in hres.get("findings", []):
            if f["severity"] == "FAIL":
                msg = f"  !! {f['code']} ({f['file']}): {f['message']}"
                log.append(msg)
                print(msg)
    except Exception as exc:
        log.append(f"  WARNING: accessory order health check failed: {exc}")
        print(f"  ~~ health check failed: {exc}")

    # ── Device price check ───────────────────────────────────────────────
    # Summary FRP against portal's cost. Three carrier price changes reached the
    # inbox but not the workbooks, and four device models showed the old FRP
    # for four weeks while every pass reported success (found 2026-10-30).
    # Reads copies and never touches the run's status: a wrong FRP is not a failed
    # refresh, so it toasts on its own rather than turning the recon routine amber.
    try:
        from pipeline.checks import check_device_prices
        plog = []
        check_device_prices.run(today, plog, notify=True)
        if plog:
            log.append("\n" + "=" * 60 + "\n  Device Price Check\n" + "=" * 60)
        for line in plog:
            log.append(line)
            print(line)
    except Exception as exc:
        log.append(f"  WARNING: device price check failed: {exc}")
        print(f"  ~~ price check failed: {exc}")

    # ── Device master Summary (all tiers, stores, devices) ───────────────
    # Rebuilt after any pass that refreshed a device file. Never fatal.
    try:
        run_master_summary_hook(results, today, log)
    except Exception as exc:
        log.append(f"  WARNING: device master summary failed: {exc}")
        print(f"  ~~ master summary failed: {exc}")

    summary_path = write_summary(results, today, log)
    print(f"\nSummary: {summary_path}")

    overall = compute_overall(results)
    alert_path = write_alert_file(results, overall, today)

    failed = [r for r in results if r["status"] != "success" or r.get("checks_failed")]
    if failed:
        # ASCII-only on the console (Windows cp1252 can't encode the warning sign)
        print(f"\n!! {overall['message']}")
        print(f"   {len(failed)} of {len(results)} report(s) had issues — check summary above.")
        if alert_path:
            print(f"   Alert written: {alert_path}")
        sys.exit(1)
    else:
        print(f"All {len(results)} report(s) updated successfully.")
        sys.exit(0)


NO_EXPORTS_MSG = "NO PORTAL EXPORTS PUBLISHED - nothing due today"


def write_no_exports_status(today: date, checked: str) -> None:
    """Record a day on which the portal published nothing (weekend or holiday).

    Deliberately NOT an alert. Running six reports against a folder that does
    not exist produced "20 of 20 tabs had no fresh data" and left
    latest_status.txt red every Saturday and Sunday. Never overwrites a real
    summary, so if exports land late and a later pass refreshes, that stands.
    """
    try:
        SUMMARY_DIR.mkdir(parents=True, exist_ok=True)
        stamp = today.strftime("%Y-%m-%d")
        path = SUMMARY_DIR / f"recon_summary_{stamp}.txt"
        if path.exists() and "[  OK  ]" in path.read_text(encoding="utf-8", errors="replace"):
            return
        nl = chr(10)
        bar = "=" * 70
        lines = ["", bar, "  DAILY RECON UPDATER - SUMMARY REPORT",
                 f"  {today.strftime('%A, %B %d, %Y')}", bar, "",
                 f"  Overall: {NO_EXPORTS_MSG}", "",
                 f"  No portal export folder for {stamp} in either location.",
                 f"  Checked: {checked}", "",
                 "  Nothing was refreshed and nothing is wrong - Portal publishes no",
                 "  exports on weekends or holidays. The next pass that finds",
                 "  exports will refresh normally.", ""]
        path.write_text(nl.join(lines), encoding="utf-8")
        status = [f"OK: {NO_EXPORTS_MSG}", f"Date: {stamp}", "",
                  "  (no portal exports published)", ""]
        (SUMMARY_DIR / "latest_status.txt").write_text(nl.join(status), encoding="utf-8")
        (SUMMARY_DIR / f"ALERT_{stamp}.txt").unlink(missing_ok=True)
    except Exception as exc:
        print(f"  ~~ could not write no-exports status: {exc}")


def write_alert_file(results: list, overall: dict, today: date) -> Optional[Path]:
    """Write a machine/human-checkable status file next to the summaries.

    Always refreshes 'latest_status.txt' (a stable pointer a morning glance or a
    monitor can read); on any problem also drops a dated ALERT_<date>.txt so a
    failed run leaves a loud, obvious artifact even if the exit code is missed."""
    try:
        SUMMARY_DIR.mkdir(parents=True, exist_ok=True)
        stamp = today.strftime("%Y-%m-%d")

        header = "OK" if overall["ok"] else "ALERT"
        detail_lines = [f"{header}: {overall['message']}", f"Date: {stamp}", ""]
        for r in results:
            tag = r.get("status", "?").upper()
            nd = r.get("tabs_no_data", 0)
            extra = f" ({nd} of {r.get('tabs_expected', 0)} tabs no fresh data)" if nd else ""
            if r.get("checks_failed"):
                extra += " (DATA CHECK FAILED - see summary)"
            detail_lines.append(f"  [{tag}] {r.get('report', '?')}{extra}")
        body = "\n".join(detail_lines) + "\n"

        # Stable pointer — overwritten every run so it never goes stale.
        (SUMMARY_DIR / "latest_status.txt").write_text(body, encoding="utf-8")

        if overall["ok"]:
            # Clear yesterday's alert (if any) so a recovered run doesn't look broken.
            stale_alert = SUMMARY_DIR / f"ALERT_{stamp}.txt"
            stale_alert.unlink(missing_ok=True)
            return None

        alert_path = SUMMARY_DIR / f"ALERT_{stamp}.txt"
        alert_path.write_text(body, encoding="utf-8")
        return alert_path
    except Exception as exc:
        print(f"  ~~ could not write alert file: {exc}")
        return None


if __name__ == "__main__":
    main()
