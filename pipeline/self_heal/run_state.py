"""Shared per-day completion state for the recon pipeline.

Both the main pass (run_daily_refresh.main) and watchdog.py record every
report outcome in watchdog_state.json, and the day's summary file also counts as
proof of completion. So the watchdog heals what is genuinely missing, not merely
what it did not run itself.

WHY (2026-09-10 / 09-11)
------------------------
* Own-work-only tracking: at 11:20 on 09-10 the watchdog found no state and
  re-ran all six reports while the 11:00 main pass was still working through the
  same workbooks - two processes driving Excel against the same files.
* No freshness: Portal re-exports land ~4:00-4:30 PM and the 17:00 pass is the
  authoritative one, so a report refreshed at 15:35 counted as done while already
  stale (observed 09-09).
* Hung passes: Task Scheduler kills the wscript wrapper at its time limit, but
  the cmd/python pair can survive as orphans. An in-flight check that trusted any
  live process would make every later pass stand down forever.

Deliberately lightweight: stdlib only, no Excel, safe to import from anywhere.
"""
import json
import os
import re
import subprocess
from datetime import date, datetime, time as dtime
from pathlib import Path
from typing import Optional

REPO_ROOT = Path(__file__).resolve().parents[2]     # state and summaries live at the repo root
STATE_PATH = REPO_ROOT / "watchdog_state.json"
SUMMARY_DIR = REPO_ROOT / "summaries"

# After this time of day, only refreshes made at or after it count as done: the
# 17:00 pass reads the ~4 PM re-exports and is the authoritative one. A time
# cutoff rather than comparing export headers keeps this cheap enough to run on
# every trigger; the known gap is an export landing after 17:00.
AUTHORITATIVE_PASS = dtime(17, 0)

# A recon process older than this is treated as hung, not busy. Task limits are
# 1h45m (main) and 2h (watchdog); a healthy full pass takes ~70-75 minutes.
HUNG_AFTER_MIN = 125

KEEP_DAYS = 14
RECON_SCRIPTS = ("run_daily_refresh.py", "run_one_report.py", "watchdog.py")

_OK_LINE = re.compile(r"^\s*\[\s*OK\s*\]\s+(.+?)\s*$")
_FILE_LINE = re.compile(r"^\s*File\s*:\s*(.+?)\s*$")
_LOC_LINE = re.compile(r"^\s*Location\s*:\s*(.+?)\s*$")


# ── state file ──────────────────────────────────────────────────────────────

def load() -> dict:
    try:
        return json.loads(STATE_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save(state: dict) -> None:
    """Atomic write; keeps only the last KEEP_DAYS days."""
    keep = sorted(state)[-KEEP_DAYS:]
    state = {d: state[d] for d in keep}
    tmp = STATE_PATH.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(state, indent=2), encoding="utf-8")
    os.replace(tmp, STATE_PATH)


def record(day: date, key: str, status: Optional[str], tabs_no_data: int,
           output_file: Optional[str], source: str) -> None:
    """Record a report outcome. The newest outcome wins, success or not."""
    state = load()
    state.setdefault(str(day), {})[key] = {
        "status": status,
        "tabs_no_data": int(tabs_no_data or 0),
        "output_file": str(output_file or ""),
        "at": datetime.now().isoformat(timespec="seconds"),
        "source": source,
    }
    save(state)


# ── summary evidence ────────────────────────────────────────────────────────

def summary_evidence(day: date) -> dict:
    """{report name: {"at": datetime, "output_file": str}} for every report the
    day's summary lists as [  OK  ]. The summary's mtime is the completion time.

    A per-report OK already means no stale tab: process_report marks a report
    with any no-data tab 'stale', which the summary prints as [STALE ].
    """
    path = SUMMARY_DIR / f"recon_summary_{day:%Y-%m-%d}.txt"
    if not path.exists():
        return {}
    at = datetime.fromtimestamp(path.stat().st_mtime)
    out, current, fname = {}, None, None
    for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
        if "PROCESS LOG" in line:
            break
        m = _OK_LINE.match(line)
        if m:
            current, fname = m.group(1), None
            out[current] = {"at": at, "output_file": ""}
            continue
        if line.lstrip().startswith("["):      # a non-OK report block begins
            current = None
            continue
        if current:
            fm = _FILE_LINE.match(line)
            if fm:
                fname = fm.group(1)
                continue
            lm = _LOC_LINE.match(line)
            if lm and fname:
                out[current]["output_file"] = str(Path(lm.group(1)) / fname)
    return out


# ── completion test ─────────────────────────────────────────────────────────

def _parse(s) -> Optional[datetime]:
    try:
        return datetime.fromisoformat(s) if s else None
    except Exception:
        return None


def _exists(p, missing_ok: bool = False) -> bool:
    if not p:
        return missing_ok
    try:
        return Path(p).exists()
    except Exception:
        return False


def is_done(day: date, key: str, name: str, now: Optional[datetime] = None) -> bool:
    """True when the report is complete AND fresh enough for this time of day.

    Evidence of success comes from the state record and/or the day's summary;
    the newest wins. A failure recorded after the newest success means it needs
    work again.

    The summary proves a report RAN, never that it is fresh: on the current day
    after AUTHORITATIVE_PASS only a state record timestamped at or after that
    time counts, because the summary's mtime belongs to the whole pass.
    """
    now = now or datetime.now()
    cutoff = (datetime.combine(day, AUTHORITATIVE_PASS)
              if day == now.date() and now.time() >= AUTHORITATIVE_PASS else None)

    state_at, summary_at, fail_at = None, None, None
    rec = load().get(str(day), {}).get(key)
    if rec:
        at = _parse(rec.get("at"))
        if (rec.get("status") == "success" and rec.get("tabs_no_data") == 0
                and _exists(rec.get("output_file"))):
            state_at = at
        else:
            fail_at = at

    ev = summary_evidence(day).get(name)
    if ev and _exists(ev.get("output_file"), missing_ok=True):
        summary_at = ev["at"]

    ok_at = max([t for t in (state_at, summary_at) if t], default=None)
    if ok_at is None:
        return False
    if fail_at and fail_at > ok_at:
        return False
    if cutoff is None:
        return True

    # Past the authoritative pass, only a PER-REPORT state record proves
    # freshness. A summary's mtime is when the whole pass finished writing, not
    # when this report refreshed, so a pass that started at 15:00 and overran to
    # 17:10 would otherwise certify 15:xx data as post-re-export - and because
    # the 17:00 pass stands down behind the in-flight guard, the day would end
    # green on pre-4PM data with nobody the wiser.
    return state_at is not None and state_at >= cutoff


# ── who else is running ─────────────────────────────────────────────────────

def in_flight(exclude_pid: Optional[int] = None) -> list:
    """Other python processes running a recon pass.

    Returns [{"pid", "script", "age_min", "hung"}]. Returns [] if the process
    list cannot be read, so callers fall back to their old behaviour.
    """
    me = exclude_pid if exclude_pid is not None else os.getpid()
    ps = ("Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
          "ForEach-Object { \"$($_.ProcessId)`t"
          "$($_.CreationDate.ToString('yyyy-MM-ddTHH:mm:ss'))`t$($_.CommandLine)\" }")
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True, text=True, errors="replace", timeout=45,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        ).stdout
    except Exception:
        return []
    now = datetime.now()
    hits = []
    for line in out.splitlines():
        parts = line.split("\t", 2)
        if len(parts) < 3:
            continue
        try:
            pid = int(parts[0].strip())
        except ValueError:
            continue
        if pid == me:
            continue
        cmd = parts[2].lower()
        script = next((s for s in RECON_SCRIPTS if s in cmd), None)
        if not script:
            continue
        started = _parse(parts[1].strip())
        age = (now - started).total_seconds() / 60 if started else 0.0
        hits.append({"pid": pid, "script": script, "age_min": round(age, 1),
                     "hung": age > HUNG_AFTER_MIN})
    return hits
