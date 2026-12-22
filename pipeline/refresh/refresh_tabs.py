"""
Portal Data Tab Refresh
Refreshes Open POs, 30 Day Sales, and Inventory On Hand tabs in the Accessory Forecasting workbook
from today's portal export files using header-mapped column ETL.

Requires: pywin32 (pip install pywin32), openpyxl
"""

import re
import shutil
import tempfile
import traceback
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

# Rows to write per Excel COM call — trades memory for fewer round-trips.
# 50k rows × ~34 cols ≈ 170MB peak; adjust down on low-RAM machines.
CHUNK_SIZE = 50_000


# ── Zombie-proof Excel lifecycle helpers (added 2026-07-29) ────────────────────
# The recurring failure mode: excel.Quit() doesn't always tear down the headless
# DispatchEx process, so it lingers holding workbook file locks — blocking the
# next run / analytics / the user's own open. These helpers let us track the
# EXACT pid WE spawned (never the user's Excel) and force-kill only that one.

def _excel_pids() -> set:
    """PIDs of every running EXCEL.EXE, via a toolhelp snapshot (ctypes, no deps).
    Works for headless/invisible Excel where an Hwnd may be 0."""
    import ctypes
    from ctypes import wintypes

    class PROCESSENTRY32(ctypes.Structure):
        _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                    ("th32ProcessID", wintypes.DWORD),
                    ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
                    ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                    ("th32ParentProcessID", wintypes.DWORD),
                    ("pcPriClassBase", ctypes.c_long), ("dwFlags", wintypes.DWORD),
                    ("szExeFile", ctypes.c_char * 260)]

    k = ctypes.windll.kernel32
    pids = set()
    try:
        snap = k.CreateToolhelp32Snapshot(0x2, 0)  # TH32CS_SNAPPROCESS
        if snap == -1:
            return pids
        e = PROCESSENTRY32()
        e.dwSize = ctypes.sizeof(PROCESSENTRY32)
        ok = k.Process32First(snap, ctypes.byref(e))
        while ok:
            if e.szExeFile.lower() == b"excel.exe":
                pids.add(e.th32ProcessID)
            ok = k.Process32Next(snap, ctypes.byref(e))
        k.CloseHandle(snap)
    except Exception:
        pass
    return pids


def _pid_alive(pid: int) -> bool:
    import ctypes
    if not pid:
        return False
    h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)  # QUERY_LIMITED_INFO
    if not h:
        return False
    code = ctypes.c_ulong()
    ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
    ctypes.windll.kernel32.CloseHandle(h)
    return code.value == 259  # STILL_ACTIVE


def _kill_pid(pid: int):
    import ctypes
    if not pid:
        return
    h = ctypes.windll.kernel32.OpenProcess(0x0001, False, pid)  # PROCESS_TERMINATE
    if h:
        ctypes.windll.kernel32.TerminateProcess(h, 1)
        ctypes.windll.kernel32.CloseHandle(h)


def _spawn_excel(win32):
    """DispatchEx a fresh headless Excel and return (app, pid). pid is the ONE
    new EXCEL.EXE that appeared (None only if the diff was ambiguous — then the
    finally block falls back to Quit-only, same as before)."""
    before = _excel_pids()
    app = win32.DispatchEx("Excel.Application")
    new = _excel_pids() - before
    pid = next(iter(new)) if len(new) == 1 else None
    return app, pid


def _proc_age_seconds(pid: int):
    """Seconds since the process started, or None if it can't be read."""
    import ctypes
    import time
    try:
        h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)   # QUERY_LIMITED_INFORMATION
        if not h:
            return None
        try:
            import ctypes.wintypes as wt
            c, e, k, u = wt.FILETIME(), wt.FILETIME(), wt.FILETIME(), wt.FILETIME()
            ok = ctypes.windll.kernel32.GetProcessTimes(
                h, ctypes.byref(c), ctypes.byref(e), ctypes.byref(k), ctypes.byref(u))
            if not ok:
                return None
            ft = (c.dwHighDateTime << 32) | c.dwLowDateTime
            started = (ft - 116444736000000000) / 1e7      # FILETIME (1601) -> unix epoch
            return time.time() - started
        finally:
            ctypes.windll.kernel32.CloseHandle(h)
    except Exception:
        return None


def _pids_with_visible_windows() -> set:
    """Pids owning a visible, titled top-level window — i.e. a real user session."""
    found = set()
    try:
        import win32gui
        import win32process

        def _cb(hwnd, _):
            try:
                if win32gui.IsWindowVisible(hwnd) and win32gui.GetWindowText(hwnd):
                    found.add(win32process.GetWindowThreadProcessId(hwnd)[1])
            except Exception:
                pass
            return True

        win32gui.EnumWindows(_cb, None)
    except Exception:
        pass
    return found


def sweep_orphan_excel(log=None, min_age_minutes: int = 20) -> int:
    """Kill headless Excel instances stranded by earlier runs. Returns the count.

    Why this exists (2026-08-11): _teardown_excel only fires when the pipeline
    reaches its own teardown. A run that is TERMINATED first — Task Scheduler
    kill, ExecutionTimeLimit, a manual stop — strands its headless EXCEL.EXE,
    which keeps holding workbook file locks. Observed today: instances stranded
    at 11:07 and 13:00 held BOTH accessory workbooks locked for hours, so the
    15:00 run failed on the lock. Failures were compounding — one killed run
    poisoned every run after it.

    Safety, in order of importance:
      * A process owning a VISIBLE TITLED WINDOW is never touched. That is the
        user's own Excel; killing it would discard their unsaved work.
      * Only '/automation -Embedding' processes qualify — that switch means
        Excel was started by COM automation, not by a person.
      * Only processes older than min_age_minutes qualify. Each report spawns
        and tears down its own instance (longest observed ~8 min for Accessory),
        so 20 minutes cannot reach an Excel belonging to a live run.
    """
    killed = 0
    try:
        import subprocess
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-CimInstance Win32_Process -Filter \"Name='EXCEL.EXE'\" | "
             "ForEach-Object { \"$($_.ProcessId)|$($_.CommandLine)\" }"],
            capture_output=True, text=True, timeout=60).stdout
    except Exception as exc:
        if log is not None:
            log.append(f"  Sweep    : could not enumerate Excel processes ({exc}) — skipped")
        return 0

    windowed = _pids_with_visible_windows()
    for line in out.splitlines():
        if "|" not in line:
            continue
        spid, _, cmdline = line.partition("|")
        try:
            pid = int(spid.strip())
        except ValueError:
            continue
        if "-embedding" not in cmdline.lower():
            continue                      # not COM-launched — leave it alone
        if pid in windowed:
            continue                      # has a real window: the user's Excel
        age = _proc_age_seconds(pid)
        if age is None or age < min_age_minutes * 60:
            continue                      # too new — could belong to a live run
        try:
            _kill_pid(pid)
            killed += 1
            if log is not None:
                log.append(f"  Sweep    : killed orphaned headless Excel pid {pid} "
                           f"(idle {age/60:.0f} min, holding file locks)")
        except Exception:
            pass
    if log is not None and not killed:
        log.append("  Sweep    : no orphaned Excel processes found")
    return killed


def _teardown_excel(app, pid, log=None):
    """Quit gracefully, then GUARANTEE the process is gone: wait up to ~3s for
    Quit to land, else force-kill the tracked pid. Only ever kills OUR pid."""
    import time
    try:
        if app is not None:
            app.ScreenUpdating = True
            app.DisplayAlerts = True
            try:
                app.Calculation = -4105
            except Exception:
                pass
            app.Quit()
    except Exception:
        pass
    # release the COM reference so Excel can exit on its own
    try:
        del app
    except Exception:
        pass
    if pid:
        for _ in range(15):  # ~3s grace for a clean Quit
            if not _pid_alive(pid):
                return
            time.sleep(0.2)
        if _pid_alive(pid):
            _kill_pid(pid)
            if log is not None:
                log.append(f"  Cleanup  : force-killed lingering Excel pid {pid} (zombie guard)")


# Waits between save attempts, in seconds. The first attempt is immediate, so
# this is 11 attempts spanning ~8.9 minutes. History:
#   6 x 3 s (~15 s)  -> 8 attempts (~3 min) on 2026-09-11, after both Tier 3-4-5
#     accessory files failed all six attempts with 'Save method of Workbook class
#     failed' during the 11:00 pass, then saved on the first try when the watchdog
#     re-ran them against the same, now free, files.
#   ~3 min -> ~8.9 min on 2026-09-29 (user), after BOTH accessory tier files
#     failed the full ~3 min window in the 11:00 pass. Nothing of the user's was
#     open; the sync client was syncing, and these are the two biggest workbooks in the
#     set (68 MB and 46 MB) in a synced folder, so the upload lock outlives a
#     3-minute window where the smaller device and House Brand files are unaffected.
# The lock is transient - cloud sync or the file being open are the usual
# holders - so the fix is always to outwait it, never to force the save.
# Cost: a GENUINELY unsaveable workbook now takes ~8.9 min to be reported
# instead of ~3. That is 6 minutes per failing report, and the pipeline reports
# STALE and skips its analytics either way, so the only thing lost is time.
SAVE_BACKOFF = (3, 5, 10, 20, 30, 45, 60, 90, 120, 150)

# Every failed save also lands here, one block per attempt (added 2026-11-02).
# The day's summary keeps only the last pass and retries never reach the
# scheduled_run logs, so after the fact neither the rate nor the holder could be
# seen: on 2026-10-30 House Brand failed all 11 attempts at 11:00, then Device
# Tier 1 needed 8 at 15:00, and nothing recorded what was going on either time.
SAVE_FAILURE_LOG = Path(__file__).resolve().parents[2] / "logs" / "save_failures.log"   # repo-root logs/


def _file_holders(path: str) -> list:
    """(pid, app name) for every process Windows says has this file open, from
    the Restart Manager. Read-only: the session is ended without shutting
    anything down. Raises if it can't tell, so the log can say so."""
    import ctypes
    from ctypes import wintypes

    class RM_UNIQUE_PROCESS(ctypes.Structure):
        _fields_ = [("dwProcessId", wintypes.DWORD), ("ProcessStartTime", wintypes.FILETIME)]

    class RM_PROCESS_INFO(ctypes.Structure):
        _fields_ = [("Process", RM_UNIQUE_PROCESS),
                    ("strAppName", wintypes.WCHAR * 256),
                    ("strServiceShortName", wintypes.WCHAR * 64),
                    ("ApplicationType", ctypes.c_int),
                    ("AppStatus", wintypes.ULONG),
                    ("TSSessionId", wintypes.DWORD),
                    ("bRestartable", wintypes.BOOL)]

    rm = ctypes.WinDLL("rstrtmgr")
    session = wintypes.DWORD()
    key = ctypes.create_unicode_buffer(33)
    rc = rm.RmStartSession(ctypes.byref(session), 0, key)
    if rc:
        raise OSError(f"RmStartSession returned {rc}")
    try:
        files = (wintypes.LPCWSTR * 1)(path)
        rc = rm.RmRegisterResources(session, 1, files, 0, None, 0, None)
        if rc:
            raise OSError(f"RmRegisterResources returned {rc}")
        needed, count, reasons = wintypes.UINT(), wintypes.UINT(32), wintypes.DWORD()
        info = (RM_PROCESS_INFO * 32)()
        rc = rm.RmGetList(session, ctypes.byref(needed), ctypes.byref(count),
                          info, ctypes.byref(reasons))
        if rc:
            raise OSError(f"RmGetList returned {rc}")
        return [(info[i].Process.dwProcessId, info[i].strAppName) for i in range(count.value)]
    finally:
        rm.RmEndSession(session)


def _workbook_disk_path(full_name: str) -> Path:
    """The workbook's path on disk. In the synced folder Excel reports FullName as
    the SharePoint URL, which the file and lock checks can't use."""
    from urllib.parse import unquote
    marker = "/Documents/"
    if full_name.lower().startswith("http") and marker in full_name:
        synced_root = Path(__file__).resolve().parents[4]   # the synced library root in production (two above the repo root)
        return synced_root.joinpath(*unquote(full_name.split(marker, 1)[1]).split("/"))
    return Path(full_name)


def _running_processes(own_pid) -> list:
    """Excel, Python and the sync and antivirus processes that could touch a file,
    one line each. CPU is cumulative, so comparing attempts shows which were busy."""
    import subprocess
    names = ("EXCEL.EXE", "OneDrive.exe", "FileCoAuth.exe", "MsMpEng.exe")
    where = " OR ".join(f"Name='{n}'" for n in names) + " OR Name LIKE 'python%'"
    out = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         f"Get-CimInstance Win32_Process -Filter \"{where}\" | ForEach-Object {{ "
         "\"$($_.ProcessId)|$($_.Name)|$($_.CreationDate.ToString('MM-dd HH:mm:ss'))|"
         "$([int](($_.KernelModeTime + $_.UserModeTime)/1e7))|$($_.CommandLine)\" }"],
        capture_output=True, text=True, timeout=15,
        creationflags=subprocess.CREATE_NO_WINDOW).stdout
    windowed = _pids_with_visible_windows()
    lines = []
    for row in out.splitlines():
        parts = row.split("|", 4)
        if len(parts) < 5:
            continue
        pid, name, started, cpu, cmd = parts
        tag = (" (this save)" if pid == str(own_pid)
               else " (has an open window)" if pid.isdigit() and int(pid) in windowed else "")
        cmd = cmd.strip()[:220]
        lines.append(f"{name} pid {pid}{tag}, started {started}, cpu {cpu}s" + (f", {cmd}" if cmd else ""))
    return lines


def _save_failure_detail(wb_com) -> list:
    """What the machine looked like when a save failed, as log lines. Each part is
    read on its own, so one that can't be read doesn't cost the others."""
    lines = []
    own_pid, disk_path = None, None

    def part(label, read):
        try:
            lines.append(f"    {label:<8}: {read()}")
        except Exception as exc:
            lines.append(f"    {label:<8}: could not read ({exc})")

    def read_workbook():
        nonlocal disk_path
        full_name = wb_com.FullName
        disk_path = _workbook_disk_path(full_name)
        return f"{full_name} | read-only {wb_com.ReadOnly} | AutoSave {wb_com.AutoSaveOn}"

    def read_file():
        st = disk_path.stat()
        free_gb = shutil.disk_usage(disk_path.anchor).free / 1e9
        return (f"{disk_path} | {st.st_size:,} bytes | modified "
                f"{datetime.fromtimestamp(st.st_mtime):%H:%M:%S} | attributes "
                f"0x{st.st_file_attributes:08X} | {free_gb:,.0f} GB free")

    def read_holders():
        return ", ".join(f"{name} pid {pid}{' (this save)' if pid == own_pid else ''}"
                         for pid, name in _file_holders(str(disk_path))) or "none"

    def read_own_pid():
        nonlocal own_pid
        import win32process
        own_pid = win32process.GetWindowThreadProcessId(wb_com.Application.Hwnd)[1]
        return own_pid

    part("Workbook", read_workbook)
    part("Excel", read_own_pid)
    part("File", read_file)
    part("Holders", read_holders)
    try:
        running = _running_processes(own_pid)
        lines.append("    Running : " + (("\n" + " " * 14).join(running) or "none of them"))
    except Exception as exc:
        lines.append(f"    Running : could not read ({exc})")
    return lines


def _log_save_event(headline: str, detail=()):
    """Append to SAVE_FAILURE_LOG. Opens and closes on every write so a hung pass
    can't hold the file, and never raises: logging must not be able to break a save."""
    import time
    try:
        text = "\n".join([f"{datetime.now():%Y-%m-%d %H:%M:%S}  {headline}", *detail]) + "\n"
        SAVE_FAILURE_LOG.parent.mkdir(parents=True, exist_ok=True)
        for _ in range(3):                  # the sync client can hold the log while uploading it
            try:
                with open(SAVE_FAILURE_LOG, "a", encoding="utf-8") as f:
                    f.write(text)
                return
            except OSError:
                time.sleep(1)
    except Exception:
        pass


def _workbook_name(wb_com) -> str:
    try:
        return wb_com.Name
    except Exception:
        return "(workbook name unavailable)"


def _save_with_retry(wb_com, log, delays=SAVE_BACKOFF) -> bool:
    """Save, retrying on transient lock ('Save method of Workbook class failed').
    A locked-during-save was the 2026-07-29 House Brand failure. Returns success."""
    import sys
    import time
    attempts = len(delays) + 1
    step = f"{sys._getframe(1).f_globals.get('__name__', '?')}, {Path(sys.argv[0]).name}"
    started = time.time()
    for i in range(attempts):
        try:
            wb_com.Save()
            if i:
                log.append(f"  Saved    : succeeded on attempt {i + 1} of {attempts}.")
                _log_save_event(f"SAVED on attempt {i + 1}/{attempts} after "
                                f"{time.time() - started:.0f}s: {_workbook_name(wb_com)} [{step}]\n")
            return True
        except Exception as exc:
            try:
                detail = _save_failure_detail(wb_com)
            except Exception as detail_exc:
                detail = [f"    Detail  : could not read ({detail_exc})"]
            _log_save_event(f"FAILED attempt {i + 1}/{attempts}: {_workbook_name(wb_com)} "
                            f"[{step}]\n    Error   : {exc}", detail)
            if i < attempts - 1:
                wait = delays[i]
                log.append(f"  Save retry {i + 1}/{attempts} (file busy, waiting {wait}s): {exc}")
                time.sleep(wait)
            else:
                log.append(f"  ERROR    : save failed after {attempts} attempts "
                           f"(~{sum(delays)}s of retries): {exc}")
                _log_save_event(f"GAVE UP after {attempts} attempts and "
                                f"{time.time() - started:.0f}s: {_workbook_name(wb_com)} [{step}]\n")
                return False
    return False


def disable_autosave(wb_com, log=None) -> Optional[bool]:
    """Turn AutoSave off on a workbook the recon just opened; returns the prior
    state (None when it could not be read). Never fatal.

    Synced workbooks open with AutoSave ON (FullName is the SharePoint URL), and
    AutoSave uploads whatever is in memory. A save that fails mid-refresh can
    then still publish a half-refreshed book, or a disconnect can leave another
    version on disk: 2026-11-09 (Acc T3-4-5 saved with its sales tab empty) and
    2026-11-19 (Device T3-4-5 lost its per-SKU In Transit formula after the
    15:13 save failure). With AutoSave off only an explicit Save writes.
    Added 2026-11-23 at the Director's go."""
    try:
        was_on = bool(wb_com.AutoSaveOn)
    except Exception as exc:
        if log is not None:
            log.append(f"    AutoSave : could not read ({exc}) - continuing")
        return None
    if was_on:
        try:
            wb_com.AutoSaveOn = False
            if log is not None:
                log.append("    AutoSave : turned OFF for this session (explicit saves only)")
        except Exception as exc:
            if log is not None:
                log.append(f"    AutoSave : could not turn off ({exc}) - continuing")
    return was_on


def restore_autosave(wb_com, was_on, log=None) -> None:
    """Turn AutoSave back ON just before closing, when disable_autosave() found it
    on AND the workbook has no unsaved changes (i.e. after a successful save, or
    when nothing was written). Never fatal.

    Excel remembers AutoSave per file: tested 2026-11-23, a recon-touched copy
    reopened with AutoSave OFF while a fresh copy opened ON. Without this, the Director's
    own copies of the daily files would open with AutoSave off. Turning it back on
    with nothing unsaved uploads nothing new (tested: the book stayed clean). After
    a FAILED save the book is dirty, so AutoSave stays off - the safe state."""
    if not was_on:
        return
    try:
        if not wb_com.Saved:
            if log is not None:
                log.append("    AutoSave : left OFF (workbook has unsaved changes)")
            return
        wb_com.AutoSaveOn = True
        if log is not None:
            log.append("    AutoSave : restored ON (nothing unsaved)")
    except Exception as exc:
        if log is not None:
            log.append(f"    AutoSave : could not restore ({exc})")


READBACK_WAIT_S = 120          # how long to wait for the save to land on disk
READBACK_TOLERANCE_ROWS = 1    # rows of slack between written and on-disk counts


def verify_saved_tabs(workbook_path, checks, save_started, log) -> Optional[str]:
    """Read the saved workbook back FROM DISK and confirm each refreshed tab holds
    the rows this run wrote. `checks` = [(sheet, data_start_row, rows_written)].
    Returns a problem description, or None when every tab matches. A file that
    cannot be read (locked, pyxlsb missing) is logged and NOT failed.

    A Save call that returns True only means Excel accepted it. On a synced book
    the file on disk can lag, hold a half-refreshed AutoSave upload, or hold an
    older version (2026-11-09: '30 Day Sales' empty on disk while rows_written
    said tens of thousands and the report said SUCCESS). Counts exactly like the in-memory
    true-row-count correction: the last non-blank cell in column A from the data
    start row. Added 2026-11-23 at the Director's go."""
    import time
    if not checks:
        return None
    path = Path(workbook_path)
    deadline = time.time() + READBACK_WAIT_S
    while True:
        try:
            mtime = path.stat().st_mtime
        except OSError:
            mtime = 0
        if save_started is None or mtime >= save_started - 2:
            break
        if time.time() > deadline:
            return (f"{path.name} on disk was not updated by the save (still "
                    f"{time.strftime('%H:%M:%S', time.localtime(mtime))} after "
                    f"{READBACK_WAIT_S}s)")
        time.sleep(3)
    try:
        from pyxlsb import open_workbook
    except ImportError:
        log.append("  Read-back: skipped (pyxlsb not installed)")
        return None
    found = None
    last_exc = None
    for _attempt in range(6):
        try:
            found = {}
            with open_workbook(str(path)) as wb:
                for sheet, data_start, _written in checks:
                    last = 0
                    with wb.get_sheet(sheet) as ws:
                        for row in ws.rows(sparse=True):
                            if not row:
                                continue
                            c = row[0]
                            if c.c == 0 and c.r + 1 >= data_start and c.v not in (None, ""):
                                last = c.r + 1
                    found[sheet] = (last - data_start + 1) if last else 0
            break
        except PermissionError as exc:
            last_exc = exc
            found = None
            time.sleep(10)
        except Exception as exc:
            log.append(f"  Read-back: could not read {path.name} ({exc}) - not checked")
            return None
    if found is None:
        log.append(f"  Read-back: {path.name} stayed locked ({last_exc}) - not checked")
        return None
    bad = [f"'{s}' has {found.get(s, 0):,} rows on disk but {w:,} were written"
           for s, _d, w in checks if abs(found.get(s, 0) - w) > READBACK_TOLERANCE_ROWS]
    if bad:
        return "; ".join(bad)
    log.append("  Read-back: on disk matches - "
               + ", ".join(f"{s} {found[s]:,}" for s, _d, _w in checks))
    return None


# ── File discovery ─────────────────────────────────────────────────────────────

def portal_daily_dir(base_dir: Path, today: date,
                  portal_folder: str = "Portal Export Folder") -> Optional[Path]:
    """Today's portal export folder, or None when nothing was published.

    Answers "is there anything to refresh today?". Portal publishes nothing on
    weekends or holidays, so every report used to run against a missing folder
    and the day came out as "20 of 20 tabs had no fresh data", leaving
    latest_status.txt red all weekend (every Sat/Sun; e.g. 09-19 and 09-20).

    Checks the same two locations the refresh uses - the main folder, then the
    Filed Exports fallback - but is stricter: the folder must also be
    non-empty. The refresh keeps its own inline resolution because it reports
    WHICH location it fell back to; this only answers the yes/no question.
    """
    for root in (base_dir / portal_folder,
                 base_dir / "Portal Export Folder" / "Filed Exports"):
        d = root / today.strftime("%Y") / today.strftime("%b") / today.strftime("%m-%d")
        try:
            if d.is_dir() and any(d.iterdir()):
                return d
        except OSError:
            continue
    return None


def find_portal_file(portal_daily_dir: Path, pattern: str) -> Optional[Path]:
    """Return the most-recently-modified file matching pattern in the portal daily folder.

    Folders that mix plain exports with 'ALL STORES' variants (e.g. Claude
    Exports) can have both match the same glob. Unless the caller's pattern
    explicitly asks for 'ALL STORES', those are excluded — they're a
    different report scope (more rows) and picking one by mtime luck would
    silently write the wrong dataset.
    """
    matches = list(portal_daily_dir.glob(pattern))
    if not matches:
        return None
    if "all stores" not in pattern.lower():
        non_full = [m for m in matches if "all stores" not in m.stem.lower()]
        if non_full:
            matches = non_full
    return max(matches, key=lambda p: p.stat().st_mtime)


_LEADING_DATE_RE = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")

_EXCEL_EPOCH = datetime(1899, 12, 30)  # Excel 1900 date system (bug-compatible)


def _excel_serial(v):
    """Convert a Python datetime/date to a raw Excel serial number.

    Writing naive datetime objects through the COM bridge shifts them by the
    local UTC offset (verified 2026-07-06: source 13:07:18 stored as 18:07:18,
    +5h CDT; a November date shifted +6h CST) — pywin32 treats naive datetimes
    as local time and converts to UTC on marshal. Writing the serial float
    bypasses date marshaling entirely; date-formatted destination cells
    display it identically to the source value.
    """
    if isinstance(v, datetime):
        delta = v - _EXCEL_EPOCH
        return delta.days + (delta.seconds + delta.microseconds / 1e6) / 86400.0
    return float((datetime(v.year, v.month, v.day) - _EXCEL_EPOCH).days)


def _trim_trailing_blanks(headers: list) -> list:
    """Rows(N).Value via COM returns the row out to Excel's column limit
    (16384), not just the meaningful columns. Trim trailing None/empty
    entries so column-count arithmetic downstream doesn't overflow."""
    last = -1
    for i, h in enumerate(headers):
        if h not in (None, ""):
            last = i
    return headers[:last + 1]


def _parse_leading_date(value) -> Optional[date]:
    """Parse a leading MM/DD/YYYY date out of portal's text date fields (e.g.
    '06/03/2026-09:00:08'). Returns None if the value isn't date-like.

    Real datetime/date objects are handled first (2026-08-17): the activations
    exports store 'Sold On' as TEXT, but the sales export gives 'Date Created'
    as a real datetime. str() on that is '2026-08-16 09:04:00', which the
    MM/DD/YYYY regex does not match — so an age filter on a datetime column
    would silently reject EVERY row.
    """
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    m = _LEADING_DATE_RE.match(str(value).strip())
    if not m:
        return None
    mm, dd, yyyy = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(yyyy, mm, dd)
    except ValueError:
        return None


# ── Column mapping ─────────────────────────────────────────────────────────────

def build_col_mapping(portal_headers: list, wb_headers: list) -> dict:
    """
    Return {wb_col_idx (0-based): portal_col_idx (0-based)} by matching header names
    (case-insensitive, stripped).  Only columns present in BOTH sources are included.
    Extra portal columns (e.g. 'Related Receipt #', 'IMEI1') are silently skipped.
    Stops at the first workbook column whose header is 'x' — this is the separator
    between data columns and formula/helper columns across all workbook tabs.
    Everything after 'x' is a helper column and must not be overwritten.
    """
    portal_by_name = {
        str(h).strip().lower(): i
        for i, h in enumerate(portal_headers) if h
    }
    mapping = {}
    for wb_i, wb_h in enumerate(wb_headers):
        if not wb_h:
            continue
        if str(wb_h).strip().lower() == "x":
            break  # separator reached — helper/formula columns follow, stop here
        key = str(wb_h).strip().lower()
        if key in portal_by_name:
            mapping[wb_i] = portal_by_name[key]
    return mapping


# ── Chunk writer ───────────────────────────────────────────────────────────────

def _flush_chunk(ws_com, chunk: list, start_row: int, n_wb_data_cols: int):
    """Write one chunk of rows into the workbook via a single COM range assignment.

    Uses Value2, not Value: at ~50,000 rows x 49 cols (~2.4M cells), Range.Value's
    automatic type-conversion/formatting layer silently corrupts data (rows get
    duplicated/overwritten with content from other rows in the same chunk) while
    still reporting success. Value2 bypasses that layer and was verified via
    independent full-sequence comparison (0 mismatches across a full production tab) to
    write correctly at the same chunk size. Confirmed no regression for
    Sold On / Invoiced At / date-like portal columns since they're exported as
    plain text strings, not native Excel dates, so Value2's lack of Date/Currency
    auto-typing (which only affects reads, not these string writes) doesn't apply.
    """
    n_rows = len(chunk)
    target = ws_com.Range(
        ws_com.Cells(start_row, 1),
        ws_com.Cells(start_row + n_rows - 1, n_wb_data_cols)
    )
    target.Value2 = chunk   # COM bridge accepts list-of-tuples as a 2-D array


# ── Tab refresh ────────────────────────────────────────────────────────────────

def _sku_variants(v) -> set:
    """Spellings an PORTAL SKU cell may take for one SKU CONTROL value (numbers lose '.0'; leading zeros optional)."""
    if v is None:
        return set()
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    if not s:
        return set()
    out = {s, s.upper()}
    if s.isdigit():
        out.add(s.lstrip("0") or "0")
    return out


def _resolve_sku_control_types(row_filter, ws_com, log: list):
    """Turn {"column": "SKU", "sku_control_types": [...]} (anywhere, including inside any_of)
    into {"column": "SKU", "allowed_values": [...]}, using the SKU CONTROL tab of the workbook
    being refreshed: every SKU (col A) whose SKU Type (col G) is listed. Read at refresh time,
    so newly filed SKUs are picked up without a config edit. Added 2026-12-09 so the Vendor D
    file's shared 'Powerbank Standard' combo counts every vendor's power banks, not only Vendor D's."""
    if not row_filter:
        return row_filter
    specs = row_filter if isinstance(row_filter, list) else [row_filter]

    def needs(s):
        return "sku_control_types" in s or any(needs(x) for x in s.get("any_of", []))
    if not any(needs(s) for s in specs):
        return row_filter
    try:
        sc = ws_com.Parent.Worksheets("SKU CONTROL")
        last = sc.Cells(sc.Rows.Count, 1).End(-4162).Row
        vals = sc.Range(f"A2:G{last}").Value or ()
    except Exception as exc:
        log.append(f"    WARNING  : SKU CONTROL unreadable for sku_control_types filter: {exc}")
        vals = ()
    by_type = {}
    for r in vals:
        t = str(r[6]).strip().lower() if r[6] is not None else ""
        by_type.setdefault(t, set()).update(_sku_variants(r[0]))
    # "@breakdown" = every SKU Type this file orders (its Sku Ordering Breakdown 'Type' column),
    # so each file in the Vendor A -> Vendor B -> Vendor C -> Vendor D -> House Brand cascade counts chain-wide stock
    # for every category it orders (the Director 2026-12-09: one universal SKU CONTROL, files back each other up).
    breakdown_types = set()
    try:
        bd = ws_com.Parent.Worksheets("Sku Ordering Breakdown")
        hdr = [str(x or "").strip().lower() for x in bd.Range("A1:L1").Value[0]]
        ti = hdr.index("type") + 1
        blast = bd.Cells(bd.Rows.Count, ti).End(-4162).Row
        col = bd.Range(bd.Cells(2, ti), bd.Cells(max(blast, 2), ti)).Value or ()
        breakdown_types = {str(c[0]).strip().lower() for c in col if c and c[0] not in (None, "")}
    except Exception as exc:
        log.append(f"    WARNING  : Sku Ordering Breakdown types unreadable for @breakdown: {exc}")

    def conv(s):
        if "any_of" in s:
            return {**s, "any_of": [conv(x) for x in s["any_of"]]}
        if "sku_control_types" in s:
            types = set()
            for t in s["sku_control_types"]:
                types |= breakdown_types if str(t).strip().lower() == "@breakdown" else {str(t).strip().lower()}
            skus = set()
            for t in types:
                skus |= by_type.get(t, set())
            log.append(f"    Filter   : SKU CONTROL types {sorted(types)} -> {len(skus)} SKU spellings")
            return {k: v for k, v in s.items() if k != "sku_control_types"} | {"allowed_values": sorted(skus)}
        return s
    return [conv(s) for s in specs]


def _build_active_filters(row_filter, portal_headers: list, today: Optional[date],
                          log: list, announce: bool = True) -> list:
    """Resolve row-filter specs against ONE source file's header row.

    Returns [(col_idx, mode, value, label), ...]. Resolved per source file so a
    supplemental (prior-day) export still filters correctly even if portal ever
    reorders its columns between exports.
    """
    active = []
    if not row_filter:
        return active
    specs = row_filter if isinstance(row_filter, list) else [row_filter]
    idx_by_name = {str(h).strip().lower(): i for i, h in enumerate(portal_headers) if h}
    for spec in specs:
        if "any_of" in spec:
            # OR group: the row passes if it passes ANY alternative. An alternative whose
            # column is missing from this export can never match (it must not widen to
            # "keep everything"). If no alternative resolves, the group is skipped with a
            # warning, like a missing single-column filter.
            alts = []
            for sub in spec["any_of"]:
                sub_active = _build_active_filters([sub], portal_headers, today, log, announce=False)
                if sub_active:
                    alts.append(sub_active)
            if not alts:
                if announce:
                    log.append("    WARNING  : any_of filter resolved no columns — no filter applied")
                continue
            active.append((None, "any_of", alts, "any_of"))
            if announce:
                log.append("    Filter   : any of [" + " | ".join(
                    f"'{s.get('column')}' in {len(s['allowed_values']) if 'allowed_values' in s else s.get('sku_control_types')}"
                    for s in spec["any_of"]) + "]")
            continue
        fidx = idx_by_name.get(str(spec.get("column", "")).strip().lower())
        if fidx is None:
            if announce:
                log.append(f"    WARNING  : Filter column '{spec['column']}' not found in portal headers — no filter applied")
            continue
        if "max_age_days" in spec or "min_age_days" in spec:
            if today is None:
                if announce:
                    log.append(f"    WARNING  : age filter on '{spec['column']}' needs `today` — no filter applied")
                continue
            lo, hi = spec.get("min_age_days"), spec.get("max_age_days")
            active.append((fidx, "age_range", (lo, hi), spec["column"]))
            if announce:
                bits = ([f">= {lo}"] if lo is not None else []) + ([f"<= {hi}"] if hi is not None else [])
                log.append(f"    Filter   : '{spec['column']}' age {' and '.join(bits)} days old (as of {today})")
        elif spec.get("required"):
            active.append((fidx, "required", None, spec["column"]))
            if announce:
                log.append(f"    Filter   : '{spec['column']}' required (blank rows excluded)")
        elif "excluded_values" in spec:
            fvals = {str(v).strip() for v in spec.get("excluded_values", [])}
            active.append((fidx, "exclude", fvals, spec["column"]))
            if announce:
                log.append(f"    Filter   : '{spec['column']}' excludes {len(fvals)} value(s)")
        else:
            fvals = {str(v).strip() for v in spec.get("allowed_values", [])}
            active.append((fidx, "allow", fvals, spec["column"]))
            if announce:
                log.append(f"    Filter   : '{spec['column']}' restricted to {len(fvals)} value(s)")
    return active


def _row_passes(row, active_filters, today: Optional[date]) -> bool:
    """AND logic — a row is kept only if it passes every active filter.
    An "any_of" entry passes if the row passes any one of its alternatives."""
    for fidx, fmode, fvals, _label in active_filters:
        if fmode == "any_of":
            if not any(_row_passes(row, alt, today) for alt in fvals):
                return False
            continue
        raw_val = row[fidx] if fidx < len(row) else None
        if fmode == "age_range":
            row_date = _parse_leading_date(raw_val)
            if row_date is None:
                return False
            age = (today - row_date).days
            lo, hi = fvals
            if (hi is not None and age > hi) or (lo is not None and age < lo):
                return False
            continue
        if fmode == "required":
            if raw_val is None or str(raw_val).strip() == "":
                return False
            continue
        val = str(raw_val).strip() if raw_val is not None else ""
        if fmode == "exclude":
            if val in fvals:
                return False
        elif val not in fvals:
            return False
    return True


def _healthy_source(portal_ws, portal_header_row, portal_file, scanned, today, min_rows):
    """Is this export complete enough that 0 filter matches means 'nothing to
    report' rather than 'export broken'? Needs at least `min_rows` data rows and
    today's date on the export's own "Date:" banner (file date as a fallback).
    Returns (ok, reason). Added 2026-11-23 for the House Brand Open POs tab, which
    went STALE on every pass whenever every Vendor E PO had been
    received, while carrying received lines as still on order."""
    if scanned < min_rows:
        return False, f"only {scanned:,} source rows (needs {min_rows:,})"
    stamp, src = None, "export Date: banner"
    try:
        for r in portal_ws.iter_rows(min_row=1, max_row=max(1, portal_header_row - 1), values_only=True):
            for v in (r or ()):
                if isinstance(v, str) and v.strip().startswith("Date:"):
                    m = re.search(r"(\d{1,2}-[A-Za-z]{3}-\d{4})", v)
                    if m:
                        stamp = datetime.strptime(m.group(1), "%d-%b-%Y").date()
                    break
            if stamp:
                break
    except Exception:
        stamp = None
    if stamp is None:
        src = "file date"
        try:
            stamp = date.fromtimestamp(portal_file.stat().st_mtime)
        except OSError:
            return False, "source date unknown"
    if today is not None and stamp != today:
        return False, f"source is from {stamp} ({src}), not today"
    return True, f"{scanned:,} rows, {src} {stamp}"


def refresh_tab(ws_com, ws_name: str, portal_file: Path,
                portal_sheet: str, portal_header_row: int,
                wb_header_row: int, wb_data_start: int,
                log: list, today: Optional[date] = None,
                row_filter: Optional[dict] = None,
                post_formulas: Optional[list] = None,
                delete_flagged_rows: Optional[dict] = None,
                supplemental_files: Optional[list] = None,
                backfill_date_column: Optional[str] = None,
                clear_on_genuine_empty: Optional[dict] = None,
                outcome: Optional[dict] = None) -> int:
    """
    Refresh a single workbook tab from one portal source file.

    Steps:
      1. Read portal export header row (openpyxl streaming).
      2. Read workbook header row (Excel COM — works for .xlsb).
      3. Build header-name column mapping.
      4. Clear old data area in workbook (data columns only, below header).
      5. Stream portal data rows and write in chunks via COM.

    row_filter: optional {"column": "Product Name", "allowed_values": [...]} (keep
    only matching rows), {"column": "Vendor Name", "excluded_values": [...]}
    (keep everything except matching rows), {"column": "Sold On", "max_age_days": 30}
    (keep only rows whose date value is within N days of `today`, for source
    files that claim a rolling window like "Last30Days" but don't always
    strictly enforce it), or {"column": "IMEI1", "required": true} (keep only
    rows where that column is non-blank — matches the business's own manual
    process of filtering out blank-IMEI rows before using this data) — or a
    list of such dicts for AND logic (a row must pass every filter to be
    kept). max_age_days requires `today` to be passed.

    delete_flagged_rows: optional {"status_column": "Status", "flag_value": "Delete Data"}.
    Some workbook tabs have a pre-existing helper-column formula (e.g. a VLOOKUP
    against a reference table) that flags rows it can't categorize — this is how
    the business already catches malformed records. After writing, this forces
    a recalculation and deletes any row where that column equals flag_value,
    matching the manual cleanup step the business already does by hand.

    Returns the number of data rows written (after any flagged-row deletion).
    """
    if not OPENPYXL_OK:
        log.append("    ERROR: openpyxl not installed — run: pip install openpyxl")
        return 0

    # ── Snapshot the portal source to a stable local temp copy ───────────────────
    # These exports get periodically regenerated/overwritten by the business's
    # own export automation throughout the day. Reading directly from the live
    # file risks a race: openpyxl streams the zip/XML incrementally, and if the
    # file is rewritten mid-read, later rows can come from a different version
    # than earlier ones — producing exactly the kind of inconsistent, garbled
    # data and row-count drift observed in production. Copying first guarantees
    # every row in this refresh comes from one consistent snapshot.
    snapshot_path = None
    try:
        tmp_dir = Path(tempfile.gettempdir()) / "portal_snapshots"
        tmp_dir.mkdir(exist_ok=True)
        snapshot_path = tmp_dir / f"{portal_file.stem}_{id(log)}{portal_file.suffix}"
        shutil.copy2(str(portal_file), str(snapshot_path))
        portal_read_path = snapshot_path
    except Exception as exc:
        log.append(f"    WARNING  : Could not snapshot portal file, reading live file directly: {exc}")
        portal_read_path = portal_file

    # ── Read portal headers ──────────────────────────────────────────────────────
    try:
        portal_wb = openpyxl.load_workbook(str(portal_read_path), read_only=True, data_only=True)
    except Exception as exc:
        log.append(f"    ERROR: Cannot open portal file: {exc}")
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)
        return 0

    if portal_sheet not in portal_wb.sheetnames:
        log.append(f"    ERROR: Sheet '{portal_sheet}' not found in {portal_file.name}")
        portal_wb.close()
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)
        return 0

    portal_ws = portal_wb[portal_sheet]
    portal_headers = []
    for row in portal_ws.iter_rows(min_row=portal_header_row, max_row=portal_header_row, values_only=True):
        portal_headers = list(row)
        break

    # ── Read workbook headers via COM ─────────────────────────────────────────
    wb_hdr_raw = ws_com.Rows(wb_header_row).Value
    if not wb_hdr_raw:
        log.append(f"    ERROR: Could not read header row {wb_header_row} from '{ws_name}'")
        portal_wb.close()
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)
        return 0
    wb_headers = [str(v).strip() if v else "" for v in wb_hdr_raw[0]]

    # ── Build column mapping ──────────────────────────────────────────────────
    col_mapping = build_col_mapping(portal_headers, wb_headers)
    if not col_mapping:
        log.append(f"    ERROR: No column name matches found for '{ws_name}'")
        portal_wb.close()
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)
        return 0

    # Number of workbook columns we will write into (1-based count)
    n_wb_data_cols = max(col_mapping.keys()) + 1
    last_col_letter = get_column_letter(n_wb_data_cols)
    log.append(f"    Columns matched: {len(col_mapping)} -> write A:{last_col_letter}")

    # ── Row filter setup (AND logic across all filters if a list is given) ────
    # Each filter spec is either {"column", "allowed_values"} (row kept only if
    # value IS in the set) or {"column", "excluded_values"} (row kept only if
    # value is NOT in the set) — exclude mode is for "all other vendors"-style
    # rules that shouldn't need updating every time a new value shows up.
    row_filter = _resolve_sku_control_types(row_filter, ws_com, log)
    active_filters = _build_active_filters(row_filter, portal_headers, today, log)

    # ── Clear existing data rows (data columns only) ──────────────────────────
    # Deliberately NOT using xlUp/UsedRange to find the clear boundary: verified
    # that after repeated ScreenUpdating=False + Value2 bulk-write cycles on this
    # .xlsb, Excel's internal last-cell/UsedRange tracking goes stale and
    # inconsistent (xlUp, UsedRange, and direct cell reads gave three different
    # answers on the same sheet, none of them the real last data row).
    # Relying on it under-clears and leaves old rows behind under the new data.
    # A large fixed bound side-steps that unreliable state entirely.
    #
    # Root cause found (2026-07-02): this sheet has its own pre-existing
    # AutoFilter active (from the template), and ClearContents() on a
    # filtered sheet SILENTLY NO-OPS via this COM automation path — verified
    # directly (values unchanged before/after the call). Disabling
    # AutoFilterMode first makes ClearContents() actually work. This was very
    # likely the true cause of the "extra rows beyond the written count"
    # symptom chased at length earlier — not write corruption.
    # DEFERRED until the first row is actually ready to write (2026-07-30).
    # Previously the clear happened here, unconditionally. On 2026-07-30 the
    # 10:00 scheduled run cleared House Brand's '30 Day Sales' tab, matched 0
    # source rows, saved, and left the tab permanently empty — the workbook
    # lost a full day of sales with the run still reporting SUCCESS. Holding
    # the clear until we have data means a bad/partial/mid-regeneration export
    # can no longer destroy good data: worst case the tab keeps what it had and
    # we alert loudly.
    CLEAR_ROW_BOUND = 1_000_000
    try:
        prev_count = int(ws_com.Parent.Application.WorksheetFunction.CountA(
            ws_com.Range(f"A{wb_data_start}:A{CLEAR_ROW_BOUND}")))
    except Exception:
        prev_count = -1
    cleared = False

    def _ensure_cleared():
        """Clear the old data area exactly once, immediately before first write."""
        nonlocal cleared
        if cleared:
            return
        if ws_com.AutoFilterMode:
            ws_com.AutoFilterMode = False
            log.append("    Disabled : pre-existing AutoFilter on destination sheet (was blocking ClearContents)")
        clear_addr = f"A{wb_data_start}:{last_col_letter}{CLEAR_ROW_BOUND}"
        ws_com.Range(clear_addr).ClearContents()
        log.append(f"    Cleared: {clear_addr} (fixed bound, not xlUp-detected)")
        cleared = True

    # ── Text-format ID columns BEFORE writing (data fidelity fix, 2026-07-06) ─
    # Range.Value2 coerces digits-only STRINGS to numbers on write. Excel
    # numbers keep only 15 significant digits, so 19-20 digit ICCIDs silently
    # lose their trailing digits, and IDs with leading zeros (some IMEIs,
    # Reference #s like '07012026') lose them entirely. The portal exports
    # deliberately store these IDs as text, and the manual copy-paste process
    # this automation replaces preserved that. Pre-formatting the destination
    # columns as Text ("@") makes Value2 keep the exact string. Detection is
    # two-fold: known ID-ish header names, plus data-driven detection on the
    # first buffered chunk (any digits-only string value marks its column).
    ID_NAME_HINTS = ("imei", "iccid", "serial", "sku", "upc", "reference", "related sn", "tracking")
    text_cols = set()
    for wb_i, portal_i in col_mapping.items():
        h = str(portal_headers[portal_i]).strip().lower() if portal_headers[portal_i] else ""
        if any(k in h for k in ID_NAME_HINTS):
            text_cols.add(wb_i)
    text_fmt_applied = False

    def _apply_text_formats(buffer_sample):
        """Union name-based cols with data-driven detection, then format.

        Data-driven rule is deliberately NARROW (fixed 2026-07-07): only flag a
        column when a digit-string value would actually be DAMAGED by Excel's
        numeric coercion — 16+ digits (15-digit float precision limit) or a
        leading zero. Flagging any digits-only string proved too aggressive:
        the sales export stores Quantity as text ('1'), and text-formatting
        that column made every downstream SUMIFS return 0 (zero sales
        velocity, broken DoH). Short no-leading-zero digit strings coerce to
        numerically identical values — the pre-2026-07-06 behavior the
        workbooks were built on."""
        for row in buffer_sample:
            for ci, v in enumerate(row):
                if isinstance(v, str):
                    s = v.strip()
                    if s.isdigit() and (len(s) >= 16 or (len(s) > 1 and s[0] == "0")):
                        text_cols.add(ci)
        for ci in sorted(text_cols):
            col_l = get_column_letter(ci + 1)
            ws_com.Range(f"{col_l}{wb_data_start}:{col_l}{CLEAR_ROW_BOUND}").NumberFormat = "@"
        if text_cols:
            log.append(f"    TextCols : {', '.join(get_column_letter(c + 1) for c in sorted(text_cols))} formatted as Text (ID fidelity)")

    # ── Stream portal data and write in chunks ───────────────────────────────────
    buffer = []
    written = 0
    current_write_row = wb_data_start

    # Index of the day-stamp column used for backfill gap detection, if enabled.
    def _date_idx_for(headers):
        if not backfill_date_column:
            return None
        want = str(backfill_date_column).strip().lower()
        for i, h in enumerate(headers):
            if h and str(h).strip().lower() == want:
                return i
        return None

    primary_date_idx = _date_idx_for(portal_headers)
    covered_days = set()   # days the PRIMARY export actually supplied rows for

    def _map_row(row, mapping, n_cols):
        """Map portal columns → workbook columns (unmapped positions stay None)."""
        wb_row = [None] * n_cols
        for wb_col_0, portal_col_0 in mapping.items():
            if portal_col_0 < len(row):
                v = row[portal_col_0]
                if isinstance(v, (datetime, date)):
                    v = _excel_serial(v)  # COM shifts naive datetimes by the UTC offset
                wb_row[wb_col_0] = v
        return tuple(wb_row)

    def _push(wb_row):
        """Buffer one mapped row, flushing to the sheet when the chunk fills."""
        nonlocal buffer, written, current_write_row, text_fmt_applied
        buffer.append(wb_row)
        if len(buffer) >= CHUNK_SIZE:
            _ensure_cleared()
            if not text_fmt_applied:
                _apply_text_formats(buffer)
                text_fmt_applied = True
            _flush_chunk(ws_com, buffer, current_write_row, n_wb_data_cols)
            current_write_row += len(buffer)
            written += len(buffer)
            buffer = []
            log.append(f"    Progress: {written:,} rows written...")

    scanned = 0   # non-blank source rows seen before filtering (genuine-empty test)
    for row in portal_ws.iter_rows(min_row=portal_header_row + 1, values_only=True):
        if row and any(v is not None and v != "" for v in row):
            scanned += 1
        # Apply row filters (AND — every configured filter must pass)
        if active_filters and not _row_passes(row, active_filters, today):
            continue
        if primary_date_idx is not None:
            d = _parse_leading_date(row[primary_date_idx] if primary_date_idx < len(row) else None)
            if d is not None:
                covered_days.add(d)
        _push(_map_row(row, col_mapping, n_wb_data_cols))

    # ── Backfill days the primary export didn't supply (2026-07-30) ───────────
    # Portal's "Last30Days" window is anchored on the export date and counts today
    # as day 0, so a morning export covers days 0..29 — and day 0 has no settled
    # sales yet. The oldest completed day (age 30) therefore never appears, and
    # the tab's aging columns top out at 29 days instead of 30. The previous
    # day's export still holds that day, so we pull ONLY the days missing from
    # today's export. Restricting by missing-day (rather than row identity)
    # means the newest day is always taken from today's export — never from the
    # prior day's partial snapshot of it — and multi-day gaps self-heal.
    # The days a complete window should contain, derived from the age-range
    # filter on the backfill column. Lets us stop opening prior-day exports the
    # moment the window is whole — without it, a lookback wide enough to clear a
    # weekend would stream several 27 MB exports every single day for nothing.
    desired_days = None
    if backfill_date_column and today is not None:
        for _fi, fmode, fvals, flabel in active_filters:
            if fmode == "age_range" and str(flabel).strip().lower() == str(backfill_date_column).strip().lower():
                lo, hi = fvals
                if hi is not None:
                    desired_days = {today - timedelta(days=n) for n in range(lo or 0, hi + 1)}
                break

    supplemental_open = []
    if supplemental_files and backfill_date_column:
        if primary_date_idx is None:
            log.append(f"    WARNING  : backfill column '{backfill_date_column}' not found in portal headers — no backfill")
        for extra_file in supplemental_files:
            if desired_days is not None and not (desired_days - covered_days):
                log.append("    Backfill : window already complete — skipping remaining prior-day exports")
                break
            try:
                extra_wb = openpyxl.load_workbook(str(extra_file), read_only=True, data_only=True)
                supplemental_open.append(extra_wb)
                extra_ws = extra_wb[portal_sheet]
            except Exception as exc:
                log.append(f"    WARNING  : Backfill source unreadable ({extra_file.name}): {exc}")
                continue
            extra_headers = []
            for r in extra_ws.iter_rows(min_row=portal_header_row, max_row=portal_header_row, values_only=True):
                extra_headers = list(r)
                break
            extra_mapping = build_col_mapping(extra_headers, wb_headers)
            extra_date_idx = _date_idx_for(extra_headers)
            if not extra_mapping or extra_date_idx is None:
                log.append(f"    WARNING  : Backfill source {extra_file.name} has no usable header match — skipped")
                continue
            extra_filters = _build_active_filters(row_filter, extra_headers, today, log, announce=False)
            added_by_day = {}
            for row in extra_ws.iter_rows(min_row=portal_header_row + 1, values_only=True):
                d = _parse_leading_date(row[extra_date_idx] if extra_date_idx < len(row) else None)
                if d is None or d in covered_days:
                    continue
                if extra_filters and not _row_passes(row, extra_filters, today):
                    continue
                _push(_map_row(row, extra_mapping, n_wb_data_cols))
                added_by_day[d] = added_by_day.get(d, 0) + 1
            # Mark AFTER the file is fully read, so every row of a missing day
            # is taken — not just the first one.
            covered_days.update(added_by_day)
            if added_by_day:
                detail = ", ".join(f"{d:%m/%d}: {n:,}" for d, n in sorted(added_by_day.items()))
                log.append(f"    Backfill : +{sum(added_by_day.values()):,} row(s) from {extra_file.name} ({detail})")
            else:
                log.append(f"    Backfill : no missing days to fill from {extra_file.name}")

    if buffer:
        _ensure_cleared()
        if not text_fmt_applied:
            _apply_text_formats(buffer)
            text_fmt_applied = True
        _flush_chunk(ws_com, buffer, current_write_row, n_wb_data_cols)
        written += len(buffer)

    for xwb in supplemental_open:
        try:
            xwb.close()
        except Exception:
            pass

    # ── Empty-source guard ────────────────────────────────────────────────────
    # Nothing matched, so the destination was never cleared and still holds its
    # previous contents. Report it as a hard failure rather than a 0-row success.
    # Genuine empty (2026-11-23): a healthy export where nothing matches the
    # filter - e.g. every House Brand PO received. Clear the tab so received
    # lines stop counting as on order. Opt-in per tab; anything that does not
    # look healthy falls through to the abort below, exactly as before.
    if written == 0 and clear_on_genuine_empty:
        ok, why = _healthy_source(portal_ws, portal_header_row, portal_file, scanned, today,
                                  int(clear_on_genuine_empty.get("min_source_rows", 1000)))
        if ok:
            _ensure_cleared()
            log.append(f"    EMPTY    : 0 of {scanned:,} rows match in a healthy export ({why}) - "
                       f"nothing outstanding, so '{ws_name}' was CLEARED (it held {prev_count:,} row(s))")
            if outcome is not None:
                outcome["empty_ok"] = True
                outcome["source_rows"] = scanned
            portal_wb.close()
            if snapshot_path and snapshot_path.exists():
                snapshot_path.unlink(missing_ok=True)
            return 0
        log.append(f"    Empty-OK : not applied - {why}")
    if written == 0:
        log.append(f"    *** ABORTED: 0 rows matched in {portal_file.name} — destination NOT cleared, "
                   f"'{ws_name}' keeps its previous {prev_count:,} row(s) ***")
        log.append("    *** Likely a partial / mid-regeneration export. Re-export the source and re-run this tab. ***")
        portal_wb.close()
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)
        return 0

    # A large collapse is legitimate sometimes (filters, vendor exits) but is far
    # more often a bad export — surface it instead of silently accepting it.
    if prev_count > 0 and written < prev_count * 0.25:
        log.append(f"    *** WARNING: '{ws_name}' dropped from {prev_count:,} to {written:,} rows "
                   f"({written / prev_count:.0%} of previous) — verify the source export ***")

    written = _apply_post_write_steps(
        ws_com, wb_data_start, written, wb_headers, log,
        post_formulas=post_formulas, delete_flagged_rows=delete_flagged_rows
    )
    _fill_helper_formulas(ws_com, wb_header_row, wb_data_start, written, log)

    portal_wb.close()
    if snapshot_path and snapshot_path.exists():
        snapshot_path.unlink(missing_ok=True)
    return written


def _fill_helper_formulas(ws_com, wb_header_row: int, wb_data_start: int,
                          written: int, log: list):
    """Extend the tab's own helper-column formulas down to the new data extent.

    Workbook tabs keep formula/helper columns after an 'x' separator column
    (Store Name / Model / Type / ... VLOOKUPs). The refresh only writes data
    columns, so when a day's data extends past the previous formula fill the
    tail rows have no helper values (bit us on Acc Inventory On Hand 2026-07-02 and Device
    In-transit 2026-07-07). This extends each helper column's EXISTING formula
    from its last formula row to the data extent — never invents content:
    columns without formulas are skipped.
    """
    if written <= 0:
        return
    try:
        hdr = ws_com.Range(ws_com.Cells(wb_header_row, 1), ws_com.Cells(wb_header_row, 100)).Value[0]
        xcol = next((i + 1 for i, v in enumerate(hdr)
                     if v is not None and str(v).strip().lower() == "x"), None)
        if not xcol:
            return
        data_last = wb_data_start + written - 1
        CH = 50_000
        for i in range(xcol, len(hdr)):
            h = hdr[i]
            if h is None or str(h).strip() == "":
                break
            col = i + 1
            # last row holding a real formula in this column
            last_f = 0
            r = wb_data_start
            while r <= data_last + 1000:
                r2 = min(r + CH - 1, data_last + 1000)
                for j, row in enumerate(ws_com.Range(ws_com.Cells(r, col), ws_com.Cells(r2, col)).Formula):
                    if isinstance(row[0], str) and row[0].startswith("="):
                        last_f = r + j
                r = r2 + 1
            if last_f == 0 or last_f >= data_last:
                continue
            ws_com.Range(ws_com.Cells(last_f, col), ws_com.Cells(data_last, col)).FillDown()
            log.append(f"    Helpers  : col {get_column_letter(col)} '{str(h).strip()}' filled {last_f:,} -> {data_last:,}")
    except Exception as exc:
        log.append(f"    WARNING  : helper fill-down failed (data written OK): {exc}")


# ── Shared post-write steps (used by both write paths) ─────────────────────────

def _apply_post_write_steps(ws_com, wb_data_start: int, written: int, wb_headers: list,
                             log: list, post_formulas: Optional[list] = None,
                             delete_flagged_rows: Optional[dict] = None) -> int:
    """Runs post_formulas, delete_flagged_rows, and true-row-count correction
    against an already-written tab. Shared by refresh_tab() (array write) and
    refresh_tab_native_copy() (native Excel copy/paste write) so both paths
    get identical formula/cleanup/verification behavior. Returns the
    corrected row count."""

    # ── Post-formulas: write formula column(s) for all data rows ─────────────
    if post_formulas and written > 0:
        for pf in post_formulas:
            col_letter = pf.get("column", "")
            formula_tpl = pf.get("formula", "")
            if not col_letter or not formula_tpl:
                continue
            try:
                col_num = openpyxl.utils.column_index_from_string(col_letter)
                # Clear any stale values in this column (from prior larger dataset)
                xlUp_inner = -4162
                old_last = ws_com.Cells(ws_com.Rows.Count, col_num).End(xlUp_inner).Row
                if old_last >= wb_data_start:
                    ws_com.Range(
                        ws_com.Cells(wb_data_start, col_num),
                        ws_com.Cells(old_last, col_num)
                    ).ClearContents()
                # Write first-row formula then fill down (Excel adjusts relative row refs)
                first_formula = formula_tpl.replace("{row}", str(wb_data_start))
                ws_com.Cells(wb_data_start, col_num).Formula = first_formula
                if written > 1:
                    ws_com.Range(
                        ws_com.Cells(wb_data_start, col_num),
                        ws_com.Cells(wb_data_start + written - 1, col_num)
                    ).FillDown()
                log.append(f"    Formula  : {col_letter}{wb_data_start}:{col_letter}{wb_data_start + written - 1} = {first_formula} (filled down)")
            except Exception as exc:
                log.append(f"    WARNING  : Post-formula col {col_letter} failed: {exc}")

    # ── Delete flagged rows (e.g. "Delete Data" status from a helper formula) ─
    if delete_flagged_rows and written > 0:
        status_col_name = delete_flagged_rows.get("status_column", "")
        flag_value = delete_flagged_rows.get("flag_value", "")
        status_col_idx = next(
            (i for i, h in enumerate(wb_headers) if h.strip().lower() == status_col_name.strip().lower()),
            None
        )
        if status_col_idx is None:
            log.append(f"    WARNING  : delete_flagged_rows column '{status_col_name}' not found in workbook headers — skipped")
        else:
            try:
                # Loop scan+delete to convergence: a single pass can leave a
                # small residual (observed: a handful of newly-flagged rows
                # appearing just past the previous boundary after deletion,
                # ~0.03% of rows) — re-scanning after each delete catches
                # whatever the previous pass missed. Capped iterations as a
                # backstop against a genuine infinite-flagging scenario.
                MAX_ITERATIONS = 5
                total_deleted = 0
                for iteration in range(MAX_ITERATIONS):
                    # Helper-column formulas (e.g. VLOOKUP) need to recalculate
                    # against the freshly-written data before the flag column
                    # reflects reality — Calculation is manual for write speed.
                    ws_com.Application.Calculate()

                    status_col_num = status_col_idx + 1
                    # Scan beyond `written` rows, not just up to it: the write
                    # process has shown it can occasionally place data further
                    # down than the Python-side row counter expects. A fixed
                    # +50,000 buffer comfortably covers that with margin, while
                    # staying well short of the template's far-below empty
                    # formula rows (which would also show as flagged and
                    # shouldn't be touched — don't scan an unbounded range).
                    scan_last_row = wb_data_start + written - 1 + 50_000
                    status_vals = ws_com.Range(
                        ws_com.Cells(wb_data_start, status_col_num),
                        ws_com.Cells(scan_last_row, status_col_num)
                    ).Value

                    # Real corruption produces SPARSE, isolated flagged rows
                    # (seen: a few dozen scattered across tens of thousands). A
                    # long run of consecutive flagged rows means the scan has
                    # drifted past the real data into empty template rows
                    # further down (which also evaluate to the flag value
                    # since they're blank) — stop there rather than deleting
                    # legitimate unused template space.
                    CONSECUTIVE_RUN_CUTOFF = 15
                    flagged_rows = []
                    consecutive = 0
                    for i, row in enumerate(status_vals):
                        is_flagged = bool(row) and str(row[0]).strip() == flag_value
                        if is_flagged:
                            consecutive += 1
                            if consecutive > CONSECUTIVE_RUN_CUTOFF:
                                # Back out the run we just started counting into
                                # legitimate territory — drop them from the list too.
                                while flagged_rows and flagged_rows[-1] == wb_data_start + i - (consecutive - CONSECUTIVE_RUN_CUTOFF - 1):
                                    flagged_rows.pop()
                                break
                            flagged_rows.append(wb_data_start + i)
                        else:
                            consecutive = 0

                    # Extra safety net: an implausibly large flagged count for
                    # what should be a rare write artifact means something's
                    # off — don't bulk-delete blindly, surface it instead.
                    FLAGGED_COUNT_SAFETY_CAP = 500
                    if len(flagged_rows) > FLAGGED_COUNT_SAFETY_CAP:
                        log.append(f"    WARNING  : {len(flagged_rows)} rows flagged '{flag_value}' — exceeds safety cap ({FLAGGED_COUNT_SAFETY_CAP}), skipping auto-delete for manual review")
                        break

                    if not flagged_rows:
                        break

                    # Delete bottom-to-top so earlier deletions don't shift the
                    # row numbers of rows still queued for deletion.
                    for r in sorted(flagged_rows, reverse=True):
                        ws_com.Rows(r).Delete()
                    written -= len(flagged_rows)
                    total_deleted += len(flagged_rows)
                    log.append(f"    Deleted  : {len(flagged_rows)} row(s) flagged '{flag_value}' in '{status_col_name}' (pass {iteration+1}) -> {written:,} rows remain")

                if total_deleted == 0:
                    log.append(f"    Deleted  : 0 rows flagged '{flag_value}' — clean")
                elif iteration == MAX_ITERATIONS - 1 and flagged_rows:
                    log.append(f"    WARNING  : Still finding flagged rows after {MAX_ITERATIONS} passes — stopped, may need manual review")
            except Exception as exc:
                log.append(f"    WARNING  : delete_flagged_rows failed: {exc}")

    # ── Correct the reported row count against the sheet's actual true extent ─
    # The in-loop `written` counter has been observed to under-report the true
    # written extent by a large, consistent margin on at least one tab (Vendor
    # Activations: the actual data ran about 2% past the reported count — a stable offset
    # reproduced across multiple runs, including with/without a source-file
    # snapshot fix, so the cause isn't pinned down). The data itself has been
    # verified correct in that overflow region — this is a reporting accuracy
    # fix, not a data-integrity one. Re-derive the true count directly from
    # column A of the written range rather than trusting the loop counter.
    if written > 0:
        try:
            probe_last_row = wb_data_start + written - 1 + 50_000
            col_a_vals = ws_com.Range(
                ws_com.Cells(wb_data_start, 1),
                ws_com.Cells(probe_last_row, 1)
            ).Value
            true_last_offset = -1
            for i, row in enumerate(col_a_vals):
                if row and row[0] not in (None, ""):
                    true_last_offset = i
            true_written = true_last_offset + 1
            if true_written != written:
                log.append(f"    NOTE     : Row count corrected {written:,} -> {true_written:,} (reported count didn't match actual sheet extent)")
                written = true_written
        except Exception as exc:
            log.append(f"    WARNING  : True row count check failed, keeping reported count: {exc}")

    return written


# ── Native copy/paste write path (avoids python-to-COM array marshaling) ───────

def refresh_tab_native_copy(excel, ws_com, ws_name: str, portal_file: Path,
                            portal_sheet: str, portal_header_row: int,
                            wb_header_row: int, wb_data_start: int,
                            log: list, today: Optional[date] = None,
                            row_filter=None, post_formulas: Optional[list] = None,
                            delete_flagged_rows: Optional[dict] = None) -> int:
    """
    Alternative to refresh_tab() that uses NATIVE Excel Copy/PasteSpecial via
    COM instead of building a Python list-of-tuples and assigning it to
    Range.Value2. Confirmed root-cause fix (2026-07-02): the array-write path
    has repeatedly corrupted large Activations writes — values from other
    rows bleeding into the wrong destination row/column — despite extensive
    mitigation (Value2, chunk sizing, fixed clear bounds, row-count
    correction). The user independently performed the same data transfer by
    hand in Excel (copy from the raw portal file, paste into the forecasting
    workbook) and got correct results every time, isolating the corruption to
    the python-to-COM array marshaling step specifically — not the data, not
    the filtering logic. This function replicates that, staged in a fresh
    blank workbook rather than touching the real destination until the very
    end: each mapped column's FULL range is Copy/PasteSpecial'd from the portal
    source into a brand-new blank workbook (no Python array of row data is
    ever assigned into a COM Range), rows that fail the (Python-evaluated,
    same logic as refresh_tab()) row_filter are deleted from that staging
    copy via native Rows().Delete(), and only the final, already-clean,
    already-compacted result is pasted into the real destination in one shot.
    Staging first — rather than copying and deleting in the destination
    directly — avoids interacting with the destination sheet's own pre-
    existing AutoFilter/formatting while the bulk of the work happens. Note:
    AutoFilter and Range.Sort were both tried first as ways to filter before
    copying, and both proved broken/unreliable specifically in this headless
    (DispatchEx, invisible) automation context — AutoFilter throws on any
    range at all, Sort silently no-ops — hence this copy-then-delete design
    instead of filter-then-copy.

    Same row_filter / post_formulas / delete_flagged_rows semantics as
    refresh_tab() — see its docstring. Requires an `excel` Application COM
    object (to open the portal source as a real workbook, not just read via
    openpyxl) in addition to the destination `ws_com` worksheet.
    """
    if not OPENPYXL_OK:
        log.append("    ERROR: openpyxl not installed — run: pip install openpyxl")
        return 0

    snapshot_path = None
    try:
        tmp_dir = Path(tempfile.gettempdir()) / "portal_snapshots"
        tmp_dir.mkdir(exist_ok=True)
        snapshot_path = tmp_dir / f"{portal_file.stem}_{id(log)}{portal_file.suffix}"
        shutil.copy2(str(portal_file), str(snapshot_path))
        portal_read_path = snapshot_path
    except Exception as exc:
        log.append(f"    ERROR: Could not snapshot portal file — refusing to open the live export writable: {exc}")
        return 0

    written = 0
    wb_headers = []
    exclude_src_rows = set()
    first_data_row = None
    src_wb_com = None
    try:
        # Not ReadOnly: we write a helper filter column into it below. Safe —
        # snapshot_path always points at the disposable local copy (never the
        # live portal export, guaranteed by the early return above), and it's
        # closed with SaveChanges=False and deleted after.
        src_wb_com = excel.Workbooks.Open(str(portal_read_path.resolve()), ReadOnly=False, UpdateLinks=0)
        src_ws_com = src_wb_com.Sheets(portal_sheet)

        # Rows(N).Value returns the FULL row out to Excel's column limit
        # (16384), not just the meaningful columns — trim trailing blanks or
        # any column-count math downstream (e.g. the helper column position)
        # overflows past valid column range.
        portal_hdr_raw = src_ws_com.Rows(portal_header_row).Value
        if not portal_hdr_raw:
            log.append(f"    ERROR: Could not read portal header row {portal_header_row}")
            return 0
        portal_headers = _trim_trailing_blanks(list(portal_hdr_raw[0]))

        wb_hdr_raw = ws_com.Rows(wb_header_row).Value
        if not wb_hdr_raw:
            log.append(f"    ERROR: Could not read header row {wb_header_row} from '{ws_name}'")
            return 0
        wb_headers = _trim_trailing_blanks([str(v).strip() if v else "" for v in wb_hdr_raw[0]])

        col_mapping = build_col_mapping(portal_headers, wb_headers)
        if not col_mapping:
            log.append(f"    ERROR: No column name matches found for '{ws_name}'")
            return 0

        n_wb_data_cols = max(col_mapping.keys()) + 1
        last_col_letter = get_column_letter(n_wb_data_cols)
        log.append(f"    Columns matched: {len(col_mapping)} -> write A:{last_col_letter} (native copy mode)")

        xlUp = -4162
        n_portal_cols = len(portal_headers)
        src_last_row = src_ws_com.Cells(src_ws_com.Rows.Count, 1).End(xlUp).Row
        first_data_row = portal_header_row + 1
        if src_last_row < first_data_row:
            log.append("    WARNING: No data rows found in portal source")
            return 0

        # ── Determine which source rows to EXCLUDE via Python-side filtering ─
        # AutoFilter and Range.Sort were both found to be broken/unreliable in
        # this headless (DispatchEx, invisible) automation context — AutoFilter
        # throws on ANY range, even a brand-new blank sheet; Sort executes
        # without error but silently doesn't reorder. Range.Copy/PasteSpecial
        # and Rows().Delete() ARE reliable here (verified directly, and
        # Rows().Delete() is already proven in production via
        # delete_flagged_rows). So: copy every row unfiltered (one native
        # Copy/PasteSpecial per column — the operation already proven not to
        # corrupt data), then delete the excluded rows from the destination
        # using the same row-deletion mechanism, driven by the SAME reliable
        # Python-side filter logic refresh_tab() already uses.
        exclude_src_rows = set()
        if row_filter:
            filter_specs = row_filter if isinstance(row_filter, list) else [row_filter]
            if any("any_of" in s or "sku_control_types" in s for s in filter_specs):
                # any_of / sku_control_types are implemented in refresh_tab() only.
                log.append("    ERROR: any_of / sku_control_types filters need write_mode array (refresh_tab), not native_copy - tab skipped")
                return 0
            portal_idx_by_name = {str(h).strip().lower(): i for i, h in enumerate(portal_headers) if h}
            active_filters = []
            for spec in filter_specs:
                fcol = str(spec.get("column", "")).strip().lower()
                fidx = portal_idx_by_name.get(fcol)
                if fidx is None:
                    log.append(f"    WARNING  : Filter column '{spec['column']}' not found in portal headers — no filter applied")
                    continue
                if "max_age_days" in spec:
                    if today is None:
                        log.append(f"    WARNING  : max_age_days filter on '{spec['column']}' needs `today` — no filter applied")
                        continue
                    active_filters.append((fidx, "max_age_days", spec["max_age_days"]))
                    log.append(f"    Filter   : '{spec['column']}' restricted to <= {spec['max_age_days']} days old (as of {today})")
                elif spec.get("required"):
                    active_filters.append((fidx, "required", None))
                    log.append(f"    Filter   : '{spec['column']}' required (blank rows excluded)")
                elif "excluded_values" in spec:
                    fvals = {str(v).strip() for v in spec.get("excluded_values", [])}
                    active_filters.append((fidx, "exclude", fvals))
                    log.append(f"    Filter   : '{spec['column']}' excludes {len(fvals)} value(s)")
                else:
                    fvals = {str(v).strip() for v in spec.get("allowed_values", [])}
                    active_filters.append((fidx, "allow", fvals))
                    log.append(f"    Filter   : '{spec['column']}' restricted to {len(fvals)} value(s)")

            if active_filters:
                src_wb_pyxl = openpyxl.load_workbook(str(portal_read_path), read_only=True, data_only=True)
                src_ws_pyxl = src_wb_pyxl[portal_sheet]
                for offset, row in enumerate(src_ws_pyxl.iter_rows(min_row=first_data_row, max_row=src_last_row, values_only=True)):
                    src_row_num = first_data_row + offset
                    keep = True
                    for fidx, fmode, fvals in active_filters:
                        raw_val = row[fidx] if fidx < len(row) else None
                        if fmode == "max_age_days":
                            row_date = _parse_leading_date(raw_val)
                            if row_date is None or (today - row_date).days > fvals:
                                keep = False
                                break
                            continue
                        if fmode == "required":
                            if raw_val is None or str(raw_val).strip() == "":
                                keep = False
                                break
                            continue
                        val = str(raw_val).strip() if raw_val is not None else ""
                        if fmode == "exclude":
                            if val in fvals:
                                keep = False
                                break
                        else:
                            if val not in fvals:
                                keep = False
                                break
                    if not keep:
                        exclude_src_rows.add(src_row_num)
                src_wb_pyxl.close()
                log.append(f"    Rows to exclude: {len(exclude_src_rows):,} of {src_last_row - first_data_row + 1:,}")

        # ── Stage in a fresh blank workbook, not the real destination ───────
        # The destination sheet already has its own AutoFilter/formatting
        # active (confirmed: AutoFilterMode=True on Activations) — doing the
        # copy + bulk row-deletion there risks interacting with that existing
        # state. A brand-new blank workbook has none of that, so every
        # intermediate operation runs in the simplest possible environment;
        # only the FINAL, already-clean, already-compacted result ever touches
        # the real destination, as one straightforward paste.
        staging_wb = excel.Workbooks.Add()
        staging_ws = staging_wb.Sheets(1)
        try:
            for wb_col_0, portal_col_0 in sorted(col_mapping.items()):
                src_col_range = src_ws_com.Range(
                    src_ws_com.Cells(first_data_row, portal_col_0 + 1),
                    src_ws_com.Cells(src_last_row, portal_col_0 + 1)
                )
                dst_top = staging_ws.Cells(1, wb_col_0 + 1)
                src_col_range.Copy()
                dst_top.PasteSpecial(Paste=-4163)  # xlPasteValues
            excel.CutCopyMode = False

            written = src_last_row - first_data_row + 1
            log.append(f"    Staged   : {written:,} rows (unfiltered) in a fresh blank workbook")

            # ── Delete excluded rows from the staging sheet ──────────────────
            # Simple one-row-at-a-time Rows().Delete(), bottom-to-top so
            # earlier deletions never shift the row numbers of rows still
            # queued for deletion. Multi-area Range addresses were tried as a
            # speed optimization but hit a hard, environment-specific limit
            # around 20-29 areas per call; plain single-row deletes run
            # ~1.4ms each (~100k rows in ~2-3 min), fast enough that the
            # batching complexity wasn't worth its fragility.
            if exclude_src_rows:
                staging_rows_to_delete = sorted(
                    (1 + (src_row - first_data_row) for src_row in exclude_src_rows),
                    reverse=True
                )
                log.append(f"    Deleting : {len(staging_rows_to_delete):,} excluded row(s) (in staging)...")
                for r in staging_rows_to_delete:
                    staging_ws.Rows(r).Delete()
                written -= len(exclude_src_rows)
                log.append(f"    Deleted  : {len(exclude_src_rows):,} excluded row(s) -> {written:,} rows remain")

            # ── Clear destination, then paste the clean, compacted result ───
            CLEAR_ROW_BOUND = 1_000_000
            clear_addr = f"A{wb_data_start}:{last_col_letter}{CLEAR_ROW_BOUND}"
            ws_com.Range(clear_addr).ClearContents()
            log.append(f"    Cleared: {clear_addr} (fixed bound, not xlUp-detected)")

            if written > 0:
                # Column-by-column, same as the source->staging copy — a
                # single 48k-row x 49-col block copy was tried here first and
                # produced a gap followed by leftover/duplicated data beyond
                # the correct extent, the same class of corruption as the
                # original Value2 bug. Per-column copies are the pattern
                # already proven reliable at this scale.
                for col in range(1, n_wb_data_cols + 1):
                    src_col_range = staging_ws.Range(
                        staging_ws.Cells(1, col),
                        staging_ws.Cells(written, col)
                    )
                    dst_top = ws_com.Cells(wb_data_start, col)
                    src_col_range.Copy()
                    dst_top.PasteSpecial(Paste=-4163)  # xlPasteValues
                excel.CutCopyMode = False
                log.append(f"    Pasted   : {written:,} clean rows into '{ws_name}' (column-by-column)")
        finally:
            staging_wb.Close(SaveChanges=False)

    finally:
        if src_wb_com:
            try:
                src_wb_com.Close(SaveChanges=False)
            except Exception:
                pass
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)

    written = _apply_post_write_steps(
        ws_com, wb_data_start, written, wb_headers, log,
        post_formulas=post_formulas, delete_flagged_rows=delete_flagged_rows
    )
    return written


# ── Device Inventory On Hand tab (Acc Forecasting) — filter + cross-compat master mapping ────

def refresh_device_inventory(ws_com, portal_file: Path, portal_sheet: str, portal_hdr_row: int,
                       wb_data_start: int, log: list,
                       cross_compat_map: Optional[list] = None) -> int:
    """Refresh the Acc Forecasting 'Device Inventory On Hand' tab from the Inventory Listing.

    Automates the user's manual process (spec confirmed 2026-07-22/23):
      keep DEVICE rows where Product Name has no "sim" AND SKU has no "O" AND
      Inventory Status in (AVAILABLE, ON_ORDER); write A=Location, B=SKU,
      C=Quantity, D=Inventory Status; E="x" separator; F/G/H formulas.

    F consults a cross-compat lookup table in this tab's N:O columns so
    interchangeable devices order under their "master" name (Phone A1 5G ->
    Phone A2 5G, etc.). G/H formulas are the tab's originals. Invariant:
    F=G=H => recognized/orderable; divergent => genuinely non-current (review
    flag) — by design.

    The N:O map is SEEDED from cross_compat_map only if N3 is empty (fresh
    workbook); once present it is the user's to edit in-sheet and is never
    overwritten here. F references a generous $N$3:$O$100 range so added map
    rows take effect without a formula change.
    """
    if not OPENPYXL_OK:
        log.append("    ERROR: openpyxl not installed — run: pip install openpyxl")
        return 0

    # snapshot the export (intraday-regeneration guard, same as refresh_tab)
    snapshot_path = None
    try:
        tmp_dir = Path(tempfile.gettempdir()) / "portal_snapshots"
        tmp_dir.mkdir(exist_ok=True)
        snapshot_path = tmp_dir / f"{portal_file.stem}_devinv_{id(log)}{portal_file.suffix}"
        shutil.copy2(str(portal_file), str(snapshot_path))
        read_path = snapshot_path
    except Exception as exc:
        log.append(f"    WARNING  : could not snapshot inventory export, reading live: {exc}")
        read_path = portal_file

    try:
        awb = openpyxl.load_workbook(str(read_path), read_only=True, data_only=True)
    except Exception as exc:
        log.append(f"    ERROR: cannot open inventory export: {exc}")
        if snapshot_path and snapshot_path.exists():
            snapshot_path.unlink(missing_ok=True)
        return 0
    if portal_sheet not in awb.sheetnames:
        log.append(f"    ERROR: sheet '{portal_sheet}' not in {portal_file.name}")
        awb.close()
        return 0
    aws = awb[portal_sheet]

    # header-name -> index (so we don't hardcode inventory column positions)
    headers = []
    for row in aws.iter_rows(min_row=portal_hdr_row, max_row=portal_hdr_row, values_only=True):
        headers = [str(v).strip() if v is not None else "" for v in row]
        break
    hidx = {h.lower(): i for i, h in enumerate(headers) if h}
    try:
        I_LOC = hidx["location"]; I_SKU = hidx["sku"]; I_PN = hidx["product name"]
        I_QTY = hidx["quantity"]; I_STAT = hidx["inventory status"]; I_CAT = hidx["product category"]
    except KeyError as k:
        log.append(f"    ERROR: inventory export missing expected column {k}")
        awb.close()
        return 0

    def gv(r, i):
        return str(r[i]).strip() if i < len(r) and r[i] is not None else ""

    kept = []
    for row in aws.iter_rows(min_row=portal_hdr_row + 1, values_only=True):
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        if gv(row, I_CAT) != "DEVICE":
            continue
        if "sim" in gv(row, I_PN).lower():        # exclude SIM kits
            continue
        if "O" in gv(row, I_SKU).upper():         # exclude demos (…O… SKU pattern)
            continue
        if gv(row, I_STAT) not in ("AVAILABLE", "ON_ORDER"):
            continue
        qty = row[I_QTY] if isinstance(row[I_QTY], (int, float)) else gv(row, I_QTY)
        kept.append((gv(row, I_LOC), gv(row, I_SKU), qty, gv(row, I_STAT)))
    awb.close()
    if snapshot_path and snapshot_path.exists():
        snapshot_path.unlink(missing_ok=True)

    log.append(f"    Filtered : DEVICE, no 'sim' in name, no 'O' in SKU, Available/On_Order -> {len(kept):,} rows")

    n = len(kept)
    if n == 0:
        log.append("    WARNING  : 0 rows after filter — leaving tab as-is")
        return 0
    last = wb_data_start + n - 1

    # AutoFilter blocks ClearContents in headless COM (proven) — disable first
    if ws_com.AutoFilterMode:
        ws_com.AutoFilterMode = False

    CLEAR_BOUND = 1_000_000
    # clear ONLY A:H below the header (keeps L legend, N:O map, everything else)
    ws_com.Range(f"A{wb_data_start}:H{CLEAR_BOUND}").ClearContents()

    # SKU is an identifier — Text format so it matches Product Config lookups
    ws_com.Range(f"B{wb_data_start}:B{CLEAR_BOUND}").NumberFormat = "@"

    ws_com.Range(ws_com.Cells(wb_data_start, 1), ws_com.Cells(last, 4)).Value2 = [tuple(r) for r in kept]
    ws_com.Range(ws_com.Cells(wb_data_start, 5), ws_com.Cells(last, 5)).Value2 = [["x"]] * n

    # seed the N:O cross-compat map only if empty (never clobber user edits)
    if cross_compat_map and not str(ws_com.Range("N3").Value or "").strip():
        ws_com.Range("N2").Value = "From (raw device)"
        ws_com.Range("O2").Value = "To (master / canonical)"
        ws_com.Range(ws_com.Cells(3, 14), ws_com.Cells(2 + len(cross_compat_map), 15)).Value = \
            [tuple(m) for m in cross_compat_map]
        log.append(f"    Seeded   : cross-compat map N3:O{2+len(cross_compat_map)} ({len(cross_compat_map)} rows)")

    r0 = wb_data_start
    fF = (f'=LET(dev,IFNA(XLOOKUP(B{r0},'
          f"'Product Config'!E:E,'Product Config'!G:G),\"\"),"
          f'IFERROR(VLOOKUP(dev,$N$3:$O$100,2,FALSE),dev))')
    fG = f'=IF(OR(F{r0}="Demo",F{r0}="BYOD"),"",F{r0})'
    fH = f"=IFNA(XLOOKUP(F{r0},'Forecasting Sheet'!D:D,'Forecasting Sheet'!D:D),\"\")"
    ws_com.Range(f"F{r0}").Formula = fF
    ws_com.Range(f"G{r0}").Formula = fG
    ws_com.Range(f"H{r0}").Formula = fH
    if last > r0:
        ws_com.Range(f"F{r0}:H{last}").FillDown()
    log.append(f"    Formulas : F/G/H filled {r0}:{last} (F applies cross-compat map)")
    return n


# ── Main entry point ───────────────────────────────────────────────────────────

def refresh_portal_data(workbook_path: Path, portal_cfg: dict,
                     base_dir: Path, today: date, log: list) -> dict:
    """
    Refresh all configured portal data tabs in the given forecasting workbook.

    Called by run_daily_refresh.process_report() after the template copy step.
    Uses Excel COM to open and write the workbook (required for .xlsb format).

    portal_cfg structure:
      {
        "portal_folder": "Portal Export Folder",
        "tabs": [
          {
            "workbook_sheet": "<exact sheet name>",
            "portal_file_pattern": "<glob pattern>",
            "portal_sheet": "<portal export sheet name>",
            "portal_header_row": <int>,
            "workbook_header_row": <int>,
            "workbook_data_start": <int>
          },
          ...
        ]
      }
    """
    result: dict = {"tabs_refreshed": [], "rows_written": 0, "error": None}

    try:
        import win32com.client as win32
    except ImportError:
        result["error"] = "pywin32 not installed — run: pip install pywin32"
        log.append(f"  WARNING (Portal refresh): {result['error']}")
        return result

    # Build today's portal daily folder:  Portal Export Folder / 2026 / Jun / 06-30
    portal_base = base_dir / portal_cfg.get("portal_folder", "Portal Export Folder")
    portal_daily_dir = (
        portal_base
        / today.strftime("%Y")
        / today.strftime("%b")
        / today.strftime("%m-%d")
    )

    if not portal_daily_dir.exists():
        # Main export folder can lag (month folder not yet created, sync delay, etc.)
        # while Filed Exports already has today's files. Fall back rather than
        # silently leaving the workbook on yesterday's data.
        fallback_dir = (
            base_dir / "Portal Export Folder" / "Filed Exports"
            / today.strftime("%Y") / today.strftime("%b") / today.strftime("%m-%d")
        )
        if fallback_dir.exists():
            log.append(f"  WARNING (Portal refresh): Main folder not found ({portal_daily_dir}) — falling back to Filed Exports: {fallback_dir}")
            portal_daily_dir = fallback_dir
        else:
            result["error"] = f"Portal daily folder not found: {portal_daily_dir} (Filed Exports fallback also missing: {fallback_dir})"
            log.append(f"  ERROR (Portal refresh): {result['error']}")
            return result

    log.append(f"  Portal folder : {portal_daily_dir}")

    excel = None
    excel_pid = None
    wb_com = None
    saved_ok = False
    save_started = None
    autosave_was_on = None
    data_starts: dict = {}   # sheet -> data start row, for the read-back check
    try:
        excel, excel_pid = _spawn_excel(win32)  # tracks the exact pid we spawned
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False

        wb_com = excel.Workbooks.Open(str(workbook_path.resolve()))
        autosave_was_on = disable_autosave(wb_com, log)

        # Calculation must be set after a workbook is open (COM rejects it on a bare app)
        try:
            excel.Calculation = -4135   # xlCalculationManual — speeds up bulk writes
        except Exception:
            pass  # non-fatal; write still works, just potentially slower

        for tab_cfg in portal_cfg.get("tabs", []):
            ws_name       = tab_cfg["workbook_sheet"]
            portal_pattern   = tab_cfg["portal_file_pattern"]
            portal_sheet     = tab_cfg["portal_sheet"]
            portal_hdr_row   = tab_cfg["portal_header_row"]
            wb_hdr_row    = tab_cfg["workbook_header_row"]
            wb_data_start = tab_cfg.get("workbook_data_start", wb_hdr_row + 1)
            if tab_cfg.get("tab_type") != "device_inventory":   # Device Inventory On Hand counts differently
                data_starts[ws_name] = wb_data_start

            log.append(f"\n  --- '{ws_name}' ---")

            # Per-tab folder override (e.g. Filed Exports subfolder for activations files)
            folder_override = tab_cfg.get("portal_folder_override")
            if folder_override:
                tab_portal_dir = (
                    base_dir / folder_override
                    / today.strftime("%Y")
                    / today.strftime("%b")
                    / today.strftime("%m-%d")
                )
            else:
                tab_portal_dir = portal_daily_dir

            # Prior-day exports used to backfill days today's export is missing
            # (see refresh_tab's backfill block). Resolved against the same
            # <root>/%Y/%b/%m-%d layout, walking back `lookback_days` days.
            backfill_cfg = tab_cfg.get("backfill_missing_days") or {}
            supplemental_files = []
            if backfill_cfg:
                tab_root = tab_portal_dir.parent.parent.parent
                for back in range(1, int(backfill_cfg.get("lookback_days", 1)) + 1):
                    prev = today - timedelta(days=back)
                    prev_dir = (tab_root / prev.strftime("%Y")
                                / prev.strftime("%b") / prev.strftime("%m-%d"))
                    prev_file = find_portal_file(prev_dir, portal_pattern)
                    if prev_file:
                        supplemental_files.append(prev_file)
                    else:
                        log.append(f"    Backfill : no export found for {prev} in {prev_dir}")

            portal_file = find_portal_file(tab_portal_dir, portal_pattern)
            if not portal_file:
                msg = f"No portal file matching '{portal_pattern}' in {tab_portal_dir}"
                log.append(f"    SKIP: {msg}")
                log.append(f"    *** STALE DATA: '{ws_name}' keeps the PREVIOUS refresh's data — re-export the source and re-run this tab ***")
                result["tabs_refreshed"].append(
                    {"sheet": ws_name, "rows_written": 0, "error": msg, "stale": True}
                )
                continue

            log.append(f"    Source : {portal_file.name}")
            try:
                src_day = date.fromtimestamp(portal_file.stat().st_mtime)
                if src_day < today:
                    log.append(f"    *** STALE SOURCE: {portal_file.name} last generated {src_day} (today is {today}) — data will be from that day ***")
            except Exception:
                pass

            try:
                ws_com = wb_com.Sheets(ws_name)
            except Exception as exc:
                msg = f"Sheet '{ws_name}' not found in workbook: {exc}"
                log.append(f"    ERROR: {msg}")
                result["tabs_refreshed"].append(
                    {"sheet": ws_name, "rows_written": 0, "error": msg}
                )
                continue

            tab_outcome: dict = {}
            if tab_cfg.get("tab_type") == "device_inventory":
                rows_written = refresh_device_inventory(
                    ws_com, portal_file, portal_sheet, portal_hdr_row,
                    wb_data_start, log,
                    cross_compat_map=tab_cfg.get("cross_compat_map")
                )
            elif tab_cfg.get("write_mode") == "native_copy":
                rows_written = refresh_tab_native_copy(
                    excel, ws_com, ws_name, portal_file,
                    portal_sheet, portal_hdr_row,
                    wb_hdr_row, wb_data_start,
                    log, today=today,
                    row_filter=tab_cfg.get("row_filter"),
                    post_formulas=tab_cfg.get("post_formulas"),
                    delete_flagged_rows=tab_cfg.get("delete_flagged_rows")
                )
            else:
                rows_written = refresh_tab(
                    ws_com, ws_name, portal_file,
                    portal_sheet, portal_hdr_row,
                    wb_hdr_row, wb_data_start,
                    log, today=today,
                    row_filter=tab_cfg.get("row_filter"),
                    post_formulas=tab_cfg.get("post_formulas"),
                    delete_flagged_rows=tab_cfg.get("delete_flagged_rows"),
                    supplemental_files=supplemental_files,
                    backfill_date_column=backfill_cfg.get("date_column"),
                    clear_on_genuine_empty=tab_cfg.get("clear_on_genuine_empty"),
                    outcome=tab_outcome
                )

            tab_result = {"sheet": ws_name, "rows_written": rows_written}
            if rows_written == 0 and tab_outcome.get("empty_ok"):
                # Healthy export with nothing to report (e.g. every House Brand PO
                # received): the tab was cleared on purpose - not stale.
                tab_result["empty_ok"] = True
            elif rows_written == 0:
                # The tab kept its previous contents (refresh_tab aborts before
                # clearing), but this run produced no fresh data — never let it
                # roll up as a success.
                tab_result["error"] = (f"0 rows matched in {portal_file.name} — tab left unchanged "
                                       f"(stale data). Re-export the source and re-run.")
                tab_result["stale"] = True
            result["tabs_refreshed"].append(tab_result)
            result["rows_written"] += rows_written
            log.append(f"    Done   : {rows_written:,} rows written.")

        # Re-enable calc, save
        try:
            excel.Calculation = -4105   # xlCalculationAutomatic
        except Exception:
            pass
        excel.ScreenUpdating = True
        import time as _time
        save_started = _time.time()
        if _save_with_retry(wb_com, log):
            saved_ok = True
            log.append("\n  Saved (Portal refresh complete).")
        else:
            result["error"] = "Save failed after retries — data written in-memory but NOT persisted to disk"

    except Exception as exc:
        result["error"] = f"Excel COM error: {exc}"
        log.append(f"  ERROR (Portal refresh): {exc}")
        log.append(traceback.format_exc())

    finally:
        if wb_com:
            restore_autosave(wb_com, autosave_was_on, log)
            try:
                wb_com.Close(SaveChanges=False)
            except Exception:
                pass
            wb_com = None
        # Guaranteed teardown: Quit, then force-kill the tracked pid if it lingers.
        _teardown_excel(excel, excel_pid, log)

    # Read-back: Save returning True is not proof the refreshed data reached disk.
    # A mismatch takes the existing NOT PERSISTED path, so the report shows STALE
    # and the watchdog re-runs it.
    if saved_ok and not result.get("error"):
        checks = [(t["sheet"], data_starts[t["sheet"]], t.get("rows_written", 0))
                  for t in result["tabs_refreshed"]
                  if t.get("rows_written", 0) > 0 and t["sheet"] in data_starts]
        problem = verify_saved_tabs(workbook_path, checks, save_started, log)
        if problem:
            result["error"] = ("Read-back check failed - refreshed data NOT persisted "
                               "to disk: " + problem)
            log.append(f"  ERROR (Portal refresh): {result['error']}")

    return result
