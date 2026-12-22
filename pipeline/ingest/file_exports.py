r"""
file_exports.py -- File portal exports into Filed Exports\<YYYY>\<Mon>\<MM-DD>
by their INTERNAL "Date:" header, never by a filesystem timestamp.

Why the internal header: the sync client rewrites LastWriteTime in bulk on re-sync, and
CreationTime survives an in-place replacement via NTFS tunneling. Both lie. The
"Date:" cell in the first ~12 rows of the first sheet is the only true stamp.

Purpose: Portal keeps auto-generating reports after logout (the ~11:00 PM batch).
Those are the real end-of-day snapshot for the PRIOR day. This files them into
that prior day's folder without destroying the earlier export the day's
workbooks were actually built from.

Default is DRY RUN. Pass --apply to move files.

  python pipeline/ingest/file_exports.py "<downloads folder>"
  python pipeline/ingest/file_exports.py "<downloads folder>" --apply
"""
import argparse, datetime as dt, re, shutil, sys
from pathlib import Path

_REPO_ROOT = Path(__file__).resolve().parents[2]   # so `pipeline` imports work when run as a script
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))
from pipeline import paths
BASE = paths.folder("portal_filed_exports")                  # config-driven (recon_config.json)
LOG  = paths.REPO / "logs" / "portal_filing.log"
DATE_RE = re.compile(r"Date:\s*(\d{1,2}-[A-Za-z]{3}-\d{4}\s+\d{1,2}:\d{2}\s*[AP]M)", re.I)


def header_date(path: Path):
    """Return the export's internal 'Date:' datetime, or None."""
    if path.suffix.lower() != ".xlsx":
        return None
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        ws = wb.worksheets[0]
        for row in ws.iter_rows(max_row=12, values_only=True):
            for cell in row:
                if cell is None:
                    continue
                m = DATE_RE.search(str(cell))
                if m:
                    wb.close()
                    return dt.datetime.strptime(m.group(1).upper().replace("  ", " "),
                                                "%d-%b-%Y %I:%M %p")
        wb.close()
    except Exception as e:
        print(f"    ! could not read header: {e}")
    return None


def target_dir(when: dt.datetime) -> Path:
    return BASE / f"{when.year}" / when.strftime("%b") / when.strftime("%m-%d")


def log(msg: str):
    LOG.parent.mkdir(parents=True, exist_ok=True)
    with LOG.open("a", encoding="utf-8") as fh:
        fh.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {msg}\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("source", help="folder holding the freshly downloaded portal exports")
    ap.add_argument("--apply", action="store_true", help="actually move files (default: dry run)")
    args = ap.parse_args()

    src = Path(args.source)
    if not src.is_dir():
        sys.exit(f"source folder not found: {src}")

    files = sorted(p for p in src.iterdir() if p.suffix.lower() in (".xlsx", ".csv") and p.is_file())
    if not files:
        sys.exit(f"no .xlsx/.csv files in {src}")

    mode = "APPLY" if args.apply else "DRY RUN"
    print(f"=== Portal export filing [{mode}] === {len(files)} candidate file(s) in {src}\n")
    filed = skipped = parked = archived = 0

    for f in files:
        stamp = header_date(f)
        print(f"  {f.name}")
        if stamp is None:
            print("    -> SKIP: no internal 'Date:' header (cannot date it safely)\n")
            skipped += 1
            continue

        dest_dir = target_dir(stamp)
        dest = dest_dir / f.name
        print(f"    header : {stamp:%d-%b-%Y %I:%M %p}")
        print(f"    target : {dest_dir}")

        if dest.exists():
            existing = header_date(dest)
            if existing is None:
                print("    -> PARK: existing file has no readable header; refusing to judge\n")
                parked += 1
                continue
            if existing == stamp:
                print(f"    -> SKIP: already filed (same header {existing:%I:%M %p})\n")
                skipped += 1
                continue
            if existing > stamp:
                side = dest_dir / f"{f.stem}__{stamp:%H%M}{f.suffix}"
                print(f"    -> PARK: on-disk copy is NEWER ({existing:%I:%M %p}); "
                      f"incoming parked as {side.name}\n")
                if args.apply:
                    shutil.move(str(f), str(side))
                    log(f"PARK  {f.name} -> {side}")
                parked += 1
                continue
            # incoming is newer: retire the older copy under its own header time
            retired = dest_dir / f"{dest.stem}__{existing:%H%M}{dest.suffix}"
            print(f"    -> ARCHIVE existing {existing:%I:%M %p} copy as {retired.name}")
            if args.apply:
                if retired.exists():
                    retired.unlink()
                shutil.move(str(dest), str(retired))
                log(f"ARCHIVE {dest.name} -> {retired.name}")
            archived += 1

        print(f"    -> FILE as canonical {dest.name}\n")
        if args.apply:
            dest_dir.mkdir(parents=True, exist_ok=True)
            shutil.move(str(f), str(dest))
            log(f"FILE  {f.name} -> {dest}")
        filed += 1

    print(f"--- {mode}: {filed} filed, {archived} archived, {parked} parked, {skipped} skipped")
    if not args.apply:
        print("--- nothing was moved. Re-run with --apply to commit.")


if __name__ == "__main__":
    main()
