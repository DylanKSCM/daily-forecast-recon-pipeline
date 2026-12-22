# Daily Forecast Recon Pipeline

**Turns a daily manual copy-and-paste routine across eight forecasting workbooks into an unattended, self-checking job that runs four times a day and flags stale data instead of passing it off as current.**

**Time saved:** the daily refresh went from about 2 hours of manual copy-and-paste to about 10 minutes of review.

---

## The problem

A multi-store wireless retailer orders devices and accessories every day from forecasting workbooks: one per device tier and one per accessory vendor. Each workbook depends on five reports exported from the carrier's dealer portal: inventory on hand, aged inventory stock, open purchase orders, 30-day sales and activations. Those exports land at unpredictable times through the day. Refreshing the tabs by hand meant filtering each export, deleting columns, pasting into the right tab and clearing what was there before. It was slow and easy to get subtly wrong, and a stale tab looks exactly like a fresh one. When it went wrong, stores ordered from yesterday's numbers and nobody noticed.

## What it does

- **Files the portal exports** by the timestamp printed inside each file, not the file's modified time, which cloud sync rewrites.
- **Refreshes every data tab** in every forecasting workbook. Source columns are matched to the tab by header name, and the same row filters the buyers used by hand are applied (activation types only, open POs only, the last 30 days only).
- **Refuses to report a stale refresh as a success.** If an export is missing, empty or from the wrong day, the tab keeps its previous data and the run is marked STALE, with an alert file explaining why.
- **Heals itself.** A watchdog reruns only the reports that are not yet done for the day, so a pass that was killed or ran too early is finished by the next trigger.
- **Checks the ordering logic, not just the data.** After each refresh it looks for faults that produce a quiet zero rather than an error: category names that don't match between sheets, selling products with no vendor SKU, device prices that no longer match the portal's cost, and in-transit totals keyed the wrong way.
- **Produces decision outputs:** transfer suggestions (overstock to stores that are out of stock and still selling), a stockout tab, a house-brand distribution-gap analysis with a bulk-order upload file, an all-tiers device summary and a one-page HTML ordering dashboard.

## Architecture

```
Dealer portal exports (.xlsx, land through the day)
        |
        v
pipeline/ingest/file_exports.py ......... file each export by its internal "Date:" banner
        |
        v
pipeline/run_daily_refresh.py ........... for each report in config/recon_config.json:
   |   copy yesterday's workbook (or refresh today's in place)
   |   refresh/refresh_tabs.py .......... header-mapped ETL + row filters -> Excel via COM
   |   stale guard ...................... 0 rows / missing export => STALE, never "success"
   |   outputs/stockout_tab.py, outputs/promo_prices.py, in-transit check
   v
post-pass outputs and checks
   |   outputs/transfers_and_dashboard .. transfers ("Rebalance" sheet) + HTML dashboard
   |   outputs/house_brand_gap_analysis . house-brand distribution gaps (+ order file)
   |   outputs/device_summary ........... all-tiers device Summary, built from copies
   |   checks/check_order_logic ......... order-logic health check (read-only)
   |   checks/check_device_prices ....... Summary FRP vs portal cost, alerts on change only
   v
summaries/  latest_status.txt, ALERT_<date>.txt, recon_summary_<date>.txt

Scheduler: Task Scheduler (4 runs a day) -> windows-task-runner -> pipeline/run_daily_refresh.py
           pipeline/self_heal/watchdog.py + run_state.py heal whatever a pass left undone
```

## Tech stack

- **Python 3** with openpyxl (streaming reads of the exports), pywin32 (Excel COM for .xlsb workbooks) and pyxlsb (fast read-only checks)
- **Excel desktop** automated headless, with process tracking so a crashed run never leaves a zombie Excel holding file locks
- **Windows Task Scheduler** and PowerShell for scheduled, self-healing runs, started through [windows-task-runner](https://github.com/DylanKSCM/windows-task-runner) so there is no console window to close by accident
- **JSON config** for every report, tab, filter and folder, so no paths or business rules are hardcoded
- **HTML/CSS** single-file dashboard

## Screenshots

All screenshots are generated from the synthetic sample data in this repo.

**Ordering dashboard:** transfer suggestions, stockout hotlist and dead stock by district.

![Ordering dashboard](docs/screenshots/ordering_dashboard.png)

**Stale guard:** one export has not landed yet, so the run reports STALE instead of success.

![Stale guard summary](docs/screenshots/stale_guard_summary.png)

**Demo run:** every check catching the fault planted in the sample data.

![Demo run](docs/screenshots/demo_run.png)

## How to run with the sample data

Needs Python 3.10+. Runs on Windows, macOS or Linux. No Excel or portal access is needed.

```bash
pip install openpyxl
python demo/run_demo.py                    # one export "late": shows the stale guard
python demo/run_demo.py --with-inventory   # every export present: all green
```

The demo builds a throwaway `workspace/` from `sample_data/*.csv` (10 fake stores, made-up models, SKUs, vendors and prices), then calls the production functions directly. It writes:

- `demo_output/Acc Ordering Daily Dashboard.html`: open it in a browser
- `demo_output/<report>/<tab>.csv`: each refreshed tab after mapping and filtering
- `demo_output/rebalance_transfers.csv`, `house_brand_gaps.csv`, `house_brand_misseeds.csv`
- `summaries/recon_summary_<date>.txt`, `latest_status.txt`, and `ALERT_<date>.txt` when something is stale

To regenerate the sample data: `python sample_data/generate_sample_data.py` (seeded, so the output is identical every time).

### Scheduling it without a console window

`scheduler/setup_scheduler.ps1` registers a task that starts Python directly, which opens a console window. To avoid that, download [windows-task-runner](https://github.com/DylanKSCM/windows-task-runner) and set the task's action to:

| Field | Value |
|---|---|
| Program | `C:\path\to\pythonw.exe` |
| Arguments | `-I "C:\path\to\run_no_window.py" --no-tree-kill --log "logs\scheduled_run_{stamp}.log" --latest "logs\scheduled_run_latest.txt" -- "C:\path\to\python.exe" -u "pipeline\run_daily_refresh.py"` |
| Start in | the folder of this repo |

`--no-tree-kill` lets a refresh that runs past the task's time limit finish instead of being cut off while Excel is writing. The trade-off is that stopping the task does not stop the refresh.

### Shown but not runnable here

These parts need Windows, desktop Excel and the live portal exports and workbooks, so they are included to read but do not run from a fresh clone:

| Part | Why it needs the live environment |
|---|---|
| Writing tabs into the `.xlsb` workbooks (`pipeline/refresh/refresh_tabs.py`: `refresh_portal_data`, `refresh_tab`) | Excel COM automation |
| Stockouts tab, promo price write-back, Product Config cost sync | Excel COM on the real workbooks |
| All-tiers device master summary (`pipeline/outputs/device_summary.py`) | Reads the three real device workbooks and lays the sheet out in Excel |
| House-brand bulk-order file (`pipeline/outputs/house_brand_order_file.py`) | Reads ship-to IDs from the real workbook (the gap analysis it uses *does* run in the demo) |
| Scheduler, watchdog process checks, orphan-Excel sweep | Windows Task Scheduler and Windows process APIs |

`config/recon_config.json` is a synthetic example with the same structure as production. Point `base_dir` at a real workspace to use it live.

## Results and impact

- **Hands-off daily refresh:** runs up to four times a day; same-day reruns refresh in place, so a late export is picked up by the next pass with no one touching it.
- **Stale data can no longer pass as current:** every tab that misses fresh data is flagged by name, and the day's status is red until it is fixed.
- **Silent ordering faults are now visible.** The health checks were written after faults that had zeroed out orders for whole accessory categories, and left device prices weeks out of date, while every run still reported success.
- **Distribution gaps quantified:** the house-brand analysis found that roughly half of stores sold none of the line while minimum-stock rules kept seeding them. It flags that stock, and proposes capped orders for the stores that do sell the line.

## Repository layout

```
pipeline/                       the production code, grouped by task
  run_daily_refresh.py          entry point: runs every report, then the post-pass steps
  paths.py                      config-driven folder resolution
  ingest/file_exports.py        file portal exports by their internal timestamp
  refresh/refresh_tabs.py       ETL engine: header mapping, row filters, Excel COM writes
  self_heal/watchdog.py         reruns whatever a scheduled pass left unfinished
  self_heal/run_state.py        shared per-day completion state
  checks/check_order_logic.py   is the ordering maths still producing sane orders?
  checks/check_device_prices.py do device prices still match the portal cost?
  outputs/                      transfers_and_dashboard, stockout_tab, promo_prices,
                                device_summary, house_brand_gap_analysis, house_brand_order_file
config/                         recon_config.json, promo_prices.json (synthetic examples)
scheduler/                      Windows Task Scheduler setup and a double-click .bat
demo/                           run_demo.py: the end-to-end demo on synthetic data
sample_data/                    synthetic CSVs and their generator
assets/, docs/                  dashboard stylesheet, engineering handoff, screenshots
```

`docs/HANDOFF.md` records the hardest bug in the project: an AutoFilter left in a template silently blocked Excel's `ClearContents()` under automation, which looked like data corruption for hours. It also covers how the fix was proven cell by cell against a hand-built ground truth.

---

*Built by Dylan Krpan in a production retail environment; all data here is synthetic.*
