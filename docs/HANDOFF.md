# Engineering handoff: the Activations tab and Excel COM pitfalls

> Sanitized copy of an internal handoff written when the pipeline first went live
> (July 2026). Row counts, file paths and people are removed; the engineering
> findings are kept because they still drive how `pipeline/refresh/refresh_tabs.py` works.

**Status:** complete. All nine tabs across the three workbook families were
production-ready and verified, including the Activations tab, which was the hard one.

## What was verified

| Workbook family      | Tab                           | Status |
|----------------------|-------------------------------|--------|
| House Brand          | Open POs, 30 Day Sales, Inventory On Hand | Clean  |
| Accessory            | Open POs, 30 Day Sales, Inventory On Hand | Clean  |
| Device               | Aged Inventory   | Clean  |
| Device               | In transit POs                | Clean  |
| Device               | Activations (Last 30 days)  | Clean  |

Main files: `pipeline/run_daily_refresh.py` (orchestrator), `pipeline/refresh/refresh_tabs.py` (the portal
refresh engine), `config/recon_config.json` (per-report config).

## How the Activations result was proven

The standard `refresh_tab()` array-write path, with the AutoFilterMode fix below and
without any row-deletion step, produces correct output. It was checked four ways:

- **Independent recount.** The expected row count was recomputed straight from the
  raw portal export with openpyxl (filters: IMEI1 not blank, Product Name in the four
  activation types). That also explained an earlier mismatch between two counts: they
  came from exports pulled at different times of day, and the portal regenerates the
  export through the day.
- **Ground truth.** The Director did the manual process by hand (filter, then paste
  into a blank workbook). The pipeline's output matched it exactly: same rows, same
  columns, same order, zero mismatched cells.
- **Positional check.** Every written cell compared to the filtered source: zero
  mismatches. Twenty random rows keyed back to the source by invoice number matched on
  every field. No IMEI columns in the destination. Rows below the data swept empty a
  long way down, so no stale data remained.
- **Defensive filter.** The `Sold On` <= 30 days filter was confirmed to be a no-op on
  a correctly bounded export, and was left in as cheap insurance.

## The process being automated

1. Open the Activations (Last 30 Days) export from the portal.
2. Filter IMEI1 to non-blank.
3. Filter Product Name to `Add a Line Activation`, `Device Upgrade`, `New Activation`,
   `Ported Activation`.
4. Paste the result into a blank workbook.
5. Delete the IMEI1 and IMEI2 columns.
6. Paste the cleaned data into the Device workbook's "Activations (Last 30 days)"
   tab, after clearing what was there.

The Director said explicitly **not** to add a "Delete Data" cleanup step. It had not
been asked for and it was causing problems.

## Root cause: an AutoFilter silently blocks ClearContents

The destination sheet carries a **pre-existing AutoFilter** in the template
(`ws.AutoFilterMode == True`). Under COM automation (`win32com`, `DispatchEx`,
invisible), that **silently blocks `Range.ClearContents()`**: the call returns no
error and does nothing. Verified directly: write a value, call ClearContents, read the
cell back, unchanged. This caused hours of "extra stale rows past the written count"
symptoms that were first misdiagnosed as COM array-write corruption.

Fix, in `refresh_tab()`, right before the clear:

```python
if ws_com.AutoFilterMode:
    ws_com.AutoFilterMode = False
```

## Confirmed broken in headless Excel; do not use

- **`Range.AutoFilter()`** throws a COM exception on any range, even a blank sheet in a
  fresh workbook. Not a protection issue; it simply fails under `DispatchEx` with
  `Visible=False`.
- **`Range.Sort()`** runs without error and **does not reorder** anything.

Both were tried as ways to filter inside Excel (mirroring the manual process). Both are
dead ends, which is why all filtering happens in Python (`_build_active_filters` and
`_row_passes`).

## Removed: `delete_flagged_rows`

An earlier config auto-deleted rows that a template formula flagged as "Delete Data".
The delete loop kept finding the same few rows without reducing the count (possibly
`Application.Calculate()` not forcing a fresh recalculation before each rescan). It was
not asked for and was removed.

## Dead code kept on purpose

`refresh_tab_native_copy()` and `_apply_post_write_steps()` are an alternate write path
(native Copy/PasteSpecial through a staging workbook) built during the investigation.
They are **not wired up**: no config sets `write_mode: "native_copy"`. The row copy
worked, but deletion-based filtering was slow and inconsistent. Safe to delete once you
confirm nothing references `write_mode`.

## Lesson: verify by field, not by aggregate

During the investigation, "0 invalid Product Names" and "row count matches" both passed
while the data was still wrong: one row's invoice number was paired with another row's
Product Name. Both values were individually valid, so the aggregate checks missed it.
Spot-check about 20 rows by invoice number against the raw source before trusting a
refresh.

## Stable context

- The main export tree is `Portal Export Folder\{YYYY}\{Mon}\{MM-DD}\`. When it is missing,
  the pipeline falls back to `Portal Export Folder\Filed Exports\...`. That is expected.
- Several report types need `ALL STORES*.xlsx` in their file pattern (Aged
  Serialized, Purchase Order, Sales By Product), because the plain-named export is either
  missing stores or a different scope (a same-day counter, not 30-day rolling).
- House Brand = Vendor E only, on all three tabs. Accessory = every other vendor, but
  only on the pending-PO tab; its 30 Day Sales and Inventory On Hand tabs deliberately include
  Vendor E too (no vendor split on inventory or sales, only on POs).
