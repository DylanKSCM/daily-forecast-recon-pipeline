# ============================================================
#  Daily Recon Scheduler Setup
#  Run this ONCE to register the Task Scheduler job.
#
#  This is the sole/primary scheduler — the Claude-app scheduled task
#  "daily-recon-portal-refresh" is a secondary layer (verification agents +
#  messaging), not the data-refresh authority.
#
#  Triggers every 2 hours, 11:00 through 17:00 (user-set 2026-08-06).
#
#  NOTE (2026-08-06): this header previously CLAIMED a 09:00-17:00 every-2-hours
#  schedule, but the code below only ever built a single trigger from a singular
#  $RunTime — $RunTimes (plural) never existed, so the retry design described
#  here was never actually implemented. It is now.
#
#  Why staggered retries instead of one "late enough" time: Portal exports do not
#  land as a batch, they trickle in across the whole day, and the spread varies
#  wildly day to day. Measured landing times (file CreationTime — NOT
#  LastWriteTime, which the sync client rewrites in bulk on re-sync and will lie to you):
#    08-03  sales 10:41, inventory 10:43, aged 10:43            <- all done by ~10:45
#    08-05  aged/activations 09:22, activations Last30 10:31,
#           Open POs 12:32, 30 Day Sales 14:18, inventory 15:26    <- dragged to 15:26
#  A single 11:00 fire caught everything on 08-03 but missed Open POs, 30 Day Sales
#  AND inventory on 08-05. Rather than guess, the pipeline now retries through the day
#  until the downloads are actually there. Same-day re-runs refresh IN PLACE
#  (never re-copy the template), so extra fires are safe and each one tops up
#  whichever tabs were still stale. Firing early is safe, just unproductive:
#  refresh_tab() aborts BEFORE clearing when a source yields 0 rows, so the tab
#  keeps its previous data and the run reports STALE rather than a false success.
#
#  Edit $RunTimes below to change.
#
#  To remove the scheduled task later:
#    Unregister-ScheduledTask -TaskName "Daily Recon" -Confirm:$false
# ============================================================

$TaskName   = "Daily Recon"
$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Definition   # scheduler\
$RepoRoot   = Split-Path -Parent $ScriptDir                            # repo root
$Script     = Join-Path $RepoRoot "pipeline\run_daily_refresh.py"
$Python     = (Get-Command python -ErrorAction SilentlyContinue).Source   # set a full path here if needed
# 24-hour format. Kept >= 2h apart so a still-running pass (ExecutionTimeLimit
# 1h45m) is never overlapped by the next fire.
$RunTimes   = @("11:00", "13:00", "15:00", "17:00")

# Verify python + the updater script exist before registering
if (-not $Python -or -not (Test-Path $Python)) { Write-Error "Python not found: $Python"; exit 1 }
if (-not (Test-Path $Script)) { Write-Error "Updater script not found: $Script"; exit 1 }

# Launch python DIRECTLY — NOT via run_daily_refresh.bat / cmd. The batch/cmd
# wrapper was the source of a repeating failure: scheduled runs zombied
# (LastTaskResult 3221225786), leaving a headless EXCEL.EXE holding workbook
# locks and today's files stale (observed 07-21, 07-27, 07-28, 07-29). The
# identical pipeline launched directly as a detached python process (the manual
# "update now" path) has never once hung. The script writes its own summary +
# ALERT files, so no stdout redirection is needed.
$Action = New-ScheduledTaskAction `
    -Execute $Python `
    -Argument "`"$Script`"" `
    -WorkingDirectory $RepoRoot

# One DAILY trigger per entry in $RunTimes (see header for why staggered).
# Same-day re-runs (a later trigger, or a manual "update now") refresh IN PLACE
# — never re-copy the template — so extra runs are always safe.
$Trigger = @($RunTimes | ForEach-Object { New-ScheduledTaskTrigger -Daily -At $_ })

# New-ScheduledTaskTrigger -At stores a fixed UTC time, which moved every pass an
# hour early when the clocks changed on 2026-11-01. Keep local clock time instead.
$Trigger | ForEach-Object { $_.StartBoundary = ([datetime]$_.StartBoundary).ToString('yyyy-MM-ddTHH:mm:ss') }

# Run as the current user, only when logged on
$Principal = New-ScheduledTaskPrincipal `
    -UserId $env:USERNAME `
    -LogonType Interactive `
    -RunLevel Limited

# ExecutionTimeLimit 1h45m, NOT 1h: full runs legitimately take over an hour and
# were being terminated at the old 1-hour cap (LastTaskResult 3221225786 /
# 0xC000013A on 2026-07-22 and 2026-07-28). A killed run is genuinely harmful —
# it can leave a tab CLEARED-but-unwritten and strands a headless EXCEL.EXE
# holding file locks. 1h45m still lands safely inside the 2-hour trigger gap.
# MultipleInstances IgnoreNew means a still-running pass is never doubled up on.
#
# AllowStartIfOnBatteries / DontStopIfGoingOnBatteries (added 2026-08-06):
# New-ScheduledTaskSettingsSet defaults BOTH battery guards to true, which had
# been silently registered on this task. On a laptop that means an unplugged
# machine skips the run entirely, and — far worse — StopIfGoingOnBatteries KILLS
# a run mid-write if it drops to battery. That is the same harmful outcome as the
# old 1-hour ExecutionTimeLimit: a tab left CLEARED-but-unwritten plus a headless
# EXCEL.EXE holding locks. Never let this pipeline be stopped mid-write.
$Settings = New-ScheduledTaskSettingsSet `
    -ExecutionTimeLimit (New-TimeSpan -Hours 1 -Minutes 45) `
    -MultipleInstances IgnoreNew `
    -StartWhenAvailable `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -WakeToRun:$false

# Remove existing task with same name if present
$existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if ($existing) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Removed existing task: $TaskName"
}

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $Action `
    -Trigger $Trigger `
    -Principal $Principal `
    -Settings $Settings `
    -Description "Daily forecasting recon update (House Brand, Accessory, Device)"

Write-Host ""
Write-Host "Scheduled task registered: '$TaskName'"
Write-Host "  Runs  : Daily at $($RunTimes -join ', ')"
Write-Host "  Script: $Script"
# ($LogFile was never defined — this printed an empty path until 2026-08-06.
#  The pipeline writes its own summary/ALERT files instead.)
Write-Host "  Output: $(Join-Path $RepoRoot 'summaries')"
Write-Host ""
Write-Host "To run it right now:"
Write-Host "  Start-ScheduledTask -TaskName '$TaskName'"
Write-Host ""
Write-Host "To view in Task Scheduler UI: taskschd.msc"
