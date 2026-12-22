' Launch the daily recon with NO visible console window.
'
' WHY:
'   The scheduled task ran python.exe directly with LogonType=InteractiveToken,
'   which pops a real console window onto the logged-in user's desktop. Closing
'   that window sends CTRL_CLOSE_EVENT to the process, which exits with
'   0xC000013A (STATUS_CONTROL_C_EXIT) - exactly the code Task Scheduler kept
'   recording: 2026-08-25, 08-26, 09-08 (11:00 and 15:00) and 09-09. The runs
'   that completed were the ones nobody was at the desk for (09-02, and the
'   18:07 pass on 09-08). Confirmed 2026-09-09 with a diagnostic probe task, which
'   reported a visible console window under a task mirroring these
'   exact settings.
'
'   InteractiveToken is KEPT on purpose. The pipeline drives Excel through COM
'   and Excel needs a real desktop; moving the task to S4U / "run whether user
'   is logged on or not" would put it in session 0 and risks breaking that.
'   Hiding the window fixes the failure without touching what Excel needs.
'
'   WshShell.Run's third argument (0) hides the window. bWaitOnReturn=True so
'   the script's exit code is python's, which is what Task Scheduler records.
'
' Optional argument is passed through to the updater (a single report key).

Option Explicit

Dim sh, fso, here, root, py, updater, logDir, logFile, extra, cmd, rc

Set sh  = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

here    = fso.GetParentFolderName(WScript.ScriptFullName)   ' scheduler\
root    = fso.GetParentFolderName(here)                      ' repo root
py      = "python.exe"   ' interpreter on PATH; set a full path here if needed
updater = fso.BuildPath(root, "pipeline\run_daily_refresh.py")
logDir  = fso.BuildPath(root, "logs")
If Not fso.FolderExists(logDir) Then fso.CreateFolder logDir

' A NEW log file per run. One shared scheduled_run.log let a hung pass's
' orphaned cmd.exe keep an exclusive append handle on it, so every later launch
' failed to open the redirect and died with exit 1 and zero output (observed
' 2026-09-09: 15:00 pass hung, 17:00 pass died instantly). Unique names mean no
' two launches ever contend for the same handle. The newest path is written to
' a *_latest.txt pointer so it is easy to find.
Function Pad2(n)
  Pad2 = Right("0" & n, 2)
End Function
Dim stamp
stamp = Year(Now) & Pad2(Month(Now)) & Pad2(Day(Now)) & "_" & _
        Pad2(Hour(Now)) & Pad2(Minute(Now)) & Pad2(Second(Now))
logFile = fso.BuildPath(logDir, "scheduled_run_" & stamp & ".log")
Dim ptr
Set ptr = fso.CreateTextFile(fso.BuildPath(logDir, "scheduled_run_latest.txt"), True)
ptr.WriteLine logFile
ptr.Close

extra = ""
If WScript.Arguments.Count > 0 Then extra = " " & WScript.Arguments(0)

' Everything the run prints goes to the log instead of a window nobody should see.
' -u = unbuffered stdout. Without it Python block-buffers when redirected
' to a file, so scheduled_run.log stays 0 bytes until the run ends and you
' cannot watch progress live (seen 2026-09-09).
cmd = "cmd /c """"" & py & """ -u """ & updater & """" & extra & _
      " >> """ & logFile & """ 2>&1"""

rc = sh.Run(cmd, 0, True)    ' 0 = hidden window, True = wait and return exit code
WScript.Quit rc
