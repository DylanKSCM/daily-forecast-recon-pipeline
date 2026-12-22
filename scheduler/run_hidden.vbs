' Generic hidden launcher: run_hidden.vbs <script.py> [arg ...]
' <script.py> is relative to the repo root, e.g. pipeline\self_heal\watchdog.py
'
' Same purpose as run_daily_refresh_hidden.vbs, but takes the target script as an
' argument so any scheduled Python step can use it.
'
' WHY: a Task Scheduler action that executes python.exe directly under
' LogonType=InteractiveToken puts a real console window on the logged-in user's
' desktop. Closing that window sends CTRL_CLOSE_EVENT and the process exits
' 0xC000013A. Proven on 2026-09-09: the recon task, moved to a hidden launcher,
' completed a full 72-minute pass, while the watchdog task registered the same
' morning with a DIRECT python action was killed at 15:30 with 3221225786 after
' 4 of 6 reports. Same machine, same hours, only the window differed.
'
' WshShell.Run's third argument (0) hides the window; bWaitOnReturn=True passes
' the child's exit code back to Task Scheduler.

Option Explicit

Dim sh, fso, here, root, py, target, logDir, logFile, args, i, cmd, rc

If WScript.Arguments.Count < 1 Then
  WScript.Echo "usage: run_hidden.vbs <script.py> [args]"
  WScript.Quit 2
End If

Set sh  = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

here    = fso.GetParentFolderName(WScript.ScriptFullName)   ' scheduler\
root    = fso.GetParentFolderName(here)                      ' repo root
py      = "python.exe"   ' interpreter on PATH; set a full path here if needed
target  = fso.BuildPath(root, WScript.Arguments(0))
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
logFile = fso.BuildPath(logDir, fso.GetBaseName(WScript.Arguments(0)) & "_scheduled_" & stamp & ".log")
Dim ptr
Set ptr = fso.CreateTextFile(fso.BuildPath(logDir, fso.GetBaseName(WScript.Arguments(0)) & "_latest.txt"), True)
ptr.WriteLine logFile
ptr.Close

args = ""
For i = 1 To WScript.Arguments.Count - 1
  args = args & " " & WScript.Arguments(i)
Next

' -u so the log fills in live instead of only at exit.
cmd = "cmd /c """"" & py & """ -u """ & target & """" & args & _
      " >> """ & logFile & """ 2>&1"""

rc = sh.Run(cmd, 0, True)
WScript.Quit rc
