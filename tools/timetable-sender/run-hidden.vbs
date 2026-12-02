' Runs send-timetable.ps1 without showing a window (for Task Scheduler)
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
d = fso.GetParentFolderName(WScript.ScriptFullName)
sh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & d & "\send-timetable.ps1"" -Quiet", 0, False
