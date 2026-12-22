' Saves the MAWB tools workbook as a global Excel add-in (.xlam).
Option Explicit

Dim ROOT, OUTDIR, xl, wb, fso, logf, dst

ROOT = "\\Mac\Home\Desktop\VBA MAWB\"
OUTDIR = ROOT & "tools\build\"
dst = OUTDIR & "MBuild.xlam"

Set fso = CreateObject("Scripting.FileSystemObject")
Set logf = fso.OpenTextFile(OUTDIR & "build_xlam2.log", 2, True)
logf.WriteLine "start " & Now

On Error Resume Next
CreateObject("WScript.Shell").Run "taskkill /f /im excel.exe", 0, True
WScript.Sleep 3000
On Error GoTo 0

If fso.FileExists(dst) Then fso.DeleteFile dst, True

Set xl = CreateObject("Excel.Application")
xl.DisplayAlerts = False
xl.Visible = False
xl.ScreenUpdating = False
xl.AutomationSecurity = 1

Set wb = xl.Workbooks.Open("C:\MAWB\MAWB Tools.xlsm", 0, True)
logf.WriteLine "open err=" & Err.Number & " " & Err.Description
Err.Clear

wb.SaveAs dst, 55
logf.WriteLine "saveas err=" & Err.Number & " " & Err.Description
Err.Clear

wb.Close False
xl.Quit
Set xl = Nothing

If fso.FileExists(dst) Then
    logf.WriteLine "OK size=" & fso.GetFile(dst).Size
Else
    logf.WriteLine "FAILED"
End If
logf.WriteLine "done " & Now
logf.Close
