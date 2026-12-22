' Builds MAWB Tools.xlsm: macro module + Workbook_Open that installs the MAWB
' toolbar fallback / Ctrl+Shift+M shortcut when the ribbon tab is unavailable.
Option Explicit

Dim ROOT, OUTDIR, xl, wb, fso, logf, f, twCode

ROOT = "\\Mac\Home\Desktop\VBA MAWB\"
OUTDIR = ROOT & "tools\build\"

Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(OUTDIR) Then fso.CreateFolder OUTDIR
Set logf = fso.OpenTextFile(OUTDIR & "build_xlsm.log", 2, True)
logf.WriteLine "start " & Now

On Error Resume Next
CreateObject("WScript.Shell").Run "taskkill /f /im excel.exe", 0, True
WScript.Sleep 2000
On Error GoTo 0

Set f = fso.OpenTextFile(OUTDIR & "thisworkbook.txt", 1)
twCode = f.ReadAll
f.Close

Set xl = CreateObject("Excel.Application")
xl.DisplayAlerts = False
xl.Visible = False
xl.ScreenUpdating = False

Set wb = xl.Workbooks.Add
wb.VBProject.VBComponents.Import ROOT & "CAINIAO_PrintableMAWB.bas"
logf.WriteLine "import err=" & Err.Number & " " & Err.Description
Err.Clear

wb.VBProject.VBComponents("ThisWorkbook").CodeModule.AddFromString twCode
logf.WriteLine "thisworkbook err=" & Err.Number & " " & Err.Description
Err.Clear

wb.Worksheets(1).Name = "MAWB"
wb.Worksheets(1).Range("A1").Value = "MAWB Generator"
wb.Worksheets(1).Range("A2").Value = "1) open the flight plan  2) click the row to print  3) MAWB tab > Generate MAWB + PDF  (or Ctrl+Shift+M)"
wb.Worksheets(1).Columns(1).ColumnWidth = 110

wb.SaveAs OUTDIR & "MAWB Tools.xlsm", 52
logf.WriteLine "save err=" & Err.Number & " " & Err.Description
Err.Clear

wb.Close False
xl.Quit
Set xl = Nothing

If fso.FileExists(OUTDIR & "MAWB Tools.xlsm") Then
    logf.WriteLine "OK size=" & fso.GetFile(OUTDIR & "MAWB Tools.xlsm").Size
Else
    logf.WriteLine "FAILED"
End If
logf.WriteLine "done " & Now
logf.Close
