Attribute VB_Name = "CAINIAO_PrintableMAWB"
'Attribute VB_Name = "CAINIAO_PrintableMAWB"
'------------------------------------------------------------------------------
' CAINIAO Printable MAWB
'
' Builds the MAWB from the active flight-plan row:
'   223 AGL FORMAT.xlsx  -> fills the fields
'   MAWB xls files\*.xlsx
'   MAWB xls files\<MAWB>.pdf   (Excel data layer)
'   MAWB xls files\<MAWB>+001.pdf  (data layer over the pre-printed form)
'
' Requirements (all next to the flight-plan workbook):
'   223 AGL FORMAT.xlsx
'   HC HIN LISTING.xlsx            (one sheet per month: 202611, 202612...)
'   MAWBBASE_CNEE_Orange.pdf       (pre-printed form - the old PDFtk base)
'   tools\pdfstamp\stamp.js + pdf-lib.min.js
'   Node.js (C:\Program Files\nodejs\node.exe)
'
' The PDF overlay used to need PDFtk; it is now done by the bundled Node/pdf-lib
' helper, and PDFtk is only used as a fallback if it happens to be installed.
'
' Tip: set the MAWB_DEBUG_LOG environment variable to a file path to get a step
' by step log (and no pop-up messages) when something has to run unattended.
'------------------------------------------------------------------------------
Option Explicit

Public wbOrigin As Workbook
Public wbMAWB As Workbook
Public wsOrigin As Worksheet
Public wbHin As Workbook
Public wsHinData As Worksheet
Public Const MYC As Double = 5.17 'Apply for QR/20260427

'Flight-plan column indexes. They are resolved from the header row at run time,
'with the legacy letters (C, F, G, H, I, K, L, M, N, O, P, Q, R, S) as fallback.
Public ColMAWB As Long
Public ColDest As Long
Public ColFlight As Long
Public ColFlightDate As Long
Public ColPkgs As Long
Public ColGW As Long
Public ColCBM As Long
Public ColVOL As Long
Public ColShipper As Long
Public ColCnee As Long
Public ColNotify As Long
Public ColMarks As Long
Public ColCommodity As Long
Public ColSpecial As Long
Public ColHandling As Long

'The PDF stamping helper lives next to the flight-plan workbook.
Public Const TOOL_SUBFOLDER As String = "\tools\pdfstamp"

'Optional diagnostics: set the MAWB_DEBUG_LOG environment variable to a file path
'and every step is appended to that file (handy when Excel runs unattended).
Public DebugLogPath As String

'The ribbon object handed to MAWBOnRibbonLoad (kept for future invalidate calls).
Public gRibbonUI As Object

'Row picked from the flight plan when the macro is started from the tools workbook.
Public mTargetRow As Long



'Ribbon callbacks receive the ribbon control as an argument, so keep it
'Optional: the ribbon passes the control, while the toolbar / Ctrl+Shift+M /
'Application.Run call it with no arguments.
Public Sub CainiaoGeneratePrintableMAWB(Optional ByVal control As Object)

    Dim wbName As String
    Dim cellRow As Long
    Dim cellColumn As Long
    Dim filePath As String

    On Error GoTo Fail

    'Keep a log path that a troubleshooting session already set.
    If Environ$("MAWB_DEBUG_LOG") <> "" Then DebugLogPath = Environ$("MAWB_DEBUG_LOG")
    'Start a fresh trace file for this run.
    If DebugLogPath = "" Then
        On Error Resume Next
        Kill Environ$("USERPROFILE") & "\MAWB_debug.txt"
        On Error GoTo Fail
    End If
    Dbg "start"

    'Normally the macro runs while the flight plan is the active workbook. When it
    'is started from the MAWB tab of the tools workbook (or from the add-in) the
    'tools workbook is active instead, so look for the open flight plan and use
    'the row that was selected in its window.
    mTargetRow = 0
    If IsFlightPlanWorkbook(ActiveWorkbook) Then
        Set wbOrigin = ActiveWorkbook
        Set wsOrigin = wbOrigin.ActiveSheet
    ElseIf Not PickFlightPlanWorkbook() Then
        If DebugLogPath = "" Then
            MsgBox "Open the flight-plan workbook, click the row you want to print, and then run the macro again.", vbExclamation, "MAWB"
        End If
        Exit Sub
    End If

    'Set opened flight-plan xls into obj var.
    wbName = wbOrigin.Name
    Dbg "origin=" & wbOrigin.FullName & " sheet=" & wsOrigin.Name

    'The MAWB template must sit in the same folder as the flight plan.
    filePath = wbOrigin.Path & "\223 AGL FORMAT.xlsx"
    If Dir(filePath) = "" Then
        Err.Raise vbObjectError + 1, , "Cannot find the MAWB template:" & vbCrLf & filePath & vbCrLf & vbCrLf & _
                                    "Please put ""223 AGL FORMAT.xlsx"" in the same folder as the flight-plan workbook."
    End If

    'Open the workbook and set it to the wb object.
    Set wbMAWB = Workbooks.Open(filePath)
    Application.DisplayAlerts = False

    ' Set the author name of the workbook
    wbMAWB.BuiltinDocumentProperties("Author") = "Beta LAU"

    'Getting current cursor's Co-ordinate.
    Workbooks(wbName).Activate
    If mTargetRow > 0 Then
        cellRow = mTargetRow
    Else
        cellRow = ActiveCell.row
    End If
    cellColumn = ActiveCell.Column

    'Work out which column holds which field (the flight plan layout can change).
    Call ResolveColumns
    Dbg "cols mawb=" & ColMAWB & " dest=" & ColDest & " flight=" & ColFlight & " date=" & ColFlightDate & _
        " pkgs=" & ColPkgs & " gw=" & ColGW & " cbm=" & ColCBM & " vol=" & ColVOL & _
        " shpr=" & ColShipper & " cnee=" & ColCnee & " notify=" & ColNotify & " marks=" & ColMarks & _
        " commodity=" & ColCommodity & " special=" & ColSpecial & " handling=" & ColHandling

    'Main
    Dbg "ReadMAWB"
    Call ReadMAWB(cellRow, cellColumn)
    Dbg "ReadParty"
    Call ReadParty(cellRow, cellColumn)
    Dbg "AssignCarrierNameAddr"
    Call AssignCarrierNameAddr
    Dbg "IssuingCarrierInfo"
    Call IssuingCarrierInfo
    Dbg "FlightInfo"
    Call FlightInfo(cellRow, cellColumn)
    Dbg "CurrencySection"
    Call CurrencySection
    Dbg "HandlingInfo"
    Call HandlingInfo(cellRow, cellColumn)
    Dbg "PCSandRate"
    Call PCSandRate(cellRow, cellColumn)
    Dbg "LoadingInfoBlock"
    Call LoadingInfoBlock(cellRow, cellColumn)
    Dbg "Commodity"
    Call Commodity(cellRow, cellColumn)
    Dbg "OtherCharges"
    Call OtherCharges(cellRow, cellColumn)
    Dbg "TotalFreightAmount"
    Call TotalFreightAmount
    Dbg "Signature"
    Call Signature
    Dbg "GenLoading"
    Call GenLoading(cellRow, cellColumn)
    Dbg "SaveFile"
    Call SaveFile(cellRow, cellColumn)
    Dbg "SaveAsPDFMinimized"
    Call SaveAsPDFMinimized
    Dbg "StampMAWB"
    Call StampMAWB    'overlay the pre-printed form (no PDFtk needed)
    Dbg "finished"

Done:
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not wbMAWB Is Nothing Then wbMAWB.Close SaveChanges:=False
    If Not wbHin Is Nothing Then wbHin.Close SaveChanges:=False
    Set wbMAWB = Nothing
    Set wbHin = Nothing
    Set wsHinData = Nothing
    Set wbOrigin = Nothing
    Set wsOrigin = Nothing
    Exit Sub

Fail:
    Dbg "ERROR " & Err.Number & " " & Err.Description
    If DebugLogPath = "" Then
        MsgBox "MAWB generation stopped:" & vbCrLf & vbCrLf & Err.Description, vbExclamation
    End If
    Resume Done

End Sub


'Appends a timestamped line to the optional debug log (see DebugLogPath).
Public Sub Dbg(ByVal msg As String)
    Dim n As Integer
    Dim logFile As String
    'Keep a trace on disk so a failure can be diagnosed later. DebugLogPath is
    'only set for unattended runs (it also silences the pop-ups).
    logFile = DebugLogPath
    If logFile = "" Then logFile = Environ$("USERPROFILE") & "\MAWB_debug.txt"
    If logFile = "" Then Exit Sub
    On Error Resume Next
    n = FreeFile
    Open logFile For Append As #n
    Print #n, Format$(Now, "hh:nn:ss") & " " & msg
    Close #n
End Sub


'Shows a message, or only logs it while the optional debug log is active.
Public Sub Notify(ByVal msg As String)
    Dbg msg
    If DebugLogPath = "" Then MsgBox msg, vbExclamation
End Sub


'Ribbon helper: opens "MAWB xls files" next to the active flight plan.
Public Sub MAWBOpenOutputFolder(Optional ByVal control As Object)
    Dim outDir As String
    Dim shellApp As Object

    On Error GoTo Fail

    If ActiveWorkbook Is Nothing Then
        MsgBox "Open the flight-plan workbook first.", vbExclamation, "MAWB"
        Exit Sub
    End If
    If StrComp(ActiveWorkbook.Name, ThisWorkbook.Name, vbTextCompare) = 0 Then
        MsgBox "Open the flight-plan workbook first.", vbExclamation, "MAWB"
        Exit Sub
    End If
    If ActiveWorkbook.Path = "" Then
        MsgBox "Save the flight-plan workbook somewhere first, then run the MAWB again.", vbExclamation, "MAWB"
        Exit Sub
    End If

    outDir = ActiveWorkbook.Path & "\MAWB xls files"
    Set shellApp = CreateObject("Shell.Application")
    If Dir(outDir, vbDirectory) = "" Then
        MkDir outDir
        shellApp.Explore ActiveWorkbook.Path
    Else
        shellApp.Explore outDir
    End If
    Exit Sub

Fail:
    MsgBox "Cannot open the output folder:" & vbCrLf & ActiveWorkbook.Path & "\MAWB xls files" & _
           vbCrLf & vbCrLf & Err.Description, vbExclamation, "MAWB"
End Sub


'Ribbon callback: Excel calls this once when the add-in is loaded.
Public Sub MAWBOnRibbonLoad(ByVal ribbonUI As Object)
    Set gRibbonUI = ribbonUI
    'The tab is on screen now, so drop the fallback command bar if one was
    'created before the ribbon rendered (Excel shows no ribbon tab until a
    'workbook window exists).
    On Error Resume Next
    Application.CommandBars("MAWB").Delete
    Err.Clear
    Dbg "ribbon loaded"
End Sub


'Turns on the debug log at an explicit path (used for troubleshooting).
Public Sub MAWBSetDebugLog(ByVal logPath As String)
    DebugLogPath = logPath
End Sub


'Builds a "MAWB" command bar (shown in Excel's Add-Ins tab) so the macro is
'always one click away when the workbook's ribbon XML cannot be loaded.
Public Sub MAWBInstallToolbar()
    Dim cb As CommandBar
    Dim btn As CommandBarButton
    Dim row As Variant
    Dim tabLabel As String

    'The ribbon tab is already there - nothing to do. Asking for the label of a
    'ribbon id throws when that control is not on screen, so this is a reliable
    'test for "the custom UI really loaded".
    On Error Resume Next
    tabLabel = Application.CommandBars.GetLabelMso("TabMAWB")
    If Err.Number = 0 And Len(tabLabel) > 0 Then
        Dbg "ribbon tab present, toolbar skipped"
        Exit Sub
    End If
    Err.Clear

    On Error Resume Next
    Application.CommandBars("MAWB").Delete
    Err.Clear
    On Error GoTo Fail

    Set cb = Application.CommandBars.Add(Name:="MAWB", Position:=msoBarFloating, Temporary:=True)

    Set btn = cb.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = CP("751F 6210 20 4D 41 57 42 20 2B 20 50 44 46")   'Generate MAWB + PDF
    btn.OnAction = "CainiaoGeneratePrintableMAWB"
    btn.Style = msoButtonCaption
    btn.FaceId = 4
    btn.TooltipText = "Generate MAWB + PDF from the selected flight-plan row"

    Set btn = cb.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = CP("958B 555F 8F38 51FA 8CC7 6599 593E")            'open output folder
    btn.OnAction = "MAWBOpenOutputFolder"
    btn.Style = msoButtonCaption
    btn.FaceId = 23
    btn.TooltipText = "Open the MAWB xls files folder"

    Set btn = cb.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = CP("4F7F 7528 65B9 5F0F")                          'usage
    btn.OnAction = "MAWBShowHelp"
    btn.Style = msoButtonCaption
    btn.FaceId = 59
    btn.TooltipText = "How to use"

    cb.Visible = True
    Application.OnKey "+^m", "CainiaoGeneratePrintableMAWB"
    Exit Sub

Fail:
    Dbg "toolbar error " & Err.Number & " " & Err.Description
End Sub



'Diagnostic: True when Excel actually loaded the ribbon customisation.
Public Function MAWB_RibbonLoaded() As Boolean
    MAWB_RibbonLoaded = Not (gRibbonUI Is Nothing)
End Function


'True when this workbook can be used as the MAWB data source.
Private Function IsFlightPlanWorkbook(ByVal wb As Workbook) As Boolean
    If wb Is Nothing Then Exit Function
    If wb.IsAddin Then Exit Function
    If StrComp(wb.Name, ThisWorkbook.Name, vbTextCompare) = 0 Then Exit Function
    If StrComp(wb.Name, "PERSONAL.XLSB", vbTextCompare) = 0 Then Exit Function
    IsFlightPlanWorkbook = True
End Function


'Looks through the other open workbooks for one that holds a valid MAWB number on
'the row the user had selected, and makes it the data source.
Private Function PickFlightPlanWorkbook() As Boolean
    Dim wb As Workbook
    Dim savedBook As Workbook
    Dim savedWs As Worksheet
    Dim savedRow As Long
    Dim rowNum As Long

    PickFlightPlanWorkbook = False

    On Error Resume Next
    Set savedBook = ActiveWorkbook
    Set savedWs = ActiveSheet
    savedRow = ActiveCell.row
    On Error GoTo 0

    For Each wb In Application.Workbooks
        If IsFlightPlanWorkbook(wb) Then
            On Error Resume Next
            wb.Activate
            If Err.Number = 0 Then
                rowNum = ActiveCell.row
                If rowNum < 2 Then rowNum = 2
                If IsMAWBRow(ActiveSheet, rowNum) Then
                    Set wbOrigin = wb
                    Set wsOrigin = ActiveSheet
                    mTargetRow = rowNum
                    PickFlightPlanWorkbook = True
                    On Error GoTo 0
                    Exit Function
                End If
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next wb

    'Nothing suitable: put the focus back where the user left it.
    On Error Resume Next
    If Not savedBook Is Nothing Then savedBook.Activate
    On Error GoTo 0
End Function


'Cheap sanity check: the MAWB number column of that row must hold xxx-xxxxxxxx.
Private Function IsMAWBRow(ByVal ws As Worksheet, ByVal rowNum As Long) As Boolean
    Dim raw As String
    Dim savedWs As Worksheet
    Dim ok As Boolean

    Set savedWs = wsOrigin

    On Error Resume Next
    Set wsOrigin = ws
    Call ResolveColumns
    raw = CStr(ws.Cells(rowNum, ColMAWB).Value)
    On Error GoTo 0

    Set wsOrigin = savedWs

    raw = Replace(raw, "-", "")
    raw = Replace(raw, " ", "")
    ok = (Len(raw) = 11 And IsNumeric(raw))
    IsMAWBRow = ok
End Function



'Ribbon helper: the three-step usage note (ASCII-only source, Chinese via CP).
Public Sub MAWBShowHelp(Optional ByVal control As Object)
    Dim msg As String

    msg = CP("4D 41 57 42 20 7522 751F 5668")
    msg = msg & vbCrLf & ""
    msg = msg & vbCrLf & CP("31 2E 20 958B 555F 822A 73ED 8A08 5283 8868 FF08 2E 78 6C 73 78 FF09")
    msg = msg & vbCrLf & CP("32 2E 20 7528 6E38 6A19 9EDE 5728 8981 5217 5370 7684 90A3 4E00 5217")
    msg = msg & vbCrLf & CP("33 2E 20 6309 300C 751F 6210 20 4D 41 57 42 20 2B 20 50 44 46 300D")
    msg = msg & vbCrLf & ""
    msg = msg & vbCrLf & CP("6210 54C1 6703 653E 5728 822A 73ED 8A08 5283 8868 65C1 7684 20 4D 41 57 42 20 78 6C 73 20 66 69 6C 65 73 5C")
    msg = msg & vbCrLf & CP("20 20 20 3C 4D 41 57 42 3E 20 4D 41 57 42 2E 78 6C 73 78 20 20 20 FF08 45 78 63 65 6C 20 6A94 FF09")
    msg = msg & vbCrLf & CP("20 20 20 3C 4D 41 57 42 3E 2B 30 30 31 2E 70 64 66 20 20 20 20 20 FF08 5DF2 758A 5370 6A58 8272 5E95 7A3F FF09")
    msg = msg & vbCrLf & ""
    msg = msg & vbCrLf & CP("540C 4E00 8CC7 6599 593E 9700 6709 FF1A 32 32 33 20 41 47 4C 20 46 4F 52 4D 41 54 2E 78 6C 73 78 3001 48 43 20 48 49 4E 20 4C 49 53 54 49 4E 47 2E 78 6C 73 78 3001")
    msg = msg & vbCrLf & CP("4D 41 57 42 42 41 53 45 5F 43 4E 45 45 5F 4F 72 61 6E 67 65 2E 70 64 66 3001 74 6F 6F 6C 73 5C 70 64 66 73 74 61 6D 70 5C")
    msg = msg & vbCrLf & ""
    msg = msg & vbCrLf & CP("50 44 46 20 758A 5370 4F7F 7528 5167 5EFA 20 4E 6F 64 65 2E 6A 73 20 2B 20 70 64 66 2D 6C 69 62 FF0C 4E0D 5FC5 5B89 88DD 20 50 44 46 74 6B 3002")
    MsgBox msg, vbInformation, "MAWB"
End Sub


    
    
Sub ReadMAWB(cellRow, cellColumn)

    'Read MAWB#
    Dim MAWBnum As String
    
    MAWBnum = CStr(wsOrigin.Cells(cellRow, ColMAWB).Value)
    
    'Remove "-"
    MAWBnum = Replace(MAWBnum, "-", "")
    
    'Remove "Space"
    MAWBnum = Replace(MAWBnum, " ", "")
        
    'Checking MAWB#.
        'Checking the whole MAWB length
        If Len(MAWBnum) <> 11 Then
            Err.Raise vbObjectError + 2, , _
                "Invalid MAWB# """ & MAWBnum & """ in row " & cellRow & " (column " & ColMAWB & ")." & vbCrLf & _
                "Please check the flight plan and try again."
        End If
        
        'Testing.
        'MsgBox MAWBnum
                
        'Get MAWB prefix
        Dim MAWBPrefix As String
        
        MAWBPrefix = Mid(MAWBnum, 1, 3)
           
        'Testing.
        'MsgBox MAWBPrefix
    
    
        'Get MAWB suffix
        Dim MAWBSuffix As String
            
        MAWBSuffix = Mid(MAWBnum, 4, 8)
        
        'Testing.
        'MsgBox "MAWB Suffix is " & MAWBSuffix
        'MsgBox "Suffix 1st 7 number is " & CLng(Mid(MAWBSuffix, 1, 7))
        'MsgBox "Suffix last number is " & Right(CLng(MAWBSuffix), 1)
        'MsgBox "Suffix MOD 7 is " & (CLng(Mid(MAWBSuffix, 1, 7)) Mod 7)
                        
        'Verifty the suffix
        If (CLng(Mid(MAWBSuffix, 1, 7)) Mod 7) <> Right(CLng(MAWBSuffix), 1) Then
            Err.Raise vbObjectError + 3, , _
                "Wrong MAWB check digit: " & MAWBnum & " in row " & cellRow & "." & vbCrLf & _
                "Please check the MAWB number and try again."
        End If
    
    'Assign MAWB# to wsMAWB.
        
    
    With wbMAWB.Worksheets("MAWB")
    'Assign Prefix & Suffix.
    .Range("A1") = MAWBPrefix
    .Range("C1") = "HKG"
    .Range("E1") = MAWBSuffix
    
    .Range("AH1") = MAWBPrefix
    .Range("AJ1") = MAWBSuffix
    
    .Range("AH62") = MAWBPrefix
    .Range("AH62") = MAWBPrefix
    End With
    
End Sub


Sub ReadParty(cellRow, cellColumn)

           
    'Get MAWB Shipper & Consignee & Notify.
    Dim Shipper As String
    Dim Consignee As String
    Dim Notify As String
            
    With wsOrigin
        Shipper = CStr(.Cells(cellRow, ColShipper).Value)
        Consignee = CStr(.Cells(cellRow, ColCnee).Value)
        Notify = CStr(.Cells(cellRow, ColNotify).Value)
    End With
    
    'Testing
    'MsgBox Shipper
    'MsgBox Consignee
    'MsgBox Notify
    
    'Manipulate MAWB Shipper & Consignee & Notify.
    'Skipping 1st two vbCrLF, then the rest of them will be deleted, in order to lessen the # of row.
    'count set to 2 consideration: 1st line CN com name, 2nd line C/O HKG com name.
    'If count set to 1: many case show that everything are too long.
    Dim count As Long
    Dim i As Long
    

    Dim tempStr As String
    Dim currentChar As String
    Dim prevChar As String
    
    
    'For Shipper
    tempStr = ""
    count = 0
    prevChar = ""
        
    For i = 1 To Len(Shipper)
        currentChar = Mid(Shipper, i, 1)
    
        ' Handle vbLf logic, keep only the first one
        If currentChar = vbLf Then
            count = count + 1
            If count > 1 Then
                currentChar = " " ' Replace additional vbLf with space
            End If
        End If
    
        ' Remove space before comma
        If prevChar = " " And currentChar = "," Then
            tempStr = Left(tempStr, Len(tempStr) - 1)
        End If
    
        ' Collapse double spaces
        If currentChar = " " And prevChar = " " Then
            ' Skip extra space
        Else
            tempStr = tempStr & currentChar
        End If
    
        prevChar = currentChar
    Next i
    
    Shipper = tempStr
    
    
    'For Consignee
    tempStr = ""
    count = 0
    prevChar = ""
        
    For i = 1 To Len(Consignee)
        currentChar = Mid(Consignee, i, 1)
    
        ' Handle vbLf logic, keep only the first one
        If currentChar = vbLf Then
            count = count + 1
            If count > 1 Then
                currentChar = " " ' Replace additional vbLf with space
            End If
        End If
    
        ' Remove space before comma
        If prevChar = " " And currentChar = "," Then
            tempStr = Left(tempStr, Len(tempStr) - 1)
        End If
    
        ' Collapse double spaces
        If currentChar = " " And prevChar = " " Then
            ' Skip extra space
        Else
            tempStr = tempStr & currentChar
        End If
    
        prevChar = currentChar
    Next i
    
    Consignee = tempStr
    
    
    'For Notify
    tempStr = ""
    count = 0
    prevChar = ""
        
    For i = 1 To Len(Notify)
        currentChar = Mid(Notify, i, 1)
    
        ' Handle vbLf logic, keep only the first one
        If currentChar = vbLf Then
            count = count + 1
            If count > 1 Then
                currentChar = " " ' Replace additional vbLf with space
            End If
        End If
    
        ' Remove space before comma
        If prevChar = " " And currentChar = "," Then
            tempStr = Left(tempStr, Len(tempStr) - 1)
        End If
    
        ' Collapse double spaces
        If currentChar = " " And prevChar = " " Then
            ' Skip extra space
        Else
            tempStr = tempStr & currentChar
        End If
    
        prevChar = currentChar
    Next i
    
    Notify = tempStr
    
    
    'Testing, # of lines should be less than previous one.
    
    
'        MsgBox Shipper
'        MsgBox Consignee
'        MsgBox Notify
    
    'Assign Shipper / Consignee / Notify to wbMAWB
    wbMAWB.Worksheets("MAWB").Range("A40") = ""
    
    With wbMAWB.Worksheets("MAWB")
        .Range("A3") = Shipper
        .Range("A9") = Consignee
        
        If Notify = "/" Then
            Notify = ""
        Else
            .Range("A40") = "CNEE Notify Party:" & vbLf & Notify
        End If
        
        'MsgBox "New Notify: " & Notify
        
        .Range("U14") = vbNewLine & "*FREIGHT PREPAID*" & vbNewLine & "**C/O AIR GLOBAL LIMITED." & vbNewLine & "ROOM 503, 5/F, HARBOUR CENTRE, TOWER 2, 8 HOK CHEUNG STREET, HUNGHOM, KOWLOON, HONG KONG."
    
        'For 488- (C6) *CPSL*
        If .Range("A1") = "488" Then
            .Range("U14") = vbNewLine & "*FREIGHT PREPAID*"
        End If
        
    End With

    
        
End Sub

    
    
Sub AssignCarrierNameAddr()

    'Determine Airline from Prefix.
    Dim prefix As String
    prefix = wbMAWB.Worksheets("MAWB").Range("A1")
    
    'Carrier selection.
    Select Case prefix
        
        Case "65"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "SAUDI ARABIAN AIRLINES"
        Case "71"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "ETHIOPIAN AIRLINES GROUP" & vbNewLine & "ADDIS ABABA, ETHIOPIA"
        Case "157"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "QATAR AIRWAYS"
        Case "172"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "CARGOLUX AIRLINES INTERNATIONAL" & vbNewLine & "LUXEMBOURG L-2990 LUXEMBOURG"
        Case "180"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "KOREAN AIRLINES CO LTD"
        Case "223"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "ONE AIR LTD" & vbNewLine & "BECKETTS PLACE, 1 HAMPTON WICK KINGSTON-UPON-THAMES, SURREY KT1 4EQ, UNITED KINGDOM"
        Case "233"
            'wbMAWB.Worksheets("MAWB").Range("Z3") = "MSC Air SPA" & vbNewLine & "Corso Sempione 32/A, Milano, Italy."
            wbMAWB.Worksheets("MAWB").Range("Z3") = "ATLAS AIR INC." & vbNewLine & "2000 WESTCHESTER AVENUE PURCHASE, New YORK, NY 10577 UNITED STATES"
        Case "317"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "AIR ATLANTA ICELANDIC"
        Case "369"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "ATLAS AIR,INC." & vbNewLine & "2000 WESTCHESTER AVENUE PURCHASE,NEW YORK UNITED STATES"
        Case "406"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "UPS AIR CARGO" & vbNewLine & "1400 NORTH HURSTBOURNE PARKWAY LOUISVILLE KY 40223 US"
        Case "485"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "ASTRAL AVIATION"
        Case "488"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "MY FREIGHTER LLC"
        Case "501"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "SILK WAY WEST AIRLINES LLC" & vbNewLine & "HEYDAR ALIYEV INTERNATIONAL AIRPORT" & vbNewLine & "BAKU, AZ1044, AZERBAIJAN"
        Case "574"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "AIR ATLANTA ICELANDIC"
        Case "586"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "EUROAVIA AIRLINES"
'        Case "574"
'            wbMAWB.Worksheets("MAWB").Range("Z3") = "ALLIED AIR LIMITED" & vbNewLine & "NAHCO CARGO OFFICE COMPLEX (2ND FLOOR) MURTALA MUHAMMED INT. AIRPORT, LAGOS, NIGERIA"
        Case "756"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "ASL AIRLINES BELGIUM"
        Case "763"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "MAERSK AIR CARGO A/S" & vbNewLine & "LYNGBY HOVEDGADE 85 2800, KOGENS LYNGBY, DENMARK"
        Case "828"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "HONG KONG AIR CARGO CARRIER LTD" & vbNewLine & "UNIT 1210-1218, 12/F, TOWER 2, KOWLOON COMMERCE CENTRE, 51 KWAI CHEONG ROAD, KWAI CHUNG, NEW TERRORIES, HONG KONG"
        Case "933"
            wbMAWB.Worksheets("MAWB").Range("Z3") = "NIPPON CARGO AIRLINES CO LTD"
        
    End Select

End Sub


Sub IssuingCarrierInfo()

    'By default, 2 selections only, AGL / DHL WH.
    
    With wbMAWB.Worksheets("MAWB")
        Select Case .Range("A1")
        
            Case "65"
                'Issuing Carrier.
                .Range("A15") = "WORLDWIDE PARTNER LOGISTICS CO LTD / HKG"
                'IATA code.
                .Range("A19") = "1337344-0006"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "71"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "1330182-0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "157"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "172"
                'Issuing Carrier.
                .Range("A15") = "CARGO-PARTNER LOGISTICS LTD / HKG"
                'IATA code.
                .Range("A19") = "1330815"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "180"
                'Issuing Carrier.
                .Range("A15") = "UPS SCS (ASIA) LTD / HKG"
                'IATA code.
                .Range("A19") = "13-3-0333"
                'IATA A/C code.
                .Range("K19") = ""
            
            Case "223"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "233"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LTD / HKG"
                'IATA code.
                .Range("A19") = "13-3 0182"
                'IATA A/C code.
                .Range("K19") = "13-3-0182-0000"
                
            Case "317"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                                
            Case "369"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                                                                
            Case "406"
                'Issuing Carrier.
                .Range("A15") = "UPS SCS (ASIA) LTD / HKG"
                'IATA code.
                .Range("A19") = "13-3-0333/0003"
                'IATA A/C code.
                .Range("K19") = ""
            
            Case "485"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "488"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                                
            Case "501"
                'Issuing Carrier.
                .Range("A15") = "DSV AIR & SEA LTD / HKG"
                'IATA code.
                .Range("A19") = "13-3 0621/0002"
                'IATA A/C code.
                .Range("K19") = ""
            
            Case "574"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "586"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
'            Case "574"
'                'Issuing Carrier.
'                .Range("A15") = "CARGO-PARTNER LOGISTICS LTD / HKG"
'                'IATA code.
'                .Range("A19") = "13-3 0815/0004"
'                'IATA A/C code.
'                .Range("K19") = "0800368HKG"
                
            Case "756"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "763"
                'Issuing Carrier.
                .Range("A15") = "AIR GLOBAL LIMITED / HKG"
                'IATA code.
                .Range("A19") = "13-3-0182 0000"
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "828"
                'Issuing Carrier.
                .Range("A15") = "DONGNAM WAREHOUSE LIMITED / HKG"
                'IATA code.
                .Range("A19") = ""
                'IATA A/C code.
                .Range("K19") = ""
                
            Case "933"
                'Issuing Carrier.
                .Range("A15") = "UPS SCS (ASIA) LTD / HKG"
                'IATA code.
                .Range("A19") = "13-3-0333"
                'IATA A/C code.
                .Range("K19") = ""
                
        End Select
    End With
    
End Sub


Sub FlightInfo(cellRow, cellColumn)
    
    With wbMAWB.Worksheets("MAWB")
    
        'Aiport of Origin.
        .Range("A21") = "HONG KONG"
        
        'Dest code, 3 letters.
        .Range("A23") = wsOrigin.Cells(cellRow, ColDest).Value
        
        'Carrier code, 2 letters.
        .Range("D23") = Mid(CStr(wsOrigin.Cells(cellRow, ColFlight).Value), 1, 2)
        
        'Dest in full name.
        Dim destFullName As String
        
        Select Case .Range("A23")
            Case "BHX"
                destFullName = "BIRMINGHAM"
            Case "BUD"
                destFullName = "BUDAPEST"
            Case "EMA"
                destFullName = "NOTTINGHAM"
            Case "JFK"
                destFullName = "NEW YORK"
            Case "KGF"
                destFullName = "KARAGANDA, SARY-ARKA"
            Case "LAX"
                destFullName = "LOS ANGELES"
            Case "LCA"
                destFullName = "LARNACA"
            Case "LGG"
                destFullName = "LIEGE"
            Case "LHR"
                destFullName = "LONDON"
            Case "MAD"
                destFullName = "MADRID"
            Case "MIA"
                destFullName = "MIAMI"
            Case "ORD"
                destFullName = "CHICAGO"
            Case "OST"
                destFullName = "OSTEND-BRUGGE,OOSTENDE"
            Case "STN"
                destFullName = "STANSTED"
            Case "TLV"
                destFullName = "TEL AVIV YAFO"
        End Select
        
        .Range("A25") = destFullName
        
        'Flight Number.
        .Range("J25") = wsOrigin.Cells(cellRow, ColFlight).Value
        
        'Flight Date (Converting format to dd/Mmm/yyyy).
        Dim flightDate As Date
        
        flightDate = CDate(wsOrigin.Cells(cellRow, ColFlightDate).Value) 'String to date convertion.
        
        .Range("P25") = Format(flightDate, "dd/Mmm/yyyy")
        
    End With

End Sub


Sub CurrencySection()
    
    With wbMAWB.Worksheets("MAWB")
    
        'Currency
        .Range("T23") = "HKD"
        
        'Wt PPD
        .Range("X23") = "PP"
        
        'Other PPD
        .Range("Z23") = "PP"
        
        'N.V.D.
        .Range("AC23") = "N.V.D."
    
        'AS PER INVOICE.
        .Range("AI23") = "AS PER INV."
        
        'Insurance Amount
        .Range("U25") = "NIL"
    
    End With
    
End Sub


Sub HandlingInfo(cellRow, cellColumn)

    'Get # of PKGS.
    Dim pkgs As String
    pkgs = CStr(wsOrigin.Cells(cellRow, ColPkgs).Value)
    
    'Gen PKGS statement.
    Dim pkgsSteatment As String
    pkgsSteatment = "TOTAL: (" & pkgs & ") PACKAGES ONLY."
    
    'Get special instructions.
    Dim specialInstructions As String
    
    specialInstructions = CStr(wsOrigin.Cells(cellRow, ColSpecial).Value)

    If InStr(specialInstructions, "BUP") > 0 Then  '0 means not found, >1 means is found.
        specialInstructions = "BUP DO NOT BREAKDOWN."
    Else
        specialInstructions = ""
    End If
        
    'Others info.
    Dim othInfo As String
    othInfo = "NO S.W.P.M. "
    
    Dim othInfo2 As String
    othInfo2 = ""
    If InStr(CStr(wsOrigin.Cells(cellRow, ColCnee).Value), "FTL-SERVICE") > 0 Then
        othInfo2 = " -CONSIGNEE WILL PICK UP CARGO AT DEST."
    End If
    
    If InStr(CStr(wsOrigin.Cells(cellRow, ColCnee).Value), "A PLUS") > 0 Then
        othInfo2 = " -CNEE CTC: Howie WANG Tel:+44 (0) 1162163488."
    End If
    
    Dim prefix As String
    prefix = wbMAWB.Worksheets("MAWB").Range("A1")

    If prefix = "71" Then
        othInfo = "NO S.W.P.M. "
        othInfo2 = ""
    End If
    
    If prefix = "501" Then
        othInfo = "NO S.W.P.M. "
        othInfo2 = ""
    End If
    
    'Gen s whole statement.
    wbMAWB.Worksheets("MAWB").Range("A27") = pkgsSteatment & vbNewLine & specialInstructions & vbNewLine & othInfo & othInfo2
    
    
    'Some special case.
'    If (wbOrigin.Worksheets(1).Range("F" & cellRow) = "LGG") And InStr(wbOrigin.Worksheets(1).Range("O" & cellRow), "A PLUS") Then
'        wbMAWB.Worksheets("MAWB").Range("A27") = pkgsSteatment & " " & specialInstructions & vbNewLine & othInfo & _
'            "-CNEE Custom office code: GB000081 (UK North Auth Consignor/nees OR Leeds North Auth Consignor/nees)"
'    End If
    
    'Some special case.
    If (CStr(wsOrigin.Cells(cellRow, ColDest).Value) = "LGG") And InStr(CStr(wsOrigin.Cells(cellRow, ColCnee).Value), "SOLUTION UNLIMITED SRL") Then
        wbMAWB.Worksheets("MAWB").Range("A27") = pkgsSteatment & " " & specialInstructions & vbNewLine & othInfo & _
            "-CNEE Email: sirui.wang@wahoo-freight.com; Info@wallitrans.com; sirui.wang@solution-unlimited.eu; z276762641@163.com"
    End If
    
    'Some special case.
    If (CStr(wsOrigin.Cells(cellRow, ColDest).Value) = "LGG") And InStr(CStr(wsOrigin.Cells(cellRow, ColCnee).Value), "BREAK&BUILD SRL") Then
        wbMAWB.Worksheets("MAWB").Range("A27") = pkgsSteatment & " " & specialInstructions & vbNewLine & othInfo & _
            "-CNEE TEL:+32 494348802"
    End If
    
    If InStr(CStr(wsOrigin.Cells(cellRow, ColCnee).Value), "NG-TERMINAL") > 0 Then
        wbMAWB.Worksheets("MAWB").Range("A27") = CStr(wsOrigin.Cells(cellRow, ColHandling).Value)
    End If
    
    
    'If the cell b4 commodity (left one) is "", that mean not "/", then assign the table's commodities into MAWB.
    If CStr(wsOrigin.Cells(cellRow, ColMarks).Value) = "" Then
        wbMAWB.Worksheets("MAWB").Range("A27") = CStr(wsOrigin.Cells(cellRow, ColHandling).Value)
    End If
    
    If InStr(CStr(wsOrigin.Cells(cellRow, ColMAWB).Value), "369-") > 0 Then  '0 means not found, >1 means is found.
        wbMAWB.Worksheets("MAWB").Range("A27") = CStr(wsOrigin.Cells(cellRow, ColHandling).Value) & vbNewLine & _
        "24 HR TEL:86-021-68918102"
    End If
  
        
End Sub


Sub PCSandRate(cellRow, cellColumn)

    
    With wbMAWB.Worksheets("MAWB")
        
        Dim specialInstructions As String
        specialInstructions = CStr(wsOrigin.Cells(cellRow, ColSpecial).Value)
    
        If InStr(specialInstructions, "BUP") > 0 Then  '0 means not found, >1 means is found.
            .Range("A32") = 1
        Else
            .Range("A32") = wsOrigin.Cells(cellRow, ColPkgs).Value
        End If
        
        'Assign est G.W. onto MAWB.
        .Range("C32") = "e" & wsOrigin.Cells(cellRow, ColGW).Value
        
        
        'Assign est C.W. onto MAWB.
        'Since the stiuation should not very complex, it will base onto G.W.
        .Range("M32") = "=C32"
        
        
        'C.W. For 5Y case, it needs to show VOL by cbm/0.006
        If .Range("A1") = "233" Then
            If wsOrigin.Cells(cellRow, ColVOL).Value > wsOrigin.Cells(cellRow, ColGW).Value Then
                .Range("M32") = wsOrigin.Cells(cellRow, ColVOL).Value
            End If
        End If
        
        
'        'C.W. For QR case (com = **Benefit All), it needs to show VOL by cbm/0.006
'        If .Range("A1").value = "157" Then
'            Dim val1 As Double, val2 As Double
'            Dim maxValue As Double
'
'            ' Convert values to Double. Val() handles text/blanks by returning 0
'            val1 = Val(.Range("C32").value)
'            val2 = Val(wbOrigin.Worksheets(1).Range("M" & cellRow).value)
'
'            ' Find the larger number
'            maxValue = Application.Max(val1, val2)
'
'            ' Only run Ceiling if maxValue is greater than 0 to avoid errors
'            If maxValue > 0 Then
'                .Range("M32").value = Format(Application.WorksheetFunction.Ceiling(maxValue, 0.5), "0.0")
'            Else
'                .Range("M32").value = "0.0"
'            End If
'
'            wbMAWB.Worksheets("MAWB").Range("U14").value = vbNewLine & "*FREIGHT PREPAID*" & vbNewLine
'        End If
                            

        
        
        '****Test area.
        
        'Below 1 line is original statement.
        '.Range("M32") = "=C32"
        

        
        '****End of test area
        
        .Range("H32") = "Q"
    
        'Determine the TACT rate, no consideration abt the wt break since it is always in ULD.
        Dim Rate As Double  'The Double data type occupies 8 bytes (64 bits) of memory, which is a reasonable amount of memory usage
        Dim dest As String
        
        Select Case .Range("A23")
            Case "BHX"
                Rate = 67.03
            Case "BUD"
                Rate = 36#
            Case "EMA"
                Rate = 67.03
            Case "JFK"
                Rate = 48.12
            Case "KGF"
                Rate = 27.87
            Case "LAX"
                Rate = 41.9
            Case "LCA"
                Rate = 50.19
            Case "LGG"
                Rate = 36#
            Case "LHR"
                Rate = 66.74
            Case "MAD"
                Rate = 36#
            Case "ORD"
                Rate = 47.06
            Case "OST"
                Rate = 36#
            Case "STN"
                Rate = 66.74
            Case "TLV"
                Rate = 49.98
            Case Else
                MsgBox "No record for port: " & .Range("A23").value & ", pls input manually."
        End Select
        
        .Range("Q32") = Rate
        
        If .Range("A15") = "CARGO-PARTNER LOGISTICS LTD / HKG" And .Range("A1") = "574" Then
            .Range("Q32") = ""
        End If
        
        'Assign formula for freightage.
        .Range("V32") = "=M32*Q32"
        
        
        'For 233- (5Y)
        If .Range("A15") = "AIR GLOBAL LTD / HKG" And .Range("A1") = "233" Then
            .Range("Q32") = ""
            
            .Range("V32") = "AS ARRANGED"
        End If
        
        'For 488- (C6) *CPSL*
        If .Range("A15") = "AIR GLOBAL LIMITED / HKG" And .Range("A1") = "488" Then
            .Range("Q32") = ""
            
            .Range("V32") = "AS ARRANGED"
        End If

    
        
        '***Special Cases.***
        
        '*******
        '* 485 *
        '*******
        If .Range("A1") = "485" Then
            .Range("Q32") = ""
            .Range("V32") = "AS ARRANGED"
        End If
    
    
    End With
    
        
End Sub


Sub LoadingInfoBlock(cellRow, cellColumn)

    With wbMAWB.Worksheets("MAWB")
        
        'Add the T/S statement based on Dest.
        .Range("A34") = "T/S CARGO FM CHINA TO " & .Range("A23") & " VIA HKG BY TRUCK."
    
        'Add SLAC pieces in the next line.
        Dim pkgs As String
        pkgs = CStr(wsOrigin.Cells(cellRow, ColPkgs).Value)
        
        Dim otherWording As String
        If InStr(.Range("A27"), "BUP") > 0 Then  '0 means not found, >1 means is found.
            otherWording = "(BUP)"
        End If

        .Range("A35").NumberFormat = "@"
        .Range("A35") = "(" & pkgs & ")" & otherWording
        
        'Add the loading heading sentence.
        .Range("A36") = ""  'reset it to nth 1st.
        
        If InStr(.Range("A27"), "BUP") = 0 Then  '0 means not found, >1 means is found.
            
        Else
            .Range("A36") = "LOADING INFO:"
        End If
        
    End With

End Sub


Sub Commodity(cellRow, cellColumn)

    Dim srcCommodity As String
    Dim actualCommodity As String
    Dim commodities() As String
    Dim i As Long

    ' Sample input string
    srcCommodity = CStr(wsOrigin.Cells(cellRow, ColCommodity).Value)
    Dbg "comm col=" & ColCommodity & " len=" & Len(srcCommodity)

    ' Split the input string into individual commodities
    commodities = Split(srcCommodity, vbLf)

    ' Initialize variables to store the extracted commodities
    Dim commodityStrings() As String
    'Split("") returns an empty array (UBound = -1); ReDim 0 To -1 would fail.
    If UBound(commodities) < 0 Then
        ReDim commodityStrings(0 To 0)
    Else
        ReDim commodityStrings(0 To UBound(commodities))
    End If

    ' Loop through the commodities and extract the commodity names using regular expressions
    For i = 0 To UBound(commodities)
        Dim regex As Object
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "^\s*(\w+(?:\s\w+)*)"
        Dim match As Object
        Set match = regex.Execute(commodities(i))
        If match.count > 0 Then
            commodityStrings(i) = UCase(match.item(0).value)
        End If
    Next i

    ' Display the extracted commodity strings
    For i = 0 To UBound(commodities)
        If Len(commodityStrings(i)) > 0 Then
            'Debug.Print "Commodity: " & commodityStrings(i)
            
            Select Case commodityStrings(i)

                Case "CONSOLIDATION SHIPMENT AS PER ATTACHED CARGO MANIFEST"
                    actualCommodity = actualCommodity & "CONSOL SHPT" & vbNewLine
                Case "CLOTHES"
                    actualCommodity = actualCommodity & "CLOTHES(T-SHIRT/DRESS)-HS:610332" & vbNewLine
                Case "CROCHET"
                    actualCommodity = actualCommodity & "CROCHET -HS:392690" & vbNewLine
                Case "SHOE"
                    actualCommodity = actualCommodity & "SHOE -HS:640291" & vbNewLine
                Case "HAIRPIN"
                    actualCommodity = actualCommodity & "HAIRPIN -HS:961519" & vbNewLine
                Case "KEY CHAIN"
                    actualCommodity = actualCommodity & "KEY CHAIN -HS:830810" & vbNewLine
                Case "LAUNDRY DETERGENT"
                    actualCommodity = actualCommodity & "LAUNDRY DETERGENT (SUPER OIL DETERGENT) -HS:340250" & vbNewLine & "-NOT RESTRICTED" & vbNewLine
                Case "CAMERA"
                    actualCommodity = actualCommodity & "CAMERA -HS:852589" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "HEADLAMP"
                    actualCommodity = actualCommodity & "HEADLAMP -HS:851220" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "LAPTOP"
                    actualCommodity = actualCommodity & "LAPTOP -HS:847130" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "LED LIGHT"
                    actualCommodity = actualCommodity & "LED LIGHT -HS:940542" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "MINI PC"
                    actualCommodity = actualCommodity & "MINI PC -HS:847130" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "MASSAGER"
                    actualCommodity = actualCommodity & "MASSAGER -HS:901910" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "NETWORK ATTACHED STORAGE"
                    actualCommodity = actualCommodity & "NETWORK ATTACHED STORAGE -HS:847330" & vbNewLine & _
                    "LITHIUM METAL BATTERIES IN COMPLIANCE WITH SECTION II OF PI970 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "SMARTWATCH"
                    actualCommodity = actualCommodity & "SMARTWATCH -HS:851762" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "TABLE LAMP"
                    actualCommodity = actualCommodity & "TABLE LAMP -HS:940511" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
                Case "TABLET PC"
                    actualCommodity = actualCommodity & "TABLET PC -HS:847130" & vbNewLine & _
                    "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967 " & _
                    "-" & CStr(wsOrigin.Cells(cellRow, ColPkgs).Value) & " PKGS"
            End Select
        End If
    Next i
    
    'Final output with cbm value.
    'If none of the keyword rules matched, print the commodity exactly as it was
    'entered in the flight plan (that is what the previous MAWBs show).
    Dim commodityText As String
    If Len(actualCommodity) = 0 Then
        commodityText = srcCommodity
        If Len(Trim$(commodityText)) > 0 Then
            If InStr(UCase$(commodityText), "CBM") = 0 Then
                commodityText = commodityText & vbNewLine & vbNewLine & _
                                wsOrigin.Cells(cellRow, ColCBM).Value & " CBM"
            End If
        End If
    Else
        commodityText = actualCommodity & vbNewLine & vbNewLine & _
                        wsOrigin.Cells(cellRow, ColCBM).Value & " CBM"
    End If

    Dbg "comm write sheets=" & wbMAWB.Worksheets.Count & " first=[" & wbMAWB.Worksheets(1).Name & "]"
    wbMAWB.Worksheets("MAWB").Range("AD32") = commodityText
            
    Dim prefix As String
    prefix = wbMAWB.Worksheets("MAWB").Range("A1")
    
    If prefix = "71" Then
        wbMAWB.Worksheets("MAWB").Range("AD32") = _
            "CLOTHES HS620331" & vbNewLine & _
            "SHOES HS640359" & vbNewLine & _
            "-NO BATTERY" & vbNewLine & _
            "" & vbNewLine & _
            "CCTV CAMERA HS852589" & vbNewLine & _
            "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI966"
    End If
        
    If prefix = "485" Then
        wbMAWB.Worksheets("MAWB").Range("AD32") = srcCommodity & vbNewLine & vbNewLine & wsOrigin.Cells(cellRow, ColCBM).Value & " cbm"
    End If
        
    If prefix = "501" Then
        wbMAWB.Worksheets("MAWB").Range("AD32") = _
            "DRESS HS392620" & vbNewLine & _
            "COAT HS420310" & vbNewLine & _
            "-NO BATTERY" & vbNewLine & _
            "" & vbNewLine & _
            "LED LIGHT HS940521" & vbNewLine & _
            "LITHIUM ION BATTERIES IN COMPLIANCE WITH SECTION II OF PI967"
    End If
    
    'If the cell b4 commodity (left one) is "", that mean not "/", then assign the table's commodities into MAWB.
    If CStr(wsOrigin.Cells(cellRow, ColMarks).Value) = "" And _
       Len(Trim$(CStr(wsOrigin.Cells(cellRow, ColCommodity).Value))) > 0 Then
            wbMAWB.Worksheets("MAWB").Range("AD32") = CStr(wsOrigin.Cells(cellRow, ColCommodity).Value) _
                & vbNewLine _
                & vbNewLine
            If InStr(CStr(wsOrigin.Cells(cellRow, ColCommodity).Value), "CBM") > 0 Then
                'do nothing.
            Else
                wbMAWB.Worksheets("MAWB").Range("AD32") = wbMAWB.Worksheets("MAWB").Range("AD32") & wsOrigin.Cells(cellRow, ColCBM).Value & " CBM"
            End If
    End If
    
    
        
    Set regex = Nothing
    Set match = Nothing

End Sub


Sub OtherCharges(cellRow, cellColumn)
    
    'Set TC value bases on B, X, P.
    ' Open the workbook as read-only
    Dim TC As Double
    
    ' Open the workbook as read-only
    Call OpenHinData(cellRow)

    ' Set the value to search for: "157-48927266" -> "157-4892 7266"
    Dim searchValue As String
    Dim rawMAWB As String
    rawMAWB = Replace(Replace(CStr(wsOrigin.Cells(cellRow, ColMAWB).Value), "-", ""), " ", "")
    searchValue = Mid(rawMAWB, 1, 3) & "-" & Mid(rawMAWB, 4, 4) & " " & Mid(rawMAWB, 8, 4)

    ' Set the range (column) to search - use the month sheet of the flight date.
    Dim rng As Range
    Dim foundCell As Range
    Set rng = wsHinData.Range("A:A")

    ' Use the Find method to search for the value
    Set foundCell = rng.Find(What:=searchValue, LookIn:=xlValues, LookAt:=xlPart)

    'Save loading / contour / pkgs / wt value.
    Dim preDeclType As String
    If foundCell Is Nothing Then
        'Not in the HIN listing yet - fall back to the standard rate and warn once.
        Notify "MAWB " & searchValue & " is not found in HC HIN LISTING.xlsx (" & wsHinData.Name & ")." & vbCrLf & _
               "The terminal charge will use the default rate."
        preDeclType = "P"
    Else
        preDeclType = CStr(wsHinData.Range("F" & foundCell.row).Value)
    End If

    'Default TC, overwritten by the Select Case below.
    TC = 1.48
    
    
    Select Case preDeclType
        Case Is = "P"
            TC = 1.48
        Case Is = "X"
            TC = 1.48
        Case Is = "B"
            TC = 1.68
    End Select
    
    Dim prefix As String
    prefix = wbMAWB.Worksheets("MAWB").Range("A1")
    
    If prefix = "71" Then
        Select Case preDeclType
        Case Is = "P"
            TC = 1.5
        Case Is = "X"
            TC = 1.5
        Case Is = "B"
            TC = 1.7
        End Select
    End If
    
    With wbMAWB.Worksheets("MAWB")
    
        Select Case .Range("A1")
        
        
            Case "65"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'TC
                .Range("AB47") = "TCC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                            
                'MYC
                .Range("Q48") = "MYC"
                .Range("U48") = "=ROUNDUP(M32*" & MYC & ",1)"
                
                'MSC
                .Range("AA48") = "MSC"
                .Range("AF48") = "=ROUNDUP(M32*" & 0.13 & ",1)"
                
                'SSC statement.
                .Range("P51") = "WEIGHT CHARGE INCLUDES A SECURITY CHARGES OF HKD 1.80 PER KG"
                
            Case "71"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'TC
                .Range("Q47") = "TCC:"
                .Range("U47") = "=ROUNDUP(C32*1.5,1)"
                            
                'AW
                .Range("Q48") = "AWC"
                .Range("U48") = 78#
                
                'CG
                .Range("Q49") = "CCC"
                .Range("U49") = 78#
                
            Case "157"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "AWC:"
                .Range("U47") = 42#
                
                'TC
                .Range("AB47") = "FEC:"
                .Range("AF47") = "=ROUNDUP(C32*" & TC & ",1)"
                
                'CG
                .Range("Q48") = "CGC:"
                .Range("U48") = 23.5
                
                'MYC
                .Range("AA48") = "MYC:"
                .Range("AF48") = "=ROUNDUP(M32*4.23,1)"
'                .Range("AF48") = 0.000001
                
                                    
                'RIC
                .Range("Q49") = "RAC:"
                .Range("U49") = "570"
                
                'SSC
                .Range("AB49") = "XBC:"
                .Range("AF49") = "=ROUNDUP(M32*2.5,1)"
                
            Case "172"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'TC
                .Range("Q47") = "TC:"
                .Range("U47") = "=ROUNDUP(C32*1.48,1)"
                
                'ADC
                .Range("AB47") = "ADC:"
                .Range("AF47") = 13#
                
                'MYC
                .Range("Q48") = "MYC:"
                .Range("U48") = "=ROUNDUP(M32*" & MYC & ",1)"
                
                'CG
                .Range("AA48") = "CG:"
                .Range("AF48") = 15.6
                
                'MW
                .Range("Q49") = "MW:"
                .Range("U49") = "=ROUNDUP(M32*2.25,1)"
                
                'XD
                .Range("AB49") = "XD:"
                .Range("AF49") = "=ROUNDUP(M32*.8,1)"
                
            Case "180"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
                'CG
                .Range("Q48") = "CG:"
                .Range("U48") = 5
                
                'MYC
                .Range("AA48") = "MYC:"
                .Range("AF48") = "=ROUNDUP(M32*" & MYC & ",1)"
                
                'SSC statement
                .Range("AA48") = "WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.5/K"
                
            Case "223"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
            Case "233"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = ""
                .Range("U47") = "AS ARRANGED"
                
                'TC
                .Range("AB47") = ""
                .Range("AF47") = ""
                '.Range("AB47") = "TC:"
                '.Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
'                'CG
'                If wbOrigin.Worksheets(1).Range("D" & cellRow) <> 0 Then
'                    .Range("Q48") = "CG:"
'                    .Range("U48") = wbOrigin.Worksheets(1).Range("D" & cellRow) * 5
'                Else
'                    .Range("Q48") = ""
'                    .Range("U48") = ""
'                End If
                
                'SSC
'                .Range("AA48") = "SSC:"
'                .Range("AF48") = "=ROUNDUP(M32*2.5,1)"
                
'                'SSC statement
'                .Range("P51") = "WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.5/K"
                
            Case "317"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""

                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#

                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
            Case "369"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
'                'CG
                If IsNumeric(wsOrigin.Cells(cellRow, 4).Value) Then
                    If CDbl(wsOrigin.Cells(cellRow, 4).Value) <> 0 Then
                        .Range("Q48") = "CG:"
                        .Range("U48") = CDbl(wsOrigin.Cells(cellRow, 4).Value) * 5
                    Else
                        .Range("Q48") = ""
                        .Range("U48") = ""
                    End If
                Else
                    .Range("Q48") = ""
                    .Range("U48") = ""
                End If
                
                'SSC
                .Range("AA48") = "SSC:"
                .Range("AF48") = "=ROUNDUP(M32*2.5,1)"
                
'                'SSC statement
'                .Range("P51") = "WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.5/K"
                
            Case "406"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
                'CG
                .Range("Q48") = "CG:"
                .Range("U48") = 5#
                
            
            Case "485"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'TC
                .Range("Q47") = ""
                .Range("U47") = "AS ARRANGED"
                
                
            Case "488"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'TC
                .Range("Q47") = ""
                .Range("U47") = "AS ARRANGED"
                                

            Case "501"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'TC
                .Range("Q47") = "TC:"
                .Range("U47") = "=ROUNDUP(C32*" & TC & ",1)"
                
                'ADC
                .Range("AB47") = "AWC:"
                .Range("AF47") = 13#
                
                'MYC
                .Range("Q48") = "MYC:"
                .Range("U48") = "=ROUNDUP(M32*4.2,1)"
                
                'CG
                .Range("AA48") = "SC:"
                .Range("AF48") = "=ROUNDUP(M32*2.5,1)"
                
            Case "574"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""

                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#

                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*" & TC & ",1)"
                
            Case "586"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""

                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#

                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*" & TC & ",1)"
'            Case "574"
'                'Clear contents.
'                .Range("Q47:AF50").value = ""
'                .Range("P51").value = ""
'
'                'ADC
'                .Range("Q47") = ""
'                .Range("U47") = "AS AGREED"
                                
            Case "756"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
                'MYC
'                .Range("Q48") = "MYC:"
'                .Range("U48") = "=ROUNDUP(M32*" & MYC & ",1)"
            
            Case "763"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
            Case "828"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "AWC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TCC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                            
                'MYC
                .Range("Q48") = "MYC"
                .Range("U48") = "=ROUNDUP(M32*" & MYC & ",1)"
                
                'SSC statement.
                .Range("P51") = "WEIGHT CHARGE INCLUDES A SECURITY CHARGES OF HKD 3.0 PER KG."
                
            Case "933"
                'Clear contents.
                .Range("Q47:AF50").value = ""
                .Range("P51").value = ""
                
                'ADC
                .Range("Q47") = "ADC:"
                .Range("U47") = 13#
                
                'TC
                .Range("AB47") = "TC:"
                .Range("AF47") = "=ROUNDUP(C32*1.48,1)"
                
                'CG
                .Range("Q48") = "CG:"
                .Range("U48") = 5
                
                'MYC
                .Range("AA48") = "MYC:"
                .Range("AF48") = "=ROUNDUP(M32*" & MYC & ",1)"
                
                'SSC statement
                .Range("P51") = "WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.0/K"
                
                'KZ MAWB statement
                .Range("A40") = "THIS IS A SHIPPER'S/AGENTS LOADED&COUNTED CONSIGNMENT THE SHPR/AGENT RELEASE THE CARRIERS RESPONSIBILITY & LIABILITY OF ANY DAMAGE & CORRECTNESS  OF TTL NO OF PIECE CONTAINED EXCEPT RESULTING FM THE  WILLFUL MISCONDUCT/GROSS NEGIGENCE OF NCA."
                
        End Select
    
    End With
    
    Set rng = Nothing
    Set foundCell = Nothing
    
    
End Sub

Sub TotalFreightAmount()

    With wbMAWB.Worksheets("MAWB")

        'Freightage.
        .Range("A47") = "=V32"
        
        'Total Other Charges.
        .Range("A55") = "=SUM(U47:U50) + SUM(AF47:AF50)"
        
        'Total Prepaid.
        .Range("A59") = "=A47+A55"
        
        
        '**SPECIAL CASE. "AS ARRANGED"
        If CStr(.Range("A47")) = "AS ARRANGED" Then
            
            .Range("A59") = "AS ARRANGED"
        
        End If
        
        'Special case for CPL.
        If .Range("A15") = "CARGO-PARTNER LOGISTICS LTD / HKG" And .Range("A1") = "574" Then
        
            .Range("V32") = "AS AGREED"
            .Range("A47") = "AS AGREED"
            .Range("A55") = "AS AGREED"
            .Range("A59") = "AS AGREED"
        
        End If
        
        
        'Special case for AGL/5Y (BNF).
        If .Range("A15") = "AIR GLOBAL LTD / HKG" And .Range("A1") = "233" Then
            .Range("V32") = "AS ARRANGED"
            .Range("A47") = "AS ARRANGED"
            .Range("A55") = "AS ARRANGED"
            .Range("A59") = "AS ARRANGED"
        End If
        
        
        'Special case for AGL/C6 (BNF).
        If .Range("A15") = "AIR GLOBAL LIMITED / HKG" And .Range("A1") = "488" Then
            .Range("V32") = "AS ARRANGED"
            .Range("A47") = "AS ARRANGED"
            .Range("A55") = "AS ARRANGED"
            .Range("A59") = "AS ARRANGED"
        End If
        
    End With

End Sub


Sub Signature()
    
    With wbMAWB.Worksheets("MAWB")
        
        Dim issuingCarrier As String
        Dim RAcode As String
        
        issuingCarrier = .Range("A15")
        
        Select Case issuingCarrier
            Case "AWOT GLOBAL EXPRESS (HK) LTD / HKG"
                RAcode = "RA20802"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD."
            Case "AIR GLOBAL LIMITED / HKG"
                RAcode = "RA20371"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD."
            Case "CARGO-PARTNER LOGISTICS LTD / HKG"
                RAcode = "RA11370"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD."
            Case "DONGNAM WAREHOUSE LIMITED / HKG"
                RAcode = "RA32805"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD."
            Case "DSV AIR & SEA LTD / HKG"
                RAcode = "RA03854"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "AIR GLOBAL LIMITED."
            Case "WORLDWIDE PARTNER LOGISTICS CO LTD / HKG"
                RAcode = "RA28490"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD."
            Case "UPS SCS (ASIA) LTD / HKG"
                RAcode = "RA01325"
                'Signature.
                .Range("P55") = "SPX"
                .Range("P56") = "AIR GLOBAL LIMITED"
            Case Else
                MsgBox "No RA code found, pls input manually."
        End Select
        
       
        'MAWB issue date.
        .Range("Q60") = "=today()"
        
        If .Range("A1") = "157" Then
            .Range("Q60") = .Range("P25")  '=Flight date
        End If
        
        'Place.
        .Range("X60") = "HONG KONG"
        
        'RA code.
        .Range("AI60") = RAcode
                
        If .Range("A1") = "488" Then
            .Range("P56") = "AIR GLOBAL LIMITED"
        End If
                
    End With

End Sub


Sub GenLoading(cellRow, cellColumn)
    
    ' Open the workbook as read-only
    Call OpenHinData(cellRow)

    ' Read the MAWB number from the flight plan: "157-48927266" -> "157-4892 7266"
    Dim MAWBNumber As String
    Dim rawMAWB As String
    rawMAWB = Replace(Replace(CStr(wsOrigin.Cells(cellRow, ColMAWB).Value), "-", ""), " ", "")
    MAWBNumber = Mid(rawMAWB, 1, 3) & "-" & Mid(rawMAWB, 4, 4) & " " & Mid(rawMAWB, 8, 4)
    
    
    
    ' Search for the MAWB number in wsHinData
    Dim rng As Range
    Dim foundCell As Range
    Set rng = wsHinData.Range("A:A")
    Set foundCell = rng.Find(What:=MAWBNumber, LookIn:=xlValues, LookAt:=xlWhole)
    
    ' Check if the value was found
    If foundCell Is Nothing Then
        Err.Raise vbObjectError + 4, , _
            "MAWB " & MAWBNumber & " is not found in HC HIN LISTING.xlsx (sheet """ & wsHinData.Name & """)." & vbCrLf & _
            "Please add the ULD / loading information to the listing and try again."
    End If
    
    ' Save the cells from C to H into a 2D array
    Dim loadingData() As Variant
    Dim rowCount As Long
    rowCount = 1
    
    Do While IsEmpty(wsHinData.Cells(foundCell.row + rowCount, 1)) And rowCount < 50
        rowCount = rowCount + 1
    Loop
    
    ReDim loadingData(1 To rowCount, 1 To 6)
    
    Dim i As Long
    For i = 1 To rowCount
        loadingData(i, 1) = wsHinData.Cells(foundCell.row + i - 1, 3).value ' PCS
        loadingData(i, 2) = wsHinData.Cells(foundCell.row + i - 1, 4).value ' WT
        loadingData(i, 3) = wsHinData.Cells(foundCell.row + i - 1, 6).value ' PreDecl type
        loadingData(i, 4) = wsHinData.Cells(foundCell.row + i - 1, 7).value ' ULD
        loadingData(i, 5) = wsHinData.Cells(foundCell.row + i - 1, 8).value ' Contour
    Next i
    
    ' Generate the "Loading" format
    Dim loading As String
    loading = ""
    
    If rowCount = 1 Then
        Select Case loadingData(1, 3)
            Case "P"
                loading = "ALL LOADED ONTO " & loadingData(1, 4) & " / " & loadingData(1, 5) & " (PREPACK)"
            Case "B"
                loading = ""
            Case Else
                loading = "ALL LOADED ONTO " & loadingData(1, 4) & " / " & loadingData(1, 5)
        End Select
    Else
        For i = 1 To rowCount
            Dim pcs As String
            pcs = IIf(loadingData(i, 1) = 1, "PKG", "PKGS")
            loading = loading & loadingData(i, 4) & " / " & loadingData(i, 5) & " / " & loadingData(i, 1) & " " & pcs & " / " & loadingData(i, 2) & " K" & vbNewLine
        Next i
    End If
    
    ' Assign the "Loading" to wbMAWB
    With wbMAWB.Worksheets(1).Range("A37")
        Dim loadingLines() As String
        loadingLines = Split(loading, vbNewLine)
        Dim j As Long
        For j = 0 To UBound(loadingLines)
            .Offset(j, 0).value = loadingLines(j)
        Next j
    End With
    
    ' Declare variables for MAWBPCS and MAWBWT
    Dim MAWBPCS As Long
    Dim MAWBWT As Double
    MAWBPCS = 0
    MAWBWT = 0
    
    ' Calculate MAWBPCS and MAWBWT by reading loadingData again
    For i = 1 To rowCount
        Select Case loadingData(i, 3)
            Case "P"
                MAWBPCS = MAWBPCS + 1
            Case "X", "B"
                MAWBPCS = MAWBPCS + loadingData(i, 1)
        End Select
        MAWBWT = MAWBWT + loadingData(i, 2)
    Next i
    
    ' Assign MAWBPCS and MAWBWT to the worksheet
    With wbMAWB.Worksheets(1)
        .Range("A32").value = MAWBPCS
        .Range("C32").value = MAWBWT
    End With
    
    If wbMAWB.Worksheets(1).Range("A1").value = "157" Then
        Dim val1 As Double, val2 As Double
        Dim maxValue As Double
    
        ' Convert values to Double. Val() handles text/blanks by returning 0
        val1 = Val(wbMAWB.Worksheets(1).Range("C32").value)
        val2 = Val(wsOrigin.Cells(cellRow, ColVOL).Value)
    
        ' Find the larger number
        maxValue = Application.Max(val1, val2)
    
        ' Only run Ceiling if maxValue is greater than 0 to avoid errors
        If maxValue > 0 Then
            wbMAWB.Worksheets(1).Range("M32").value = Format(Application.WorksheetFunction.Ceiling(maxValue, 0.5), "0.0")
        Else
            wbMAWB.Worksheets(1).Range("M32").value = "0.0"
        End If
        
        
    End If

    
    
    ' Clean up
    Set rng = Nothing
    Set foundCell = Nothing
End Sub


'Sub SaveFile(cellRow As Long, cellColumn As Long)
'
'    Dim currentPath As String
'    Dim newFolderPath As String
'    Dim newWorkbookName As String
'    Dim newFileName As String
'    Dim oneDrivePath As String
'
'    ' Get the local OneDrive path using environment variable
'    oneDrivePath = Environ("OneDrive")
'
'    ' If OneDrive path is not found, fallback to user's Documents folder
'    If oneDrivePath = "" Then
'        oneDrivePath = Environ("USERPROFILE") & "\Documents"
'    End If
'
'    ' Create subfolder inside OneDrive
'    newFolderPath = oneDrivePath & "\MAWB xls files"
'
'    ' Create the folder if it doesn't exist
'    On Error Resume Next
'    MkDir newFolderPath
'    On Error GoTo 0
'
'    ' Generate filename from cell value
'    newFileName = wbOrigin.Worksheets(1).Range("C" & cellRow).value & " MAWB"
'
'    ' Build full path for new workbook
'    newWorkbookName = newFolderPath & "\" & newFileName & ".xlsx"
'
'    ' Save the workbook
'    On Error Resume Next
'    wbMAWB.SaveAs fileName:=newWorkbookName, FileFormat:=xlOpenXMLWorkbook
'    If Err.Number <> 0 Then
'        MsgBox "Save failed: " & Err.Description
'    End If
'    On Error GoTo 0
'
'End Sub




Sub SaveFile(cellRow, cellColumn)

    Dim currentPath As String
    Dim newFolderPath As String

    ' Get the current path of the workbook
    currentPath = wbOrigin.Path

    ' Specify the name of the new folder
    newFolderPath = currentPath & "\MAWB xls files"

    ' Create the new folder (ignore the error if the folder already exists)
    On Error Resume Next
    MkDir newFolderPath
    On Error GoTo 0

    'Stroe a MAWB# xxx-xxxxxxxx as new file name.
    Dim newFileName As String
    Dim newWorkbookName As String
    newFileName = CStr(wsOrigin.Cells(cellRow, ColMAWB).Value) & " MAWB"
    newWorkbookName = newFolderPath & "\" & newFileName & ".xlsx"

    ' Save the MAWB workbook to the new folder with the .xlsx format
    ' (Application.DisplayAlerts is already False, so overwriting is silent)
    wbMAWB.SaveAs fileName:=newWorkbookName, FileFormat:=xlOpenXMLWorkbook

End Sub


'Returns the MAWB number used in the output file names ("157-48927266").
Private Function MAWBBaseName() As String
    Dim n As String
    n = wbMAWB.Name
    If LCase$(Right$(n, 5)) = ".xlsx" Then n = Left$(n, Len(n) - 5)
    If LCase$(Right$(n, 5)) = " mawb" Then n = Left$(n, Len(n) - 5)
    MAWBBaseName = Trim$(n)
End Function


Sub SaveAsPDFMinimized()

    Dim pdfPath As String

    ' Define the path to save the PDF (the data layer produced by Excel)
    pdfPath = wbMAWB.Path & "\TEMP" & MAWBBaseName() & ".pdf"

    ' Remove an old copy so the export never trips over a locked file
    On Error Resume Next
    If Dir(pdfPath) <> "" Then Kill pdfPath
    On Error GoTo 0

    'Excel's PDF export takes the paper size of the default printer. The MAWB
    'form is A4, so make sure the printer is set to A4 (best effort, no error).
    Call EnsureA4Paper

    ' Save the worksheet as PDF with minimized size
    wbMAWB.Worksheets(1).ExportAsFixedFormat Type:=xlTypePDF, _
                                             fileName:=pdfPath, _
                                             Quality:=xlQualityMinimum, _
                                             IncludeDocProperties:=True, _
                                             IgnorePrintAreas:=False, _
                                             OpenAfterPublish:=False


    If Dir(pdfPath) = "" Then
        Err.Raise vbObjectError + 5, , "Excel could not create the PDF:" & vbCrLf & pdfPath
    End If

    'The form is A4. A Letter page would shift every field, so warn loudly.
    If Not PdfIsA4(pdfPath) Then
        Notify "The Excel PDF came out as Letter size instead of A4." & vbCrLf & vbCrLf & _
               "The MAWB fields will not line up with the pre-printed form." & vbCrLf & _
               "Please set the default printer's paper size to A4 and run again."
    End If

End Sub


'Asks Windows to switch the default printer's paper size to A4 (best effort).
'Only done once per Excel session because PowerShell takes a few seconds to start.
Private Sub EnsureA4Paper()
    Static done As Boolean
    Dim psCommand As String

    If done Then Exit Sub
    done = True

    psCommand = "$p=(Get-CimInstance Win32_Printer | Where-Object {$_.Default}).Name; " & _
                "if($p){$c=Get-PrintConfiguration -PrinterName $p; " & _
                "if($c.PaperSize -ne 'A4'){Set-PrintConfiguration -PrinterName $p -PaperSize A4}}"
    Dbg "ensure A4: " & RunAndWait("powershell -NoProfile -ExecutionPolicy Bypass -Command " & Quote(psCommand))
End Sub


'Quick check on the page size inside the exported PDF (A4 width = 595 pt).
Private Function PdfIsA4(ByVal pdfPath As String) As Boolean
    Dim f As Integer
    Dim s As String
    Dim i As Long
    Dim j As Long
    Dim box As String

    On Error GoTo Unknown
    f = FreeFile
    Open pdfPath For Binary Access Read As #f
    s = Space$(LOF(f))
    Get #f, , s
    Close #f

    i = InStr(s, "/MediaBox")
    If i = 0 Then GoTo Unknown
    j = InStr(i, s, "]")
    If j = 0 Then GoTo Unknown
    box = Mid$(s, i, j - i + 1)

    'Letter = 612 x 792. Anything close to A4 is fine.
    PdfIsA4 = Not (InStr(box, "612") > 0 And InStr(box, "792") > 0)
    Exit Function

Unknown:
    On Error Resume Next
    If f > 0 Then Close #f
    PdfIsA4 = True
End Function

'Stamp the pre-printed MAWB form behind the page Excel just exported.
'Replaces the old "MoveFile + PDFtk" pair, so PDFtk is no longer required.
Sub StampMAWB()

    Dim basePath As String
    Dim overlayPath As String
    Dim outPath As String
    Dim baseName As String

    baseName = MAWBBaseName()
    overlayPath = wbMAWB.Path & "\TEMP" & baseName & ".pdf"
    outPath = wbMAWB.Path & "\" & baseName & "+001.pdf"

    basePath = FindBasePDF()
    If basePath = "" Then
        Notify "Cannot find the pre-printed MAWB form (MAWBBASE_CNEE_Orange.pdf)." & vbCrLf & vbCrLf & _
               "Please put it in the same folder as the flight-plan workbook." & vbCrLf & _
               "The Excel PDF was kept at:" & vbCrLf & overlayPath
        Exit Sub
    End If
    Dbg "base=" & basePath

    ' 1) Preferred: the small Node/pdf-lib stamper that ships in \tools\pdfstamp.
    Dim nodeExe As String
    Dim jsPath As String
    nodeExe = FindNodeExe()
    jsPath = FindStampScript()

    If nodeExe <> "" And jsPath <> "" Then
        jsPath = LocalCopyOfStamper(jsPath)
    End If

    If nodeExe <> "" And jsPath <> "" Then
        If RunAndWait(Quote(nodeExe) & " " & Quote(jsPath) & " " & _
                      Quote(basePath) & " " & Quote(overlayPath) & " " & Quote(outPath)) Then
            CleanUpTempPDF overlayPath
            Exit Sub
        End If
        Notify "The PDF stamping step failed." & vbCrLf & vbCrLf & _
               "The Excel PDF was kept at:" & vbCrLf & overlayPath
        Exit Sub
    End If

    ' 2) Fallback: PDFtk, if it happens to be installed.
    Dim pdftkPath As String
    pdftkPath = FindPdfTk()
    If pdftkPath <> "" Then
        If RunAndWait(Quote(pdftkPath) & " " & Quote(basePath) & " stamp " & _
                      Quote(overlayPath) & " output " & Quote(outPath)) Then
            CleanUpTempPDF overlayPath
            Exit Sub
        End If
    End If

    Notify "Cannot stamp the MAWB form: neither the PDF helper nor PDFtk was found." & vbCrLf & vbCrLf & _
           "The PDF helper should be here:" & vbCrLf & wbOrigin.Path & TOOL_SUBFOLDER & "\stamp.js" & vbCrLf & _
           "Node.js is required (C:\Program Files\nodejs\node.exe)." & vbCrLf & vbCrLf & _
           "The Excel PDF was kept at:" & vbCrLf & overlayPath

End Sub


Private Sub CleanUpTempPDF(ByVal pdfPath As String)
    On Error Resume Next
    If Dir(pdfPath) <> "" Then Kill pdfPath
    On Error GoTo 0
End Sub


'Finds the pre-printed form. MAWBBASE_CNEE_Orange.pdf is the file shipped with this project.
Private Function FindBasePDF() As String
    Dim names As Variant
    Dim folders As Variant
    Dim i As Long
    Dim j As Long
    Dim candidate As String
    Dim parentDir As String

    names = Array("MAWBBASE_compressed.pdf", "MAWBBASE_CNEE_Orange.pdf", "CNEE_ORANGE.pdf")

    'The add-in lives in %APPDATA%\Microsoft\AddIns, so the form copied next to it
    'is found from any flight-plan folder.
    parentDir = ParentFolder(wbOrigin.Path)

    folders = Array(wbOrigin.Path, wbOrigin.Path & "\app\assets\bases", wbOrigin.Path & "\app\data\bases", _
                    parentDir, _
                    ThisWorkbook.Path, ThisWorkbook.Path & TOOL_SUBFOLDER, _
                    ThisWorkbook.Path & "\assets\bases", ThisWorkbook.Path & "\bases", _
                    "C:\MAWB", "C:\MAWB\assets\bases")

    For j = LBound(folders) To UBound(folders)
        For i = LBound(names) To UBound(names)
            candidate = CStr(folders(j)) & "\" & CStr(names(i))
            If Dir(candidate) <> "" Then
                FindBasePDF = candidate
                Exit Function
            End If
        Next i
    Next j
End Function


'Returns the folder above the given path ("" when there is none).
Private Function ParentFolder(ByVal path As String) As String
    Dim p As Long
    If Len(path) = 0 Then Exit Function
    p = InStrRev(path, "\")
    If p > 3 Then ParentFolder = Left$(path, p - 1)
End Function



'Finds the local Node.js executable (installed with the default MSI).
Private Function FindNodeExe() As String
    Dim candidates As Variant
    Dim i As Long
    Dim candidate As String

    candidates = Array( _
        Environ$("ProgramFiles") & "\nodejs\node.exe", _
        Environ$("ProgramFiles(x86)") & "\nodejs\node.exe", _
        Environ$("LOCALAPPDATA") & "\Programs\nodejs\node.exe", _
        Environ$("APPDATA") & "\npm\node.exe", _
        "C:\Program Files\nodejs\node.exe")

    For i = LBound(candidates) To UBound(candidates)
        candidate = CStr(candidates(i))
        If Dir(candidate) <> "" Then
            FindNodeExe = candidate
            Exit Function
        End If
    Next i

    'Last resort: "node.exe" on PATH.
    If CommandExists("node.exe") Then FindNodeExe = "node.exe"
End Function


Private Function FindStampScript() As String
    Dim candidates As Variant
    Dim i As Long
    Dim candidate As String

    candidates = Array( _
        wbOrigin.Path & TOOL_SUBFOLDER & "\stamp.js", _
        ParentFolder(wbOrigin.Path) & TOOL_SUBFOLDER & "\stamp.js", _
        ThisWorkbook.Path & TOOL_SUBFOLDER & "\stamp.js", _
        ThisWorkbook.Path & "\stamp.js", _
        "C:\MAWB" & TOOL_SUBFOLDER & "\stamp.js", _
        Environ$("USERPROFILE") & "\Desktop\VBA MAWB" & TOOL_SUBFOLDER & "\stamp.js")

    For i = LBound(candidates) To UBound(candidates)
        candidate = CStr(candidates(i))
        If Dir(candidate) <> "" Then
            FindStampScript = candidate
            Exit Function
        End If
    Next i
End Function


'Node.js refuses to start a script that sits on a UNC path (\\Mac\Home\...),
'so copy the helper to the local Temp folder and run it from there.
Private Function LocalCopyOfStamper(ByVal jsPath As String) As String
    Dim fso As Object
    Dim srcDir As String
    Dim dstDir As String

    On Error GoTo Failed
    Set fso = CreateObject("Scripting.FileSystemObject")
    srcDir = fso.GetParentFolderName(jsPath)
    dstDir = Environ$("TEMP") & "\mawb_pdfstamp"
    If Not fso.FolderExists(dstDir) Then fso.CreateFolder dstDir
    fso.CopyFile srcDir & "\stamp.js", dstDir & "\stamp.js", True
    fso.CopyFile srcDir & "\pdf-lib.min.js", dstDir & "\pdf-lib.min.js", True
    Dbg "stamper copied to " & dstDir
    LocalCopyOfStamper = dstDir & "\stamp.js"
    Exit Function

Failed:
    LocalCopyOfStamper = ""
End Function


Private Function FindPdfTk() As String
    Dim candidates As Variant
    Dim i As Long

    candidates = Array( _
        Environ$("ProgramFiles(x86)") & "\PDFtk\bin\pdftk.exe", _
        Environ$("ProgramFiles") & "\PDFtk\bin\pdftk.exe", _
        "C:\Program Files (x86)\PDFtk\bin\pdftk.exe", _
        "C:\Program Files\PDFtk\bin\pdftk.exe")

    For i = LBound(candidates) To UBound(candidates)
        If Dir(CStr(candidates(i))) <> "" Then
            FindPdfTk = CStr(candidates(i))
            Exit Function
        End If
    Next i

    If CommandExists("pdftk.exe") Then FindPdfTk = "pdftk.exe"
End Function


Private Function Quote(ByVal s As String) As String
    Quote = Chr$(34) & s & Chr$(34)
End Function


'Runs a command line hidden and waits for it. Returns True when exit code = 0.
Private Function RunAndWait(ByVal commandLine As String) As Boolean
    Dim wsh As Object
    Dim exitCode As Long

    On Error GoTo Failed
    Set wsh = CreateObject("WScript.Shell")
    exitCode = wsh.Run(commandLine, 0, True)
    RunAndWait = (exitCode = 0)
    Exit Function

Failed:
    RunAndWait = False
End Function


Private Function CommandExists(ByVal exeName As String) As Boolean
    Dim wsh As Object
    Dim exec As Object

    On Error GoTo Failed
    Set wsh = CreateObject("WScript.Shell")
    Set exec = wsh.Exec(wsh.ExpandEnvironmentStrings("%ComSpec%") & " /c where " & exeName)
    Do While exec.Status = 0
        DoEvents
    Loop
    CommandExists = (exec.exitCode = 0)
    Exit Function

Failed:
    CommandExists = False
End Function


'Reads the flight-plan header row and maps every field we need to its column.
'The legacy letters are kept as fallback for older flight-plan files.
Public Sub ResolveColumns()

    'Legacy layout (original template).
    ColMAWB = 3         'C
    ColDest = 6         'F
    ColFlight = 7       'G
    ColFlightDate = 8   'H
    ColPkgs = 9         'I
    ColGW = 11          'K
    ColCBM = 12         'L
    ColVOL = 13         'M
    ColShipper = 14     'N
    ColCnee = 15        'O
    ColSpecial = 16     'P
    ColHandling = 16    'P
    ColNotify = 17      'Q
    ColMarks = 18       'R
    ColCommodity = 19   'S

    Dim lastCol As Long
    Dim c As Long
    Dim h As String
    Dim colTemin As Long
    Dim colRemarks As Long

    lastCol = wsOrigin.Cells(1, wsOrigin.Columns.Count).End(xlToLeft).Column
    If lastCol > 200 Then lastCol = 200

    For c = 1 To lastCol
        h = UCase$(Trim$(CStr(wsOrigin.Cells(1, c).Value)))
        If h <> "" Then
            'Chinese headers are written as Unicode code points so this .bas stays ASCII-only
            '(.bas files are imported as ANSI and would otherwise be garbled).
            If InStr(h, CP("603B 63D0 8FD0 5355 53F7")) > 0 Then ColMAWB = c        'MAWB number
            If InStr(h, CP("76EE 7684 7AD9")) > 0 Then ColDest = c                    'destination
            If InStr(h, CP("822A 73ED 53F7")) > 0 Then ColFlight = c                  'flight number
            If InStr(h, CP("822A 73ED 65E5 671F")) > 0 Then ColFlightDate = c         'flight date
            If InStr(h, CP("9884 62A5 4EF6 6570")) > 0 Then ColPkgs = c               'packages
            If InStr(h, CP("9884 62A5 6BDB 91CD")) > 0 Then ColGW = c                 'gross weight
            If InStr(h, CP("9884 62A5 4F53 79EF")) > 0 Then ColCBM = c                'volume (cbm)
            If InStr(h, CP("8BA1 8D39 91CD 91CF")) > 0 Then ColVOL = c                'volumetric weight
            If InStr(h, "SHIPPER") > 0 Then ColShipper = c
            If InStr(h, "CONSIGNEE") > 0 Then ColCnee = c
            If InStr(h, "NOTIFY") > 0 Then ColNotify = c
            If InStr(h, "MARKS") > 0 Then ColMarks = c
            If InStr(h, "NATURE") > 0 Then ColCommodity = c
            If InStr(h, CP("7279 654F")) > 0 Then colTemin = c                       'special / bonded
            If InStr(h, CP("5907 6CE8")) > 0 Then colRemarks = c                     'order remarks
            If InStr(h, "HANDLING") > 0 Then ColHandling = c
        End If
    Next c

    'Use the remark column when the flight plan has one (it carries the BUP note),
    'otherwise keep the "special / bonded" column.
    If colRemarks > 0 Then
        ColSpecial = colRemarks
    ElseIf colTemin > 0 Then
        ColSpecial = colTemin
    End If

End Sub


'Builds a string from space separated Unicode code points (used for the Chinese headers).
Private Function CP(ByVal points As String) As String
    Dim parts() As String
    Dim i As Long
    parts = Split(points, " ")
    For i = LBound(parts) To UBound(parts)
        CP = CP & ChrW$(CLng("&H" & parts(i)))
    Next i
End Function


'Opens HC HIN LISTING.xlsx once (read-only) and selects the sheet for the flight date.
Private Sub OpenHinData(ByVal cellRow As Long)
    Dim path As String

    If Not wsHinData Is Nothing Then Exit Sub

    path = wbOrigin.Path & "\HC HIN LISTING.xlsx"
    If Dir(path) = "" Then
        Err.Raise vbObjectError + 6, , "Cannot find HC HIN LISTING.xlsx next to the flight plan:" & vbCrLf & path
    End If

    Set wbHin = Workbooks.Open(path, ReadOnly:=True)
    Set wsHinData = wbHin.Worksheets(HinSheetName(wbHin, cellRow))
    Dbg "HIN sheet " & wsHinData.Name
End Sub


'HC HIN LISTING.xlsx has one sheet per month (202610, 202611...).
'Use the sheet that matches the flight date, falling back to the first sheet.
Private Function HinSheetName(ByVal wbHin As Workbook, ByVal cellRow As Long) As String
    Dim wanted As String
    Dim flightDate As Date

    On Error Resume Next
    flightDate = CDate(wsOrigin.Cells(cellRow, ColFlightDate).Value)
    If Err.Number = 0 Then
        wanted = Format$(flightDate, "yyyymm")
        Err.Clear
        If SheetExists(wbHin, wanted) Then
            HinSheetName = wanted
            On Error GoTo 0
            Exit Function
        End If
    End If
    On Error GoTo 0

    HinSheetName = wbHin.Worksheets(1).Name
End Function


Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim sh As Object

    On Error Resume Next
    Set sh = wb.Sheets(sheetName)
    SheetExists = Not sh Is Nothing
    On Error GoTo 0
    Set sh = Nothing
End Function







