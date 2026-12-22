Attribute VB_Name = "mod_Audit_Trail"
' @Title: Audit Trail 改動紀錄工作表自動記錄
' @Category: closing
' @App: Excel
' @Macro: Take_Snapshot / Log_Changes
' @Summary: 標記批核前後變動嘅金額並記錄操作時間與用戶。
' @Covers: vba_acc_13
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Audit_Trail  (covers vba_acc_13)
' Record what changed on a sheet between "before approval" and
' "after approval", with time and user.
'   1. Take_Snapshot       : run on the sheet BEFORE review. Saves a
'                            copy of all values to a very-hidden sheet.
'   2. Log_Changes         : run AFTER changes. Every cell whose value
'                            differs from the snapshot is written to
'                            sheet "Audit_Trail" (time, user, sheet,
'                            cell, old, new, difference) and the changed
'                            cells are coloured light blue.
'                            You can then refresh the snapshot.
' Snapshot sheet name: "_snap_" + first 25 chars of the sheet name.
' Compares values (formula results), not formulas.
'==============================================================

Private Const SH_LOG As String = "Audit_Trail"
Private Const SNAP_PREFIX As String = "_snap_"
Private Const CLR_CHANGED As Long = 16247773   ' RGB(221,235,247)

Public Sub Take_Snapshot()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim snap As Worksheet
    Dim lastCell As Range

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    If Left$(ws.Name, Len(SNAP_PREFIX)) = SNAP_PREFIX Or ws.Name = SH_LOG Then
        MsgBox "Activate the sheet you want to track first.", vbExclamation, "mod_Audit_Trail"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set snap = GetSnapSheet(ws, True)
    snap.Cells.Clear
    Set lastCell = LastUsedCell(ws)
    If Not lastCell Is Nothing Then
        snap.Range("A1").Resize(lastCell.Row, lastCell.Column).Value = _
            ws.Range("A1").Resize(lastCell.Row, lastCell.Column).Value
    End If
    snap.Visible = xlSheetVeryHidden
    ws.Activate

    MsgBox "Snapshot saved for sheet '" & ws.Name & "' at " & Format(Now, "yyyy-mm-dd hh:nn:ss") & ".", _
           vbInformation, "mod_Audit_Trail"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Audit_Trail"
    Resume CleanExit
End Sub

Public Sub Log_Changes()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim snap As Worksheet
    Dim logWs As Worksheet
    Dim c1 As Range
    Dim c2 As Range
    Dim nRows As Long
    Dim nCols As Long
    Dim cur As Variant
    Dim old As Variant
    Dim r As Long
    Dim c As Long
    Dim logRow As Long
    Dim nChg As Long
    Dim stamp As Date
    Dim who As String
    Dim ans As VbMsgBoxResult

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set snap = GetSnapSheet(ws, False)
    If snap Is Nothing Then
        MsgBox "No snapshot for this sheet. Run Take_Snapshot first.", vbExclamation, "mod_Audit_Trail"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set c1 = LastUsedCell(ws)
    Set c2 = LastUsedCell(snap)
    nRows = 1: nCols = 1
    If Not c1 Is Nothing Then nRows = c1.Row: nCols = c1.Column
    If Not c2 Is Nothing Then
        If c2.Row > nRows Then nRows = c2.Row
        If c2.Column > nCols Then nCols = c2.Column
    End If
    cur = ws.Range("A1").Resize(nRows, nCols).Value
    old = snap.Range("A1").Resize(nRows, nCols).Value
    If Not IsArray(cur) Then cur = ToArray(cur)
    If Not IsArray(old) Then old = ToArray(old)

    Set logWs = GetOrCreateLog(ActiveWorkbook)
    logRow = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row
    stamp = Now
    who = Application.UserName & " (" & Environ$("USERNAME") & ")"

    For r = 1 To nRows
        For c = 1 To nCols
            If Not SameValue(cur(r, c), old(r, c)) Then
                logRow = logRow + 1
                nChg = nChg + 1
                logWs.Cells(logRow, 1).Value = stamp
                logWs.Cells(logRow, 2).Value = who
                logWs.Cells(logRow, 3).Value = ws.Name
                logWs.Cells(logRow, 4).Value = ws.Cells(r, c).Address(False, False)
                logWs.Cells(logRow, 5).Value = ShowVal(old(r, c))
                logWs.Cells(logRow, 6).Value = ShowVal(cur(r, c))
                If IsNum(cur(r, c)) Or IsNum(old(r, c)) Then
                    logWs.Cells(logRow, 7).Value = Round(NumOrZero(cur(r, c)) - NumOrZero(old(r, c)), 2)
                End If
                ws.Cells(r, c).Interior.Color = CLR_CHANGED
            End If
        Next c
    Next r
    logWs.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    logWs.Columns(7).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    logWs.Columns("A:G").AutoFit

    Application.ScreenUpdating = True
    ans = MsgBox(nChg & " changed cell(s) logged to '" & SH_LOG & "'." & vbCrLf & vbCrLf & _
                 "Refresh the snapshot now (so the next log starts from here)?", vbYesNo + vbQuestion, "mod_Audit_Trail")
    If ans = vbYes Then
        snap.Cells.Clear
        snap.Range("A1").Resize(nRows, nCols).Value = ws.Range("A1").Resize(nRows, nCols).Value
    End If

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Audit_Trail"
    Resume CleanExit
End Sub

Private Function GetSnapSheet(ByVal ws As Worksheet, ByVal create As Boolean) As Worksheet
    Dim nm As String
    Dim s As Worksheet
    nm = SNAP_PREFIX & Left$(ws.Name, 25)
    On Error Resume Next
    Set s = ws.Parent.Worksheets(nm)
    On Error GoTo 0
    If s Is Nothing And create Then
        Set s = ws.Parent.Worksheets.Add(After:=ws.Parent.Worksheets(ws.Parent.Worksheets.Count))
        s.Name = nm
    End If
    Set GetSnapSheet = s
End Function

Private Function GetOrCreateLog(ByVal wb As Workbook) As Worksheet
    Dim s As Worksheet
    On Error Resume Next
    Set s = wb.Worksheets(SH_LOG)
    On Error GoTo 0
    If s Is Nothing Then
        Set s = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        s.Name = SH_LOG
        s.Range("A1:G1").Value = Array("Time", "User", "Sheet", "Cell", "Old value", "New value", "Difference")
        s.Range("A1:G1").Font.Bold = True
    End If
    Set GetOrCreateLog = s
End Function

Private Function LastUsedCell(ByVal ws As Worksheet) As Range
    Dim lr As Range
    Dim lc As Range
    Set lr = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    Set lc = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If lr Is Nothing Or lc Is Nothing Then Exit Function
    Set LastUsedCell = ws.Cells(lr.Row, lc.Column)
End Function

Private Function ToArray(ByVal v As Variant) As Variant
    Dim a(1 To 1, 1 To 1) As Variant
    a(1, 1) = v
    ToArray = a
End Function

Private Function SameValue(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then
        If IsError(a) And IsError(b) Then SameValue = (CStr(a) = CStr(b))
        Exit Function
    End If
    If IsEmpty(a) And IsEmpty(b) Then SameValue = True: Exit Function
    If IsNum(a) And IsNum(b) Then
        SameValue = (Abs(CDbl(a) - CDbl(b)) < 0.000001)
    Else
        SameValue = (CStr(a) = CStr(b))
    End If
End Function

Private Function ShowVal(ByVal v As Variant) As Variant
    If IsError(v) Then
        ShowVal = "#ERROR"
    ElseIf VarType(v) = vbString Then
        ShowVal = "'" & v
    Else
        ShowVal = v
    End If
End Function

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    IsNum = IsNumeric(v)
End Function

Private Function NumOrZero(ByVal v As Variant) As Double
    If IsNum(v) Then NumOrZero = CDbl(v)
End Function