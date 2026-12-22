Attribute VB_Name = "mod_UAT_Workbook"
' @Title: 一鍵建立標準 UAT 活頁簿
' @Covers: n300_vba_001
' @Summary: 建立封面、範圍、個案、執行、缺陷同簽收工作表，套用統一欄名、下拉選單同凍結標題。
' @Category: closing
' @App: Excel
' @Macro: Make_UAT_Workbook
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Run it from any workbook. A new workbook opens with the sheets
' Cover, Scope, Requirements, Cases, Steps, Defects, Sign-off and
' Lists, using the column names that the other UAT macros expect.
' Your current workbook is not changed. Save the new one yourself.
'==============================================================

' ---- Settings ----
Private Const MAX_ROWS As Long = 1000 ' rows that get a drop-down list

Private Const MOD_NAME As String = "mod_UAT_Workbook"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_UAT_Workbook()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_UAT_Workbook

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Make_UAT_Workbook()
    Dim wb As Workbook, ws As Worksheet, first As Worksheet, a As Variant, i As Long, p As Variant
    Set wb = Workbooks.Add
    Set first = wb.Worksheets(1)
    a = Array("Cover|Item,Value", "Scope|Item,Module,In / Out,Reason,Agreed By,Date", _
        "Requirements|Req ID,Module,Title,Priority,Owner,Scope", _
        "Cases|Case ID,Req ID,Module,Title,Precondition,Priority,Tester,Status,Executed On,Actual Result,Defect ID,Evidence,Depends On,Est Hours,Planned Start,Planned End", _
        "Steps|Case ID,Step,Action,Expected,Result", _
        "Defects|Defect ID,Case ID,Module,Title,Type,Severity,Priority,Status,Owner,Vendor,Opened,Due,Closed,Environment,Steps,Expected,Actual,Evidence,Fix Version,Retest,Reopen Count,Comments", _
        "Sign-off|Module,Owner,Cases,Passed,Open Defects,Decision,Signed By,Signed On,Remarks", _
        "Lists|Tester,Module,Status,Priority,Severity,Defect Status")
    For i = 0 To UBound(a)
        p = Split(a(i), "|")
        Set ws = GetSh(p(0), p(1))
        Freeze ws, 1, 0
        ws.Columns.ColumnWidth = 16
    Next i
    Set ws = Sh("Cover")
    For Each p In Array("Project", "System", "UAT Round", "Environment", "Version", "UAT Lead", "Start Date", "End Date", "Entry Criteria", "Exit Criteria")
        i = LastRow(ws) + 1
        ws.Cells(i, 1).Value = p
    Next p
    ws.Columns(2).ColumnWidth = 60
    Set ws = Sh("Lists")
    FillList ws, 3, "Not Run,Pass,Fail,Blocked"
    FillList ws, 4, "High,Medium,Low"
    FillList ws, 5, "Critical,High,Medium,Low"
    FillList ws, 6, "New,In Progress,Ready for Retest,Reopened,Closed"
    DropCol "Requirements", "Priority", "=Lists!$D$2:$D$4"
    DropCol "Requirements", "Scope", "In,Out"
    DropCol "Scope", "In / Out", "In,Out"
    DropCol "Cases", "Priority", "=Lists!$D$2:$D$4"
    DropCol "Cases", "Status", "=Lists!$C$2:$C$5"
    DropCol "Cases", "Tester", "=Lists!$A$2:$A$100"
    DropCol "Cases", "Module", "=Lists!$B$2:$B$100"
    DropCol "Steps", "Result", "=Lists!$C$2:$C$5"
    DropCol "Defects", "Severity", "=Lists!$E$2:$E$5"
    DropCol "Defects", "Priority", "=Lists!$D$2:$D$4"
    DropCol "Defects", "Status", "=Lists!$F$2:$F$6"
    DropCol "Sign-off", "Decision", "Approved,Approved with conditions,Rejected"
    Application.DisplayAlerts = False
    first.Delete
    Application.Goto Sh("Cover").Range("B2")
    Say "New UAT workbook is ready. Fill the Lists sheet first, then save the workbook."
End Sub

Private Sub FillList(ByVal ws As Worksheet, ByVal c As Long, ByVal list As String)
    Dim a As Variant, i As Long
    a = Split(list, ",")
    For i = 0 To UBound(a)
        ws.Cells(i + 2, c).Value = a(i)
    Next i
End Sub

Private Sub DropCol(ByVal shName As String, ByVal head As String, ByVal list As String)
    Drop Sh(shName).Cells(2, Col(Sh(shName), head)).Resize(MAX_ROWS), list
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
End Function

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function

Private Function NewSh(ByVal shName As String) As Worksheet
    ' Always a new sheet: an existing one is never overwritten
    Dim k As Long, s As String
    s = Left$(shName, 31)
    k = 1
    Do While HasSh(s)
        k = k + 1
        s = Left$(shName, 26) & " (" & k & ")"
    Loop
    Set NewSh = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count))
    NewSh.Name = s
End Function

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
End Function

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Function LastCol(ByVal ws As Worksheet) As Long
    ' Counts hidden columns too, which End(xlToLeft) would skip
    Dim c As Range
    Set c = ws.Rows(1).Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious)
    LastCol = 1
    If Not c Is Nothing Then LastCol = c.Column
End Function

Private Sub Freeze(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    ' Freezes the top rows / left columns; ignored when the window cannot do it
    If Not ActiveSheet Is ws Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = r
    ActiveWindow.SplitColumn = c
    ActiveWindow.FreezePanes = True
End Sub

Private Function Col(ByVal ws As Worksheet, ByVal head As String, Optional ByVal must As Boolean = True) As Long
    ' Column number of a header in row 1 (0 when it is optional and missing)
    Dim c As Long
    For c = 1 To LastCol(ws)
        If StrComp(Txt(ws.Cells(1, c).Value), head, vbTextCompare) = 0 Then
            Col = c
            Exit Function
        End If
    Next c
    If must Then Fail "Sheet """ & ws.Name & """ has no column named """ & head & """ in row 1."
End Function

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
