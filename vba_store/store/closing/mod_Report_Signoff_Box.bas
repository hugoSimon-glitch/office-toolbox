Attribute VB_Name = "mod_Report_Signoff_Box"
' @Title: 報表驗收簽核意見框
' @Covers: n300_vba_080
' @Summary: 喺每份待驗收報表加入統一意見框，記錄驗收人、結論同待改項目，再彙總到驗收總表。
' @Category: closing
' @App: Excel
' @Macro: Add_Signoff_Box / Collect_Signoffs
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Add_Signoff_Box puts the same small box (Reviewer, Date, Decision,
' Changes needed) two rows below the data of the active report sheet.
' Collect_Signoffs reads the box of every sheet into one summary.
'==============================================================

' ---- Settings ----
Private Const SHEET_SUM As String = "Report Sign-offs"

Private Const MOD_NAME As String = "mod_Report_Signoff_Box"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Add_Signoff_Box()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Add_Signoff_Box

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

Private Sub Run_Add_Signoff_Box()
    Dim ws As Worksheet, r As Long, i As Long, p As Range
    Set ws = ActiveSheet
    If BoxRow(ws) > 0 Then Fail "This sheet already has a sign-off box."
    r = LastRow(ws) + 2
    ws.Cells(r, 1).Value = "REPORT SIGN-OFF"
    ws.Cells(r, 1).Font.Bold = True
    For i = 1 To 4
        ws.Cells(r + i, 1).Value = Array("Reviewer", "Date", "Decision", "Changes needed")(i - 1)
    Next i
    Set p = ws.Cells(r + 1, 2).Resize(4)
    p.Interior.Color = 13431551
    p.HorizontalAlignment = xlLeft
    p.Cells(2).NumberFormat = "yyyy-mm-dd"
    Drop p.Cells(3), "Accepted,Accepted with changes,Rejected"
    ws.Cells(r, 1).Resize(5, 2).Borders.Color = 10921638
    Application.Goto p.Cells(1)
End Sub

Public Sub Collect_Signoffs()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Collect_Signoffs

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

Private Sub Run_Collect_Signoffs()
    Dim o As Worksheet, ws As Worksheet, r As Long, k As Long, wait_ As Long
    If HasSh(SHEET_SUM) Then
        Set o = Sh(SHEET_SUM)
        o.Cells.Clear
    Else
        Set o = NewSh(SHEET_SUM)
    End If
    Head o, "Sheet,Reviewer,Date,Decision,Changes Needed"
    k = 1
    For Each ws In ActiveWorkbook.Worksheets
        r = BoxRow(ws)
        If r > 0 Then
            k = k + 1
            PutRow o, k, ws.Name, ws.Cells(r + 1, 2).Value, ws.Cells(r + 2, 2).Value, ws.Cells(r + 3, 2).Value, ws.Cells(r + 4, 2).Value
            If Len(Txt(ws.Cells(r + 3, 2).Value)) = 0 Or Len(Txt(ws.Cells(r + 1, 2).Value)) = 0 Then
                o.Cells(k, 4).Value = "Waiting"
                wait_ = wait_ + 1
            End If
            o.Cells(k, 4).Interior.Color = IIf(o.Cells(k, 4).Value = "Accepted", 13561798, IIf(o.Cells(k, 4).Value = "Rejected", 13551615, 10284031))
        End If
    Next ws
    Look o
    Say k - 1 & " report(s) with a box, " & wait_ & " still waiting."
End Sub

Private Function BoxRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    For r = LastRow(ws) To 1 Step -1
        If Txt(ws.Cells(r, 1).Value) = "REPORT SIGN-OFF" Then
            BoxRow = r
            Exit Function
        End If
    Next r
End Function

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

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
End Sub

Private Sub Look(ByVal ws As Worksheet)
    ' Column widths, wrapping and a filter on row 1
    Dim c As Long, n As Long
    n = LastCol(ws)
    ws.Range(ws.Columns(1), ws.Columns(n)).AutoFit
    For c = 1 To n
        If ws.Columns(c).ColumnWidth > 50 Then
            ws.Columns(c).ColumnWidth = 50
            ws.Columns(c).WrapText = True
        End If
    Next c
    If Not ws.AutoFilterMode And LastRow(ws) > 1 Then ws.Cells(1, 1).Resize(LastRow(ws), n).AutoFilter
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

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
