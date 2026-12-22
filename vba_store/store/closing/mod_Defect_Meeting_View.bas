Attribute VB_Name = "mod_Defect_Meeting_View"
' @Title: 缺陷會議逐張檢視模式
' @Covers: n300_vba_049
' @Summary: 以大字版顯示一張缺陷，可上一張、下一張並即時填決定、負責人同日期。
' @Category: closing
' @App: Excel
' @Macro: Start_Defect_Meeting / Next_Defect / Prev_Defect
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Start_Defect_Meeting shows one open defect at a time in large type.
' Type Decision, Owner and Due in the yellow boxes, then use the
' buttons: Next and Previous save what you typed. Decisions are kept on
' the Meeting Decisions sheet; mod_Meeting_Writeback puts them into the
' Defects sheet after the meeting.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_VIEW As String = "Defect Meeting"
Private Const SHEET_LOG As String = "Meeting Decisions"

Private Const MOD_NAME As String = "mod_Defect_Meeting_View"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Start_Defect_Meeting()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Start_Defect_Meeting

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

Private Sub Run_Start_Defect_Meeting()
    Dim v As Worksheet, i As Long, b As Object, a As Variant
    If Not HasSh(SHEET_VIEW) Then
        Set v = NewSh(SHEET_VIEW)
        v.Columns(1).ColumnWidth = 18
        v.Columns(2).ColumnWidth = 90
        a = Array("Defect ID", "Title", "Module", "Severity", "Priority", "Status", "Steps", "Expected", "Actual", "Comments", "Decision", "Owner", "Due")
        For i = 0 To UBound(a)
            v.Cells(i + 3, 1).Value = a(i)
        Next i
        v.Range("A3:B15").Font.Size = 16
        v.Range("B3:B15").WrapText = True
        v.Range("A3:B15").VerticalAlignment = xlTop
        v.Range("B3:B15").HorizontalAlignment = xlLeft
        v.Range("A3:B15").Borders.Color = 12566463
        v.Range("B13:B15").Interior.Color = 13431551
        For i = 0 To 1
            Set b = v.Buttons.Add(110 + i * 110, 4, 100, 24)
            b.Caption = Array("Previous", "Next")(i)
            b.OnAction = Array("Prev_Defect", "Next_Defect")(i)
        Next i
    End If
    Move_ 0
End Sub

Public Sub Next_Defect()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Next_Defect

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

Private Sub Run_Next_Defect()
    Move_ 1
End Sub

Public Sub Prev_Defect()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Prev_Defect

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

Private Sub Run_Prev_Defect()
    Move_ -1
End Sub

Private Sub Move_(ByVal dirn As Long)
    Dim v As Worksheet, ws As Worksheet, list As Collection, r As Long, i As Long, at_ As Long, id As String
    Set v = Sh(SHEET_VIEW)
    Set ws = Sh(SHEET_DEFECTS)
    Keep v
    Set list = New Collection
    For r = 2 To LastRow(ws)
        id = Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)
        If Len(id) > 0 And Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
            list.Add r
            If StrComp(id, Txt(v.Range("B3").Value), vbTextCompare) = 0 Then at_ = list.Count
        End If
    Next r
    If list.Count = 0 Then Fail "There is no open defect."
    at_ = WorksheetFunction.Max(1, WorksheetFunction.Min(list.Count, at_ + dirn))
    v.Range("A1").Value = "No. " & at_ & " of " & list.Count
    For i = 3 To 15
        v.Cells(i, 2).Value = Cel(ws, list(at_), Col(ws, Txt(v.Cells(i, 1).Value), False))
    Next i
    v.Range("B13").ClearContents
    v.Range("B15").NumberFormat = "yyyy-mm-dd"
    v.Range("A20").Value = "shown"
    v.Range("A20").Font.Color = vbWhite
    v.Range("B20").Value = Txt(v.Range("B14").Value) & "|" & Txt(v.Range("B15").Value)
    v.Range("B20").Font.Color = vbWhite
    Application.Goto v.Range("B13")
End Sub

Private Sub Keep(ByVal v As Worksheet)
    ' Saves a decision, or a changed owner / due date
    Dim lg As Worksheet, r As Long
    If Txt(v.Range("A20").Value) <> "shown" Then Exit Sub
    If Len(Txt(v.Range("B13").Value)) = 0 And Txt(v.Range("B20").Value) = Txt(v.Range("B14").Value) & "|" & Txt(v.Range("B15").Value) Then Exit Sub
    Set lg = GetSh(SHEET_LOG, "Time,Defect ID,Decision,Owner,Due,Written Back")
    r = LastRow(lg) + 1
    PutRow lg, r, Now, Txt(v.Range("B3").Value), Txt(v.Range("B13").Value), Txt(v.Range("B14").Value), v.Range("B15").Value
    lg.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm"
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
