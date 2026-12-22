Attribute VB_Name = "mod_My_Work_List"
' @Title: 測試員個人工作清單頁
' @Covers: n300_vba_042
' @Summary: 選姓名後建立個人頁，列出今日要做、重測、阻塞同逾期個案。
' @Category: closing
' @App: Excel
' @Macro: Make_My_Work_List
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Type a tester name. A personal sheet lists that person's open cases in
' groups: Retest, Overdue, Due today, Blocked and Coming up.
' Running it again for the same name rebuilds that person's sheet.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_My_Work_List"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_My_Work_List()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_My_Work_List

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

Private Sub Run_Make_My_Work_List()
    Dim ws As Worksheet, o As Worksheet, who As String, r As Long, k As Long, g_ As Variant, grp As String, s As String, d As Variant, n As Long, cE As Long, seen As Long
    Set ws = Sh(SHEET_CASES)
    who = Ask("Tester name:", Application.UserName)
    If Len(who) = 0 Then Fail "A name is needed."
    s = Left$("My " & SafeName(who), 31)
    cE = Col(ws, "Planned End", False)
    For r = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(r, Col(ws, "Tester")).Value), who, vbTextCompare) = 0 Then seen = seen + 1
    Next r
    If seen = 0 Then Fail "No case is assigned to " & who & "."
    If HasSh(s) Then
        Set o = Sh(s)
        o.Cells.Clear
    Else
        Set o = NewSh(s)
    End If
    Head o, "Group,Case ID,Title,Module,Priority,Planned End,Status,Actual Result"
    k = 1
    For Each g_ In Array("Retest", "Overdue", "Due today", "Blocked", "Coming up")
        For r = 2 To LastRow(ws)
            If StrComp(Txt(ws.Cells(r, Col(ws, "Tester")).Value), who, vbTextCompare) = 0 Then
                s = Verdict(ws.Cells(r, Col(ws, "Status")).Value)
                d = Cel(ws, r, cE)
                grp = "Coming up"
                If s = "Pass" Then
                    grp = ""
                ElseIf s = "Fail" Then
                    grp = "Retest"
                ElseIf s = "Blocked" Then
                    grp = "Blocked"
                ElseIf IsDate(d) Then
                    If CDate(d) < Date Then grp = "Overdue"
                    If Int(CDate(d)) = Date Then grp = "Due today"
                End If
                If grp = g_ Then
                    k = k + 1
                    PutRow o, k, grp, ws.Cells(r, Col(ws, "Case ID")).Value, Cel(ws, r, Col(ws, "Title", False)), Cel(ws, r, Col(ws, "Module", False)), Cel(ws, r, Col(ws, "Priority", False)), d, s, Cel(ws, r, Col(ws, "Actual Result", False))
                    o.Cells(k, 1).Interior.Color = Choose(WorksheetFunction.Match(grp, Array("Retest", "Overdue", "Due today", "Blocked", "Coming up"), 0), 10284031, 13551615, 13561798, 14277081, 16247773)
                End If
            End If
        Next r
    Next g_
    Look o
    Application.Goto o.Range("A1")
    Say who & ": " & k - 1 & " open case(s) out of " & seen & "."
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
End Function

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

Private Function Verdict(ByVal v As Variant) As String
    ' Pass / Fail / Blocked / Not Run, English or Chinese
    Dim s As String
    s = LCase$(Txt(v))
    Select Case s
        Case "pass", "passed", "ok", "p", ChrW(&H901A) & ChrW(&H904E): Verdict = "Pass"
        Case "fail", "failed", "f", ChrW(&H5931) & ChrW(&H6557): Verdict = "Fail"
        Case "blocked", "block", "b", ChrW(&H963B) & ChrW(&H585E): Verdict = "Blocked"
        Case Else: Verdict = "Not Run"
    End Select
End Function

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbCr, vbLf, vbTab)
        s = Replace(s, c, "_")
    Next c
    SafeName = Trim$(Left$(s, 100))
    If Len(SafeName) = 0 Then SafeName = "Untitled"
End Function
