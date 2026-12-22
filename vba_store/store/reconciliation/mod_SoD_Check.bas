Attribute VB_Name = "mod_SoD_Check"
' @Title: SoD 衝突規則表維護與標示
' @Covers: n300_vba_094
' @Summary: 維護衝突權限組合，標示同時擁有兩項權限嘅用戶同例外批准日期。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_SoD
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Check_SoD compares User Permissions (User, Permission) with SoD Rules
' (Rule, Permission A, Permission B, Risk) and lists each user holding
' both sides. SoD Exceptions (User, Rule, Approved By, Valid Until) is
' used to show which conflicts are approved and still valid.
' Missing rule and exception sheets are created for you to fill in.
'==============================================================

' ---- Settings ----
Private Const SHEET_PERM As String = "User Permissions"
Private Const SHEET_RULES As String = "SoD Rules"
Private Const SHEET_EXC As String = "SoD Exceptions"

Private Const MOD_NAME As String = "mod_SoD_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_SoD()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_SoD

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

Private Sub Run_Check_SoD()
    Dim ws As Worksheet, ru As Worksheet, ex As Worksheet, o As Worksheet, has_ As Object, us As Object, ap As Object, r As Long, k As Long, u As Variant, a As String, b As String, s As String, key As String, open_ As Long
    Set ws = Sh(SHEET_PERM)
    Set ru = GetSh(SHEET_RULES, "Rule,Permission A,Permission B,Risk")
    Set ex = GetSh(SHEET_EXC, "User,Rule,Approved By,Valid Until")
    If LastRow(ru) < 2 Then Fail "Fill in the " & SHEET_RULES & " sheet, then run again."
    Set has_ = Dict()
    Set us = Dict()
    Set ap = Dict()
    For r = 2 To LastRow(ws)
        a = Txt(ws.Cells(r, Col(ws, "User")).Value)
        If Len(a) > 0 Then
            us(a) = 1
            has_(a & "|" & Txt(ws.Cells(r, Col(ws, "Permission")).Value)) = 1
        End If
    Next r
    For r = 2 To LastRow(ex)
        key = Txt(ex.Cells(r, Col(ex, "User")).Value) & "|" & Txt(ex.Cells(r, Col(ex, "Rule")).Value)
        If Len(Txt(ex.Cells(r, Col(ex, "Approved By")).Value)) = 0 Then
            ap(key) = "Exception has no approver"
        ElseIf Not IsDate(ex.Cells(r, Col(ex, "Valid Until")).Value) Then
            ap(key) = "Exception has no end date"
        ElseIf ex.Cells(r, Col(ex, "Valid Until")).Value < Date Then
            ap(key) = "Exception expired " & Format$(ex.Cells(r, Col(ex, "Valid Until")).Value, "yyyy-mm-dd")
        Else
            ap(key) = "Approved until " & Format$(ex.Cells(r, Col(ex, "Valid Until")).Value, "yyyy-mm-dd")
        End If
    Next r
    Set o = NewSh("SoD Result")
    Head o, "User,Rule,Permission A,Permission B,Risk,Status"
    k = 1
    For Each u In us.Keys
        For r = 2 To LastRow(ru)
            a = Txt(ru.Cells(r, Col(ru, "Permission A")).Value)
            b = Txt(ru.Cells(r, Col(ru, "Permission B")).Value)
            If Len(a) > 0 And Len(b) > 0 And has_.Exists(u & "|" & a) And has_.Exists(u & "|" & b) Then
                key = u & "|" & Txt(ru.Cells(r, Col(ru, "Rule")).Value)
                s = "Not approved"
                If ap.Exists(key) Then s = ap(key)
                k = k + 1
                PutRow o, k, u, Txt(ru.Cells(r, Col(ru, "Rule")).Value), a, b, Cel(ru, r, Col(ru, "Risk", False)), s
                If Left$(s, 14) = "Approved until" Then
                    o.Cells(k, 6).Interior.Color = 13561798
                Else
                    o.Cells(k, 6).Interior.Color = 13551615
                    open_ = open_ + 1
                End If
            End If
        Next r
    Next u
    Look o
    Say k - 1 & " conflict(s), " & open_ & " without a valid approval."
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

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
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
