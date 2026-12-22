Attribute VB_Name = "mod_Scope_Tag"
' @Title: 測試範圍內外 (In / Out of Scope) 標籤器
' @Covers: n300_vba_009
' @Summary: 選取需求後加上範圍標記、原因同日期，並自動更新範圍摘要數量。
' @Category: closing
' @App: Excel
' @Macro: Mark_In_Scope / Mark_Out_Of_Scope
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select requirements, then run Mark_In_Scope or Mark_Out_Of_Scope.
' Out of scope asks for a reason. The date is filled in for you, and
' the Scope Summary sheet counts In, Out and Not decided by module.
'==============================================================

' ---- Settings ----
Private Const SHEET_REQ As String = "Requirements"
Private Const SHEET_SUM As String = "Scope Summary"

Private Const MOD_NAME As String = "mod_Scope_Tag"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Mark_In_Scope()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_In_Scope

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

Private Sub Run_Mark_In_Scope()
    Tag "In", ""
End Sub

Public Sub Mark_Out_Of_Scope()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Out_Of_Scope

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

Private Sub Run_Mark_Out_Of_Scope()
    Dim why As String
    why = Ask("Why is it out of scope?")
    If Len(why) = 0 Then Fail "A reason is needed. Nothing was changed."
    Tag "Out", why
End Sub

Private Sub Tag(ByVal mark As String, ByVal why As String)
    Dim ws As Worksheet, r As Variant, n As Long, cS As Long, cR As Long, cD As Long
    Set ws = Sh(SHEET_REQ)
    cS = AddCol(ws, "Scope")
    cR = AddCol(ws, "Scope Reason")
    cD = AddCol(ws, "Scope Date")
    For Each r In SelRows(ws)
        ws.Cells(r, cS).Value = mark
        ws.Cells(r, cS).Interior.Color = IIf(mark = "In", 13561798, 14277081)
        ws.Cells(r, cR).Value = why
        ws.Cells(r, cD).Value = Date
        n = n + 1
    Next r
    Summary ws, cS
    Say n & " requirement(s) marked " & mark & "."
End Sub

Private Sub Summary(ByVal ws As Worksheet, ByVal cS As Long)
    Dim o As Worksheet, cnt As Object, r As Long, c As Long, m As String, k As Variant, v As Variant
    c = Col(ws, "Module", False)
    Set cnt = Dict()
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Req ID")).Value)) > 0 Then
            m = Txt(Cel(ws, r, c))
            If Len(m) = 0 Then m = "(no module)"
            If Not cnt.Exists(m) Then cnt(m) = Array(0, 0, 0)
            v = cnt(m)
            Select Case LCase$(Txt(ws.Cells(r, cS).Value))
                Case "in": v(0) = v(0) + 1
                Case "out": v(1) = v(1) + 1
                Case Else: v(2) = v(2) + 1
            End Select
            cnt(m) = v
        End If
    Next r
    Set o = GetSh(SHEET_SUM, "Module,In,Out,Not decided,Total")
    If LastRow(o) > 1 Then o.Range("A2").Resize(LastRow(o), 5).ClearContents
    r = 1
    For Each k In cnt.Keys
        r = r + 1
        PutRow o, r, k, cnt(k)(0), cnt(k)(1), cnt(k)(2), cnt(k)(0) + cnt(k)(1) + cnt(k)(2)
    Next k
    o.Cells(r + 1, 1).Value = "Total"
    o.Cells(r + 1, 2).Resize(1, 4).Formula = "=SUM(B2:B" & r & ")"
    Application.Goto ws.Range(ws.Cells(2, 1).Address)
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

Private Function AddCol(ByVal ws As Worksheet, ByVal head As String) As Long
    ' Like Col, but adds the header at the right when it is missing
    AddCol = Col(ws, head, False)
    If AddCol = 0 Then
        AddCol = LastCol(ws)
        If Len(Txt(ws.Cells(1, AddCol).Value)) > 0 Then AddCol = AddCol + 1
        ws.Cells(1, AddCol).Value = head
        ws.Cells(1, AddCol).Font.Bold = True
    End If
End Function

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
End Function
