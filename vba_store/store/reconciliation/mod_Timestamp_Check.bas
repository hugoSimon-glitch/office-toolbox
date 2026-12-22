Attribute VB_Name = "mod_Timestamp_Check"
' @Title: 單據日期與系統時間合理性檢查
' @Covers: n300_vba_101
' @Summary: 標示建立時間早過單據日期、未來日期、非常規時段同批核早過提交項目。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_Timestamps
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Checks the active list for impossible or unusual times. Columns used
' when present: Document Date, Created On, Submitted On, Approved On.
' Finds: created before the document date, future dates, approved before
' submitted, weekend or outside-hours entries. Results go to a new sheet.
'==============================================================

' ---- Settings ----
Private Const START_HOUR As Long = 7
Private Const END_HOUR As Long = 21
Private Const DOC_COL As String = "Document"

Private Const MOD_NAME As String = "mod_Timestamp_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Timestamps()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Timestamps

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

Private Sub Run_Check_Timestamps()
    Dim ws As Worksheet, o As Worksheet, r As Long, k As Long, d As Variant, c As Variant, s As Variant, a As Variant, h As Variant, id As String, n As Long
    Set ws = ActiveSheet
    If Col(ws, "Created On", False) + Col(ws, "Approved On", False) + Col(ws, "Submitted On", False) = 0 Then Fail "This sheet has none of the columns Created On, Submitted On, Approved On."
    n = LastRow(ws)
    Set o = NewSh("Time Check")
    Head o, "Row,Document,Problem,Detail,Level"
    k = 1
    For r = 2 To n
        id = Txt(Cel(ws, r, Col(ws, DOC_COL, False)))
        d = Cel(ws, r, Col(ws, "Document Date", False))
        c = Cel(ws, r, Col(ws, "Created On", False))
        s = Cel(ws, r, Col(ws, "Submitted On", False))
        a = Cel(ws, r, Col(ws, "Approved On", False))
        If IsDate(d) And IsDate(c) Then
            If Int(CDbl(CDate(c))) < Int(CDbl(CDate(d))) Then Hit o, k, r, id, "Created before the document date", d, c, "Check"
        End If
        If IsDate(s) And IsDate(a) Then
            If CDate(a) < CDate(s) Then Hit o, k, r, id, "Approved before it was submitted", s, a, "Serious"
        End If
        If IsDate(c) And IsDate(a) Then
            If CDate(a) < CDate(c) Then Hit o, k, r, id, "Approved before it was created", c, a, "Serious"
        End If
        For Each h In Array("Document Date", "Created On", "Submitted On", "Approved On")
            c = Cel(ws, r, Col(ws, h, False))
            If IsDate(c) Then
                If CDate(c) > Now And Int(CDbl(CDate(c))) > CDbl(Date) - (h <> "Document Date") * 0 Then Hit o, k, r, id, h & " is in the future", c, Empty, "Serious"
                If h <> "Document Date" Then
                    If Weekday(CDate(c), vbMonday) > 5 Then
                        Hit o, k, r, id, h & " is on a weekend", c, Empty, "Unusual"
                    ElseIf CDbl(CDate(c)) <> Int(CDbl(CDate(c))) And (Hour(CDate(c)) < START_HOUR Or Hour(CDate(c)) >= END_HOUR) Then
                        Hit o, k, r, id, h & " is outside " & START_HOUR & ":00 - " & END_HOUR & ":00", c, Empty, "Unusual"
                    End If
                End If
            End If
        Next h
    Next r
    Look o
    Say n - 1 & " row(s) checked, " & k - 1 & " point(s) to look at, " & WorksheetFunction.CountIf(o.Columns(5), "Serious") & " serious."
End Sub

Private Sub Hit(ByVal o As Worksheet, ByRef k As Long, ByVal r As Long, ByVal id As String, ByVal what As String, ByVal a As Variant, ByVal b As Variant, ByVal lv As String)
    k = k + 1
    PutRow o, k, r, id, what, Format$(CDate(a), "yyyy-mm-dd hh:nn") & IIf(IsEmpty(b), "", " / " & Format$(b, "yyyy-mm-dd hh:nn")), lv
    o.Cells(k, 5).Interior.Color = IIf(lv = "Serious", 13551615, 10284031)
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
