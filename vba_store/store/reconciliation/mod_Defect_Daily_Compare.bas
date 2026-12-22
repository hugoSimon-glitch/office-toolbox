Attribute VB_Name = "mod_Defect_Daily_Compare"
' @Title: 每日缺陷快照與昨日比較
' @Covers: n300_vba_060
' @Summary: 每日保存狀態快照，顯示今日新開、關閉、重開同改優先級嘅缺陷。
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_With_Yesterday
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Run once a day. It stores today's status and priority of every defect
' on a hidden sheet and compares them with the last earlier day: newly
' opened, closed, reopened and priority changes go to a new sheet.
' Running twice on one day just updates today's record.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_KEEP As String = "Defect Snapshots"

Private Const MOD_NAME As String = "mod_Defect_Daily_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_With_Yesterday()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_With_Yesterday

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

Private Sub Run_Compare_With_Yesterday()
    Dim ws As Worksheet, kp As Worksheet, o As Worksheet, old As Object, r As Long, k As Long, d As Double, id As String, s As String, p As String, a As Variant, w_ As String, cnt As Object, x As Variant, t As String, act As Worksheet
    Set act = ActiveSheet
    Set ws = Sh(SHEET_DEFECTS)
    Set kp = GetSh(SHEET_KEEP, "Date,Defect ID,Status,Priority")
    For r = LastRow(kp) To 2 Step -1
        If Int(Num(kp.Cells(r, 1).Value2)) = CDbl(Date) Then
            kp.Rows(r).Delete
        ElseIf Num(kp.Cells(r, 1).Value2) > d Then
            d = Num(kp.Cells(r, 1).Value2)
        End If
    Next r
    Set old = Dict()
    For r = 2 To LastRow(kp)
        If Num(kp.Cells(r, 1).Value2) = d And d > 0 Then old(Txt(kp.Cells(r, 2).Value)) = Array(Txt(kp.Cells(r, 3).Value), Txt(kp.Cells(r, 4).Value))
    Next r
    k = LastRow(kp)
    Set cnt = Dict()
    If d > 0 Then
        Set o = NewSh("Defects " & Format$(Date, "mm-dd"))
        Head o, "Change,Defect ID,Title,Before,Now"
    End If
    For r = 2 To LastRow(ws)
        id = Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)
        If Len(id) > 0 Then
            s = Txt(ws.Cells(r, Col(ws, "Status")).Value)
            p = Txt(Cel(ws, r, Col(ws, "Priority", False)))
            k = k + 1
            PutRow kp, k, Date, id, s, p
            If d > 0 Then
                w_ = ""
                If Not old.Exists(id) Then
                    w_ = "New"
                    a = Array("", "")
                Else
                    a = old(id)
                    old.Remove id
                    If IsClosed(s) And Not IsClosed(a(0)) Then
                        w_ = "Closed"
                    ElseIf (IsClosed(a(0)) And Not IsClosed(s)) Or (LCase$(s) = "reopened" And LCase$(a(0)) <> "reopened") Then
                        w_ = "Reopened"
                    ElseIf StrComp(a(1), p, vbTextCompare) <> 0 Then
                        w_ = "Priority"
                    ElseIf StrComp(a(0), s, vbTextCompare) <> 0 Then
                        w_ = "Status"
                    End If
                End If
                If Len(w_) > 0 Then
                    cnt(w_) = cnt(w_) + 1
                    PutRow o, LastRow(o) + 1, w_, id, Cel(ws, r, Col(ws, "Title", False)), a(0) & IIf(Len(a(1)) > 0, " / " & a(1), ""), s & IIf(Len(p) > 0, " / " & p, "")
                End If
            End If
        End If
    Next r
    kp.Columns(1).NumberFormat = "yyyy-mm-dd"
    If Not act Is kp Then kp.Visible = xlSheetHidden
    If d = 0 Then Fail "Today is recorded. Run again tomorrow to see the changes."
    For Each x In old.Keys
        cnt("Removed") = cnt("Removed") + 1
        PutRow o, LastRow(o) + 1, "Removed", x, "", old(x)(0), "(no longer on the sheet)"
    Next x
    Look o
    For Each x In cnt.Keys
        t = t & vbCrLf & "  " & x & ": " & cnt(x)
    Next x
    Say "Compared with " & Format$(d, "yyyy-mm-dd") & ":" & IIf(Len(t) > 0, t, " no change.")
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
