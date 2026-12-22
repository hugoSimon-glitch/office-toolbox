Attribute VB_Name = "mod_Approver_Leave_Check"
' @Title: 審批人代理與放假安排檢查
' @Covers: n300_vba_095
' @Summary: 核對 UAT 期間審批人假期同代理人額度，標示冇人可批嘅日期。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_Approver_Leave
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs Approvers (Name, Limit, Delegate) and Leave (Name, From, To).
' Type the UAT period: for every working day an approver is away, the
' delegate must exist, be at work and have a limit at least as high.
' Days with nobody who can approve are listed.
'==============================================================

' ---- Settings ----
Private Const SHEET_APP As String = "Approvers"
Private Const SHEET_LEAVE As String = "Leave"

Private Const MOD_NAME As String = "mod_Approver_Leave_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Approver_Leave()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Approver_Leave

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

Private Sub Run_Check_Approver_Leave()
    Dim ap As Worksheet, lv As Worksheet, o As Worksheet, a As String, b As String, d As Double, r As Long, i As Long, at_ As Object, k As Long, nm As String, dl As String, why As String, cN As Long, cL As Long, cD As Long
    Set ap = Sh(SHEET_APP)
    Set lv = Sh(SHEET_LEAVE)
    cN = Col(ap, "Name")
    cL = Col(ap, "Limit")
    cD = Col(ap, "Delegate")
    a = Ask("UAT start date:", Format$(Date, "yyyy-mm-dd"))
    b = Ask("UAT end date:", Format$(Date + 30, "yyyy-mm-dd"))
    If Not IsDate(a) Or Not IsDate(b) Then Fail "Please type dates such as 2026-01-31."
    If CDate(b) < CDate(a) Or CDate(b) - CDate(a) > 366 Then Fail "The period is not valid (at most one year)."
    Set at_ = Dict()
    For r = 2 To LastRow(ap)
        If Len(Txt(ap.Cells(r, cN).Value)) > 0 Then at_(Txt(ap.Cells(r, cN).Value)) = r
    Next r
    Set o = NewSh("Approver Gaps")
    Head o, "Date,Day,Approver,Limit,Delegate,Problem"
    k = 1
    For d = CDbl(CDate(a)) To CDbl(CDate(b))
        If Weekday(d, vbMonday) < 6 Then
            For r = 2 To LastRow(ap)
                nm = Txt(ap.Cells(r, cN).Value)
                If Len(nm) > 0 And Away(lv, nm, d) Then
                    dl = Txt(ap.Cells(r, cD).Value)
                    why = ""
                    If Len(dl) = 0 Then
                        why = "No delegate"
                    ElseIf Not at_.Exists(dl) Then
                        why = "Delegate is not on the approver list"
                    ElseIf Away(lv, dl, d) Then
                        why = "Delegate is away too"
                    ElseIf Num(ap.Cells(at_(dl), cL).Value) < Num(ap.Cells(r, cL).Value) Then
                        why = "Delegate's limit is lower (" & Format$(Num(ap.Cells(at_(dl), cL).Value), "#,##0") & ")"
                    End If
                    If Len(why) > 0 Then
                        k = k + 1
                        PutRow o, k, CDate(d), Format$(d, "ddd"), nm, ap.Cells(r, cL).Value, dl, why
                    End If
                End If
            Next r
        End If
    Next d
    o.Columns(1).NumberFormat = "yyyy-mm-dd"
    o.Columns(4).NumberFormat = "#,##0"
    Look o
    Say k - 1 & " gap(s) found. Public holidays are not taken into account."
End Sub

Private Function Away(ByVal lv As Worksheet, ByVal nm As String, ByVal d As Double) As Boolean
    Dim r As Long
    For r = 2 To LastRow(lv)
        If StrComp(Txt(lv.Cells(r, Col(lv, "Name")).Value), nm, vbTextCompare) = 0 And IsDate(lv.Cells(r, Col(lv, "From")).Value) And IsDate(lv.Cells(r, Col(lv, "To")).Value) Then
            If d >= Int(lv.Cells(r, Col(lv, "From")).Value2) And d <= Int(lv.Cells(r, Col(lv, "To")).Value2) Then Away = True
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
