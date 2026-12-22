Attribute VB_Name = "mod_Difference_Reasons"
' @Title: 遷移差異原因下拉與跟進表
' @Covers: n300_vba_063
' @Summary: 為差異列加入時差、對照錯、來源錯等原因，統計已解釋同未解釋總額。
' @Category: reconciliation
' @App: Excel
' @Macro: Add_Reason_List / Summarise_Reasons
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' On a sheet with a Difference column, Add_Reason_List adds a Reason
' drop-down and a Follow-up column. After choosing reasons, run
' Summarise_Reasons for explained and unexplained totals.
'==============================================================

' ---- Settings ----
Private Const COL_DIFF As String = "Difference"
Private Const REASONS As String = "Timing,Mapping error,Source error,Rounding,Exchange rate,Duplicate,Other"

Private Const MOD_NAME As String = "mod_Difference_Reasons"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Add_Reason_List()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Add_Reason_List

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

Private Sub Run_Add_Reason_List()
    Dim ws As Worksheet, n As Long, c As Long
    Set ws = ActiveSheet
    c = Col(ws, COL_DIFF)
    n = LastRow(ws)
    If n < 2 Then Fail "There are no rows."
    Drop ws.Cells(2, AddCol(ws, "Reason")).Resize(n - 1), REASONS
    c = AddCol(ws, "Follow-up By")
    c = AddCol(ws, "Follow-up Date")
    Say "Choose a reason for each difference, then run Summarise_Reasons."
End Sub

Public Sub Summarise_Reasons()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Summarise_Reasons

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

Private Sub Run_Summarise_Reasons()
    Dim ws As Worksheet, o As Worksheet, r As Long, d As Double, s As String, cnt As Object, net As Object, ab As Object, k As Variant, n As Long, ex As Double, un As Double
    Set ws = ActiveSheet
    Set cnt = Dict()
    Set net = Dict()
    Set ab = Dict()
    For r = 2 To LastRow(ws)
        d = Num(ws.Cells(r, Col(ws, COL_DIFF)).Value)
        If Abs(d) > 0.004 Then
            s = Txt(ws.Cells(r, Col(ws, "Reason")).Value)
            If Len(s) = 0 Then
                s = "(not explained)"
                un = un + Abs(d)
            Else
                ex = ex + Abs(d)
            End If
            cnt(s) = cnt(s) + 1
            net(s) = net(s) + d
            ab(s) = ab(s) + Abs(d)
        End If
    Next r
    If cnt.Count = 0 Then Fail "There is no difference left."
    Set o = NewSh("Reason Summary")
    Head o, "Reason,Items,Net Difference,Absolute Difference"
    n = 1
    For Each k In cnt.Keys
        n = n + 1
        PutRow o, n, k, cnt(k), Round(net(k), 2), Round(ab(k), 2)
        If k = "(not explained)" Then o.Cells(n, 1).Resize(1, 4).Interior.Color = 13551615
    Next k
    PutRow o, n + 1, "Total"
    o.Cells(n + 1, 2).Resize(1, 3).Formula = "=SUM(B2:B" & n & ")"
    o.Rows(n + 1).Font.Bold = True
    o.Range("C:D").NumberFormat = "#,##0.00"
    o.Columns.AutoFit
    Say "Explained: " & Format$(ex, "#,##0.00") & vbCrLf & "Not explained: " & Format$(un, "#,##0.00")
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

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
