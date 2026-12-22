Attribute VB_Name = "mod_Tolerance_Filter"
' @Title: 遷移核對容忍值篩選器
' @Covers: n300_vba_065
' @Summary: 輸入金額同百分比容忍值，只顯示超出範圍差異並更新未解釋總額。
' @Category: reconciliation
' @App: Excel
' @Macro: Filter_By_Tolerance / Show_All_Differences
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Type an amount and a percentage. A row is hidden when its difference
' is within either one, so only rows over BOTH stay on screen. The
' message shows the total still outside tolerance.
' Show_All_Differences brings every row back.
'==============================================================

' ---- Settings ----
Private Const COL_DIFF As String = "Difference"
Private Const COL_BASE As String = "Old Balance"

Private Const MOD_NAME As String = "mod_Tolerance_Filter"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Filter_By_Tolerance()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Filter_By_Tolerance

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

Private Sub Run_Filter_By_Tolerance()
    Dim ws As Worksheet, a As String, p As String, r As Long, cD As Long, cB As Long, cT As Long, d As Double, b As Double, n As Long, tot As Double, hid As Double
    Set ws = ActiveSheet
    cD = Col(ws, COL_DIFF)
    cB = Col(ws, COL_BASE)
    a = Ask("Tolerance amount:", "100")
    p = Replace(Ask("Tolerance percent of " & COL_BASE & ":", "1"), "%", "")
    If Not IsNumeric(a) Or Not IsNumeric(p) Then Fail "Please type numbers."
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    cT = AddCol(ws, "Tolerance")
    For r = 2 To LastRow(ws)
        d = Abs(Num(ws.Cells(r, cD).Value))
        b = Abs(Num(ws.Cells(r, cB).Value))
        If d > CDbl(a) And d > b * CDbl(p) / 100 Then
            ws.Cells(r, cT).Value = "Over"
            n = n + 1
            tot = tot + Num(ws.Cells(r, cD).Value)
        Else
            ws.Cells(r, cT).Value = "Within"
            hid = hid + Num(ws.Cells(r, cD).Value)
        End If
    Next r
    ws.Range("A1").Resize(LastRow(ws), LastCol(ws)).AutoFilter cT, "Over"
    Say n & " row(s) are over the tolerance, net " & Format$(tot, "#,##0.00") & "." & vbCrLf & "Hidden rows add up to net " & Format$(hid, "#,##0.00") & "."
End Sub

Public Sub Show_All_Differences()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_All_Differences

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

Private Sub Run_Show_All_Differences()
    If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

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
