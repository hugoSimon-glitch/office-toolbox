Attribute VB_Name = "mod_Pivot_Total_Check"
' @Title: 樞紐表與系統總數核對
' @Covers: n300_vba_081
' @Summary: 由交易明細更新樞紐表，自動取總數比對系統報表指定格。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_Pivot_Total
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Go to a sheet with a pivot table and run. The pivot is refreshed, its
' grand total is compared with the total in the system report (type the
' cell, for example Report!B10), and the source rows are added up again
' as a second check. Hidden pivot items are pointed out.
'==============================================================

' ---- Settings ----
Private Const TOLERANCE As Double = 0.01

Private Const MOD_NAME As String = "mod_Pivot_Total_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Pivot_Total()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Pivot_Total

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

Private Sub Run_Check_Pivot_Total()
    Dim ws As Worksheet, pt As Object, a As String, sys_ As Double, tot As Double, src As Double, rg As Range, c As Long, r As Long, f As String, msg As String, pf As Object, hid As String
    Set ws = ActiveSheet
    If ws.PivotTables.Count = 0 Then Fail "This sheet has no pivot table."
    Set pt = ws.PivotTables(1)
    If pt.DataFields.Count = 0 Then Fail "The pivot has no value field."
    pt.PivotCache.Refresh
    a = Ask("Cell with the system total:", "Report!B10")
    If InStr(a, "!") = 0 Then Fail "Type the sheet and cell, for example Report!B10."
    Set rg = Sh(Replace(Left$(a, InStrRev(a, "!") - 1), "'", "")).Range(Mid$(a, InStrRev(a, "!") + 1))
    If IsError(rg.Value) Then Fail a & " holds an Excel error."
    If Not IsNumeric(rg.Value) Or IsEmpty(rg.Value) Then Fail a & " does not hold a number."
    sys_ = rg.Value
    tot = pt.GetPivotData(pt.DataFields(1).Name).Value
    f = pt.DataFields(1).SourceName
    Set rg = Nothing
    On Error Resume Next
    Set rg = Application.Range(Application.ConvertFormula(pt.SourceData, xlR1C1, xlA1))
    On Error GoTo 0
    If Not rg Is Nothing Then
        For c = 1 To rg.Columns.Count
            If StrComp(Txt(rg.Cells(1, c).Value), f, vbTextCompare) = 0 Then
                For r = 2 To rg.Rows.Count
                    src = src + Num(rg.Cells(r, c).Value)
                Next r
            End If
        Next c
        msg = vbCrLf & "Source rows: " & Format$(src, "#,##0.00")
        If pt.DataFields(1).Function = xlSum And Abs(src - tot) > TOLERANCE Then msg = msg & "  <- the pivot leaves something out (filter?)"
    End If
    For Each pf In pt.PivotFields
        If pf.Orientation = xlRowField Or pf.Orientation = xlColumnField Or pf.Orientation = xlPageField Then
            If pf.HiddenItems.Count > 0 Then hid = hid & " " & pf.Name
        End If
    Next pf
    Say IIf(Abs(tot - sys_) <= TOLERANCE, "MATCH", "DIFFERENT by " & Format$(tot - sys_, "#,##0.00")) & vbCrLf & "Pivot: " & Format$(tot, "#,##0.00") & vbCrLf & "System: " & Format$(sys_, "#,##0.00") & msg & IIf(Len(hid) > 0, vbCrLf & "Items are hidden in:" & hid, "")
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
