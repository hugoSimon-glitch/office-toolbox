Attribute VB_Name = "mod_Report_Diff_Circles"
' @Title: 報表驗收差異圈示與批註
' @Covers: n300_vba_077
' @Summary: 將系統報表同預期版本差異圈起，並加差額批註，唔改動原值。
' @Category: reconciliation
' @App: Excel
' @Macro: Circle_Report_Differences / Clear_Report_Circles
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Compares sheet Report with sheet Expected cell by cell. Different
' cells get a red circle and a note with the expected value and the
' difference. No value is changed. Clear_Report_Circles removes them.
' Both sheets must have the same layout.
'==============================================================

' ---- Settings ----
Private Const SHEET_REPORT As String = "Report"
Private Const SHEET_EXPECT As String = "Expected"
Private Const TOLERANCE As Double = 0.005
Private Const MAX_MARKS As Long = 200

Private Const MOD_NAME As String = "mod_Report_Diff_Circles"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Circle_Report_Differences()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Circle_Report_Differences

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

Private Sub Run_Circle_Report_Differences()
    Dim a As Worksheet, b As Worksheet, r As Long, c As Long, x As Variant, y As Variant, n As Long, t As String, s As Shape, p As Range
    Set a = Sh(SHEET_REPORT)
    Set b = Sh(SHEET_EXPECT)
    Wipe a
    For r = 1 To WorksheetFunction.Max(LastRow(a), LastRow(b))
        For c = 1 To WorksheetFunction.Max(Wide(a), Wide(b))
            x = a.Cells(r, c).Value
            y = b.Cells(r, c).Value
            t = ""
            If IsError(x) Or IsError(y) Then
                If a.Cells(r, c).Text <> b.Cells(r, c).Text Then t = "Expected: " & b.Cells(r, c).Text
            ElseIf VarType(x) = vbDouble And VarType(y) = vbDouble Then
                If Abs(x - y) > TOLERANCE Then t = "Expected: " & Format$(y, "#,##0.00") & vbLf & "Difference: " & Format$(x - y, "#,##0.00")
            ElseIf Txt(x) <> Txt(y) Then
                t = "Expected: " & IIf(Len(Txt(y)) > 0, Txt(y), "(blank)")
            End If
            If Len(t) > 0 Then
                n = n + 1
                If n <= MAX_MARKS Then
                    Set p = a.Cells(r, c)
                    Set s = a.Shapes.AddShape(msoShapeOval, p.Left + 1, p.Top + 1, p.Width - 2, p.Height - 2)
                    s.Fill.Visible = msoFalse
                    s.Line.ForeColor.RGB = 255
                    s.Line.Weight = 1.75
                    s.Name = "RDIFF_" & n
                    s.Placement = xlMoveAndSize
                    If p.Comment Is Nothing Then p.AddComment "DIFF " & t
                End If
            End If
        Next c
    Next r
    Say n & " cell(s) are different." & IIf(n > MAX_MARKS, " Only the first " & MAX_MARKS & " are marked.", "")
End Sub

Public Sub Clear_Report_Circles()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Clear_Report_Circles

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

Private Sub Run_Clear_Report_Circles()
    Wipe Sh(SHEET_REPORT)
End Sub

Private Function Wide(ByVal ws As Worksheet) As Long
    Wide = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
End Function

Private Sub Wipe(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 6) = "RDIFF_" Then ws.Shapes(i).Delete
    Next i
    For i = ws.Comments.Count To 1 Step -1
        If Left$(ws.Comments(i).Text, 5) = "DIFF " Then ws.Comments(i).Delete
    Next i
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

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function
