Attribute VB_Name = "mod_Subtotal_Check"
' @Title: 報表小計公式與明細重算比較
' @Covers: n300_vba_082
' @Summary: 識別小計列並重算上方明細，標示固定值小計同計錯範圍。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_Subtotals
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Click the amount column of a report and run. Rows whose label contains
' Subtotal or Total are found, the detail above is added up again, and
' wrong or typed-in totals are listed. A Subtotal covers the rows since
' the previous subtotal; a Total covers every detail row so far.
'==============================================================

' ---- Settings ----
Private Const LABEL_COL As Long = 1 ' column with the row names
Private Const TOLERANCE As Double = 0.005

Private Const MOD_NAME As String = "mod_Subtotal_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Subtotals()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Subtotals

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

Private Sub Run_Check_Subtotals()
    Dim ws As Worksheet, o As Worksheet, r As Long, c As Long, s As String, part As Variant, all_ As Variant, v As Double, want_ As Double, n As Long, k As Long, bad As Long, kind As String, why As String
    Set ws = ActiveSheet
    c = ActiveCell.Column
    If c = LABEL_COL Then Fail "Click the amount column first."
    Set o = NewSh("Subtotal Check")
    Head o, "Cell,Label,Report Value,Recalculated,Difference,Problem"
    k = 1
    part = CDec(0)
    all_ = CDec(0)
    For r = 1 To LastRow(ws)
        s = LCase$(Txt(ws.Cells(r, LABEL_COL).Value))
        If Not IsError(ws.Cells(r, c).Value) Then
            If IsNumeric(ws.Cells(r, c).Value) And Not IsEmpty(ws.Cells(r, c).Value) And VarType(ws.Cells(r, c).Value) <> vbString Then
                v = ws.Cells(r, c).Value
                kind = ""
                If InStr(s, "subtotal") > 0 Or InStr(s, "sub-total") > 0 Or InStr(s, "sub total") > 0 Or InStr(s, ChrW(&H5C0F) & ChrW(&H8A08)) > 0 Then
                    kind = "sub"
                ElseIf InStr(s, "total") > 0 Or InStr(s, ChrW(&H7E3D) & ChrW(&H8A08)) > 0 Or InStr(s, ChrW(&H5408) & ChrW(&H8A08)) > 0 Then
                    kind = "all"
                End If
                If Len(kind) = 0 Then
                    part = part + CDec(v)
                    all_ = all_ + CDec(v)
                Else
                    n = n + 1
                    want_ = IIf(kind = "sub", part, all_)
                    why = ""
                    If Abs(v - want_) > TOLERANCE Then why = "Does not equal the detail"
                    If Not ws.Cells(r, c).HasFormula Then why = why & IIf(Len(why) > 0, "; ", "") & "Typed value, not a formula"
                    k = k + 1
                    PutRow o, k, ws.Cells(r, c).Address(0, 0), ws.Cells(r, LABEL_COL).Value, v, want_, Round(v - want_, 2), IIf(Len(why) > 0, why, "OK")
                    If Abs(v - want_) > TOLERANCE Then
                        o.Cells(k, 6).Interior.Color = 13551615
                        bad = bad + 1
                    End If
                    part = CDec(0)
                End If
            End If
        End If
    Next r
    Look o
    Say n & " total row(s) checked, " & bad & " wrong."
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
