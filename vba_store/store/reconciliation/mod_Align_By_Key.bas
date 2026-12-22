Attribute VB_Name = "mod_Align_By_Key"
' @Title: 工作表比較前自動對齊鍵值
' @Covers: n300_vba_133
' @Summary: 按鍵值喺兩張表插入空位令相同項目並排，方便直接目測比較。
' @Category: reconciliation
' @App: Excel
' @Macro: Align_Two_Sheets
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Puts sheet Old and sheet New next to each other on a new sheet, with
' the same key on the same row and gaps where one side has no record.
' Different cells turn amber. The original sheets are not changed.
' Repeated keys are matched first to first, second to second.
'==============================================================

' ---- Settings ----
Private Const SHEET_LEFT As String = "Old"
Private Const SHEET_RIGHT As String = "New"
Private Const KEY_COL As String = "Code"

Private Const MOD_NAME As String = "mod_Align_By_Key"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Align_Two_Sheets()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Align_Two_Sheets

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

Private Sub Run_Align_Two_Sheets()
    Dim a As Worksheet, b As Worksheet, o As Worksheet, x As Object, y As Object, k As Variant, r As Long, c As Long, j As Long, na As Long, nb As Long, n(0 To 3) As Long, bad As Boolean, s As String
    Set a = Sh(SHEET_LEFT)
    Set b = Sh(SHEET_RIGHT)
    na = LastCol(a)
    nb = LastCol(b)
    Set x = Keys(a)
    Set y = Keys(b)
    Set o = NewSh("Aligned")
    For c = 1 To na
        o.Cells(1, c).Value = SHEET_LEFT & ": " & Txt(a.Cells(1, c).Value)
    Next c
    o.Cells(1, na + 1).Value = "Result"
    For c = 1 To nb
        o.Cells(1, na + 1 + c).Value = SHEET_RIGHT & ": " & Txt(b.Cells(1, c).Value)
    Next c
    o.Rows(1).Font.Bold = True
    r = 1
    For Each k In x.Keys
        r = r + 1
        Copy_ a, x(k), o, r, 0, na
        If y.Exists(k) Then
            Copy_ b, y(k), o, r, na + 1, nb
            bad = False
            For c = 1 To na
                j = Col(b, Txt(a.Cells(1, c).Value), False)
                If j > 0 And Len(Txt(a.Cells(1, c).Value)) > 0 Then
                    If a.Cells(x(k), c).Text <> b.Cells(y(k), j).Text Or Txt(Cel(a, x(k), c)) <> Txt(Cel(b, y(k), j)) Then
                        o.Cells(r, c).Interior.Color = 10284031
                        o.Cells(r, na + 1 + j).Interior.Color = 10284031
                        bad = True
                    End If
                End If
            Next c
            s = IIf(bad, "Different", "Same")
            n(IIf(bad, 1, 0)) = n(IIf(bad, 1, 0)) + 1
        Else
            s = "Only in " & SHEET_LEFT
            n(2) = n(2) + 1
        End If
        o.Cells(r, na + 1).Value = s
    Next k
    For Each k In y.Keys
        If Not x.Exists(k) Then
            r = r + 1
            Copy_ b, y(k), o, r, na + 1, nb
            o.Cells(r, na + 1).Value = "Only in " & SHEET_RIGHT
            n(3) = n(3) + 1
        End If
    Next k
    o.Columns(na + 1).Interior.Color = 15921906
    Look o
    Freeze o, 1, 0
    Say "Same " & n(0) & ", different " & n(1) & ", only in " & SHEET_LEFT & " " & n(2) & ", only in " & SHEET_RIGHT & " " & n(3) & "."
End Sub

Private Function Keys(ByVal ws As Worksheet) As Object
    Dim r As Long, k As String, i As Long, d As Object, c As Long
    Set d = Dict()
    c = Col(ws, KEY_COL)
    For r = 2 To LastRow(ws)
        k = Txt(ws.Cells(r, c).Value)
        If Len(k) > 0 Then
            i = 1
            Do While d.Exists(k & vbTab & i)
                i = i + 1
            Loop
            d(k & vbTab & i) = r
        End If
    Next r
    Set Keys = d
End Function

Private Sub Copy_(ByVal ws As Worksheet, ByVal r As Long, ByVal o As Worksheet, ByVal t As Long, ByVal skip As Long, ByVal n As Long)
    Dim c As Long
    For c = 1 To n
        o.Cells(t, skip + c).NumberFormat = IIf(VarType(ws.Cells(r, c).Value) = vbString, "@", ws.Cells(r, c).NumberFormat)
        o.Cells(t, skip + c).Value = ws.Cells(r, c).Value
    Next c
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

Private Sub Freeze(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    ' Freezes the top rows / left columns; ignored when the window cannot do it
    If Not ActiveSheet Is ws Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = r
    ActiveWindow.SplitColumn = c
    ActiveWindow.FreezePanes = True
End Sub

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
