Attribute VB_Name = "mod_Paste_Screenshot"
' @Title: 剪貼簿截圖貼入對應步驟
' @Covers: n300_vba_032
' @Summary: 將剪貼簿截圖放入選取步驟旁，統一縮放、命名並記錄貼上時間。
' @Category: files
' @App: Excel
' @Macro: Paste_Step_Screenshot
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Take a screenshot (Win+Shift+S), click the step row it belongs to and
' run. The picture goes into the Screenshot column, is scaled to fit,
' named after the case and step, and the time is recorded.
'==============================================================

' ---- Settings ----
Private Const PIC_WIDTH As Long = 180 ' points
Private Const COL_PIC As String = "Screenshot"

Private Const MOD_NAME As String = "mod_Paste_Screenshot"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Paste_Step_Screenshot()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Paste_Step_Screenshot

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

Private Sub Run_Paste_Step_Screenshot()
    Dim ws As Worksheet, r As Long, c As Long, cT As Long, p As Shape, nm As String, k As Long
    Set ws = ActiveSheet
    r = SelRows(ws)(1)
    nm = "EV_" & Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
    If Col(ws, "Step", False) > 0 Then nm = nm & "_S" & Txt(ws.Cells(r, Col(ws, "Step")).Value)
    c = AddCol(ws, COL_PIC)
    cT = AddCol(ws, "Screenshot Time")
    For Each p In ws.Shapes
        If Left$(p.Name, Len(nm) + 1) = nm & "_" Then k = k + 1
    Next p
    Set p = PastePic(ws, ws.Cells(r, c))
    p.LockAspectRatio = msoTrue
    p.Width = PIC_WIDTH
    If p.Height > 380 Then p.Height = 380
    p.Name = nm & "_" & (k + 1)
    p.AlternativeText = p.Name & " " & Format$(Now, "yyyy-mm-dd hh:nn")
    If ws.Columns(c).Width < PIC_WIDTH Then ws.Columns(c).ColumnWidth = PIC_WIDTH / 5.2
    p.Left = ws.Cells(r, c).Left + 2 + k * 14
    p.Top = ws.Cells(r, c).Top + 2 + k * 14
    p.Placement = xlMove
    If ws.Rows(r).RowHeight < p.Height + 4 + k * 14 Then ws.Rows(r).RowHeight = WorksheetFunction.Min(p.Height + 4 + k * 14, 409)
    ws.Cells(r, cT).Value = Now
    ws.Cells(r, cT).NumberFormat = "yyyy-mm-dd hh:mm"
    Application.StatusBar = p.Name & " added"
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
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

Private Function PastePic(ByVal ws As Worksheet, ByVal at As Range) As Shape
    ' Pastes the picture on the clipboard and returns it
    Dim n As Long
    n = ws.Shapes.Count
    On Error Resume Next
    ws.Paste at
    On Error GoTo 0
    If ws.Shapes.Count = n Then Fail "There is no picture on the clipboard. Take a screenshot first."
    Set PastePic = ws.Shapes(ws.Shapes.Count)
End Function
