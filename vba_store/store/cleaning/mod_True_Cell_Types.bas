Attribute VB_Name = "mod_True_Cell_Types"
' @Title: 儲存格真實類型顯示器
' @Covers: n300_vba_029
' @Summary: 用新表列出選取格顯示值、真實值、類型同隱藏字元，方便解釋匯入錯誤。
' @Category: cleaning
' @App: Excel
' @Macro: Show_True_Types
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select cells and run. A new sheet lists what each cell shows, what is
' really stored, its type, length and any hidden characters, which
' explains most "the system rejects my file" problems.
'==============================================================

' ---- Settings ----
Private Const MAX_CELLS As Long = 5000

Private Const MOD_NAME As String = "mod_True_Cell_Types"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_True_Types()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_True_Types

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

Private Sub Run_Show_True_Types()
    Dim c As Range, src As Range, o As Worksheet, k As Long, s As String, ty As String
    If TypeName(Selection) <> "Range" Then Fail "Select the cells to check first."
    Set src = Intersect(Selection, ActiveSheet.UsedRange)
    If src Is Nothing Then Fail "The selected cells are empty."
    If src.Cells.CountLarge > MAX_CELLS Then Fail "Please select " & MAX_CELLS & " cells or fewer."
    Set o = NewSh("True Types")
    Head o, "Cell,Shown,Stored,Type,Length,Hidden Characters,Formula"
    k = 1
    For Each c In src.Cells
        k = k + 1
        If IsError(c.Value) Then
            ty = "Error"
            s = c.Text
        Else
            s = CStr(c.Value2)
            Select Case VarType(c.Value)
                Case vbEmpty: ty = "Blank"
                Case vbString: ty = IIf(Len(s) = 0, "Empty text", IIf(IsNumeric(s), "Text that looks like a number", IIf(IsDate(s), "Text that looks like a date", "Text")))
                Case vbDate: ty = "Date"
                Case vbBoolean: ty = "True / False"
                Case Else: ty = "Number"
            End Select
        End If
        o.Range("B" & k & ":C" & k).NumberFormat = "@"
        o.Cells(k, 7).NumberFormat = "@"
        o.Cells(k, 1).Value = c.Address(0, 0)
        o.Cells(k, 2).Value = Left$(c.Text, 250)
        o.Cells(k, 3).Value = Left$(s, 250)
        o.Cells(k, 4).Value = ty
        o.Cells(k, 5).Value = Len(s)
        o.Cells(k, 6).Value = Odd(s)
        If c.HasFormula Then o.Cells(k, 7).Value = Left$(c.Formula, 250)
        If Left$(ty, 10) = "Text that " Or ty = "Error" Or ty = "Empty text" Or Len(Odd(s)) > 0 Then o.Cells(k, 1).Resize(1, 7).Interior.Color = 10284031
    Next c
    Look o
    Say k - 1 & " cell(s) listed. Amber rows are the usual causes of import errors."
End Sub

Private Function Odd(ByVal s As String) As String
    Dim i As Long, w_ As Long
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) = " " Then Odd = "space at start; "
    If Right$(s, 1) = " " Then Odd = Odd & "space at end; "
    For i = 1 To Len(s)
        w_ = AscW(Mid$(s, i, 1)) And &HFFFF&
        Select Case w_
            Case 0 To 31, 127, 160, 8203 To 8207, 12288, 65279
                Odd = Odd & Choose(1 - (w_ = 10) - 2 * (w_ = 9) - 3 * (w_ = 160) - 4 * (w_ = 12288), "hidden character", "line break", "tab", "non-breaking space", "full-width space") & " at " & i & "; "
        End Select
        If Len(Odd) > 200 Then Exit For
    Next i
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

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
