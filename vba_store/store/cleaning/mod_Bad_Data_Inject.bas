Attribute VB_Name = "mod_Bad_Data_Inject"
' @Title: 錯誤測試資料一鍵注入
' @Covers: n300_vba_018
' @Summary: 複製正確資料後，按選項加入空白必填、錯日期、超長文字或負數，並記錄改咗邊格。
' @Category: cleaning
' @App: Excel
' @Macro: Inject_Bad_Data
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Copies the active data sheet and puts deliberate mistakes in the
' copy, each on its own row, so you can test the system's checks.
' Letters: B blank required field, D wrong date, L text too long,
' N negative amount. The Error Log sheet lists every changed cell.
' The original sheet is not changed.
'==============================================================

' ---- Settings ----
Private Const REQUIRED_COLS As String = "Customer,Invoice No"
Private Const DATE_COLS As String = "Invoice Date,Due Date,Date"
Private Const TEXT_COLS As String = "Description,Customer"
Private Const AMOUNT_COLS As String = "Amount"
Private Const LONG_LENGTH As Long = 300

Private Const MOD_NAME As String = "mod_Bad_Data_Inject"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Inject_Bad_Data()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Inject_Bad_Data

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

Private Sub Run_Inject_Bad_Data()
    Dim src As Worksheet, ws As Worksheet, lg As Worksheet, opt As String, r As Long, h As Variant, k As Variant, n As Long, list As String, was As Variant, now_ As Variant, c As Long
    Set src = ActiveSheet
    If LastRow(src) < 2 Then Fail "The active sheet has no data."
    opt = UCase$(Ask("Mistakes to add (B blank, D date, L long text, N negative):", "BDLN"))
    src.Copy After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count)
    Set ws = ActiveSheet
    ws.Name = Left$("BAD " & src.Name, 25) & " " & Format$(Now, "nnss")
    Set lg = NewSh("Error Log")
    Head lg, "Sheet,Cell,Column,Original,Changed To,Mistake"
    r = 1
    For Each k In Array("B", "D", "L", "N")
        If InStr(opt, k) > 0 Then
            list = Choose(InStr("BDLN", k), REQUIRED_COLS, DATE_COLS, TEXT_COLS, AMOUNT_COLS)
            For Each h In Split(list, ",")
                c = Col(ws, Trim$(h), False)
                If c > 0 Then
                    r = r + 1
                    If r > LastRow(src) Then r = 2
                    was = src.Cells(r, c).Value
                    Select Case k
                        Case "B": now_ = Empty
                        Case "D": now_ = "31/02/2026"
                        Case "L": now_ = String$(LONG_LENGTH, "X")
                        Case "N": now_ = -Abs(Num(was)) - IIf(Num(was) = 0, 1, 0)
                    End Select
                    If k = "D" Then ws.Cells(r, c).NumberFormat = "@"
                    ws.Cells(r, c).Value = now_
                    ws.Cells(r, c).Interior.Color = 10284031
                    n = n + 1
                    PutRow lg, n + 1, ws.Name, ws.Cells(r, c).Address(0, 0), Txt(h), was, IIf(k = "L", LONG_LENGTH & " letters", now_), Choose(InStr("BDLN", k), "Blank required field", "Date that does not exist", "Text too long", "Negative amount")
                End If
            Next h
        End If
    Next k
    Look lg
    Say n & " mistake(s) added to sheet """ & ws.Name & """. See Error Log."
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
