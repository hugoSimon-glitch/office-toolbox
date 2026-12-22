Attribute VB_Name = "mod_Test_Customers"
' @Title: 一鍵建立虛構客戶與發票測試列
' @Covers: n300_vba_016
' @Summary: 按輸入筆數喺新工作表產生清楚標示 TEST 嘅客戶、日期、金額同參考編號。
' @Category: cleaning
' @App: Excel
' @Macro: Make_Test_Customers
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Asks how many rows you want and makes a new sheet of made-up
' customers and invoices. Every name and reference starts with TEST so
' it cannot be mistaken for real data. No real names are used.
'==============================================================

' ---- Settings ----
Private Const PREFIX As String = "TEST"
Private Const MAX_ROWS As Long = 5000

Private Const MOD_NAME As String = "mod_Test_Customers"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Test_Customers()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Test_Customers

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

Private Sub Run_Make_Test_Customers()
    Dim ws As Worksheet, n As Long, i As Long, s As String, a() As Variant
    s = Ask("How many test rows?", "20")
    If Not IsNumeric(s) Then Fail "Please type a number."
    n = CLng(s)
    If n < 1 Or n > MAX_ROWS Then Fail "The number must be 1 to " & MAX_ROWS & "."
    ReDim a(1 To n, 1 To 8)
    Randomize
    For i = 1 To n
        a(i, 1) = PREFIX & "-C" & Format$((i - 1) \ 3 + 1, "0000")
        a(i, 2) = PREFIX & " Customer " & Format$((i - 1) \ 3 + 1, "0000") & " Ltd"
        a(i, 3) = PREFIX & "-INV-" & Format$(i, "00000")
        a(i, 4) = CLng(Date) - Int(Rnd * 90)
        a(i, 5) = a(i, 4) + 30
        a(i, 6) = Choose(Int(Rnd * 3) + 1, "HKD", "USD", "CNY")
        a(i, 7) = Round(Rnd * 50000 + 100, 2)
        a(i, 8) = PREFIX & "-REF-" & Format$(Date, "yymmdd") & "-" & Format$(i, "0000")
    Next i
    Set ws = NewSh("TEST Data")
    Head ws, "Customer ID,Customer,Invoice No,Invoice Date,Due Date,Currency,Amount,Reference"
    ws.Range("A2").Resize(n, 8).Value = a
    ws.Range("D:E").NumberFormat = "yyyy-mm-dd"
    ws.Columns(7).NumberFormat = "#,##0.00"
    Look ws
    Say n & " made-up rows are on sheet """ & ws.Name & """."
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
