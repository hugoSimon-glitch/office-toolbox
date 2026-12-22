Attribute VB_Name = "mod_Doc_Chain"
' @Title: 測試單據流水鏈登記
' @Covers: n300_vba_020
' @Summary: 記錄同一測試情景產生嘅報價、訂單、送貨、發票同收款編號，雙擊任何一個可睇返成條鏈。
' @Category: reconciliation
' @App: Excel
' @Macro: Record_Doc / Show_Doc_Chain
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keeps every document of a test scenario on one row of the Doc Chain
' sheet: Quotation, Order, Delivery, Invoice, Receipt.
' Record_Doc adds a number. Show_Doc_Chain takes the document number in
' the selected cell (any sheet) and shows its whole chain.
' For double-click, right-click the Doc Chain tab, View Code, and paste:
'   Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
'       Cancel = True: Show_Doc_Chain
'   End Sub
'==============================================================

' ---- Settings ----
Private Const SHEET_CHAIN As String = "Doc Chain"
Private Const DOC_TYPES As String = "Quotation,Order,Delivery,Invoice,Receipt"

Private Const MOD_NAME As String = "mod_Doc_Chain"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Record_Doc()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Record_Doc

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

Private Sub Run_Record_Doc()
    Dim ws As Worksheet, sc As String, k As String, no As String, r As Long, i As Long, c As Long
    Set ws = GetSh(SHEET_CHAIN, "Scenario," & DOC_TYPES)
    sc = Ask("Scenario ID:")
    k = Ask("Document type (" & DOC_TYPES & "):")
    c = Col(ws, k, False)
    If c < 2 Or Len(sc) = 0 Then Fail "The scenario or document type is not valid."
    no = Ask(k & " number:")
    If Len(no) = 0 Then Fail "A document number is needed."
    For i = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(i, 1).Value), sc, vbTextCompare) = 0 Then r = i
    Next i
    If r = 0 Then r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = sc
    ws.Cells(r, c).NumberFormat = "@"
    If Len(Txt(ws.Cells(r, c).Value)) > 0 Then no = Txt(ws.Cells(r, c).Value) & "; " & no
    ws.Cells(r, c).Value = no
    ws.Columns.AutoFit
    Say sc & ": " & k & " " & no
End Sub

Public Sub Show_Doc_Chain()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Doc_Chain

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

Private Sub Run_Show_Doc_Chain()
    Dim ws As Worksheet, no As String, r As Long, c As Long, p As Variant, hit As Long, s As String
    Set ws = Sh(SHEET_CHAIN)
    no = Txt(ActiveCell.Value)
    If Len(no) = 0 Then no = Ask("Document number:")
    For r = 2 To LastRow(ws)
        For c = 1 To LastCol(ws)
            For Each p In Split(Txt(ws.Cells(r, c).Value), ";")
                If hit = 0 And InStr(1, ";" & Replace(no, " ", "") & ";", ";" & Trim$(p) & ";", vbTextCompare) > 0 Then hit = r
            Next p
        Next c
    Next r
    If hit = 0 Then Fail no & " is not on the " & SHEET_CHAIN & " sheet."
    ws.Range("A2").Resize(LastRow(ws), LastCol(ws)).Interior.Pattern = xlNone
    ws.Cells(hit, 1).Resize(1, LastCol(ws)).Interior.Color = 10284031
    For c = 1 To LastCol(ws)
        s = s & Txt(ws.Cells(1, c).Value) & ": " & IIf(Len(Txt(ws.Cells(hit, c).Value)) > 0, Txt(ws.Cells(hit, c).Value), "(none yet)") & vbCrLf
    Next c
    Say s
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

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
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
