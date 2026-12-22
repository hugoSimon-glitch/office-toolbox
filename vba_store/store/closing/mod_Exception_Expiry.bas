Attribute VB_Name = "mod_Exception_Expiry"
' @Title: 批准例外到期日追蹤
' @Covers: n300_vba_102
' @Summary: 記錄 UAT 例外原因、批准人同到期日，自動按七日內到期同已過期排序。
' @Category: closing
' @App: Excel
' @Macro: Refresh_Exceptions
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keeps UAT exceptions on the Exceptions sheet (Exception ID, Reason,
' Approved By, Expires). Refresh_Exceptions works out the days left,
' marks expired and soon-expiring ones, and sorts them to the top.
' The sheet is created on the first run. Closed ones go to the bottom.
'==============================================================

' ---- Settings ----
Private Const SHEET_EXC As String = "Exceptions"
Private Const SOON_DAYS As Long = 7

Private Const MOD_NAME As String = "mod_Exception_Expiry"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Refresh_Exceptions()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Refresh_Exceptions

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

Private Sub Run_Refresh_Exceptions()
    Dim ws As Worksheet, r As Long, cD As Long, cS As Long, cL As Long, cO As Long, n As Long, a As Long, b As Long, d As Long, c As Long, s As String
    If Not HasSh(SHEET_EXC) Then
        Set ws = GetSh(SHEET_EXC, "Exception ID,Reason,Approved By,Expires,Closed On")
        ws.Columns.ColumnWidth = 20
        Fail "The sheet is ready. Fill it in, then run again."
    End If
    Set ws = Sh(SHEET_EXC)
    cD = Col(ws, "Expires")
    cL = AddCol(ws, "Days Left")
    cS = AddCol(ws, "State")
    cO = AddCol(ws, "Order")
    n = LastRow(ws)
    For r = 2 To n
        If Len(Txt(ws.Cells(r, Col(ws, "Exception ID")).Value)) > 0 Then
            ws.Cells(r, cL).ClearContents
            If Len(Txt(Cel(ws, r, Col(ws, "Closed On", False)))) > 0 Then
                s = "Closed"
                ws.Cells(r, cO).Value = 900000
            ElseIf Not IsDate(ws.Cells(r, cD).Value) Then
                s = "No expiry date"
                ws.Cells(r, cO).Value = -900000
                a = a + 1
            Else
                d = Int(ws.Cells(r, cD).Value2) - CLng(Date)
                ws.Cells(r, cL).Value = d
                ws.Cells(r, cO).Value = d
                s = IIf(d < 0, "Expired", IIf(d <= SOON_DAYS, "Expires soon", "Valid"))
                If d < 0 Then a = a + 1
                If d >= 0 And d <= SOON_DAYS Then b = b + 1
            End If
            If Len(Txt(ws.Cells(r, Col(ws, "Approved By")).Value)) = 0 And s <> "Closed" Then s = s & ", no approver"
            ws.Cells(r, cS).Value = s
            ws.Cells(r, cS).Interior.Color = IIf(Left$(s, 7) = "Expired" Or Left$(s, 2) = "No" Or InStr(s, "no app") > 0, 13551615, IIf(s = "Expires soon", 10284031, IIf(s = "Closed", 14277081, 13561798)))
        Else
            ws.Cells(r, cO).Value = 999999
        End If
    Next r
    If n > 2 Then ws.Range("A1").Resize(n, LastCol(ws)).Sort ws.Cells(1, cO), xlAscending, Header:=xlYes
    ws.Columns(cO).Delete
    Say a & " expired or without a date, " & b & " expiring within " & SOON_DAYS & " days."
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function
