Attribute VB_Name = "mod_Recon_Lock"
' @Title: 遷移核對結果鎖定與留痕
' @Covers: n300_vba_075
' @Summary: 完成核對後保存輸入範圍、總額同時間，鎖定結果頁，之後改動會提示重做。
' @Category: reconciliation
' @App: Excel
' @Macro: Lock_Recon / Check_Recon_Inputs
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' When a reconciliation is finished, go to the result sheet and run
' Lock_Recon. It records the row count, amount total and a fingerprint
' of each input sheet, and locks the result sheet (no password).
' Check_Recon_Inputs later tells you if any input changed since then,
' which means the reconciliation must be done again.
'==============================================================

' ---- Settings ----
Private Const INPUT_SHEETS As String = "Old,New"
Private Const AMOUNT_COL As String = "Amount"
Private Const SHEET_LOG As String = "Recon Lock Log"

Private Const MOD_NAME As String = "mod_Recon_Lock"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Lock_Recon()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Lock_Recon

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

Private Sub Run_Lock_Recon()
    Dim rs As Worksheet, lg As Worksheet, h As Variant, r As Long, ws As Worksheet
    Set rs = ActiveSheet
    For Each h In Split(INPUT_SHEETS, ",")
        If StrComp(rs.Name, Trim$(h), vbTextCompare) = 0 Then Fail "Go to the result sheet, not an input sheet."
        Set ws = Sh(Trim$(h))
    Next h
    If rs.ProtectContents Then Fail "This sheet is already locked."
    Set lg = GetSh(SHEET_LOG, "Result Sheet,Locked On,Locked By,Input Sheet,Range,Rows,Total,Fingerprint,Last Check")
    r = LastRow(lg)
    For Each h In Split(INPUT_SHEETS, ",")
        r = r + 1
        Set ws = Sh(Trim$(h))
        PutRow lg, r, rs.Name, Now, Application.UserName, ws.Name, ws.UsedRange.Address(0, 0), LastRow(ws) - 1, Total(ws), Print_(ws)
    Next h
    lg.Columns(2).NumberFormat = "yyyy-mm-dd hh:mm"
    lg.Columns.AutoFit
    rs.Protect
    rs.Tab.Color = 5287936
    Application.Goto rs.Range("A1")
    Say "Locked. Run Check_Recon_Inputs before relying on this sheet later."
End Sub

Public Sub Check_Recon_Inputs()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Recon_Inputs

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

Private Sub Run_Check_Recon_Inputs()
    Dim lg As Worksheet, r As Long, bad As String, n As Long, ws As Worksheet, k As Object, i As Long
    Set lg = Sh(SHEET_LOG)
    Set k = Dict()
    For r = 2 To LastRow(lg)
        k(Txt(lg.Cells(r, 1).Value) & "|" & Txt(lg.Cells(r, 4).Value)) = r
    Next r
    For i = 0 To k.Count - 1
        r = k.Items()(i)
        n = n + 1
        If Not HasSh(Txt(lg.Cells(r, 4).Value)) Then
            bad = bad & vbCrLf & lg.Cells(r, 1).Value & ": input " & lg.Cells(r, 4).Value & " is gone"
            lg.Cells(r, 9).Value = "Input missing"
        Else
            Set ws = Sh(Txt(lg.Cells(r, 4).Value))
            If Print_(ws) <> Txt(lg.Cells(r, 8).Value) Then
                bad = bad & vbCrLf & lg.Cells(r, 1).Value & ": input " & ws.Name & " changed (rows " & lg.Cells(r, 6).Value & " to " & LastRow(ws) - 1 & ", total " & lg.Cells(r, 7).Value & " to " & Total(ws) & ")"
                lg.Cells(r, 9).Value = "CHANGED " & Format$(Now, "yyyy-mm-dd hh:nn")
                lg.Cells(r, 9).Interior.Color = 13551615
            Else
                lg.Cells(r, 9).Value = "Same " & Format$(Now, "yyyy-mm-dd hh:nn")
                lg.Cells(r, 9).Interior.Color = 13561798
            End If
        End If
    Next i
    Say IIf(Len(bad) > 0, "Do the reconciliation again:" & bad, "All " & n & " input(s) are unchanged since the lock.")
End Sub

Private Function Total(ByVal ws As Worksheet) As Double
    Dim r As Long, c As Long
    c = Col(ws, AMOUNT_COL, False)
    If c = 0 Then Exit Function
    For r = 2 To LastRow(ws)
        Total = Total + Num(ws.Cells(r, c).Value)
    Next r
    Total = Round(Total, 2)
End Function

Private Function Print_(ByVal ws As Worksheet) As String
    ' Simple fingerprint of all values and their positions
    Dim c As Range, h As Double, s As String, i As Long
    h = 7
    For Each c In ws.UsedRange.Cells
        If Not IsEmpty(c.Value) Then
            If IsError(c.Value) Then s = c.Text Else s = CStr(c.Value2)
            s = c.Row & "," & c.Column & "=" & s
            For i = 1 To Len(s)
                h = h * 31 + (AscW(Mid$(s, i, 1)) And &HFFFF&)
                h = h - Int(h / 1000000007#) * 1000000007#
            Next i
        End If
    Next c
    Print_ = "F" & Format$(h, "0")
End Function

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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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
