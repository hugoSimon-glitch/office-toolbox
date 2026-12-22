Attribute VB_Name = "mod_Master_Lookup_Check"
' @Title: 主檔關聯值檢查
' @Covers: n300_vba_027
' @Summary: 檢查交易表客戶、產品同部門碼是否存在於主檔，列出漏咗嘅值同數量。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_Master_Values
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Master Map sheet: Column (in the transaction sheet), Master
' Sheet, Master Column. Go to the transaction sheet and run. Values
' missing from the master turn red and are listed with a count.
' Text and number forms of the same code are treated as equal.
'==============================================================

' ---- Settings ----
Private Const SHEET_MAP As String = "Master Map"

Private Const MOD_NAME As String = "mod_Master_Lookup_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Master_Values()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Master_Values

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

Private Sub Run_Check_Master_Values()
    Dim ws As Worksheet, mp As Worksheet, ms As Worksheet, o As Worksheet, i As Long, r As Long, c As Long, k As Long, ok As Object, bad As Object, v As String, n As Long, x As Variant, hd As String
    Set ws = ActiveSheet
    Set mp = Sh(SHEET_MAP)
    If ws Is mp Then Fail "Go to the transaction sheet first."
    Set o = NewSh("Missing In Master")
    Head o, "Column,Value,Rows,First Row,Master Sheet"
    k = 1
    For i = 2 To LastRow(mp)
        hd = Txt(mp.Cells(i, Col(mp, "Column")).Value)
        If Len(hd) > 0 Then
            c = Col(ws, hd)
            Set ms = Sh(Txt(mp.Cells(i, Col(mp, "Master Sheet")).Value))
            Set ok = Dict()
            Set bad = Dict()
            For r = 2 To LastRow(ms)
                ok(Txt(ms.Cells(r, Col(ms, Txt(mp.Cells(i, Col(mp, "Master Column")).Value))).Value)) = 1
            Next r
            For r = 2 To LastRow(ws)
                v = Txt(ws.Cells(r, c).Value)
                If Len(v) > 0 Then
                    If Not ok.Exists(v) Then
                        ws.Cells(r, c).Interior.Color = 13551615
                        If Not bad.Exists(v) Then bad(v) = Array(0, r)
                        bad(v) = Array(bad(v)(0) + 1, bad(v)(1))
                        n = n + 1
                    End If
                End If
            Next r
            For Each x In bad.Keys
                k = k + 1
                PutRow o, k, hd, x, bad(x)(0), bad(x)(1), ms.Name
            Next x
        End If
    Next i
    Look o
    Say k - 1 & " value(s) are missing from the master sheets, used in " & n & " cell(s)."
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
