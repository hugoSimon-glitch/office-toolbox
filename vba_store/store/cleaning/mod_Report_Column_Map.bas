Attribute VB_Name = "mod_Report_Column_Map"
' @Title: 新舊報表欄位對照表套用
' @Covers: n300_vba_083
' @Summary: 按對照表將舊報表欄名及次序轉成新格式，方便直接比較。
' @Category: cleaning
' @App: Excel
' @Macro: Apply_Report_Map
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Report Map sheet: Old (column name in the old report), New
' (name in the new report). Rows are in the order you want.
' Go to the old report and run: a new sheet has the new names and order.
' Old columns missing from the map are added at the right in amber.
'==============================================================

' ---- Settings ----
Private Const SHEET_MAP As String = "Report Map"

Private Const MOD_NAME As String = "mod_Report_Column_Map"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Apply_Report_Map()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Apply_Report_Map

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

Private Sub Run_Apply_Report_Map()
    Dim ws As Worksheet, mp As Worksheet, o As Worksheet, r As Long, c As Long, k As Long, n As Long, used As Object, miss As String, ext As Long
    Set ws = ActiveSheet
    Set mp = Sh(SHEET_MAP)
    If ws Is mp Then Fail "Go to the old report first."
    n = LastRow(ws)
    Set used = Dict()
    Set o = NewSh("Mapped Report")
    For r = 2 To LastRow(mp)
        If Len(Txt(mp.Cells(r, Col(mp, "New")).Value)) > 0 Then
            k = k + 1
            c = Col(ws, Txt(mp.Cells(r, Col(mp, "Old")).Value), False)
            If c = 0 Then
                miss = miss & vbCrLf & "  " & Txt(mp.Cells(r, Col(mp, "Old")).Value)
                o.Cells(1, k).Interior.Color = 13551615
            Else
                used(c) = 1
                CopyCol ws, c, o, k, n
            End If
            o.Cells(1, k).Value = Txt(mp.Cells(r, Col(mp, "New")).Value)
        End If
    Next r
    For c = 1 To LastCol(ws)
        If Not used.Exists(c) And Len(Txt(ws.Cells(1, c).Value)) > 0 Then
            k = k + 1
            ext = ext + 1
            CopyCol ws, c, o, k, n
            o.Cells(1, k).Interior.Color = 10284031
        End If
    Next c
    o.Rows(1).Font.Bold = True
    o.Columns.AutoFit
    Say k & " column(s) written, " & ext & " not in the map." & IIf(Len(miss) > 0, vbCrLf & "Not found in this report:" & miss, "")
End Sub

Private Sub CopyCol(ByVal ws As Worksheet, ByVal c As Long, ByVal o As Worksheet, ByVal k As Long, ByVal n As Long)
    ' Values and number formats, no formulas
    Dim r As Long
    For r = 1 To n
        If VarType(ws.Cells(r, c).Value) = vbString Then o.Cells(r, k).NumberFormat = "@" Else o.Cells(r, k).NumberFormat = ws.Cells(r, c).NumberFormat
        o.Cells(r, k).Value = ws.Cells(r, c).Value
    Next r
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
