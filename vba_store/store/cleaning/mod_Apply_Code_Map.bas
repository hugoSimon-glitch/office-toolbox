Attribute VB_Name = "mod_Apply_Code_Map"
' @Title: 舊碼新碼 VLOOKUP 對照自動套用
' @Covers: n300_vba_064
' @Summary: 由對照表將舊客戶或科目碼轉做新碼，未對應項目保留並標示。
' @Category: cleaning
' @App: Excel
' @Macro: Apply_Code_Map
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Code Map sheet (Old, New). Click any cell in the column with
' the old codes and run: a "New ..." column is added next to it. Codes
' without a match stay blank there and turn amber; old codes are kept.
' An old code that maps to two different new codes stops the macro.
'==============================================================

' ---- Settings ----
Private Const SHEET_MAP As String = "Code Map"

Private Const MOD_NAME As String = "mod_Apply_Code_Map"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Apply_Code_Map()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Apply_Code_Map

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

Private Sub Run_Apply_Code_Map()
    Dim ws As Worksheet, mp As Worksheet, m As Object, r As Long, c As Long, n As Long, miss As Long, s As String, h As String
    Set ws = ActiveSheet
    Set mp = Sh(SHEET_MAP)
    If ws Is mp Then Fail "Go to the data sheet and click the old code column."
    Set m = Dict()
    For r = 2 To LastRow(mp)
        s = Txt(mp.Cells(r, Col(mp, "Old")).Value)
        If Len(s) > 0 Then
            If m.Exists(s) Then
                If m(s) <> Txt(mp.Cells(r, Col(mp, "New")).Value) Then Fail "Old code " & s & " has two different new codes in " & SHEET_MAP & "."
            End If
            m(s) = Txt(mp.Cells(r, Col(mp, "New")).Value)
        End If
    Next r
    c = ActiveCell.Column
    h = Txt(ws.Cells(1, c).Value)
    If Len(h) = 0 Then Fail "This column has no header."
    If StrComp(Txt(ws.Cells(1, c + 1).Value), "New " & h, vbTextCompare) <> 0 Then
        ws.Columns(c + 1).Insert
        ws.Cells(1, c + 1).Value = "New " & h
    End If
    ws.Cells(2, c + 1).Resize(LastRow(ws)).NumberFormat = "@"
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, c).Value)
        ws.Cells(r, c + 1).Interior.Pattern = xlNone
        ws.Cells(r, c + 1).ClearContents
        If Len(s) > 0 Then
            If m.Exists(s) And Len(m(s)) > 0 Then
                ws.Cells(r, c + 1).Value = m(s)
                n = n + 1
            Else
                ws.Cells(r, c + 1).Interior.Color = 10284031
                miss = miss + 1
            End If
        End If
    Next r
    Say n & " code(s) converted, " & miss & " without a match (amber)."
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
