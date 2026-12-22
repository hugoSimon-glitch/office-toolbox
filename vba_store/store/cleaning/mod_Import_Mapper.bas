Attribute VB_Name = "mod_Import_Mapper"
' @Title: 匯入範本欄位對照助手
' @Covers: n300_vba_024
' @Summary: 將測試資料欄名對照系統匯入範本，漏欄同未知欄標色，再輸出新表。
' @Category: cleaning
' @App: Excel
' @Macro: Map_To_Import
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Field Map sheet: Source (your column), Target (column name in
' the import template), Required (Y). Go to the data sheet and run: a
' new sheet is made in the template's order. A missing source column
' turns red, a required blank turns amber, and your columns that the
' map does not use are listed in the message.
'==============================================================

' ---- Settings ----
Private Const SHEET_MAP As String = "Field Map"

Private Const MOD_NAME As String = "mod_Import_Mapper"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Map_To_Import()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Map_To_Import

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

Private Sub Run_Map_To_Import()
    Dim ws As Worksheet, mp As Worksheet, o As Worksheet, i As Long, c As Long, n As Long, k As Long, r As Long, used As Object, miss As Long, blank_ As Long, extra As String, must As Boolean
    Set ws = ActiveSheet
    Set mp = Sh(SHEET_MAP)
    If ws Is mp Then Fail "Go to the data sheet first."
    n = LastRow(ws)
    Set o = NewSh("Import Data")
    Set used = Dict()
    For i = 2 To LastRow(mp)
        If Len(Txt(mp.Cells(i, Col(mp, "Target")).Value)) > 0 Then
            k = k + 1
            o.Cells(1, k).Value = Txt(mp.Cells(i, Col(mp, "Target")).Value)
            o.Cells(1, k).Font.Bold = True
            must = UCase$(Left$(Txt(Cel(mp, i, Col(mp, "Required", False))), 1)) = "Y"
            c = 0
            If Len(Txt(mp.Cells(i, Col(mp, "Source")).Value)) > 0 Then c = Col(ws, Txt(mp.Cells(i, Col(mp, "Source")).Value), False)
            If c = 0 Then
                o.Cells(1, k).Interior.Color = IIf(must, 13551615, 10284031)
                miss = miss + 1
            Else
                used(c) = 1
                For r = 2 To n
                    o.Cells(r, k).NumberFormat = ws.Cells(r, c).NumberFormat
                    If VarType(ws.Cells(r, c).Value) = vbString Then o.Cells(r, k).NumberFormat = "@"
                    o.Cells(r, k).Value = ws.Cells(r, c).Value
                    If must And Len(Txt(ws.Cells(r, c).Value)) = 0 Then
                        o.Cells(r, k).Interior.Color = 10284031
                        blank_ = blank_ + 1
                    End If
                Next r
            End If
        End If
    Next i
    For c = 1 To LastCol(ws)
        If Not used.Exists(c) And Len(Txt(ws.Cells(1, c).Value)) > 0 Then extra = extra & vbCrLf & "  " & Txt(ws.Cells(1, c).Value)
    Next c
    o.Columns.AutoFit
    Say n - 1 & " row(s), " & k & " column(s). Missing columns: " & miss & ". Required blanks: " & blank_ & "." & IIf(Len(extra) > 0, vbCrLf & "Not used:" & extra, "")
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function
