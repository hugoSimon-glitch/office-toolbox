Attribute VB_Name = "mod_List_Refresh"
' @Title: 測試員名單同步更新下拉選單
' @Covers: n300_vba_010
' @Summary: 由設定表讀取測試員同模組，更新全部工作表下拉選單，保留已填值。
' @Category: cleaning
' @App: Excel
' @Macro: Refresh_Lists
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Put testers, modules and other choices on the Lists sheet, one list
' per column. Every column with the same header on the other sheets
' gets that drop-down. Existing values stay; values that are not in
' the list turn amber so you can check them.
'==============================================================

' ---- Settings ----
Private Const SHEET_LISTS As String = "Lists"
Private Const MAX_ROWS As Long = 1000

Private Const MOD_NAME As String = "mod_List_Refresh"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Refresh_Lists()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Refresh_Lists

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

Private Sub Run_Refresh_Lists()
    Dim ls As Worksheet, ws As Worksheet, c As Long, k As Long, n As Long, r As Long, done_ As Long, odd As Long, h As String, ok As Object, s As String
    Set ls = Sh(SHEET_LISTS)
    For c = 1 To LastCol(ls)
        h = Txt(ls.Cells(1, c).Value)
        n = ls.Cells(ls.Rows.Count, c).End(xlUp).Row
        If Len(h) > 0 And n > 1 Then
            Set ok = Dict()
            For r = 2 To n
                ok(Txt(ls.Cells(r, c).Value)) = 1
            Next r
            For Each ws In ActiveWorkbook.Worksheets
                k = 0
                If Not ws Is ls And Not ws.ProtectContents Then k = Col(ws, h, False)
                If k > 0 Then
                    Drop ws.Cells(2, k).Resize(MAX_ROWS), "='" & Replace(ls.Name, "'", "''") & "'!" & ls.Range(ls.Cells(2, c), ls.Cells(n, c)).Address
                    done_ = done_ + 1
                    For r = 2 To LastRow(ws)
                        s = Txt(ws.Cells(r, k).Value)
                        If Len(s) > 0 And Not ok.Exists(s) Then
                            ws.Cells(r, k).Interior.Color = 10284031
                            odd = odd + 1
                        ElseIf ws.Cells(r, k).Interior.Color = 10284031 Then
                            ws.Cells(r, k).Interior.Pattern = xlNone
                        End If
                    Next r
                End If
            Next ws
        End If
    Next c
    Say done_ & " column(s) now use the lists. " & odd & " value(s) are not in a list (amber)."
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

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
