Attribute VB_Name = "mod_Defect_Colours"
' @Title: 缺陷狀態按規則變色
' @Covers: n300_vba_047
' @Summary: 按新開、處理中、待重測、重開同關閉狀態標示整列，唔會重複增加格式規則。
' @Category: closing
' @App: Excel
' @Macro: Colour_Defects / Clear_Defect_Colours
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Colours whole rows of the Defects sheet by Status, using conditional
' formatting, so colours follow when the status changes.
' Running it again replaces its own rules only; other rules stay.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const MARKER As String = "DEFCLR"

Private Const MOD_NAME As String = "mod_Defect_Colours"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Colour_Defects()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Colour_Defects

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

Private Sub Run_Colour_Defects()
    Dim ws As Worksheet, a As Variant, i As Long, rg As Range, c As String, f As Object
    Set ws = Sh(SHEET_DEFECTS)
    Clear_ ws
    c = Split(ws.Cells(1, Col(ws, "Status")).Address(True, False), "$")(0)
    Set rg = ws.Range("A2").Resize(WorksheetFunction.Max(LastRow(ws) + 500, 1000), LastCol(ws))
    a = Array("New", 13551615, "In Progress", 10284031, "Ready for Retest", 16247773, "Ready to Close", 14348258, "Reopened", 10066431, "Closed", 15132390)
    For i = 0 To UBound(a) Step 2
        Set f = rg.FormatConditions.Add(xlExpression, , "=AND(TRIM($" & c & rg.Row & ")=""" & a(i) & """,N(""" & MARKER & """)=0)")
        f.Interior.Color = a(i + 1)
        If a(i) = "Closed" Then f.Font.Color = 8421504
        f.StopIfTrue = False
    Next i
    Say "6 status colours are set on " & SHEET_DEFECTS & "."
End Sub

Public Sub Clear_Defect_Colours()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Clear_Defect_Colours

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

Private Sub Run_Clear_Defect_Colours()
    Clear_ Sh(SHEET_DEFECTS)
End Sub

Private Sub Clear_(ByVal ws As Worksheet)
    Dim i As Long, s As String
    For i = ws.Cells.FormatConditions.Count To 1 Step -1
        s = ""
        On Error Resume Next
        s = ws.Cells.FormatConditions(i).Formula1
        On Error GoTo 0
        If InStr(s, MARKER) > 0 Then ws.Cells.FormatConditions(i).Delete
    Next i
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
