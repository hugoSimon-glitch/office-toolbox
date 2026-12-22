Attribute VB_Name = "mod_Repro_Template"
' @Title: 缺陷重現步驟範本插入
' @Covers: n300_vba_048
' @Summary: 按缺陷類型（畫面、計算、介面、權限）插入對應重現步驟範本，填寫時唔會漏咗關鍵資料。
' @Category: cleaning
' @App: Excel
' @Macro: Insert_Repro_Template
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select defects and run. The Steps cell gets a fill-in template that
' matches the Type column (Screen, Calculation, Interface, Permission;
' anything else gets a general one). Cells already filled are kept.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"

Private Const MOD_NAME As String = "mod_Repro_Template"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Insert_Repro_Template()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Insert_Repro_Template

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

Private Sub Run_Insert_Repro_Template()
    Dim ws As Worksheet, r As Variant, n As Long, skip As Long, cS As Long, t As String
    Set ws = Sh(SHEET_DEFECTS)
    cS = AddCol(ws, "Steps")
    For Each r In SelRows(ws)
        If Len(Txt(ws.Cells(r, cS).Value)) > 0 Then
            skip = skip + 1
        Else
            Select Case LCase$(Left$(Txt(Cel(ws, r, Col(ws, "Type", False))), 4))
                Case "scre", "ui": t = "Screen / menu path:|Browser and version:|1. |2. |What was shown:|What should be shown:|Happens every time? (Y/N):|Screenshot file:"
                Case "calc": t = "Document no.:|Input values:|Formula or rule expected:|System result:|Expected result (show working):|Difference:|Rounding setting:"
                Case "inte": t = "Interface / file name:|Batch or message ID:|Sent at:|Source record:|Error code and text:|Records sent / received:|Can it be re-sent? (Y/N):"
                Case "perm", "acce": t = "Test user ID (no password):|Role assigned:|Function tried:|Expected: allowed / refused|What the system did:|Message shown:"
                Case Else: t = "Preconditions:|1. |2. |3. |Expected result:|Actual result:|Test data used:|Happens every time? (Y/N):"
            End Select
            ws.Cells(r, cS).Value = Replace(t, "|", vbLf)
            ws.Cells(r, cS).WrapText = True
            n = n + 1
        End If
    Next r
    If ws.Columns(cS).ColumnWidth < 40 Then ws.Columns(cS).ColumnWidth = 40
    Say n & " template(s) inserted, " & skip & " kept as they were."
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

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
End Function
