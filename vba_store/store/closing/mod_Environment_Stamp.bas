Attribute VB_Name = "mod_Environment_Stamp"
' @Title: 執行環境資料自動蓋印
' @Covers: n300_vba_045
' @Summary: 為執行結果填入電腦名、Excel 版本、測試環境同版本號，敏感欄可以關閉。
' @Category: closing
' @App: Excel
' @Macro: Stamp_Environment
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select cases and run. Environment, Build, Excel version, Windows and
' (optionally) computer name are filled in, so a failure can be repeated
' later. Set WITH_COMPUTER or WITH_USER to 0 to leave those out.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const WITH_COMPUTER As Long = 1
Private Const WITH_USER As Long = 0

Private Const MOD_NAME As String = "mod_Environment_Stamp"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Stamp_Environment()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Stamp_Environment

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

Private Sub Run_Stamp_Environment()
    Dim ws As Worksheet, r As Variant, n As Long, rows_ As Collection
    Static env As String, bld As String
    Set ws = Sh(SHEET_CASES)
    Set rows_ = SelRows(ws)
    env = Ask("Test environment:", IIf(Len(env) > 0, env, "UAT"))
    bld = Ask("System build / version:", bld)
    For Each r In rows_
        ws.Cells(r, AddCol(ws, "Environment")).Value = env
        ws.Cells(r, AddCol(ws, "Build")).NumberFormat = "@"
        ws.Cells(r, AddCol(ws, "Build")).Value = bld
        ws.Cells(r, AddCol(ws, "Excel")).NumberFormat = "@"
        ws.Cells(r, AddCol(ws, "Excel")).Value = Application.Version & "." & Application.Build
        ws.Cells(r, AddCol(ws, "Windows")).Value = Application.OperatingSystem
        If WITH_COMPUTER = 1 Then ws.Cells(r, AddCol(ws, "Computer")).Value = Environ$("COMPUTERNAME")
        If WITH_USER = 1 Then ws.Cells(r, AddCol(ws, "Windows User")).Value = Environ$("USERNAME")
        ws.Cells(r, AddCol(ws, "Stamped On")).Value = Now
        n = n + 1
    Next r
    Say n & " case(s) stamped: " & env & " " & bld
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
