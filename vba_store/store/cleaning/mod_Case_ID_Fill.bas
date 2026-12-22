Attribute VB_Name = "mod_Case_ID_Fill"
' @Title: 測試個案編號自動產生
' @Covers: n300_vba_002
' @Summary: 按模組代碼同流水號為空白個案補編號，保留已有編號，並標示重複項目。
' @Category: cleaning
' @App: Excel
' @Macro: Fill_Case_IDs
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Fills blank Case IDs on the Cases sheet, e.g. AP-001, AP-002.
' IDs that are already there never change. Duplicates turn amber.
' MODULE_CODES gives the prefix for a module; without one, the first
' letters of the module name are used, or TC for non-English names.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const MODULE_CODES As String = "Accounts Payable=AP;Accounts Receivable=AR;General Ledger=GL;Fixed Assets=FA"
Private Const DIGITS As Long = 3

Private Const MOD_NAME As String = "mod_Case_ID_Fill"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Fill_Case_IDs()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Fill_Case_IDs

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

Private Sub Run_Fill_Case_IDs()
    Dim ws As Worksheet, r As Long, cId As Long, cMod As Long, cTitle As Long, n As Long, dup As Long, seen As Object, s As String
    Set ws = Sh(SHEET_CASES)
    cId = Col(ws, "Case ID")
    cMod = Col(ws, "Module")
    cTitle = Col(ws, "Title")
    Set seen = Dict()
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, cId).Value)) = 0 And Len(Txt(ws.Cells(r, cMod).Value) & Txt(ws.Cells(r, cTitle).Value)) > 0 Then
            ws.Cells(r, cId).Value = NextId(ws, cId, Code(Txt(ws.Cells(r, cMod).Value)) & "-", DIGITS)
            n = n + 1
        End If
        s = Txt(ws.Cells(r, cId).Value)
        If Len(s) > 0 Then
            If seen.Exists(s) Then
                ws.Cells(r, cId).Interior.Color = 10284031
                ws.Cells(seen(s), cId).Interior.Color = 10284031
                dup = dup + 1
            Else
                seen(s) = r
            End If
        End If
    Next r
    Say n & " new ID(s) added. " & dup & " duplicate(s) marked amber."
End Sub

Private Function Code(ByVal m As String) As String
    Dim p As Variant, i As Long, ch As String
    For Each p In Split(MODULE_CODES, ";")
        If InStr(p, "=") > 0 Then
            If StrComp(Trim$(Split(p, "=")(0)), m, vbTextCompare) = 0 Then
                Code = Trim$(Split(p, "=")(1))
                Exit Function
            End If
        End If
    Next p
    For i = 1 To Len(m)
        ch = UCase$(Mid$(m, i, 1))
        If ch Like "[A-Z0-9]" And Len(Code) < 4 Then Code = Code & ch
    Next i
    If Len(Code) = 0 Then Code = "TC"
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

Private Function NextId(ByVal ws As Worksheet, ByVal c As Long, ByVal prefix As String, Optional ByVal digits As Long = 3) As String
    ' Highest number already used with this prefix, plus one
    Dim r As Long, s As String, m As Double
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, c).Value)
        If StrComp(Left$(s, Len(prefix)), prefix, vbTextCompare) = 0 Then
            s = Mid$(s, Len(prefix) + 1)
            If Len(s) > 0 And Len(s) < 10 And Not s Like "*[!0-9]*" Then
                If CDbl(s) > m Then m = CDbl(s)
            End If
        End If
    Next r
    NextId = prefix & Format$(m + 1, String$(digits, "0"))
End Function
