Attribute VB_Name = "mod_Case_Variation"
' @Title: 選取個案一鍵複製成新變化版本
' @Covers: n300_vba_006
' @Summary: 複製選取個案全部步驟，配新編號並清空執行結果，方便建立類似情景。
' @Category: cleaning
' @App: Excel
' @Macro: Copy_As_Variation
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select one or more cases on the Cases sheet and run. Each is copied
' to the bottom with a new ID (TC-01 becomes TC-01-V2) together with
' all its steps. Results, dates, evidence and defect links are blank
' in the copy; the original is not changed.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"
Private Const CLEAR_COLS As String = "Status,Executed On,Actual Result,Defect ID,Evidence,Actual Minutes"

Private Const MOD_NAME As String = "mod_Case_Variation"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Copy_As_Variation()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Copy_As_Variation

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

Private Sub Run_Copy_As_Variation()
    Dim ws As Worksheet, st As Worksheet, r As Variant, i As Long, k As Long, n As Long, m As Long, cId As Long, sId As Long, last As Long, id As String, nid As String, used As Object, h As Variant, c As Long
    Set ws = Sh(SHEET_CASES)
    Set st = Sh(SHEET_STEPS)
    cId = Col(ws, "Case ID")
    sId = Col(st, "Case ID")
    Set used = Dict()
    For i = 2 To LastRow(ws)
        used(Txt(ws.Cells(i, cId).Value)) = 1
    Next i
    For Each r In SelRows(ws)
        id = Txt(ws.Cells(r, cId).Value)
        If Len(id) > 0 Then
            k = 2
            Do While used.Exists(id & "-V" & k)
                k = k + 1
            Loop
            nid = id & "-V" & k
            used(nid) = 1
            last = LastRow(ws) + 1
            ws.Rows(r).Copy ws.Rows(last)
            ws.Cells(last, cId).Value = nid
            For Each h In Split(CLEAR_COLS, ",")
                c = Col(ws, h, False)
                If c > 0 Then ws.Cells(last, c).ClearContents
            Next h
            last = LastRow(st)
            m = last
            For i = 2 To last
                If StrComp(Txt(st.Cells(i, sId).Value), id, vbTextCompare) = 0 Then
                    m = m + 1
                    st.Rows(i).Copy st.Rows(m)
                    st.Cells(m, sId).Value = nid
                    If Col(st, "Result", False) > 0 Then st.Cells(m, Col(st, "Result")).ClearContents
                End If
            Next i
            n = n + 1
        End If
    Next r
    Application.CutCopyMode = False
    Say n & " variation(s) added at the bottom of " & SHEET_CASES & "."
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
