Attribute VB_Name = "mod_Data_Spec_Check"
' @Title: 資料長度與格式即時檢查
' @Covers: n300_vba_019
' @Summary: 按規格表檢查選取範圍長度、日期、數字同可選值，錯誤格加註原因。
' @Category: cleaning
' @App: Excel
' @Macro: Check_Selected_Data
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Field Spec sheet with Field, Type (Text, Number, Date),
' Max Length, Required (Y) and Allowed (values separated by ;).
' Select data rows on any sheet and run: wrong cells turn red and get
' a note with the reason. Run again after fixing to clear the marks.
'==============================================================

' ---- Settings ----
Private Const SHEET_SPEC As String = "Field Spec"

Private Const MOD_NAME As String = "mod_Data_Spec_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Selected_Data()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Selected_Data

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

Private Sub Run_Check_Selected_Data()
    Dim ws As Worksheet, sp As Worksheet, i As Long, c As Long, r As Variant, v As Variant, s As String, why As String, n As Long, bad As Long, a As Variant, hit As Boolean, miss As String
    Set ws = ActiveSheet
    Set sp = Sh(SHEET_SPEC)
    If ws Is sp Then Fail "Go to the data sheet and select the rows to check."
    For i = 2 To LastRow(sp)
        c = Col(ws, Txt(sp.Cells(i, Col(sp, "Field")).Value), False)
        If c = 0 Then
            miss = miss & " " & Txt(sp.Cells(i, Col(sp, "Field")).Value)
        Else
            For Each r In SelRows(ws)
                n = n + 1
                v = ws.Cells(r, c).Value
                s = Txt(v)
                why = ""
                If IsError(v) Then
                    why = "Excel error value"
                ElseIf Len(s) = 0 Then
                    If UCase$(Left$(Txt(sp.Cells(i, Col(sp, "Required")).Value), 1)) = "Y" Then why = "Required but blank"
                Else
                    Select Case LCase$(Txt(sp.Cells(i, Col(sp, "Type")).Value))
                        Case "number": If VarType(v) = vbString Or Not IsNumeric(v) Then why = "Not a real number"
                        Case "date": If VarType(v) <> vbDate Then why = "Not a real date"
                    End Select
                    If Num(sp.Cells(i, Col(sp, "Max Length")).Value) > 0 And Len(CStr(v)) > Num(sp.Cells(i, Col(sp, "Max Length")).Value) Then why = why & IIf(Len(why) > 0, "; ", "") & "Too long (" & Len(CStr(v)) & ")"
                    If Len(Txt(sp.Cells(i, Col(sp, "Allowed")).Value)) > 0 Then
                        hit = False
                        For Each a In Split(Txt(sp.Cells(i, Col(sp, "Allowed")).Value), ";")
                            If StrComp(Trim$(a), s, vbTextCompare) = 0 Then hit = True
                        Next a
                        If Not hit Then why = why & IIf(Len(why) > 0, "; ", "") & "Not an allowed value"
                    End If
                End If
                With ws.Cells(r, c)
                    If Not .Comment Is Nothing Then
                        If Left$(.Comment.Text, 6) = "CHECK:" Then
                            .Comment.Delete
                            .Interior.Pattern = xlNone
                        End If
                    End If
                    If Len(why) > 0 Then
                        bad = bad + 1
                        .Interior.Color = 13551615
                        If .Comment Is Nothing Then .AddComment "CHECK: " & why
                    End If
                End With
            Next r
        End If
    Next i
    Say n & " cell(s) checked, " & bad & " with a problem." & IIf(Len(miss) > 0, vbCrLf & "Not on this sheet:" & miss, "")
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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
