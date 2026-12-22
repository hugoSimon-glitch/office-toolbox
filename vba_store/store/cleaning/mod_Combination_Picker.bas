Attribute VB_Name = "mod_Combination_Picker"
' @Title: 測試情景組合勾選器
' @Covers: n300_vba_022
' @Summary: 喺矩陣勾選客戶類型、付款方式同幣別，為每個勾選組合新增一列測試資料同情景編號。
' @Category: cleaning
' @App: Excel
' @Macro: Make_Combination_Grid / Build_Scenarios
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Make_Combination_Grid reads three lists from the Lists sheet
' (Customer Type, Payment Method, Currency) and draws a grid.
' Type x in the combinations you want to test, then run
' Build_Scenarios: one row per x is added to the Scenarios sheet.
' Combinations already there are not added twice.
'==============================================================

' ---- Settings ----
Private Const SHEET_LISTS As String = "Lists"
Private Const LIST_A As String = "Customer Type"
Private Const LIST_B As String = "Payment Method"
Private Const LIST_C As String = "Currency"
Private Const SHEET_GRID As String = "Combinations"
Private Const SHEET_OUT As String = "Scenarios"

Private Const MOD_NAME As String = "mod_Combination_Picker"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Combination_Grid()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Combination_Grid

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

Private Sub Run_Make_Combination_Grid()
    Dim ls As Worksheet, o As Worksheet, a As Collection, b As Collection, c As Collection, x As Variant, y As Variant, k As Long, i As Long
    Set ls = Sh(SHEET_LISTS)
    If HasSh(SHEET_GRID) Then Fail "Sheet """ & SHEET_GRID & """ already exists. Rename or delete it first."
    Set a = Vals(ls, LIST_A)
    Set b = Vals(ls, LIST_B)
    Set c = Vals(ls, LIST_C)
    Set o = NewSh(SHEET_GRID)
    Head o, LIST_A & "," & LIST_B
    For i = 1 To c.Count
        o.Cells(1, i + 2).Value = c(i)
        o.Cells(1, i + 2).Font.Bold = True
    Next i
    k = 1
    For Each x In a
        For Each y In b
            k = k + 1
            PutRow o, k, x, y
        Next y
    Next x
    With o.Range("C2").Resize(k - 1, c.Count)
        .Interior.Color = 13431551
        .HorizontalAlignment = xlCenter
        .Borders.Color = 12566463
    End With
    o.Columns.AutoFit
    Say "Type x in the yellow boxes, then run Build_Scenarios."
End Sub

Public Sub Build_Scenarios()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Build_Scenarios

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

Private Sub Run_Build_Scenarios()
    Dim g_ As Worksheet, o As Worksheet, have As Object, r As Long, c As Long, k As String, n As Long, i As Long
    Set g_ = Sh(SHEET_GRID)
    Set o = GetSh(SHEET_OUT, "Scenario ID," & LIST_A & "," & LIST_B & "," & LIST_C & ",Status")
    Set have = Dict()
    For r = 2 To LastRow(o)
        have(Txt(o.Cells(r, 2).Value) & "|" & Txt(o.Cells(r, 3).Value) & "|" & Txt(o.Cells(r, 4).Value)) = 1
    Next r
    For r = 2 To LastRow(g_)
        For c = 3 To LastCol(g_)
            If Len(Txt(g_.Cells(r, c).Value)) > 0 Then
                k = Txt(g_.Cells(r, 1).Value) & "|" & Txt(g_.Cells(r, 2).Value) & "|" & Txt(g_.Cells(1, c).Value)
                If Not have.Exists(k) Then
                    have(k) = 1
                    i = LastRow(o) + 1
                    PutRow o, i, NextId(o, 1, "SCN-"), g_.Cells(r, 1).Value, g_.Cells(r, 2).Value, g_.Cells(1, c).Value, "Not Run"
                    n = n + 1
                End If
            End If
        Next c
    Next r
    o.Columns.AutoFit
    Say n & " new scenario(s) added to " & SHEET_OUT & "."
End Sub

Private Function Vals(ByVal ws As Worksheet, ByVal head As String) As Collection
    Dim r As Long, c As Long
    Set Vals = New Collection
    c = Col(ws, head)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, c).Value)) > 0 Then Vals.Add Txt(ws.Cells(r, c).Value)
    Next r
    If Vals.Count = 0 Then Fail "The list """ & head & """ is empty."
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

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
End Function

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
End Sub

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
