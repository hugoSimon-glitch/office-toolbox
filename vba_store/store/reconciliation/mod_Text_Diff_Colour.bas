Attribute VB_Name = "mod_Text_Diff_Colour"
' @Title: 兩欄文字差異逐字標色
' @Covers: n300_vba_129
' @Summary: 比較左右兩格文字，將增加、刪除同改動字元用顏色標示。
' @Category: reconciliation
' @App: Excel
' @Macro: Colour_Text_Differences / Clear_Text_Colours
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select two columns side by side and run. Characters only in the left
' cell turn red with a line through them; characters only in the right
' cell turn blue and bold. Formulas and numbers cannot be coloured by
' character and are skipped. Clear_Text_Colours resets the selection.
'==============================================================

' ---- Settings ----
Private Const MAX_LEN As Long = 1500

Private Const MOD_NAME As String = "mod_Text_Diff_Colour"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Colour_Text_Differences()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Colour_Text_Differences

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

Private Sub Run_Colour_Text_Differences()
    Dim rg As Range, r As Long, a As Range, b As Range, n As Long, skip As Long
    If TypeName(Selection) <> "Range" Then Fail "Select two columns first."
    If Selection.Areas.Count <> 1 Or Selection.Columns.Count <> 2 Then Fail "Select exactly two columns side by side."
    Set rg = Intersect(Selection, ActiveSheet.UsedRange)
    If rg Is Nothing Then Fail "The selection is empty."
    If rg.Columns.Count <> 2 Then Fail "One of the two columns is empty."
    For r = 1 To rg.Rows.Count
        Set a = rg.Cells(r, 1)
        Set b = rg.Cells(r, 2)
        If Not IsError(a.Value) And Not IsError(b.Value) Then
            If CStr(a.Value) <> CStr(b.Value) Then
                If Bad(a) Or Bad(b) Then
                    skip = skip + 1
                Else
                    Plain a
                    Plain b
                    Mark a, b
                    n = n + 1
                End If
            End If
        End If
    Next r
    Say n & " pair(s) coloured, " & skip & " skipped (formula, number or longer than " & MAX_LEN & ")."
End Sub

Public Sub Clear_Text_Colours()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Clear_Text_Colours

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

Private Sub Run_Clear_Text_Colours()
    Dim c As Range
    For Each c In Intersect(Selection, ActiveSheet.UsedRange).Cells
        Plain c
    Next c
End Sub

Private Function Bad(ByVal c As Range) As Boolean
    Bad = c.HasFormula Or (VarType(c.Value) <> vbString And Not IsEmpty(c.Value)) Or Len(c.Value) > MAX_LEN
End Function

Private Sub Plain(ByVal c As Range)
    c.Font.ColorIndex = xlAutomatic
    c.Font.Strikethrough = False
    c.Font.Bold = False
End Sub

Private Sub Mark(ByVal a As Range, ByVal b As Range)
    ' Longest common subsequence; what is not common gets coloured
    Dim s As String, t As String, n As Long, m As Long, i As Long, j As Long, d() As Long, ka() As Boolean, kb() As Boolean
    s = a.Value
    t = b.Value
    n = Len(s)
    m = Len(t)
    ReDim d(0 To n + 1, 0 To m + 1)
    ReDim ka(0 To n + 1)
    ReDim kb(0 To m + 1)
    For i = n To 1 Step -1
        For j = m To 1 Step -1
            If Mid$(s, i, 1) = Mid$(t, j, 1) Then
                d(i, j) = d(i + 1, j + 1) + 1
            ElseIf d(i + 1, j) >= d(i, j + 1) Then
                d(i, j) = d(i + 1, j)
            Else
                d(i, j) = d(i, j + 1)
            End If
        Next j
    Next i
    i = 1
    j = 1
    Do While i <= n And j <= m
        If Mid$(s, i, 1) = Mid$(t, j, 1) Then
            ka(i) = True
            kb(j) = True
            i = i + 1
            j = j + 1
        ElseIf d(i + 1, j) >= d(i, j + 1) Then
            i = i + 1
        Else
            j = j + 1
        End If
    Loop
    i = 1
    Do While i <= n
        j = i
        Do While j <= n And Not ka(j)
            j = j + 1
        Loop
        If j > i Then
            a.Characters(i, j - i).Font.Color = 255
            a.Characters(i, j - i).Font.Strikethrough = True
        End If
        i = j + 1
    Loop
    i = 1
    Do While i <= m
        j = i
        Do While j <= m And Not kb(j)
            j = j + 1
        Loop
        If j > i Then
            b.Characters(i, j - i).Font.Color = 12611584
            b.Characters(i, j - i).Font.Bold = True
        End If
        i = j + 1
    Loop
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub
