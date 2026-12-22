Attribute VB_Name = "mod_Fix_BankDates"
' @Title: Bank Statement 日期格式統一修復
' @Category: closing
' @App: Excel
' @Macro: Fix_Selected_Dates / ParseTextDate
' @Summary: 解決銀行匯出 CSV 常見嘅 DD/MM/YYYY 同 MM/DD/YYYY 混亂文字日期，統一轉成真正 Excel Date 並格式化為 yyyy-mm-dd。
' @Covers: sug-004, vba_acc_03
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Fix_BankDates  (covers sug-004, vba_acc_03)
' Convert text dates in the selected cells into real Excel dates
' (formatted yyyy-mm-dd) without relying on the PC's regional setting.
'
' Supported text formats:
'   DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY   (DEFAULT_DMY = True)
'   MM/DD/YYYY                            (set DEFAULT_DMY = False)
'   YYYYMMDD, YYYY-MM-DD, YYYY/MM/DD
'   DD-MMM-YYYY / DD MMM YYYY (e.g. 05-Mar-2026), 2-digit years -> 20xx
'   Excel serial numbers / real dates are kept as they are.
' Ambiguous rule: if the first part > 12 it must be the day, if the
' second part > 12 it must be the day; otherwise DEFAULT_DMY decides.
' Cells that cannot be parsed are left unchanged and coloured orange.
' Usage: select the date column (or cells), run Fix_Selected_Dates.
'==============================================================

Private Const DEFAULT_DMY As Boolean = True    ' HK bank statements are usually DD/MM/YYYY
Private Const OUT_FORMAT As String = "yyyy-mm-dd"
Private Const CLR_FAIL As Long = 9420794       ' RGB(250,191,143)

Public Sub Fix_Selected_Dates()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim rng As Range
    Dim c As Range
    Dim d As Date
    Dim nFixed As Long
    Dim nFail As Long
    Dim nSkip As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select the cells that hold the dates.", vbExclamation, "mod_Fix_BankDates"
        GoTo CleanExit
    End If

    Set rng = Intersect(Selection, Selection.Worksheet.UsedRange)
    If rng Is Nothing Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For Each c In rng.Cells
        If c.HasFormula Then
            nSkip = nSkip + 1
        ElseIf IsEmpty(c.Value) Then
            ' nothing
        ElseIf VarType(c.Value) = vbDate Then
            c.NumberFormat = OUT_FORMAT
            nSkip = nSkip + 1
        ElseIf IsNumeric(c.Value) And Len(CStr(c.Value)) <> 8 Then
            nSkip = nSkip + 1          ' probably a serial number or an amount
        ElseIf ParseTextDate(CStr(c.Value), d) Then
            c.NumberFormat = OUT_FORMAT
            c.Value = d
            c.Interior.Pattern = xlNone
            nFixed = nFixed + 1
        Else
            c.Interior.Color = CLR_FAIL
            nFail = nFail + 1
        End If
    Next c

    MsgBox "Converted: " & nFixed & vbCrLf & _
           "Could not parse (orange): " & nFail & vbCrLf & _
           "Skipped (formula / already a date / number): " & nSkip, vbInformation, "mod_Fix_BankDates"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Fix_BankDates"
    Resume CleanExit
End Sub

' Returns True and sets d when s is a recognised date text.
Public Function ParseTextDate(ByVal s As String, ByRef d As Date) As Boolean
    Dim t As String
    Dim parts() As String
    Dim y As Long
    Dim m As Long
    Dim dd As Long
    Dim a As Long
    Dim b As Long

    t = Trim$(Replace(s, Chr$(160), " "))
    If Len(t) = 0 Then Exit Function
    If InStr(t, " ") > 0 And InStr(t, ":") > 0 Then t = Left$(t, InStr(t, " ") - 1)   ' drop time part

    ' YYYYMMDD
    If Len(t) = 8 And IsAllDigits(t) Then
        y = CLng(Left$(t, 4)): m = CLng(Mid$(t, 5, 2)): dd = CLng(Right$(t, 2))
        ParseTextDate = BuildDate(y, m, dd, d)
        Exit Function
    End If

    t = Replace(Replace(Replace(t, ".", "/"), "-", "/"), " ", "/")
    Do While InStr(t, "//") > 0
        t = Replace(t, "//", "/")
    Loop
    parts = Split(t, "/")
    If UBound(parts) <> 2 Then Exit Function

    ' DD/MMM/YYYY
    If Not IsAllDigits(parts(1)) Then
        m = MonthFromName(parts(1))
        If m = 0 Or Not IsAllDigits(parts(0)) Or Not IsAllDigits(parts(2)) Then Exit Function
        dd = CLng(parts(0)): y = FixYear(CLng(parts(2)))
        ParseTextDate = BuildDate(y, m, dd, d)
        Exit Function
    End If

    If Not (IsAllDigits(parts(0)) And IsAllDigits(parts(2))) Then Exit Function

    ' YYYY/MM/DD
    If Len(parts(0)) = 4 Then
        y = CLng(parts(0)): m = CLng(parts(1)): dd = CLng(parts(2))
        ParseTextDate = BuildDate(y, m, dd, d)
        Exit Function
    End If

    a = CLng(parts(0)): b = CLng(parts(1)): y = FixYear(CLng(parts(2)))
    If a > 12 Then
        dd = a: m = b
    ElseIf b > 12 Then
        m = a: dd = b
    ElseIf DEFAULT_DMY Then
        dd = a: m = b
    Else
        m = a: dd = b
    End If
    ParseTextDate = BuildDate(y, m, dd, d)
End Function

Private Function BuildDate(ByVal y As Long, ByVal m As Long, ByVal dd As Long, ByRef d As Date) As Boolean
    If y < 1900 Or y > 2999 Then Exit Function
    If m < 1 Or m > 12 Then Exit Function
    If dd < 1 Or dd > Day(DateSerial(y, m + 1, 0)) Then Exit Function
    d = DateSerial(y, m, dd)
    BuildDate = True
End Function

Private Function FixYear(ByVal y As Long) As Long
    If y < 100 Then
        FixYear = 2000 + y
    Else
        FixYear = y
    End If
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Private Function MonthFromName(ByVal s As String) As Long
    Dim names As Variant
    Dim i As Long
    names = Array("JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC")
    s = UCase$(Left$(Trim$(s), 3))
    For i = 0 To 11
        If s = names(i) Then
            MonthFromName = i + 1
            Exit Function
        End If
    Next i
End Function