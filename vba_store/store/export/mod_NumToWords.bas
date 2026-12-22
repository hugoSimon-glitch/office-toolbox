Attribute VB_Name = "mod_NumToWords"
' @Title: 支票/收據金額轉英文大寫函式 (UDF)
' @Covers: vba2_acc_12
' @Summary: 自訂 Excel 公式 `=NumToWords(A1)` 即時轉出正式英文金額。
' @Category: export
' @App: Excel
' @Macro: NumToWords / Write_Words_Next_To_Selection
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Worksheet function:
'   =NumToWords(A1)                -> HONG KONG DOLLARS ONE THOUSAND
'                                     TWO HUNDRED AND THIRTY-FOUR AND
'                                     CENTS FIFTY-SIX ONLY
'   =NumToWords(A1, "US DOLLARS")  -> other currency wording
'   =NumToWords(A1, "", FALSE)     -> words only, no currency / ONLY
' Amounts are rounded to 2 decimals (half away from zero) first.
' Negative amounts start with MINUS. Text or blank gives "".
' Macro Write_Words_Next_To_Selection writes the words (as values,
' not formulas) into the column to the right of the selected cells.
'==============================================================

' ---- Settings ----
Private Const DEFAULT_CCY As String = "HONG KONG DOLLARS"

Public Function NumToWords(ByVal amount As Variant, Optional ByVal currencyName As String = DEFAULT_CCY, _
                           Optional ByVal withOnly As Boolean = True) As String
    Dim v As Double, dollars As Double, cents As Long
    Dim s As String
    Dim neg As Boolean
    If IsError(amount) Then Exit Function
    If IsEmpty(amount) Or Not IsNumeric(amount) Then Exit Function
    v = CDbl(amount)
    neg = (v < 0)
    v = Abs(v)
    v = Int(v * 100 + 0.5 + 0.0000001) / 100
    dollars = Int(v)
    cents = CLng((v - dollars) * 100 + 0.0000001)
    s = IntWords(dollars)
    If Len(currencyName) > 0 Then s = currencyName & " " & s
    If cents > 0 Then s = s & " AND CENTS " & IntWords(CDbl(cents))
    If withOnly Then s = s & " ONLY"
    If neg Then s = "MINUS " & s
    NumToWords = s
End Function

Public Sub Write_Words_Next_To_Selection()
    Dim prevScreen As Boolean
    Dim c As Range
    Dim n As Long
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Application.ScreenUpdating = False
    For Each c In Selection.Cells
        If IsNumeric(c.Value) And Not IsEmpty(c.Value) Then
            c.Offset(0, 1).Value = NumToWords(c.Value)
            n = n + 1
        End If
    Next c
    MsgBox n & " amount(s) written in words.", vbInformation, "mod_NumToWords"
CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_NumToWords"
    Resume CleanExit
End Sub

Private Function IntWords(ByVal n As Double) As String
    Dim parts As String
    Dim scaleV As Variant, scaleN As Variant
    Dim i As Long
    Dim chunk As Long
    If n = 0 Then
        IntWords = "ZERO"
        Exit Function
    End If
    scaleV = Array(1000000000000#, 1000000000#, 1000000#, 1000#)
    scaleN = Array("TRILLION", "BILLION", "MILLION", "THOUSAND")
    For i = 0 To 3
        If n >= scaleV(i) Then
            chunk = Int(n / scaleV(i))
            parts = parts & Below1000(chunk) & " " & scaleN(i) & " "
            n = n - chunk * scaleV(i)
        End If
    Next i
    If n > 0 Then
        If Len(parts) > 0 And n < 100 Then parts = parts & "AND "
        parts = parts & Below1000(CLng(n))
    End If
    IntWords = Trim$(parts)
End Function

Private Function Below1000(ByVal n As Long) As String
    Dim ones As Variant, tens As Variant
    Dim s As String
    ones = Array("", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE", "TEN", "ELEVEN", _
                 "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN", "SEVENTEEN", "EIGHTEEN", "NINETEEN")
    tens = Array("", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY")
    If n >= 100 Then
        s = ones(n \ 100) & " HUNDRED"
        n = n Mod 100
        If n > 0 Then s = s & " AND "
    End If
    If n >= 20 Then
        s = s & tens(n \ 10)
        If n Mod 10 > 0 Then s = s & "-" & ones(n Mod 10)
    ElseIf n > 0 Then
        s = s & ones(n)
    End If
    Below1000 = Trim$(s)
End Function