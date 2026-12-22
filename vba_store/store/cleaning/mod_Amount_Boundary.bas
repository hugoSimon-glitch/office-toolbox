Attribute VB_Name = "mod_Amount_Boundary"
' @Title: 金額邊界測試值快速填入
' @Covers: n300_vba_023
' @Summary: 按上限產生零、一仙、剛好、超出一仙同負數測試值，並列預期可接受或拒絕。
' @Category: cleaning
' @App: Excel
' @Macro: Fill_Boundary_Values
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Asks for the approval or entry limit and lists the amounts worth
' testing around it: negative, zero, smallest unit, just under, exactly
' at, just over and far over, with the result you should expect.
' Change ZERO_OK to 1 if the system should accept zero.
'==============================================================

' ---- Settings ----
Private Const UNIT As Double = 0.01
Private Const ZERO_OK As Long = 0

Private Const MOD_NAME As String = "mod_Amount_Boundary"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Fill_Boundary_Values()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Fill_Boundary_Values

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

Private Sub Run_Fill_Boundary_Values()
    Dim ws As Worksheet, s As String, lim As Double, z As Variant, i As Long, v As Double, k As Long
    s = Ask("Limit amount:", "10000")
    If Not IsNumeric(s) Then Fail "Please type a number."
    lim = CDbl(s)
    If lim <= UNIT Then Fail "The limit must be more than " & UNIT & "."
    Set ws = NewSh("Boundary Values")
    Head ws, "No.,Test,Amount,Expected,Actual,Result"
    z = Array("Negative", -UNIT, "Zero", 0, "Smallest amount", UNIT, "Just under the limit", lim - UNIT, "Exactly the limit", lim, "Just over the limit", lim + UNIT, "Far over the limit", lim * 10)
    For i = 0 To UBound(z) Step 2
        v = Round(z(i + 1), 6)
        k = i \ 2 + 1
        PutRow ws, k + 1, k, z(i), v, IIf(v < 0 Or v > lim Or (v = 0 And ZERO_OK = 0), "Reject", "Accept")
    Next i
    ws.Columns(3).NumberFormat = "#,##0.00##"
    Drop ws.Range("F2:F8"), "Pass,Fail"
    ws.Columns.AutoFit
    Say "7 test amounts are on sheet """ & ws.Name & """."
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

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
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

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
