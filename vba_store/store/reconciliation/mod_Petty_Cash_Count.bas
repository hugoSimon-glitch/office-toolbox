Attribute VB_Name = "mod_Petty_Cash_Count"
' @Title: 零用現金點算與補充計算
' @Covers: n300_vba_140
' @Summary: 輸入各面額數量同收據總額，計算差額、應補金額同簽核表。
' @Category: reconciliation
' @App: Excel
' @Macro: New_Petty_Cash_Count
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Makes a petty cash count sheet with Hong Kong notes and coins. Type
' the quantities, the fixed float and the receipts total in the yellow
' cells; the total, difference and top-up amount are formulas.
' Difference = cash + receipts - float. Top-up = float - cash counted.
'==============================================================

' ---- Settings ----
Private Const DENOMS As String = "1000,500,100,50,20,10,5,2,1,0.5,0.2,0.1"

Private Const MOD_NAME As String = "mod_Petty_Cash_Count"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub New_Petty_Cash_Count()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_New_Petty_Cash_Count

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

Private Sub Run_New_Petty_Cash_Count()
    Dim o As Worksheet, a As Variant, i As Long, r As Long, n As Long, nm As String
    nm = "Petty Cash " & Format$(Date, "yyyy-mm-dd")
    i = 1
    Do While HasSh(nm)
        i = i + 1
        nm = "Petty Cash " & Format$(Date, "yyyy-mm-dd") & " (" & i & ")"
    Loop
    Set o = NewSh(nm)
    a = Split(DENOMS, ",")
    n = UBound(a) + 1
    o.Range("A1").Value = "Petty cash count"
    o.Range("A1").Font.Size = 16
    o.Range("A1").Font.Bold = True
    o.Range("A2").Value = "Date"
    o.Range("B2").Value = Date
    o.Range("B2").NumberFormat = "yyyy-mm-dd"
    Head o, "Note / Coin,Quantity,Amount", 4
    For i = 1 To n
        o.Cells(i + 4, 1).Value = Val(a(i - 1))
        o.Cells(i + 4, 3).Formula = "=ROUND(A" & i + 4 & "*B" & i + 4 & ",2)"
    Next i
    r = n + 5
    o.Range("A5:A" & r - 1).NumberFormat = "$#,##0.0"
    With o.Range("B5:B" & r - 1)
        .Interior.Color = 13431551
        .Validation.Delete
        .Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlGreaterEqual, "0"
        .Validation.ErrorMessage = "Type a whole number."
    End With
    PutRow o, r, "Cash counted"
    o.Cells(r, 3).Formula = "=SUM(C5:C" & r - 1 & ")"
    PutRow o, r + 1, "Receipts not yet claimed"
    PutRow o, r + 2, "Fixed float"
    o.Range("C" & r + 1 & ":C" & r + 2).Interior.Color = 13431551
    PutRow o, r + 3, "Difference (+ over, - short)"
    o.Cells(r + 3, 3).Formula = "=ROUND(C" & r & "+C" & r + 1 & "-C" & r + 2 & ",2)"
    PutRow o, r + 4, "Amount to top up"
    o.Cells(r + 4, 3).Formula = "=MAX(0,ROUND(C" & r + 2 & "-C" & r & ",2))"
    With o.Cells(r + 3, 3).FormatConditions.Add(xlCellValue, xlNotEqual, "=0")
        .Interior.Color = 13551615
    End With
    o.Range("C5:C" & r + 4).NumberFormat = "#,##0.00;[Red]-#,##0.00;-"
    o.Range("A" & r & ":C" & r + 4).Font.Bold = True
    o.Range("A4:C" & r + 4).Borders.Color = 12566463
    PutRow o, r + 6, "Reason for difference:"
    PutRow o, r + 8, "Counted by:", "", "Witness:"
    PutRow o, r + 10, "Approved by:", "", "Date:"
    o.Columns(1).ColumnWidth = 30
    o.Range("B:C").ColumnWidth = 18
    Application.Goto o.Range("B5")
End Sub

' ---- Shared helpers ----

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
