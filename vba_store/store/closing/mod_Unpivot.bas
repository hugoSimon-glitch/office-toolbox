Attribute VB_Name = "mod_Unpivot"
' @Title: 將多欄交叉表還原成標準清單 (Unpivot)
' @Covers: vba2_xl_15
' @Summary: 將 Jan-Dec 12 欄橫表快速轉換成「月份 / 金額」直表。
' @Category: closing
' @App: Excel
' @Macro: Unpivot_Selection
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Select the whole cross-tab INCLUDING its header row, e.g.
'   Account | Dept | Jan | Feb | ... | Dec
' and run. You are asked how many columns on the left are labels
' (here 2). Output sheet "Unpivot":
'   Account | Dept | Month | Amount
' one row per label row per month. Blank amounts are skipped
' unless KEEP_BLANKS = True. Header names of the month columns are
' kept as text exactly as shown (Jan, 2026-01, Q1 ...).
'==============================================================

' ---- Settings ----
Private Const SH_OUT As String = "Unpivot"
Private Const KEEP_BLANKS As Boolean = False
Private Const PERIOD_NAME As String = "Period"
Private Const VALUE_NAME As String = "Amount"

Public Sub Unpivot_Selection()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim src As Range
    Dim data As Variant, hdr() As String
    Dim nLab As Variant
    Dim nR As Long, nC As Long, i As Long, j As Long, k As Long, outN As Long
    Dim outArr() As Variant
    Dim wsOut As Worksheet

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Set src = Selection.Areas(1)
    If src.Rows.Count < 2 Or src.Columns.Count < 2 Then
        MsgBox "Select the cross-tab including its header row.", vbExclamation, "mod_Unpivot"
        GoTo CleanExit
    End If
    nLab = Application.InputBox("How many label columns on the left?", "mod_Unpivot", 1, Type:=1)
    If VarType(nLab) = vbBoolean Then GoTo CleanExit
    If nLab < 1 Or nLab >= src.Columns.Count Then
        MsgBox "Label columns must be between 1 and " & src.Columns.Count - 1 & ".", vbExclamation, "mod_Unpivot"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = src.Value
    nR = UBound(data, 1)
    nC = UBound(data, 2)
    ReDim hdr(1 To nC)
    For j = 1 To nC
        hdr(j) = src.Cells(1, j).Text
    Next j
    ReDim outArr(1 To (nR - 1) * (nC - nLab) + 1, 1 To nLab + 2)
    For j = 1 To nLab
        outArr(1, j) = hdr(j)
    Next j
    outArr(1, nLab + 1) = PERIOD_NAME
    outArr(1, nLab + 2) = VALUE_NAME
    outN = 1
    For i = 2 To nR
        For j = nLab + 1 To nC
            If KEEP_BLANKS Or Not (IsEmpty(data(i, j)) Or Len(Trim$(CStr(data(i, j)))) = 0) Then
                outN = outN + 1
                For k = 1 To nLab
                    outArr(outN, k) = data(i, k)
                Next k
                outArr(outN, nLab + 1) = "'" & hdr(j)
                outArr(outN, nLab + 2) = data(i, j)
            End If
        Next j
    Next i

    On Error Resume Next
    Set wsOut = ActiveWorkbook.Worksheets(SH_OUT)
    On Error GoTo ErrHandler
    If wsOut Is Nothing Then
        Set wsOut = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    wsOut.Range("A1").Resize(outN, nLab + 2).Value = outArr
    wsOut.Rows(1).Font.Bold = True
    wsOut.Columns(nLab + 2).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsOut.Columns.AutoFit
    wsOut.Activate
    MsgBox (outN - 1) & " row(s) written to '" & SH_OUT & "'.", vbInformation, "mod_Unpivot"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Unpivot"
    Resume CleanExit
End Sub