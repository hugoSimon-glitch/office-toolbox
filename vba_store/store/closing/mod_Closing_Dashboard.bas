Attribute VB_Name = "mod_Closing_Dashboard"
' @Title: 月結 Checklist 同進度儀表板
' @Category: closing
' @App: Excel
' @Macro: Update_Closing_Dashboard
' @Summary: 自動掃描各部門月結工作表是否已填齊及 Balance，更新總表狀態燈號（Done / Pending / Variance）。
' @Covers: sug-003, vba_acc_17
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Closing_Dashboard  (covers sug-003, vba_acc_17)
' Month-end closing checklist with traffic-light status.
'
' Sheet "Summary" (you prepare columns A:B, from row 2):
'   col A = Worksheet name to check (e.g. "Sales", "HR", "Bank")
'   col B = Address of the check cell on that sheet (e.g. "H50").
'           The check cell should hold a difference that must be 0.
' The macro writes:
'   col C = Check value (rounded to 2 dp)
'   col D = Status: Done (|diff| <= TOLERANCE), Variance, Pending
'           (check cell blank), Missing (sheet / address not found)
'   col E = Last checked time
'   Cell H1 = "Completion %", H2 = Done / total
' Colours: Done = green, Variance = red, Pending = amber, Missing = grey.
'==============================================================

Private Const SH_SUMMARY As String = "Summary"
Private Const FIRST_ROW As Long = 2
Private Const TOLERANCE As Double = 0.005
Private Const CLR_GREEN As Long = 13561798    ' RGB(198,239,206)
Private Const CLR_RED As Long = 13551615      ' RGB(255,199,206)
Private Const CLR_AMBER As Long = 10284031    ' RGB(255,235,156)
Private Const CLR_GREY As Long = 14277081     ' RGB(217,217,217)

Public Sub Update_Closing_Dashboard()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim wsSum As Worksheet
    Dim wsChk As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim shName As String
    Dim addr As String
    Dim v As Variant
    Dim status As String
    Dim clr As Long
    Dim nTotal As Long
    Dim nDone As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculate     ' make sure check cells are up to date

    Set wb = ActiveWorkbook
    Set wsSum = wb.Worksheets(SH_SUMMARY)
    lastRow = wsSum.Cells(wsSum.Rows.Count, 1).End(xlUp).Row

    wsSum.Range("A1:E1").Value = Array("Sheet", "Check Cell", "Check Value", "Status", "Last Checked")
    wsSum.Range("A1:E1").Font.Bold = True

    For r = FIRST_ROW To lastRow
        shName = Trim$(CStr(wsSum.Cells(r, 1).Value))
        addr = Trim$(CStr(wsSum.Cells(r, 2).Value))
        If Len(shName) > 0 Then
            nTotal = nTotal + 1
            wsSum.Cells(r, 3).ClearContents
            Set wsChk = Nothing
            On Error Resume Next
            Set wsChk = wb.Worksheets(shName)
            If Not wsChk Is Nothing Then v = wsChk.Range(addr).Value
            If Err.Number <> 0 Then Set wsChk = Nothing
            Err.Clear
            On Error GoTo ErrHandler

            If wsChk Is Nothing Then
                status = "Missing"
                clr = CLR_GREY
            ElseIf IsError(v) Then
                status = "Variance"
                clr = CLR_RED
                wsSum.Cells(r, 3).Value = "#ERR"
            ElseIf IsEmpty(v) Or Len(Trim$(CStr(v))) = 0 Then
                status = "Pending"
                clr = CLR_AMBER
            ElseIf Not IsNumeric(v) Then
                status = "Pending"
                clr = CLR_AMBER
                wsSum.Cells(r, 3).Value = v
            Else
                wsSum.Cells(r, 3).Value = Round(CDbl(v), 2)
                If Abs(CDbl(v)) <= TOLERANCE Then
                    status = "Done"
                    clr = CLR_GREEN
                    nDone = nDone + 1
                Else
                    status = "Variance"
                    clr = CLR_RED
                End If
            End If

            wsSum.Cells(r, 4).Value = status
            wsSum.Cells(r, 4).Interior.Color = clr
            wsSum.Cells(r, 5).Value = Now
        End If
    Next r

    wsSum.Columns(3).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsSum.Columns(5).NumberFormat = "yyyy-mm-dd hh:mm"
    wsSum.Range("H1").Value = "Completion %"
    wsSum.Range("H1").Font.Bold = True
    If nTotal > 0 Then
        wsSum.Range("H2").Value = nDone / nTotal
    Else
        wsSum.Range("H2").Value = 0
    End If
    wsSum.Range("H2").NumberFormat = "0%"
    If nTotal > 0 And nDone = nTotal Then
        wsSum.Range("H2").Interior.Color = CLR_GREEN
    Else
        wsSum.Range("H2").Interior.Color = CLR_AMBER
    End If
    wsSum.Columns("A:H").AutoFit

    MsgBox "Dashboard updated: " & nDone & " of " & nTotal & " done.", vbInformation, "mod_Closing_Dashboard"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Closing_Dashboard"
    Resume CleanExit
End Sub