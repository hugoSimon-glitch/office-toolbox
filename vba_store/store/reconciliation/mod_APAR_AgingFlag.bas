Attribute VB_Name = "mod_APAR_AgingFlag"
' @Title: AP / AR 賬齡自動分組 (Aging Bucket)
' @Category: reconciliation
' @Summary: 根據 Cutoff Date 同 Invoice Date / Due Date 自動計算逾期日數，並填寫 0-30 / 31-60 / 61-90 / 90+ 賬齡區間。
' @Tags: AP, AR, Aging, 賬齡, 對賬
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub APAR_Calculate_Aging()
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim dateCol As String, daysCol As String, bucketCol As String
    Dim cutoffInput As String
    Dim cutoffDate As Date, invDate As Date
    Dim ageDays As Long
    Dim prevScreen As Boolean, prevCalc As XlCalculation

    ' === 可按需要修改欄位 ===
    dateCol = "C"       ' Invoice Date / Due Date 欄
    daysCol = "F"       ' 輸出：逾期日數欄
    bucketCol = "G"     ' 輸出：賬齡區間欄
    ' =======================

    cutoffInput = InputBox("請輸入結算日期 (Cutoff Date, 格式 YYYY-MM-DD)：", "AP/AR 賬齡分析", Format$(Date, "yyyy-mm-dd"))
    If Len(Trim$(cutoffInput)) = 0 Then Exit Sub
    If Not IsDate(cutoffInput) Then
        MsgBox "日期格式唔正確，請用 YYYY-MM-DD。", vbExclamation, "AP/AR Aging"
        Exit Sub
    End If
    cutoffDate = CDate(cutoffInput)

    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, dateCol).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "找不到資料列。", vbExclamation, "AP/AR Aging"
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ws.Cells(1, daysCol).Value = "Days Outstanding"
    ws.Cells(1, bucketCol).Value = "Aging Bucket"

    For i = 2 To lastRow
        If IsDate(ws.Cells(i, dateCol).Value) Then
            invDate = CDate(ws.Cells(i, dateCol).Value)
            ageDays = DateDiff("d", invDate, cutoffDate)
            ws.Cells(i, daysCol).Value = ageDays

            Select Case ageDays
                Case Is <= 0
                    ws.Cells(i, bucketCol).Value = "Current / Not Due"
                Case 1 To 30
                    ws.Cells(i, bucketCol).Value = "1-30 Days"
                Case 31 To 60
                    ws.Cells(i, bucketCol).Value = "31-60 Days"
                Case 61 To 90
                    ws.Cells(i, bucketCol).Value = "61-90 Days"
                Case Else
                    ws.Cells(i, bucketCol).Value = "90+ Days"
            End Select
        Else
            ws.Cells(i, daysCol).Value = ""
            ws.Cells(i, bucketCol).Value = "Invalid Date"
        End If
    Next i

    ws.Columns(daysCol & ":" & bucketCol).AutoFit
    MsgBox "賬齡計算完成！共處理 " & (lastRow - 1) & " 筆（Cutoff: " & Format$(cutoffDate, "yyyy-mm-dd") & "）。", vbInformation, "AP/AR Aging"

CleanExit:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "執行失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "AP/AR Aging Error"
    Resume CleanExit
End Sub
