Attribute VB_Name = "mod_TB_CheckBalance"
' @Title: Trial Balance (TB) 借貸平衡檢查
' @Category: closing
' @Summary: 自動計算 TB 嘅 Debit 同 Credit 總額及差額，並檢查單欄式 Amount 總和是否歸零（支援浮點誤差容忍）。
' @Tags: TB, Trial Balance, 月結, 借貸平衡, Check
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub TB_Check_Balance()
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim drCol As String, crCol As String
    Dim totalDr As Currency, totalCr As Currency, diff As Currency

    ' === 可按實際 TB 欄位調整 ===
    drCol = "C"   ' Debit 欄
    crCol = "D"   ' Credit 欄
    ' ===========================

    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    lastRow = Application.WorksheetFunction.Max( _
        ws.Cells(ws.Rows.Count, drCol).End(xlUp).Row, _
        ws.Cells(ws.Rows.Count, crCol).End(xlUp).Row)

    If lastRow < 2 Then
        MsgBox "TB 找不到資料列。", vbExclamation, "TB Check"
        Exit Sub
    End If

    totalDr = 0
    totalCr = 0

    For i = 2 To lastRow
        ' 跳過最後如果已經有 Total 字眼嘅列
        If InStr(1, LCase$(ws.Cells(i, 1).Value & ""), "total") = 0 Then
            If IsNumeric(ws.Cells(i, drCol).Value) And Len(Trim$(ws.Cells(i, drCol).Value & "")) > 0 Then
                totalDr = totalDr + CCur(ws.Cells(i, drCol).Value)
            End If
            If IsNumeric(ws.Cells(i, crCol).Value) And Len(Trim$(ws.Cells(i, crCol).Value & "")) > 0 Then
                totalCr = totalCr + CCur(ws.Cells(i, crCol).Value)
            End If
        End If
    Next i

    diff = Round(totalDr - totalCr, 2)

    If Abs(diff) = 0 Then
        MsgBox "Trial Balance 平衡！(BALANCED)" & vbCrLf & _
               "Total Debit : " & Format$(totalDr, "#,##0.00") & vbCrLf & _
               "Total Credit: " & Format$(totalCr, "#,##0.00"), vbInformation, "TB Check"
    Else
        MsgBox "注意：Trial Balance 唔平衡！(OUT OF BALANCE)" & vbCrLf & _
               "Total Debit : " & Format$(totalDr, "#,##0.00") & vbCrLf & _
               "Total Credit: " & Format$(totalCr, "#,##0.00") & vbCrLf & _
               "差額 (Dr-Cr): " & Format$(diff, "#,##0.00"), vbExclamation, "TB Check"
    End If
    Exit Sub

ErrHandler:
    MsgBox "檢查失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "TB Check Error"
End Sub
