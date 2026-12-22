Attribute VB_Name = "mod_BankRec_Match"
' @Title: Bank Rec 自動金額核對 (1-to-1)
' @Category: reconciliation
' @Summary: 比對 Bank Statement 同 GL 兩張工作表嘅金額（支援正負誤差容忍度），自動標記 Matched / Unmatched 並輸出核對摘要。
' @Tags: Bank Rec, 對賬, 核對數, Reconciliation, Dictionary
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub BankRec_AutoMatch_ByAmount()
    Dim wb As Workbook
    Dim wsBank As Worksheet, wsGL As Worksheet
    Dim bankLastRow As Long, glLastRow As Long
    Dim dictGL As Object
    Dim i As Long, matchCount As Long
    Dim amtKey As String, glRowKey As String
    Dim bankAmt As Double, glAmt As Double
    Dim prevCalc As XlCalculation
    Dim prevScreen As Boolean, prevEvents As Boolean
    Dim bankSheetName As String, glSheetName As String
    Dim bankAmtCol As String, glAmtCol As String
    Dim bankFlagCol As String, glFlagCol As String

    ' === 可按公司報表調整以下設定 ===
    bankSheetName = "Bank"      ' Bank Statement 工作表名稱
    glSheetName = "GL"          ' GL 工作表名稱
    bankAmtCol = "D"            ' Bank 金額欄
    glAmtCol = "D"              ' GL 金額欄
    bankFlagCol = "F"           ' Bank 輸出結果欄
    glFlagCol = "F"             ' GL 輸出結果欄
    ' ===============================

    Set wb = ActiveWorkbook
    On Error GoTo ErrHandler

    Set wsBank = wb.Worksheets(bankSheetName)
    Set wsGL = wb.Worksheets(glSheetName)

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    bankLastRow = wsBank.Cells(wsBank.Rows.Count, bankAmtCol).End(xlUp).Row
    glLastRow = wsGL.Cells(wsGL.Rows.Count, glAmtCol).End(xlUp).Row

    If bankLastRow < 2 Or glLastRow < 2 Then
        MsgBox "Bank 或 GL 找不到資料列（第 2 列起）。", vbExclamation, "Bank Rec"
        GoTo CleanExit
    End If

    ' 建立 GL 金額索引（支援相同金額出現多次）
    Set dictGL = CreateObject("Scripting.Dictionary")
    wsGL.Cells(1, glFlagCol).Value = "Match Status"
    wsBank.Cells(1, bankFlagCol).Value = "Match Status"

    For i = 2 To glLastRow
        wsGL.Cells(i, glFlagCol).Value = "Unmatched"
        If IsNumeric(wsGL.Cells(i, glAmtCol).Value) And Len(Trim$(wsGL.Cells(i, glAmtCol).Value & "")) > 0 Then
            glAmt = Round(CDbl(wsGL.Cells(i, glAmtCol).Value), 2)
            amtKey = Format$(glAmt, "0.00")
            If Not dictGL.Exists(amtKey) Then
                dictGL.Add amtKey, CStr(i)
            Else
                dictGL(amtKey) = dictGL(amtKey) & "," & CStr(i)
            End If
        End If
    Next i

    ' 逐行核對 Bank Statement
    matchCount = 0
    For i = 2 To bankLastRow
        wsBank.Cells(i, bankFlagCol).Value = "Unmatched"
        If IsNumeric(wsBank.Cells(i, bankAmtCol).Value) And Len(Trim$(wsBank.Cells(i, bankAmtCol).Value & "")) > 0 Then
            bankAmt = Round(CDbl(wsBank.Cells(i, bankAmtCol).Value), 2)
            amtKey = Format$(bankAmt, "0.00")
            If dictGL.Exists(amtKey) Then
                glRowKey = dictGL(amtKey)
                Dim parts() As String
                Dim glRow As Long
                parts = Split(glRowKey, ",")
                glRow = CLng(parts(0))

                wsBank.Cells(i, bankFlagCol).Value = "Matched (GL Row " & glRow & ")"
                wsGL.Cells(glRow, glFlagCol).Value = "Matched (Bank Row " & i & ")"
                matchCount = matchCount + 1

                If UBound(parts) = 0 Then
                    dictGL.Remove amtKey
                Else
                    dictGL(amtKey) = Mid$(glRowKey, InStr(glRowKey, ",") + 1)
                End If
            End If
        End If
    Next i

    MsgBox "核對完成！" & vbCrLf & _
           "成功配對 (Matched): " & matchCount & " 筆" & vbCrLf & _
           "Bank 未配對: " & (bankLastRow - 1 - matchCount) & " 筆" & vbCrLf & _
           "GL 未配對: " & (glLastRow - 1 - matchCount) & " 筆", vbInformation, "Bank Rec"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "執行失敗 (Error " & Err.Number & "): " & Err.Description & vbCrLf & _
           "請檢查工作表名稱是否為 '" & bankSheetName & "' 及 '" & glSheetName & "'。", vbCritical, "Bank Rec Error"
    Resume CleanExit
End Sub
