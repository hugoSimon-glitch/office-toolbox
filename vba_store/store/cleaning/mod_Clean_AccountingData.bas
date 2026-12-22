Attribute VB_Name = "mod_Clean_AccountingData"
' @Title: 會計資料一鍵清理 (空格 / 文字數字 / 負號尾)
' @Category: cleaning
' @Summary: 清理選取範圍內嘅多餘空格、不可見字元 (Chr(160))，並將文字格式數字及尾置負號 (如 123.45-) 轉換成真正數值。
' @Tags: Cleaning, Trim, 資料清理, ERP, TextToNumber
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Clean_Selected_Range()
    Dim rng As Range
    Dim arr As Variant
    Dim r As Long, c As Long
    Dim s As String
    Dim numCount As Long, trimCount As Long
    Dim prevScreen As Boolean, prevCalc As XlCalculation

    If TypeName(Selection) <> "Range" Then
        MsgBox "請先選取要清理嘅儲存格範圍。", vbExclamation, "資料清理"
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Exit Sub

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    If rng.Cells.CountLarge = 1 Then
        s = CleanText(rng.Value & "")
        If rng.Value & "" <> s Then trimCount = 1
        If TryParseAccountingNumber(s, rng) Then numCount = 1 Else rng.Value = s
    Else
        arr = rng.Value
        For r = 1 To UBound(arr, 1)
            For c = 1 To UBound(arr, 2)
                If Not IsError(arr(r, c)) And Not IsEmpty(arr(r, c)) Then
                    If VarType(arr(r, c)) = vbString Then
                        s = CleanText(CStr(arr(r, c)))
                        If s <> CStr(arr(r, c)) Then trimCount = trimCount + 1

                        ' 處理尾置負號 (e.g. 1,234.56-)
                        If Len(s) > 1 And Right$(s, 1) = "-" Then
                            Dim negBody As String
                            negBody = Replace$(Left$(s, Len(s) - 1), ",", "")
                            If IsNumeric(negBody) Then
                                arr(r, c) = -CDbl(negBody)
                                numCount = numCount + 1
                            Else
                                arr(r, c) = s
                            End If
                        ' 處理括號負數 (e.g. (1,234.56))
                        ElseIf Len(s) > 2 And Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
                            Dim parenBody As String
                            parenBody = Replace$(Mid$(s, 2, Len(s) - 2), ",", "")
                            If IsNumeric(parenBody) Then
                                arr(r, c) = -CDbl(parenBody)
                                numCount = numCount + 1
                            Else
                                arr(r, c) = s
                            End If
                        Else
                            Dim plainBody As String
                            plainBody = Replace$(s, ",", "")
                            If Len(plainBody) > 0 And IsNumeric(plainBody) Then
                                ' 避免將前導零編碼（如 00123）誤轉數字
                                If Not (Len(plainBody) > 1 And Left$(plainBody, 1) = "0" And Mid$(plainBody, 2, 1) <> ".") Then
                                    arr(r, c) = CDbl(plainBody)
                                    numCount = numCount + 1
                                Else
                                    arr(r, c) = s
                                End If
                            Else
                                arr(r, c) = s
                            End If
                        End If
                    End If
                End If
            Next c
        Next r
        rng.Value = arr
    End If

    MsgBox "清理完成！" & vbCrLf & _
           "修復空格/隱形字元: " & trimCount & " 格" & vbCrLf & _
           "文字轉真正數字: " & numCount & " 格", vbInformation, "資料清理"

CleanExit:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "清理失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "資料清理錯誤"
    Resume CleanExit
End Sub

Private Function CleanText(ByVal raw As String) As String
    raw = Replace$(raw, Chr$(160), " ")
    raw = Application.WorksheetFunction.Clean(raw)
    CleanText = Trim$(raw)
End Function

Private Function TryParseAccountingNumber(ByVal s As String, ByVal targetCell As Range) As Boolean
    Dim body As String
    If Len(s) > 1 And Right$(s, 1) = "-" Then
        body = Replace$(Left$(s, Len(s) - 1), ",", "")
        If IsNumeric(body) Then
            targetCell.Value = -CDbl(body)
            TryParseAccountingNumber = True
        End If
    ElseIf Len(s) > 0 And IsNumeric(Replace$(s, ",", "")) Then
        body = Replace$(s, ",", "")
        If Not (Len(body) > 1 And Left$(body, 1) = "0" And Mid$(body, 2, 1) <> ".") Then
            targetCell.Value = CDbl(body)
            TryParseAccountingNumber = True
        End If
    End If
End Function
