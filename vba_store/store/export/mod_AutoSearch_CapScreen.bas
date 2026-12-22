Attribute VB_Name = "mod_AutoSearch_CapScreen"
' @Title: 自動搜尋並截圖匯出 PNG (支援單一 / 多關鍵字)
' @Category: export
' @Summary: 在目前工作表搜尋單一或多個關鍵字（用逗號分隔），逐個將標題列同符合結果列標黃高亮，批量截圖匯出成 PNG 存至 Screenshots 資料夾（方便做 Audit Evidence）。
' @Tags: Search, MultiKeyword, Screenshot, CapScreen, PNG, Audit Evidence, Export
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub AutoSearch_And_CapScreen()
    Dim wsSrc As Worksheet, wsTemp As Worksheet
    Dim rngSearch As Range, rngFound As Range, rngCap As Range
    Dim firstAddr As String
    Dim rawInput As String, normalized As String
    Dim kwList As Variant, kwItem As Variant
    Dim keyword As String, outFolder As String, outPath As String
    Dim lastCol As Long, nextRow As Long, c As Long
    Dim okCount As Long, missCount As Long
    Dim summaryMsg As String
    Dim chObj As ChartObject
    Dim dictRows As Object
    Dim rowKey As Variant
    Dim wb As Workbook
    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation, prevAlerts As Boolean

    Set wb = ActiveWorkbook
    Set wsSrc = ActiveSheet

    rawInput = Trim$(InputBox( _
        "請輸入要搜尋並截圖嘅關鍵字（可一次過輸入多個，用逗號 , 分隔）：" & vbCrLf & _
        "例子：INV-001, INV-005, ABC Ltd", _
        "自動搜尋並截圖（多關鍵字）", ""))
    If Len(rawInput) = 0 Then Exit Sub

    ' 統一全形逗號及分號為半形逗號
    normalized = Replace$(rawInput, "，", ",")
    normalized = Replace$(normalized, "；", ",")
    normalized = Replace$(normalized, ";", ",")
    kwList = Split(normalized, ",")

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    prevAlerts = Application.DisplayAlerts

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False

    Set rngSearch = wsSrc.UsedRange
    If rngSearch Is Nothing Then
        MsgBox "目前工作表係空白嘅。", vbExclamation, "自動搜尋並截圖"
        GoTo CleanExit
    End If

    lastCol = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column
    If lastCol < 1 Then lastCol = rngSearch.Columns.Count

    ' 準備輸出資料夾
    If Len(wb.Path) > 0 Then
        outFolder = wb.Path & "\Screenshots\"
    Else
        outFolder = Environ$("USERPROFILE") & "\Desktop\Excel_Screenshots\"
    End If
    EnsureFolderExists outFolder

    summaryMsg = ""
    okCount = 0
    missCount = 0

    For Each kwItem In kwList
        keyword = Trim$(CStr(kwItem))
        If Len(keyword) > 0 Then
            Set dictRows = CreateObject("Scripting.Dictionary")
            Set rngFound = rngSearch.Find(What:=keyword, LookIn:=xlValues, LookAt:=xlPart, _
                                          SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)

            If Not rngFound Is Nothing Then
                firstAddr = rngFound.Address
                Do
                    If rngFound.Row > 1 Then
                        If Not dictRows.Exists(rngFound.Row) Then
                            dictRows.Add rngFound.Row, True
                        End If
                    End If
                    Set rngFound = rngSearch.FindNext(rngFound)
                    If rngFound Is Nothing Then Exit Do
                Loop While rngFound.Address <> firstAddr
            End If

            If dictRows.Count = 0 Then
                missCount = missCount + 1
                summaryMsg = summaryMsg & "[-] " & keyword & "：搵唔到符合資料列" & vbCrLf
            Else
                ' 建立暫存工作表整理標題列 + 符合列
                Set wsTemp = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
                wsTemp.Name = "TMP_CAP_" & Format$(Now, "hhnnss")

                wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(1, lastCol)).Copy Destination:=wsTemp.Cells(1, 1)
                nextRow = 2

                For Each rowKey In dictRows.Keys
                    wsSrc.Range(wsSrc.Cells(CLng(rowKey), 1), wsSrc.Cells(CLng(rowKey), lastCol)).Copy _
                        Destination:=wsTemp.Cells(nextRow, 1)
                    For c = 1 To lastCol
                        If InStr(1, CStr(wsTemp.Cells(nextRow, c).Value & ""), keyword, vbTextCompare) > 0 Then
                            wsTemp.Cells(nextRow, c).Interior.Color = RGB(255, 242, 153)
                            wsTemp.Cells(nextRow, c).Font.Bold = True
                        End If
                    Next c
                    nextRow = nextRow + 1
                Next rowKey

                wsTemp.Columns.AutoFit
                Set rngCap = wsTemp.Range(wsTemp.Cells(1, 1), wsTemp.Cells(nextRow - 1, lastCol))

                outPath = outFolder & "Search_" & CleanFileName(keyword) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".png"

                rngCap.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
                Set chObj = wsTemp.ChartObjects.Add(Left:=0, Top:=0, Width:=rngCap.Width + 8, Height:=rngCap.Height + 8)
                chObj.Chart.Paste
                DoEvents
                chObj.Chart.Export Filename:=outPath, FilterName:="PNG"
                chObj.Delete
                Set chObj = Nothing

                wsTemp.Delete
                Set wsTemp = Nothing

                okCount = okCount + 1
                summaryMsg = summaryMsg & "[OK] " & keyword & "：截圖完成（" & dictRows.Count & " 列）" & vbCrLf
            End If
        End If
    Next kwItem

    MsgBox "批量搜尋並截圖完成！" & vbCrLf & _
           "成功匯出：" & okCount & " 張 | 無符合：" & missCount & " 個" & vbCrLf & _
           "儲存資料夾：" & outFolder & vbCrLf & vbCrLf & summaryMsg, _
           vbInformation, "自動搜尋並截圖（多關鍵字）"

CleanExit:
    On Error Resume Next
    If Not chObj Is Nothing Then chObj.Delete
    If Not wsTemp Is Nothing Then wsTemp.Delete
    Application.CutCopyMode = False
    Application.DisplayAlerts = prevAlerts
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "執行失敗 (Error " & Err.Number & ")：" & Err.Description, vbCritical, "自動搜尋並截圖"
    Resume CleanExit
End Sub

Private Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If
End Sub

Private Function CleanFileName(ByVal rawText As String) As String
    Dim badChars As Variant, ch As Variant
    Dim res As String
    res = Left$(Trim$(rawText), 30)
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|", " ")
    For Each ch In badChars
        res = Replace$(res, CStr(ch), "_")
    Next ch
    If Len(res) = 0 Then res = "result"
    CleanFileName = res
End Function
