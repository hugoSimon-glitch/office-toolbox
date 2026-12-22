Attribute VB_Name = "mod_Merge_Workbooks"
' @Title: 批量合併資料夾內多個 Excel 檔案
' @Category: files
' @Summary: 彈出資料夾選擇視窗，將入面所有 .xlsx / .xls / .xlsm 嘅第一張工作表合併去新工作表，並自動加上來源檔名欄位。
' @Tags: Merge, 合併, Consolidation, Multi-file, Folder
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Merge_All_Workbooks_In_Folder()
    Dim fd As FileDialog
    Dim folderPath As String, fileName As String
    Dim wbDest As Workbook, wbSrc As Workbook
    Dim wsDest As Worksheet, wsSrc As Worksheet
    Dim nextRow As Long, srcLastRow As Long, srcLastCol As Long
    Dim fileCount As Long
    Dim headerCopied As Boolean
    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "請選擇要合併嘅 Excel 資料夾"
    If fd.Show <> -1 Then Exit Sub

    folderPath = fd.SelectedItems(1)
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrHandler
    Set wbDest = ActiveWorkbook
    Set wsDest = wbDest.Worksheets.Add(After:=wbDest.Worksheets(wbDest.Worksheets.Count))
    wsDest.Name = "Merged_" & Format$(Now, "yyyymmdd_hhnn")

    nextRow = 1
    fileCount = 0
    headerCopied = False

    fileName = Dir(folderPath & "*.xls*")
    Do While Len(fileName) > 0
        ' 跳過暫存檔同自己
        If Left$(fileName, 2) <> "~$" And (folderPath & fileName) <> wbDest.FullName Then
            Set wbSrc = Workbooks.Open(Filename:=folderPath & fileName, ReadOnly:=True, UpdateLinks:=0)
            Set wsSrc = wbSrc.Worksheets(1)

            If Application.WorksheetFunction.CountA(wsSrc.Cells) > 0 Then
                srcLastRow = wsSrc.Cells.Find("*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
                srcLastCol = wsSrc.Cells.Find("*", LookIn:=xlValues, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column

                If Not headerCopied Then
                    wsDest.Cells(1, 1).Value = "Source File"
                    wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(1, srcLastCol)).Copy Destination:=wsDest.Cells(1, 2)
                    headerCopied = True
                    nextRow = 2
                End If

                If srcLastRow >= 2 Then
                    wsSrc.Range(wsSrc.Cells(2, 1), wsSrc.Cells(srcLastRow, srcLastCol)).Copy Destination:=wsDest.Cells(nextRow, 2)
                    wsDest.Range(wsDest.Cells(nextRow, 1), wsDest.Cells(nextRow + srcLastRow - 2, 1)).Value = fileName
                    nextRow = nextRow + srcLastRow - 1
                End If
                fileCount = fileCount + 1
            End If

            wbSrc.Close SaveChanges:=False
        End If
        fileName = Dir
    Loop

    wsDest.Columns.AutoFit
    MsgBox "合併完成！共合併 " & fileCount & " 個檔案，總計 " & (nextRow - 2) & " 筆資料。", vbInformation, "Merge Workbooks"

CleanExit:
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "合併失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "Merge Error"
    Resume CleanExit
End Sub
