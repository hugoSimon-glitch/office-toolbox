Attribute VB_Name = "mod_Range_To_Word"
' @Title: Excel 表格一鍵貼入 Word 並自動排版
' @Category: closing
' @App: Word
' @Macro: Send_Selection_To_Word
' @Summary: 將選取 Range 匯入 Word 並套用統一欄寬與標題重複。
' @Covers: vba_wd_02
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Range_To_Word  (covers vba_wd_02)
' Send the selected Excel range to Word as a real (editable) Word
' table and format it in one go:
'   - pasted at the cursor of the Word document that is open, or into
'     a new document if Word has none open
'   - width = 100% of the page, first row repeats on every page (bold,
'     light grey), thin borders, font TABLE_FONT / TABLE_SIZE
'   - number cells (Excel numbers) right-aligned
'   - rows are not allowed to break across pages
' Word is driven by late binding - no reference needed.
'==============================================================

Private Const TABLE_FONT As String = "Arial"
Private Const TABLE_SIZE As Single = 9
Private Const wdAutoFitWindow As Long = 2
Private Const wdPreferredWidthPercent As Long = 2
Private Const wdAlignParagraphRight As Long = 2
Private Const wdLineStyleSingle As Long = 1

Public Sub Send_Selection_To_Word()
    Dim wdApp As Object
    Dim doc As Object
    Dim tbl As Object
    Dim rng As Range
    Dim r As Long
    Dim c As Long
    Dim nTablesBefore As Long

    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection
    If rng.Areas.Count > 1 Then
        MsgBox "Please select one block of cells.", vbExclamation, "mod_Range_To_Word"
        Exit Sub
    End If

    On Error Resume Next
    Set wdApp = GetObject(, "Word.Application")
    On Error GoTo ErrHandler
    If wdApp Is Nothing Then Set wdApp = CreateObject("Word.Application")
    wdApp.Visible = True
    If wdApp.Documents.Count = 0 Then
        Set doc = wdApp.Documents.Add
    Else
        Set doc = wdApp.ActiveDocument
    End If
    nTablesBefore = doc.Tables.Count

    rng.Copy
    wdApp.Selection.PasteExcelTable False, False, False
    Application.CutCopyMode = False

    If doc.Tables.Count = nTablesBefore Then
        MsgBox "Word did not receive a table (is the cursor inside another table?).", vbExclamation, "mod_Range_To_Word"
        Exit Sub
    End If
    ' the new table is the last one that ends before the cursor
    Set tbl = NewestTableBefore(doc, wdApp.Selection.Start)
    If tbl Is Nothing Then Set tbl = doc.Tables(doc.Tables.Count)

    With tbl
        .PreferredWidthType = wdPreferredWidthPercent
        .PreferredWidth = 100
        .AutoFitBehavior wdAutoFitWindow
        .Range.Font.Name = TABLE_FONT
        .Range.Font.Size = TABLE_SIZE
        .Borders.Enable = True
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
        .Rows.AllowBreakAcrossPages = False
        .Rows(1).HeadingFormat = True
        .Rows(1).Range.Font.Bold = True
        .Rows(1).Shading.BackgroundPatternColor = RGB(217, 217, 217)
    End With

    ' right-align cells that are numbers in Excel
    If tbl.Rows.Count = rng.Rows.Count And tbl.Columns.Count = rng.Columns.Count Then
        For r = 2 To rng.Rows.Count
            For c = 1 To rng.Columns.Count
                If IsNumeric(rng.Cells(r, c).Value) And Not IsEmpty(rng.Cells(r, c).Value) _
                   And VarType(rng.Cells(r, c).Value) <> vbString Then
                    tbl.Cell(r, c).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
                End If
            Next c
        Next r
    End If

    wdApp.Activate
    Exit Sub

ErrHandler:
    Application.CutCopyMode = False
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Range_To_Word"
End Sub

Private Function NewestTableBefore(ByVal doc As Object, ByVal pos As Long) As Object
    Dim t As Object
    Dim bestEnd As Long
    bestEnd = -1
    For Each t In doc.Tables
        If t.Range.End <= pos + 1 And t.Range.End > bestEnd Then
            bestEnd = t.Range.End
            Set NewestTableBefore = t
        End If
    Next t
End Function