Attribute VB_Name = "mod_Minutes_To_Word"
' @Title: Excel 產生會議紀錄並直接轉 Word PDF
' @Category: closing
' @App: Excel
' @Macro: Minutes_To_Word_PDF
' @Summary: 將結構化議程表格直接寫入 Word 並匯出 PDF。
' @Covers: vba_wd_09
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Minutes_To_Word  (covers vba_wd_09)
' Turn a structured agenda / minutes sheet into a Word document and a
' PDF in one click.
'   Sheet "Minutes":
'     B1 = Meeting title     B2 = Date     B3 = Venue
'     B4 = Attendees         B5 = Prepared by (optional)
'     Row 7 = headers, rows 8+ = items:
'       A = No.  B = Agenda item  C = Discussion / decision
'       D = Action  E = Owner  F = Due date
'   Output (same folder as this workbook, or Documents if unsaved):
'     Minutes_<yyyymmdd>_<title>.docx and .pdf
'   The Word file has a heading block, a minutes table and a separate
'   "Action items" table (rows where column D is filled).
'==============================================================

Private Const SH_MIN As String = "Minutes"
Private Const FIRST_ITEM_ROW As Long = 8
Private Const wdFormatXMLDocument As Long = 12
Private Const wdExportFormatPDF As Long = 17
Private Const wdCollapseEnd As Long = 0
Private Const wdAutoFitWindow As Long = 2

Public Sub Minutes_To_Word_PDF()
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim wdApp As Object
    Dim doc As Object
    Dim rng As Object
    Dim tbl As Object
    Dim startedWord As Boolean
    Dim lastRow As Long
    Dim r As Long
    Dim nItems As Long
    Dim nAct As Long
    Dim i As Long
    Dim title As String
    Dim folder As String
    Dim fBase As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    Set ws = ThisWorkbook.Worksheets(SH_MIN)
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lastRow < FIRST_ITEM_ROW Then
        MsgBox "No agenda items from row " & FIRST_ITEM_ROW & ".", vbExclamation, "mod_Minutes_To_Word"
        Exit Sub
    End If
    nItems = lastRow - FIRST_ITEM_ROW + 1
    For r = FIRST_ITEM_ROW To lastRow
        If Len(Trim$(ShownText(ws.Cells(r, 4)))) > 0 Then nAct = nAct + 1
    Next r

    title = ShownText(ws.Range("B1"))
    If Len(title) = 0 Then title = "Meeting"
    folder = ThisWorkbook.Path
    If Len(folder) = 0 Then folder = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    fBase = folder & Application.PathSeparator & "Minutes_" & Format(DateOrToday(ws.Range("B2").Value), "yyyymmdd") & "_" & SafeFileName(title)

    Application.ScreenUpdating = False
    On Error Resume Next
    Set wdApp = GetObject(, "Word.Application")
    On Error GoTo ErrHandler
    If wdApp Is Nothing Then
        Set wdApp = CreateObject("Word.Application")
        startedWord = True
    End If

    Set doc = wdApp.Documents.Add
    Set rng = doc.Content
    rng.Text = title
    rng.Style = doc.Styles(-2)             ' wdStyleHeading1
    rng.InsertParagraphAfter
    AddLine doc, "Date: " & ShownText(ws.Range("B2"))
    AddLine doc, "Venue: " & ShownText(ws.Range("B3"))
    AddLine doc, "Attendees: " & ShownText(ws.Range("B4"))
    If Len(ShownText(ws.Range("B5"))) > 0 Then AddLine doc, "Prepared by: " & ShownText(ws.Range("B5"))
    AddLine doc, ""

    ' Minutes table
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    Set tbl = doc.Tables.Add(rng, nItems + 1, 3)
    tbl.Cell(1, 1).Range.Text = "No."
    tbl.Cell(1, 2).Range.Text = "Agenda item"
    tbl.Cell(1, 3).Range.Text = "Discussion / decision"
    i = 1
    For r = FIRST_ITEM_ROW To lastRow
        i = i + 1
        tbl.Cell(i, 1).Range.Text = ShownText(ws.Cells(r, 1))
        tbl.Cell(i, 2).Range.Text = ShownText(ws.Cells(r, 2))
        tbl.Cell(i, 3).Range.Text = ShownText(ws.Cells(r, 3))
    Next r
    FormatTable tbl

    ' Action items table
    If nAct > 0 Then
        AddLine doc, ""
        AddLine doc, "Action items"
        doc.Paragraphs(doc.Paragraphs.Count - 1).Range.Style = doc.Styles(-3)   ' wdStyleHeading2
        Set rng = doc.Content
        rng.Collapse wdCollapseEnd
        Set tbl = doc.Tables.Add(rng, nAct + 1, 4)
        tbl.Cell(1, 1).Range.Text = "No."
        tbl.Cell(1, 2).Range.Text = "Action"
        tbl.Cell(1, 3).Range.Text = "Owner"
        tbl.Cell(1, 4).Range.Text = "Due"
        i = 1
        For r = FIRST_ITEM_ROW To lastRow
            If Len(Trim$(ShownText(ws.Cells(r, 4)))) > 0 Then
                i = i + 1
                tbl.Cell(i, 1).Range.Text = ShownText(ws.Cells(r, 1))
                tbl.Cell(i, 2).Range.Text = ShownText(ws.Cells(r, 4))
                tbl.Cell(i, 3).Range.Text = ShownText(ws.Cells(r, 5))
                tbl.Cell(i, 4).Range.Text = ShownText(ws.Cells(r, 6))
            End If
        Next r
        FormatTable tbl
    End If

    doc.SaveAs2 Filename:=fBase & ".docx", FileFormat:=wdFormatXMLDocument
    doc.ExportAsFixedFormat OutputFileName:=fBase & ".pdf", ExportFormat:=wdExportFormatPDF
    doc.Close SaveChanges:=False
    Set doc = Nothing

    MsgBox "Saved:" & vbCrLf & fBase & ".docx" & vbCrLf & fBase & ".pdf", vbInformation, "mod_Minutes_To_Word"

CleanExit:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    If startedWord And Not wdApp Is Nothing Then wdApp.Quit
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Minutes_To_Word"
    Resume CleanExit
End Sub

Private Sub AddLine(ByVal doc As Object, ByVal txt As String)
    Dim rng As Object
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    rng.InsertAfter txt
    rng.Style = doc.Styles(-1)             ' wdStyleNormal
    rng.InsertParagraphAfter
End Sub

Private Sub FormatTable(ByVal tbl As Object)
    tbl.Borders.Enable = True
    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(1).Range.Font.Bold = True
    tbl.Rows(1).Shading.BackgroundPatternColor = RGB(217, 217, 217)
    tbl.Range.Font.Size = 10
    tbl.AutoFitBehavior wdAutoFitWindow
End Sub

Private Function ShownText(ByVal c As Range) As String
    If IsError(c.Value) Then Exit Function
    ShownText = c.Text
    If Len(ShownText) > 0 And Len(Replace(ShownText, "#", "")) = 0 Then ShownText = CStr(c.Value)
End Function

Private Function DateOrToday(ByVal v As Variant) As Date
    If IsDate(v) Then
        DateOrToday = CDate(v)
    Else
        DateOrToday = Date
    End If
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf, vbTab)
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    SafeFileName = Left$(Trim$(s), 60)
End Function