Attribute VB_Name = "mod_Word_MailMerge"
' @Title: Excel 名單自動批量生成 Word 函件
' @Category: reconciliation
' @App: Excel
' @Macro: Make_Word_Letters
' @Summary: 由 Excel 控制 Word 範本替換佔位符並另存獨立 `.docx`。
' @Covers: vba_wd_01
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Word_MailMerge  (covers vba_wd_01)
' Excel list -> one Word letter per row, from a Word template.
'   ActiveSheet: row 1 = headers, one letter per data row (row 2 on).
'   Word template (.docx / .dotx): write placeholders as {{Header}},
'   e.g. "Dear {{Contact}}, the balance of {{Company}} is HK${{Amount}}".
'   Placeholders also work in headers / footers / text boxes.
'   Values are inserted as they are DISPLAYED in Excel (so dates and
'   amounts keep your number formats).
'   File name = value of column FILE_NAME_HEADER (falls back to row no.)
'   Output: <template folder>\Letters_yyyymmdd\<name>.docx
'           (+ .pdf when MAKE_PDF = True)
'   Rows with "N" in a column called "Send" are skipped (optional).
' Word is driven by late binding - no reference needed.
'==============================================================

Private Const FILE_NAME_HEADER As String = "Company"
Private Const MAKE_PDF As Boolean = False
Private Const SKIP_HEADER As String = "Send"
Private Const wdFormatXMLDocument As Long = 12
Private Const wdExportFormatPDF As Long = 17
Private Const wdFindStop As Long = 0

Public Sub Make_Word_Letters()
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim tpl As Variant
    Dim outFolder As String
    Dim wdApp As Object
    Dim doc As Object
    Dim startedWord As Boolean
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim nameCol As Long
    Dim skipCol As Long
    Dim fName As String
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    tpl = Application.GetOpenFilename("Word template (*.docx;*.dotx;*.doc),*.docx;*.dotx;*.doc", , "Choose the Word template")
    If VarType(tpl) = vbBoolean Then Exit Sub

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Then
        MsgBox "No data rows.", vbExclamation, "mod_Word_MailMerge"
        Exit Sub
    End If
    For c = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value)), FILE_NAME_HEADER, vbTextCompare) = 0 Then nameCol = c
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value)), SKIP_HEADER, vbTextCompare) = 0 Then skipCol = c
    Next c

    outFolder = Left$(tpl, InStrRev(tpl, Application.PathSeparator)) & "Letters_" & Format(Date, "yyyymmdd")
    If Len(Dir(outFolder, vbDirectory)) = 0 Then MkDir outFolder

    Application.ScreenUpdating = False
    On Error Resume Next
    Set wdApp = GetObject(, "Word.Application")
    On Error GoTo ErrHandler
    If wdApp Is Nothing Then
        Set wdApp = CreateObject("Word.Application")
        startedWord = True
    End If
    wdApp.Visible = False

    For r = 2 To lastRow
        If skipCol > 0 Then
            If UCase$(Trim$(CStr(ws.Cells(r, skipCol).Value))) = "N" Then GoTo NextRow
        End If
        If Application.WorksheetFunction.CountA(ws.Rows(r)) = 0 Then GoTo NextRow

        Set doc = wdApp.Documents.Add(Template:=CStr(tpl))
        For c = 1 To lastCol
            If Len(Trim$(CStr(ws.Cells(1, c).Value))) > 0 Then
                ReplaceEverywhere doc, "{{" & Trim$(CStr(ws.Cells(1, c).Value)) & "}}", ShownText(ws.Cells(r, c))
            End If
        Next c

        If nameCol > 0 Then
            fName = SafeFileName(ShownText(ws.Cells(r, nameCol)))
        Else
            fName = ""
        End If
        If Len(fName) = 0 Then fName = "Row" & r
        fName = outFolder & Application.PathSeparator & Format(r - 1, "000") & "_" & fName

        doc.SaveAs2 Filename:=fName & ".docx", FileFormat:=wdFormatXMLDocument
        If MAKE_PDF Then doc.ExportAsFixedFormat OutputFileName:=fName & ".pdf", ExportFormat:=wdExportFormatPDF
        doc.Close SaveChanges:=False
        Set doc = Nothing
        n = n + 1
NextRow:
    Next r

    MsgBox n & " letter(s) saved in:" & vbCrLf & outFolder, vbInformation, "mod_Word_MailMerge"

CleanExit:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    If startedWord And Not wdApp Is Nothing Then wdApp.Quit
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & "Row: " & r, vbCritical, "mod_Word_MailMerge"
    Resume CleanExit
End Sub

' Replace text in every story (body, headers, footers, text boxes).
' Works with replacement text longer than 255 characters.
Private Sub ReplaceEverywhere(ByVal doc As Object, ByVal findTxt As String, ByVal repTxt As String)
    Dim story As Object
    Dim rng As Object
    Dim guard As Long
    For Each story In doc.StoryRanges
        Do
            Set rng = story.Duplicate
            With rng.Find
                .ClearFormatting
                .Text = findTxt
                .MatchCase = False
                .MatchWildcards = False
                .Forward = True
                .Wrap = wdFindStop
            End With
            guard = 0
            Do While rng.Find.Execute
                rng.Text = repTxt
                rng.Collapse 0          ' wdCollapseEnd
                guard = guard + 1
                If guard > 10000 Then Exit Do
            Loop
            Set story = story.NextStoryRange
        Loop Until story Is Nothing
    Next story
End Sub

Private Function ShownText(ByVal c As Range) As String
    If IsError(c.Value) Then Exit Function
    ShownText = c.Text
    If Len(ShownText) > 0 And Len(Replace(ShownText, "#", "")) = 0 Then ShownText = CStr(c.Value)
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf, vbTab)
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    SafeFileName = Left$(Trim$(s), 80)
End Function