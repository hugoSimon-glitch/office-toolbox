Attribute VB_Name = "mod_Confirmations_Outlook"
' @Title: 審計詢證函批量建立並存 Outlook 草稿
' @Category: reconciliation
' @App: Excel
' @Macro: Build_Confirmation_Drafts
' @Summary: 結合 Word 生成詢證函 PDF 並自動掛上 Outlook Draft。
' @Covers: vba_wd_10
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Confirmations_Outlook  (covers vba_wd_10)
' Audit confirmation letters: Excel list -> Word letter -> PDF ->
' Outlook DRAFT with the PDF attached. Nothing is sent: every e-mail
' is only saved in your Outlook Drafts folder for you to review and
' send yourself.
'   Sheet "Confirmations", row 1 = headers, data from row 2. Required
'   headers (any order, case ignored): Party, Email, Balance, AsAt
'   Optional: Type (AR / AP / Bank), Ref, Contact, Cc
'   Word template: placeholders {{Header}} for any column, e.g.
'   {{Party}}, {{Balance}}, {{AsAt}}, {{Ref}} - values as displayed.
'   Output folder: <template folder>\Confirmations_yyyymmdd\
'   Draft subject:  SUBJECT_TEXT & " - " & Party & " - " & AsAt
'   Rows with an empty Email get a PDF but no draft (listed at the end).
' Word and Outlook are driven by late binding - no references needed.
'==============================================================

Private Const SH_DATA As String = "Confirmations"
Private Const SUBJECT_TEXT As String = "Balance confirmation request"
Private Const BODY_TEXT As String = "Dear {{Contact}}," & vbCrLf & vbCrLf & _
    "For audit purposes, please find attached our balance confirmation request as at {{AsAt}}." & vbCrLf & _
    "Kindly confirm the balance, or note any difference, and reply to this e-mail." & vbCrLf & vbCrLf & _
    "Thank you."
Private Const wdExportFormatPDF As Long = 17
Private Const wdFindStop As Long = 0
Private Const olMailItem As Long = 0

Public Sub Build_Confirmation_Drafts()
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim tpl As Variant
    Dim outFolder As String
    Dim wdApp As Object
    Dim olApp As Object
    Dim doc As Object
    Dim mail As Object
    Dim startedWord As Boolean
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim cParty As Long
    Dim cEmail As Long
    Dim cAsAt As Long
    Dim cCc As Long
    Dim pdfPath As String
    Dim body As String
    Dim nPdf As Long
    Dim nDraft As Long
    Dim noMail As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    cParty = FindCol(ws, lastCol, "Party")
    cEmail = FindCol(ws, lastCol, "Email")
    cAsAt = FindCol(ws, lastCol, "AsAt")
    cCc = FindCol(ws, lastCol, "Cc")
    If cParty = 0 Or cEmail = 0 Or FindCol(ws, lastCol, "Balance") = 0 Or cAsAt = 0 Then
        MsgBox "Headers Party, Email, Balance and AsAt are required in row 1.", vbExclamation, "mod_Confirmations_Outlook"
        Exit Sub
    End If
    If lastRow < 2 Then Exit Sub

    tpl = Application.GetOpenFilename("Word template (*.docx;*.dotx),*.docx;*.dotx", , "Choose the confirmation template")
    If VarType(tpl) = vbBoolean Then Exit Sub
    outFolder = Left$(tpl, InStrRev(tpl, Application.PathSeparator)) & "Confirmations_" & Format(Date, "yyyymmdd")
    If Len(Dir(outFolder, vbDirectory)) = 0 Then MkDir outFolder

    If MsgBox("Create " & (lastRow - 1) & " PDF letter(s) and save Outlook DRAFTS (nothing is sent)?", _
              vbOKCancel + vbQuestion, "mod_Confirmations_Outlook") <> vbOK Then Exit Sub

    Application.ScreenUpdating = False
    On Error Resume Next
    Set wdApp = GetObject(, "Word.Application")
    On Error GoTo ErrHandler
    If wdApp Is Nothing Then
        Set wdApp = CreateObject("Word.Application")
        startedWord = True
    End If
    Set olApp = CreateObject("Outlook.Application")

    For r = 2 To lastRow
        If Len(Trim$(ShownText(ws.Cells(r, cParty)))) = 0 Then GoTo NextRow

        Set doc = wdApp.Documents.Add(Template:=CStr(tpl))
        For c = 1 To lastCol
            If Len(Trim$(CStr(ws.Cells(1, c).Value))) > 0 Then
                ReplaceEverywhere doc, "{{" & Trim$(CStr(ws.Cells(1, c).Value)) & "}}", ShownText(ws.Cells(r, c))
            End If
        Next c
        pdfPath = outFolder & Application.PathSeparator & Format(r - 1, "000") & "_" & SafeFileName(ShownText(ws.Cells(r, cParty))) & ".pdf"
        doc.ExportAsFixedFormat OutputFileName:=pdfPath, ExportFormat:=wdExportFormatPDF
        doc.Close SaveChanges:=False
        Set doc = Nothing
        nPdf = nPdf + 1

        If Len(Trim$(ShownText(ws.Cells(r, cEmail)))) = 0 Then
            noMail = noMail & vbCrLf & "  " & ShownText(ws.Cells(r, cParty))
        Else
            body = FillText(BODY_TEXT, ws, r, lastCol)
            Set mail = olApp.CreateItem(olMailItem)
            With mail
                .To = Trim$(ShownText(ws.Cells(r, cEmail)))
                If cCc > 0 Then .CC = Trim$(ShownText(ws.Cells(r, cCc)))
                .Subject = SUBJECT_TEXT & " - " & ShownText(ws.Cells(r, cParty)) & " - " & ShownText(ws.Cells(r, cAsAt))
                .Body = body
                .Attachments.Add pdfPath
                .Save                   ' DRAFT ONLY - never .Send
            End With
            Set mail = Nothing
            nDraft = nDraft + 1
        End If
NextRow:
    Next r

    MsgBox nPdf & " PDF(s) saved in:" & vbCrLf & outFolder & vbCrLf & vbCrLf & _
           nDraft & " Outlook draft(s) saved in your Drafts folder (not sent)." & _
           IIf(Len(noMail) > 0, vbCrLf & vbCrLf & "No e-mail address (PDF only):" & noMail, ""), _
           vbInformation, "mod_Confirmations_Outlook"

CleanExit:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    If startedWord And Not wdApp Is Nothing Then wdApp.Quit
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & "Row: " & r, vbCritical, "mod_Confirmations_Outlook"
    Resume CleanExit
End Sub

Private Function FindCol(ByVal ws As Worksheet, ByVal lastCol As Long, ByVal h As String) As Long
    Dim c As Long
    For c = 1 To lastCol
        If StrComp(Replace(Trim$(CStr(ws.Cells(1, c).Value)), " ", ""), h, vbTextCompare) = 0 Then
            FindCol = c
            Exit Function
        End If
    Next c
End Function

Private Function FillText(ByVal txt As String, ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As String
    Dim c As Long
    For c = 1 To lastCol
        If Len(Trim$(CStr(ws.Cells(1, c).Value))) > 0 Then
            txt = Replace(txt, "{{" & Trim$(CStr(ws.Cells(1, c).Value)) & "}}", ShownText(ws.Cells(r, c)), , , vbTextCompare)
        End If
    Next c
    txt = Replace(txt, "{{Contact}}", "Sir/Madam", , , vbTextCompare)   ' no Contact column / blank
    FillText = Replace(txt, "Dear ,", "Dear Sir/Madam,")
End Function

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
                rng.Collapse 0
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