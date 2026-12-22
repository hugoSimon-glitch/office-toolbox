Attribute VB_Name = "mod_HeaderFooter"
' @Title: Word 頁首頁尾批量更新（公司標誌/日期）
' @Category: reconciliation
' @App: Word
' @Macro: Update_Active_Document / Update_All_Documents_InFolder
' @Summary: 統一更新文件嘅頁首標題與頁尾頁碼格式。
' @Covers: vba_wd_06
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_HeaderFooter  (covers vba_wd_06)   *** WORD module ***
' Set the same header and footer in every section of the active
' document (or of every Word file in a folder).
'   Header: optional logo picture (LOGO_PATH, left) + HEADER_TEXT
'           (right). Leave LOGO_PATH = "" for text only.
'   Footer: FOOTER_LEFT (left)  |  "Page X of Y" (centre)  |  date (right)
'           The date is a field updated when printed/opened.
'   Applies to primary, first-page and even-page headers/footers.
'   Update_Active_Document          : active document only
'   Update_All_Documents_InFolder   : all .docx in a folder, saved in place
'                                     (keep a backup!)
'==============================================================

Private Const LOGO_PATH As String = ""                ' e.g. "C:\Logos\company.png"
Private Const LOGO_HEIGHT_PT As Single = 28
Private Const HEADER_TEXT As String = "Company Name Limited"
Private Const FOOTER_LEFT As String = "Private & Confidential"
Private Const DATE_FORMAT As String = "d MMMM yyyy"

Public Sub Update_Active_Document()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    If Documents.Count = 0 Then Exit Sub
    Application.ScreenUpdating = False
    ApplyTo ActiveDocument
    MsgBox "Header / footer updated.", vbInformation, "mod_HeaderFooter"
CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_HeaderFooter"
    Resume CleanExit
End Sub

Public Sub Update_All_Documents_InFolder()
    Dim prevScreen As Boolean
    Dim folder As String
    Dim files As Collection
    Dim f As String
    Dim item As Variant
    Dim doc As Document
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the folder (files are saved in place)"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1)
    End With
    If MsgBox("Update and SAVE every .docx in" & vbCr & folder & "?" & vbCr & "Keep a backup first.", _
              vbOKCancel + vbQuestion, "mod_HeaderFooter") <> vbOK Then Exit Sub

    Set files = New Collection
    f = Dir(folder & Application.PathSeparator & "*.docx")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then files.Add f
        f = Dir()
    Loop

    Application.ScreenUpdating = False
    For Each item In files
        Set doc = Documents.Open(FileName:=folder & Application.PathSeparator & item, AddToRecentFiles:=False, Visible:=False)
        ApplyTo doc
        doc.Close SaveChanges:=True
        Set doc = Nothing
        n = n + 1
    Next item
    MsgBox n & " document(s) updated.", vbInformation, "mod_HeaderFooter"

CleanExit:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_HeaderFooter"
    Resume CleanExit
End Sub

Private Sub ApplyTo(ByVal doc As Document)
    Dim sec As Section
    Dim i As Long
    Dim kinds As Variant
    kinds = Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)
    For Each sec In doc.Sections
        For i = LBound(kinds) To UBound(kinds)
            ' linked headers/footers just follow the previous section
            With sec.Headers(kinds(i))
                If .Exists And (sec.Index = 1 Or Not .LinkToPrevious) Then BuildHeader doc, .Range
            End With
            With sec.Footers(kinds(i))
                If .Exists And (sec.Index = 1 Or Not .LinkToPrevious) Then BuildFooter doc, .Range
            End With
        Next i
    Next sec
End Sub

Private Sub BuildHeader(ByVal doc As Document, ByVal rng As Range)
    Dim r As Range
    Dim shp As InlineShape
    Dim usable As Single
    usable = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin
    rng.Text = vbTab & HEADER_TEXT
    rng.ParagraphFormat.TabStops.ClearAll
    rng.ParagraphFormat.TabStops.Add Position:=usable, Alignment:=wdAlignTabRight
    If Len(LOGO_PATH) > 0 Then
        If Len(Dir(LOGO_PATH)) > 0 Then
            Set r = rng.Duplicate
            r.Collapse wdCollapseStart
            Set shp = r.InlineShapes.AddPicture(FileName:=LOGO_PATH, LinkToFile:=False, SaveWithDocument:=True, Range:=r)
            shp.LockAspectRatio = msoTrue
            shp.Height = LOGO_HEIGHT_PT
        End If
    End If
End Sub

' Text with tokens first, then each token is swapped for a live field.
Private Sub BuildFooter(ByVal doc As Document, ByVal rng As Range)
    Dim usable As Single
    usable = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin
    rng.Text = FOOTER_LEFT & vbTab & "Page [[P]] of [[N]]" & vbTab & "[[D]]"
    rng.Font.Size = 8
    With rng.ParagraphFormat.TabStops
        .ClearAll
        .Add Position:=usable / 2, Alignment:=wdAlignTabCenter
        .Add Position:=usable, Alignment:=wdAlignTabRight
    End With
    TokenToField doc, rng, "[[P]]", wdFieldPage, ""
    TokenToField doc, rng, "[[N]]", wdFieldNumPages, ""
    TokenToField doc, rng, "[[D]]", wdFieldEmpty, "DATE \@ """ & DATE_FORMAT & """"
End Sub

Private Sub TokenToField(ByVal doc As Document, ByVal story As Range, ByVal token As String, _
                         ByVal fType As WdFieldType, ByVal fText As String)
    Dim r As Range
    Set r = story.Duplicate
    With r.Find
        .ClearFormatting
        .Text = token
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    If r.Find.Execute Then
        r.Text = ""
        If fType = wdFieldEmpty Then
            doc.Fields.Add Range:=r, Type:=wdFieldEmpty, Text:=fText, PreserveFormatting:=False
        Else
            doc.Fields.Add Range:=r, Type:=fType, PreserveFormatting:=False
        End If
    End If
End Sub