Attribute VB_Name = "mod_Word_Ref_Check"
' @Title: Word 條款交叉引用錯誤檢查
' @Covers: n300_vba_145
' @Summary: 更新欄位後搵出找不到引用來源、手打條款編號同失效書籤。
' @Category: cleaning
' @App: Word
' @Macro: Check_References
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Updates all fields, then lists in a new document: cross-references
' whose source is missing, references to bookmarks that no longer exist,
' and clause numbers typed by hand (clause 3, section 2.1), which will
' not change when the numbering changes. Save your document first.
'==============================================================

' ---- Settings ----
Private Const WORDS_EN As String = "[Cc]lause,[Ss]ection,[Pp]aragraph,[Aa]rticle"

Private Const MOD_NAME As String = "mod_Word_Ref_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_References()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_Check_References

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Check_References()
    Dim doc As Object, f As Object, a As Collection, n As String, res As String, i As Long, w_ As Variant, rg As Object, x As Variant, hid As Boolean, out_ As Object, t As Object, cn As Long, zh As String
    Set doc = ActiveDocument
    Set a = New Collection
    hid = doc.Bookmarks.ShowHidden
    doc.Bookmarks.ShowHidden = True
    doc.Fields.Update
    zh = ChrW(&H932F) & ChrW(&H8AA4)
    For Each f In doc.Fields
        res = f.Result.Text
        If f.Type = wdFieldRef Or f.Type = wdFieldPageRef Or f.Type = wdFieldNoteRef Then
            n = Target(f.Code.Text)
            If Len(n) > 0 And Not doc.Bookmarks.Exists(n) Then
                a.Add Array("Source is missing", Trim$(f.Code.Text) & "  shows: " & Left$(res, 60), f.Result.Information(wdActiveEndPageNumber))
            End If
        ElseIf Left$(res, 6) = "Error!" Or Left$(res, 2) = zh Then
            a.Add Array("Field shows an error", Left$(res, 80), f.Result.Information(wdActiveEndPageNumber))
        End If
    Next f
    doc.Bookmarks.ShowHidden = hid
    For Each w_ In Split(WORDS_EN & "," & ChrW(&H7B2C), ",")
        Set rg = doc.Content
        With rg.Find
            .ClearFormatting
            .Text = IIf(Left$(w_, 1) = "[", w_ & " [0-9]", w_ & "[0-9]")
            .MatchWildcards = True
            .Forward = True
            .Wrap = wdFindStop
        End With
        Do While rg.Find.Execute
            rg.MoveEndWhile "0123456789."
            If Left$(w_, 1) = "[" Or doc.Range(rg.End, rg.End + 1).Text = ChrW(&H689D) Then
                If Not InField(doc, rg) Then a.Add Array("Typed by hand", rg.Paragraphs(1).Range.Characters(1).Text & "... " & rg.Text, rg.Information(wdActiveEndPageNumber))
            End If
            rg.Collapse wdCollapseEnd
        Loop
    Next w_
    If a.Count = 0 Then
        Say "All references are fine."
        Exit Sub
    End If
    Set out_ = Documents.Add
    out_.Content.Text = "Reference check: " & doc.Name & vbCr
    Set t = out_.Tables.Add(out_.Range(out_.Content.End - 1, out_.Content.End - 1), a.Count + 1, 3)
    t.Borders.Enable = True
    t.Rows(1).HeadingFormat = True
    For i = 1 To 3
        t.Cell(1, i).Range.Text = Array("Problem", "Text", "Page")(i - 1)
    Next i
    For Each x In a
        cn = cn + 1
        For i = 1 To 3
            t.Cell(cn + 1, i).Range.Text = CStr(x(i - 1))
        Next i
    Next x
    Say a.Count & " point(s) to check are listed in a new document."
End Sub

Private Function Target(ByVal code As String) As String
    ' Bookmark name inside REF / PAGEREF / NOTEREF
    Dim p As Variant
    For Each p In Split(Trim$(code), " ")
        If Len(p) > 0 Then
            Select Case UCase$(p)
                Case "REF", "PAGEREF", "NOTEREF"
                Case Else
                    If Left$(p, 1) <> "\" Then Target = Replace(p, """", "")
                    Exit Function
            End Select
        End If
    Next p
End Function

Private Function InField(ByVal doc As Object, ByVal rg As Object) As Boolean
    Dim f As Object
    For Each f In doc.Fields
        If f.Result.Start < rg.End And f.Result.End > rg.Start Then InField = True
    Next f
End Function

' ---- Shared helpers ----

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub
