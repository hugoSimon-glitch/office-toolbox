Attribute VB_Name = "mod_Revision_Summary"
' @Title: Word 文件改動摘要頁產生
' @Covers: n300_vba_147
' @Summary: 讀取追蹤修訂，按作者同類型計數，將重要增刪內容列成摘要頁。
' @Category: export
' @App: Word
' @Macro: Summarise_Revisions
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Reads the tracked changes of the active document and makes a new
' document: a count by author and type, then a list of inserted and
' deleted text with date and page. Your document is not changed and no
' change is accepted or rejected.
'==============================================================

' ---- Settings ----
Private Const MIN_LEN As Long = 3 ' shorter insertions and deletions are only counted
Private Const MAX_LIST As Long = 300

Private Const MOD_NAME As String = "mod_Revision_Summary"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Summarise_Revisions()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_Summarise_Revisions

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

Private Sub Run_Summarise_Revisions()
    Dim doc As Object, rv As Object, d As Object, au As Object, a As Collection, k As String, x As Variant, s As String, out_ As Object, t As Object, i As Long, r As Long, tp As Long, cut_ As Long
    Set doc = ActiveDocument
    If doc.Revisions.Count = 0 Then Fail "This document has no tracked changes."
    Set d = Dict()
    Set au = Dict()
    Set a = New Collection
    For Each rv In doc.Revisions
        tp = IIf(rv.Type = wdRevisionInsert, 1, IIf(rv.Type = wdRevisionDelete, 2, 3))
        k = rv.Author
        If Len(k) = 0 Then k = "(no name)"
        au(k) = 1
        d(k & vbTab & tp) = d(k & vbTab & tp) + 1
        If tp < 3 Then
            s = Trim$(Replace(Replace(rv.Range.Text, vbCr, " "), Chr$(7), " "))
            If Len(s) >= MIN_LEN Then
                If a.Count < MAX_LIST Then a.Add Array(k, IIf(tp = 1, "Inserted", "Deleted"), Left$(s, 300), Format$(rv.Date, "yyyy-mm-dd hh:nn"), CStr(rv.Range.Information(wdActiveEndPageNumber))) Else cut_ = cut_ + 1
            End If
        End If
    Next rv
    Set out_ = Documents.Add
    out_.Content.Text = "Summary of changes: " & doc.Name & vbCr
    out_.Paragraphs(1).Style = wdStyleHeading1
    Set t = NewTable(out_, au.Count + 1, "Author,Inserted,Deleted,Format and other")
    r = 1
    For Each x In au.Keys
        r = r + 1
        t.Cell(r, 1).Range.Text = x
        For i = 1 To 3
            t.Cell(r, i + 1).Range.Text = CStr(Val(d(x & vbTab & i)))
        Next i
    Next x
    out_.Content.InsertParagraphAfter
    If a.Count > 0 Then
        Set t = NewTable(out_, a.Count + 1, "Author,Change,Text,Date,Page")
        r = 1
        For Each x In a
            r = r + 1
            For i = 0 To 4
                t.Cell(r, i + 1).Range.Text = x(i)
            Next i
        Next x
    End If
    Say doc.Revisions.Count & " change(s) by " & au.Count & " author(s). " & a.Count & " text change(s) are listed" & IIf(cut_ > 0, ", " & cut_ & " more were left out", "") & "."
End Sub

Private Function NewTable(ByVal doc As Object, ByVal n As Long, ByVal heads As String) As Object
    Dim a As Variant, i As Long, t As Object
    a = Split(heads, ",")
    doc.Content.InsertParagraphAfter
    doc.Paragraphs(doc.Paragraphs.Count).Style = wdStyleNormal
    Set t = doc.Tables.Add(doc.Range(doc.Content.End - 1, doc.Content.End - 1), n, UBound(a) + 1)
    t.Borders.Enable = True
    For i = 0 To UBound(a)
        t.Cell(1, i + 1).Range.Text = a(i)
    Next i
    t.Rows(1).Range.Font.Bold = True
    t.Rows(1).HeadingFormat = True
    Set NewTable = t
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function
