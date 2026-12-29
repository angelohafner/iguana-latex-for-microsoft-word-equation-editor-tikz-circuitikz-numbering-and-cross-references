Attribute VB_Name = "IguanaTemplate"
Option Explicit
Private Const Prefix As String = "IguanaWord/1 "
Private Const TagEq As String = "IgEq_"

Public Sub IguanaTabVisible(ByVal control As Office.IRibbonControl, ByRef returnedVal)
    Dim a As COMAddIn
    returnedVal = True
    For Each a In Application.COMAddIns
        If a.ProgId = "IguanaWord.Connect" Then returnedVal = Not a.Connect
    Next
End Sub

Public Sub IguanaAction(ByVal control As Office.IRibbonControl)
    Select Case control.Id
        Case "iwInsert": IguanaInsert
        Case "iwEdit": IguanaEdit
        Case "iwCopy": IguanaCopy
        Case "iwNumber": IguanaNumber
        Case "iwCite": IguanaCite
    End Select
End Sub

Public Sub IguanaInsert()
    Render 0
End Sub
Public Sub IguanaEdit()
    Render 1
End Sub
Public Sub IguanaCopy()
    Render 2
End Sub

Private Function ReadText(ByVal path As String) As String
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .LoadFromFile path
        ReadText = .ReadText
        .Close
    End With
End Function
Private Sub WriteText(ByVal path As String, ByVal value As String)
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .WriteText value
        .SaveToFile path, 2
        .Close
    End With
End Sub
Private Function ConvertText(ByVal value As String, ByVal encode As Boolean) As String
    Dim node As Object
    Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("code")
    node.DataType = "bin.base64"
    With CreateObject("ADODB.Stream")
        .Open
        If encode Then
            .Type = 2
            .Charset = "utf-8"
            .WriteText value
            .Position = 0
            .Type = 1
            .Position = 3
            node.nodeTypedValue = .Read
            ConvertText = Replace(Replace(node.Text, vbLf, ""), vbCr, "")
        Else
            node.Text = value
            .Type = 1
            .Write node.nodeTypedValue
            .Position = 0
            .Type = 2
            .Charset = "utf-8"
            ConvertText = .ReadText
        End If
        .Close
    End With
End Function

Private Function ImageWidth(ByVal path As String) As Long
    Dim f As Integer, bytes(0 To 3) As Byte
    f = FreeFile
    Open path For Binary Access Read As #f
    Get #f, 17, bytes
    Close #f
    ImageWidth = CLng(bytes(2)) * 256 + bytes(3)
End Function

Private Function EditorPath() As String
    Dim path As String
    path = Environ$("LOCALAPPDATA") & "\IguanaWord\v2.4\Editor.exe"
    If Dir$(path) = "" Then path = ThisDocument.path & "\bin\Editor.exe"
    If Dir$(path) = "" Then Err.Raise 5, , "Keep the bin folder next to the Iguana template."
    EditorPath = path
End Function

Private Sub Render(ByVal mode As Integer)
    Dim r As Range, dest As Range, pic As InlineShape, data As Variant, raw As String, src As String
    Dim folder As String, fs As Object, code As Long, ratio As Double, quick As Boolean
    Dim b As Bookmark, undo As Boolean, w As Long, splitAt As Long, maxW As Single, clip As Object
    On Error GoTo Failed
    Set r = Selection.Range.Duplicate
    ratio = 1
    If mode = 0 Then
        src = r.Text
        If r.InlineShapes.Count > 0 Or InStr(src, Chr(7)) Or InStr(src, Chr(12)) Then Err.Raise 5, , "Select only LaTeX source code."
        If Right$(src, 1) = vbCr Then
            r.End = r.End - 1
            src = r.Text
        End If
        If Len(src) = 0 Then src = "E=mc^2"
        raw = "0" & vbLf & Replace(Replace(src, vbCr, vbCrLf), Chr(11), vbCrLf)
    Else
        If r.InlineShapes.Count <> 1 Then Err.Raise 5, , "Select an Iguana image."
        Set pic = r.InlineShapes(1)
        If Left$(pic.AlternativeText, Len(Prefix)) <> Prefix Then Err.Raise 5, , "Select an Iguana image."
        data = Split(Mid$(pic.AlternativeText, Len(Prefix) + 1), " ", 3)
        src = ConvertText(data(2), False)
        If mode = 2 Then
            Set clip = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
            clip.SetText src
            clip.PutInClipboard
            Exit Sub
        End If
        raw = data(0) & vbLf & src
        quick = CLng(data(1)) > 0
        ratio = pic.Width * 6 / Abs(CLng(data(1)))
        Set r = pic.Range.Duplicate
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.BuildPath(fs.GetSpecialFolder(2), fs.GetTempName)
    fs.CreateFolder folder
    folder = folder & "\"
    WriteText folder & "input", raw
    If quick Then WriteText folder & "quick", "1"
    code = CreateObject("WScript.Shell").Run("""" & EditorPath() & """ """ & Left$(folder, Len(folder) - 1) & """", 1, True)
    If code = 1 Then GoTo Finish
    If code <> 0 Then Err.Raise 5, , "The editor could not generate the image."
    raw = ReadText(folder & "result")
    splitAt = InStr(raw, vbLf)
    w = ImageWidth(folder & "formula.png")
    If ReadText(folder & "engine") = "tex" Then w = -2 * w
    src = Prefix & Left$(raw, splitAt - 1) & " " & w & " " & ConvertText(Mid$(raw, splitAt + 1), True)
    Application.UndoRecord.StartCustomRecord "Iguana LaTeX"
    undo = True
    Set dest = r.Duplicate
    dest.Collapse wdCollapseEnd
    Set pic = dest.InlineShapes.AddPicture(folder & "formula.png", False, True, dest)
    pic.AlternativeText = src
    pic.Title = "LaTeX"
    pic.LockAspectRatio = msoTrue
    maxW = pic.Range.Sections(1).PageSetup.TextColumns(1).Width - 36
    pic.Width = Abs(w) * ratio / 6
    If pic.Width > maxW And maxW > 0 Then pic.Width = maxW
    If pic.Range.Start > r.Start Then
        r.End = pic.Range.Start
        r.Delete
    End If
    For Each b In pic.Range.Paragraphs(1).Range.Bookmarks
        If Left$(b.Name, 5) = TagEq And b.Range.Start = pic.Range.End + 1 Then AlignPic pic, b.Range
    Next
    pic.Range.Select
Finish:
    On Error Resume Next
    If undo Then Application.UndoRecord.EndCustomRecord
    If Right$(folder, 1) = "\" Then
        Dim item As Variant
        For Each item In Array("input", "quick", "result", "formula.png", "engine")
            If fs.FileExists(folder & item) Then fs.DeleteFile folder & item
        Next
        RmDir Left$(folder, Len(folder) - 1)
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Iguana LaTeX"
    Resume Finish
End Sub

Private Sub AlignPic(ByVal pic As InlineShape, ByVal num As Range)
    Dim width As Single, pos As Single
    width = pic.Range.Sections(1).PageSetup.TextColumns(1).Width
    If pic.Range.Information(wdWithInTable) Then
        With pic.Range.Cells(1)
            width = .Width - .LeftPadding - .RightPadding
        End With
    End If
    With pic.Range.ParagraphFormat
        .Alignment = wdAlignParagraphLeft
        .FirstLineIndent = 0
        .LeftIndent = 0
        .RightIndent = 0
        .LineSpacingRule = wdLineSpaceSingle
        .TabStops.ClearAll
        .TabStops.Add width / 2, wdAlignTabCenter, wdTabLeaderSpaces
        .TabStops.Add width, wdAlignTabRight, wdTabLeaderSpaces
    End With
    If width > 90 And pic.Width > width - 84 Then pic.Width = width - 84
    ActiveDocument.Range(pic.Range.Start - 1, num.End).Font.Underline = wdUnderlineNone
    pos = (pic.Height - 11) / 2
    If pos < 0 Then pos = 0
    If pos > 300 Then pos = 300
    num.Font.Position = Int(pos)
End Sub

Public Sub IguanaNumber()
    Dim d As Document, pic As InlineShape, b As Bookmark, key As String, eqLabel As String
    Dim n As Long, p As Long, seq As Field, num As Range, undo As Boolean
    On Error GoTo Failed
    Set d = ActiveDocument
    If Selection.InlineShapes.Count <> 1 Or Selection.StoryType <> wdMainTextStory Then Err.Raise 5, , "Select an inline equation in the main body of the document."
    Set pic = Selection.InlineShapes(1)
    p = pic.Range.Start
    Application.UndoRecord.StartCustomRecord "Number Equation"
    undo = True
    For Each b In d.Bookmarks
        If Left$(b.Name, 5) = TagEq Then
            If b.Range.Start = p + 2 Then
                If d.Range(p + 1, p + 2).Text = vbTab Then
                    AlignPic pic, b.Range
                    GoTo Finish
                End If
            ElseIf b.Range.End = p - 1 Then
                If d.Range(p - 1, p).Text = vbTab Then
                    key = b.Name
                    n = b.Range.Start
                    If n > 0 Then
                        If d.Range(n - 1, n).Text = ChrW(&H200B) Then n = n - 1
                    End If
                    d.Range(n, p).Delete
                    Exit For
                End If
            ElseIf b.Range.Start = p + 3 Then
                If d.Range(p + 1, p + 3).Text = "  " Then
                    key = b.Name
                    d.Range(p + 1, b.Range.End).Delete
                    Exit For
                End If
            End If
        End If
    Next
    If key = "" Then
        eqLabel = Trim$(InputBox("Equation ID (e.g. eq:energy)", "Number Equation"))
        If eqLabel = "" Then GoTo Finish
        key = TagEq & Replace(Replace(Replace(eqLabel, ":", "_"), " ", "_"), "-", "_")
        If Len(key) > 40 Or key Like "*[!a-zA-Z0-9_]*" Then Err.Raise 5, , "Use up to 35 characters without accents."
        If d.Bookmarks.Exists(key) Then Err.Raise 5, , "This ID is already in use."
    End If
    p = pic.Range.Start
    If p + 1 < pic.Range.Paragraphs(1).Range.End - 1 Then
        If d.Range(p + 1, p + 2).Text <> vbCr Then d.Range(p + 1, p + 1).InsertAfter vbCr
    End If
    If p > pic.Range.Paragraphs(1).Range.Start Then d.Range(p, p).InsertBefore vbCr
    p = pic.Range.Start
    d.Range(p, p).InsertBefore vbTab
    p = pic.Range.End
    d.Range(p, p).InsertAfter vbTab & "( )"
    Set seq = d.Fields.Add(d.Range(p + 2, p + 3), wdFieldEmpty, "SEQ IguanaEq \* ARABIC", False)
    seq.Update
    Set num = d.Range(p + 1, seq.Result.End + 2)
    d.Bookmarks.Add key, num
    AlignPic pic, num
    pic.Range.Select
Finish:
    If undo Then Application.UndoRecord.EndCustomRecord
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Iguana LaTeX"
    Resume Finish
End Sub

Public Sub IguanaCite()
    Dim d As Document, b As Bookmark, key As String, options As String, answer As String, refField As Field
    On Error GoTo Failed
    Set d = ActiveDocument
    If Selection.Start <> Selection.End Or Selection.StoryType <> wdMainTextStory Then Err.Raise 5, , "Place the cursor in the main body of the document."
    For Each b In d.Bookmarks
        If Left$(b.Name, 5) = TagEq And Len(options) < 800 Then options = options & vbCrLf & b.Range.Text & "   " & Replace(Mid$(b.Name, 6), "_", " ")
    Next
    If options = "" Then Err.Raise 5, , "Number an equation first."
    answer = Trim$(InputBox("Enter the equation number or ID." & vbCrLf & options, "Cross-reference"))
    If answer = "" Then Exit Sub
    key = TagEq & Replace(Replace(Replace(answer, ":", "_"), " ", "_"), "-", "_")
    If Not d.Bookmarks.Exists(key) Then
        For Each b In d.Bookmarks
            If Left$(b.Name, 5) = TagEq And b.Range.Text = "(" & answer & ")" Then key = b.Name
        Next
    End If
    If Not d.Bookmarks.Exists(key) Then Err.Raise 5, , "Equation not found."
    Set refField = d.Fields.Add(Selection.Range, wdFieldEmpty, "REF " & key & " \h \* CHARFORMAT", False)
    refField.Code.Font.Underline = wdUnderlineNone
    refField.Update
    refField.Result.Font.Underline = wdUnderlineNone
    d.Range(refField.Result.End + 1, refField.Result.End + 1).Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Iguana LaTeX"
End Sub
