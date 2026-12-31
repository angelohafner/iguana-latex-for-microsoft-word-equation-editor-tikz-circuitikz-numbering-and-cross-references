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
    Dim path As Variant, fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    For Each path In Array(Environ$("LOCALAPPDATA") & "\IguanaWord\v2.6\Editor.exe", _
                          Environ$("LOCALAPPDATA") & "\OfficeScienceSuite\Iguana\Editor.exe", _
                          ThisDocument.path & "\bin\Editor.exe")
        If fs.FileExists(path) Then
            If Left$(fs.GetFileVersion(path), 4) = "2.6." Then
                EditorPath = CStr(path)
                Exit Function
            End If
        End If
    Next
    Err.Raise 5, , "Install Iguana LaTeX 2.6 or keep its bin folder next to the Word template."
End Function

Private Sub Render(ByVal mode As Integer)
    Dim r As Range, dest As Range, pic As InlineShape, data As Variant, raw As String, src As String
    Dim folder As String, fs As Object, code As Long, ratio As Double, quick As Boolean
    Dim face As String, key As String, undo As Boolean, w As Long, splitAt As Long, maxW As Single, clip As Object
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
        If Left$(pic.Title, 8) = "LaTeX - " Then face = Mid$(pic.Title, 9)
        ratio = pic.Width * 6 / Abs(CLng(data(1)))
        Set r = pic.Range.Duplicate
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.BuildPath(fs.GetSpecialFolder(2), fs.GetTempName)
    fs.CreateFolder folder
    folder = folder & "\"
    WriteText folder & "input", raw
    If Len(face) > 0 Then WriteText folder & "font", face
    If quick Then WriteText folder & "quick", "1"
    code = CreateObject("WScript.Shell").Run("""" & EditorPath() & """ """ & Left$(folder, Len(folder) - 1) & """", 1, True)
    If code = 1 Then GoTo Finish
    If code <> 0 Then Err.Raise 5, , "The editor could not generate the image."
    raw = ReadText(folder & "result")
    splitAt = InStr(raw, vbLf)
    w = ImageWidth(folder & "formula.png")
    If ReadText(folder & "engine") = "tex" Then w = -2 * w
    face = Trim$(ReadText(folder & "font"))
    src = Prefix & Left$(raw, splitAt - 1) & " " & w & " " & ConvertText(Mid$(raw, splitAt + 1), True)
    Application.UndoRecord.StartCustomRecord "Iguana LaTeX"
    undo = True
    Set dest = r.Duplicate
    dest.Collapse wdCollapseEnd
    Set pic = dest.InlineShapes.AddPicture(folder & "formula.png", False, True, dest)
    pic.AlternativeText = src
    pic.Title = IIf(w < 0, "LaTeX - " & face, "LaTeX")
    pic.LockAspectRatio = msoTrue
    maxW = pic.Range.Sections(1).PageSetup.TextColumns(1).Width - 36
    pic.Width = Abs(w) * ratio / 6
    If pic.Width > maxW And maxW > 0 Then pic.Width = maxW
    If pic.Range.Start > r.Start Then
        r.End = pic.Range.Start
        r.Delete
    End If
    If mode = 1 Then key = NumberKey(pic)
    If Len(key) > 0 Then
        LayoutNumber pic, key
    Else
        pic.Range.Select
    End If
Finish:
    On Error Resume Next
    If undo Then Application.UndoRecord.EndCustomRecord
    If Right$(folder, 1) = "\" Then
        Dim item As Variant
        For Each item In Array("input", "quick", "result", "formula.png", "engine", "font")
            If fs.FileExists(folder & item) Then fs.DeleteFile folder & item
        Next
        RmDir Left$(folder, Len(folder) - 1)
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Iguana LaTeX"
    Resume Finish
End Sub

Private Function EquationTable(ByVal pic As InlineShape) As Table
    Dim tbl As Table
    If Not pic.Range.Information(wdWithInTable) Then Exit Function
    If pic.Range.Cells(1).ColumnIndex <> 2 Then Exit Function
    Set tbl = pic.Range.Tables(1)
    If tbl.Rows.Count <> 1 Or tbl.Range.Cells.Count <> 3 Then Exit Function
    If tbl.Cell(1, 2).Range.InlineShapes.Count = 1 Then Set EquationTable = tbl
End Function

Private Function NumberKey(ByVal pic As InlineShape) As String
    Dim d As Document, b As Bookmark, p As Long, third As Long, tbl As Table
    Set d = pic.Range.Document
    p = pic.Range.Start
    third = -1
    Set tbl = EquationTable(pic)
    If Not tbl Is Nothing Then third = tbl.Cell(1, 3).Range.Start
    For Each b In d.Bookmarks
        If Left$(b.Name, Len(TagEq)) = TagEq Then
            If b.Range.Start = third Then
                NumberKey = b.Name
            ElseIf b.Range.Start = p + 2 Then
                If d.Range(p + 1, p + 2).Text = vbTab Then NumberKey = b.Name
            ElseIf b.Range.Start = p + 3 Then
                If d.Range(p + 1, p + 3).Text = "  " Then NumberKey = b.Name
            ElseIf b.Range.End = p - 1 Then
                If d.Range(p - 1, p).Text = vbTab Then NumberKey = b.Name
            End If
            If Len(NumberKey) > 0 Then Exit Function
        End If
    Next
End Function

Private Sub FormatRow(ByVal tbl As Table, ByVal pic As InlineShape, ByVal num As Range)
    Dim width As Single, side As Single, points As Single, digits As Long, idx As Long
    With pic.Range.Sections(1).PageSetup
        width = .TextColumns(1).Width
        If width <= 0 Or width > .PageWidth Then width = .PageWidth - .LeftMargin - .RightMargin
    End With
    points = num.Font.Size
    If points < 6 Or points > 96 Then points = 12
    digits = Len(num.Text) - 2
    If digits < 2 Then digits = 2
    side = points * (1.5 + 0.55 * digits)
    If side < 30 Then side = 30
    If side > width / 4 Then side = width / 4
    With tbl
        .AllowAutoFit = False
        .Rows.Alignment = wdAlignRowLeft
        .Rows.SetLeftIndent 0, wdAdjustNone
        .Rows.AllowBreakAcrossPages = False
        .Rows.HeightRule = wdRowHeightAuto
        .Borders.Enable = False
        .LeftPadding = 0
        .RightPadding = 0
        .TopPadding = 0
        .BottomPadding = 0
        .Columns(1).SetWidth side, wdAdjustNone
        .Columns(2).SetWidth width - 2 * side, wdAdjustNone
        .Columns(3).SetWidth side, wdAdjustNone
    End With
    For idx = 1 To 3
        tbl.Cell(1, idx).VerticalAlignment = wdCellAlignVerticalCenter
        With tbl.Cell(1, idx).Range
            .Font.Position = 0
            .Font.Underline = wdUnderlineNone
            With .ParagraphFormat
                .Alignment = IIf(idx = 3, wdAlignParagraphRight, wdAlignParagraphCenter)
                .LeftIndent = 0
                .RightIndent = 0
                .FirstLineIndent = 0
                .SpaceBefore = 0
                .SpaceAfter = 0
                .LineSpacingRule = wdLineSpaceSingle
                .TabStops.ClearAll
            End With
        End With
    Next
    pic.LockAspectRatio = msoTrue
    width = tbl.Cell(1, 2).Width - 1
    If width > 0 And pic.Width > width Then pic.Width = width
    pic.Range.Select
End Sub

Private Sub AlignInCell(ByVal pic As InlineShape, ByVal num As Range)
    Dim width As Single, pos As Single, maxWidth As Single
    With pic.Range.Cells(1)
        width = .Width - .LeftPadding - .RightPadding
    End With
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
    maxWidth = width - 84
    If maxWidth < width * 0.2 Then maxWidth = width * 0.2
    pic.LockAspectRatio = msoTrue
    If pic.Width > maxWidth Then pic.Width = maxWidth
    pic.Range.Document.Range(pic.Range.Start - 1, num.End).Font.Underline = wdUnderlineNone
    pos = (pic.Height - 11) / 2
    If pos < 0 Then pos = 0
    If pos > 300 Then pos = 300
    num.Font.Position = Int(pos)
    pic.Range.Select
End Sub

Private Sub LayoutNumber(ByVal pic As InlineShape, ByVal key As String)
    Dim d As Document, tbl As Table, num As Range, para As Range, fld As Field
    Dim p As Long, first As Long, last As Long, limit As Long, code As String
    Dim inCell As Boolean, paired As Boolean, image As InlineShape
    Set d = pic.Range.Document
    inCell = pic.Range.Information(wdWithInTable)
    p = pic.Range.Start
    code = "SEQ IguanaEq \* ARABIC"
    If d.Bookmarks.Exists(key) Then
        Set num = d.Bookmarks(key).Range
        Set tbl = EquationTable(pic)
        If Not tbl Is Nothing Then
            If num.Start = tbl.Cell(1, 3).Range.Start Then
                FormatRow tbl, pic, num
                Exit Sub
            End If
        End If
        If num.End < p Then
            For Each fld In num.Fields
                If fld.Type = wdFieldSequence Then code = Trim$(fld.code.Text)
            Next
            first = num.Start
            If first > 0 Then
                If d.Range(first - 1, first).Text = ChrW(&H200B) Then first = first - 1
            End If
            d.Range(first, p).Delete
        Else
            If num.Start = p + 3 Then d.Range(p + 1, p + 3).Text = vbTab
            paired = True
        End If
    End If
    p = pic.Range.Start
    first = p
    Set para = pic.Range.Paragraphs(1).Range
    If paired And p > para.Start Then
        If d.Range(p - 1, p).Text = vbTab Then first = first - 1
    End If
    If first > para.Start Then
        d.Range(first, first).InsertBefore vbCr
        first = first + 1
    End If
    If first = pic.Range.Start Then d.Range(first, first).InsertBefore vbTab
    If Not paired Then
        p = pic.Range.End
        d.Range(p, p).InsertAfter vbTab & "( )"
        Set fld = d.Fields.Add(d.Range(p + 2, p + 3), wdFieldEmpty, code, False)
        fld.Update
        d.Bookmarks.Add key, d.Range(p + 1, fld.Result.End + 2)
    End If
    Set num = d.Bookmarks(key).Range
    last = num.End
    If last < pic.Range.Paragraphs(1).Range.End - IIf(inCell, 2, 1) Then d.Range(last, last).InsertAfter vbCr
    If inCell Then
        AlignInCell pic, num
        Exit Sub
    End If
    If first > 0 Then
        If Right$(d.Range(first - 1, first).Text, 1) = Chr(7) Then
            d.Range(first, first).InsertBefore vbCr
            first = first + 1
            last = last + 1
        End If
    End If
    limit = last + 1
    If limit < d.Content.End Then
        If d.Range(limit, limit).Information(wdWithInTable) Then limit = last
    End If
    Set tbl = d.Range(first, limit).ConvertToTable(Separator:=wdSeparateByTabs, NumRows:=1, NumColumns:=3)
    Set image = tbl.Cell(1, 2).Range.InlineShapes(1)
    Set num = tbl.Cell(1, 3).Range
    d.Bookmarks.Add key, d.Range(num.Start, num.End - 1)
    FormatRow tbl, image, d.Bookmarks(key).Range
End Sub

Public Sub IguanaNumber()
    Dim d As Document, pic As InlineShape, key As String, eqLabel As String, undo As Boolean
    On Error GoTo Failed
    Set d = ActiveDocument
    If Selection.InlineShapes.Count <> 1 Or Selection.StoryType <> wdMainTextStory Then Err.Raise 5, , "Select an inline equation in the main body of the document."
    Set pic = Selection.InlineShapes(1)
    key = NumberKey(pic)
    If key = "" Then
        eqLabel = Trim$(InputBox("Equation ID (e.g. eq:energy)", "Number Equation"))
        If eqLabel = "" Then Exit Sub
        key = TagEq & Replace(Replace(Replace(eqLabel, ":", "_"), " ", "_"), "-", "_")
        If Len(key) > 40 Or key Like "*[!a-zA-Z0-9_]*" Then Err.Raise 5, , "Use up to 35 characters without accents."
        If d.Bookmarks.Exists(key) Then Err.Raise 5, , "This ID is already in use."
    End If
    Application.UndoRecord.StartCustomRecord "Number Equation"
    undo = True
    LayoutNumber pic, key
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
