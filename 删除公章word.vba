'删除文档中所有盖公章
Sub DelAllOfficialSealImages()
    Dim i As Long, h As Integer, w As Integer, j As Integer, s As String
    Dim sp As Shape, shaps As Shapes, inps As InlineShapes, inp As InlineShape
	Dim oDoc As Document, book_name As String, book_basename As String, suffix As String
    Set oDoc = ActiveDocument
    book_name = oDoc.Name
    book_basename = CreateObject("scripting.filesystemobject").getbasename(book_name)
    suffix = Replace(book_name, book_basename, "")
    If suffix <> ".docx" Then
        MsgBox "不支持.doc格式，请先另存为docx格式"
        Exit Sub
    End If	
    s = MsgBox("确定要删除公章吗？", vbYesNoCancel)
    If s = vbNo Or s = vbCancel Then
        Exit Sub
    End If
    Set shaps = oDoc.Shapes
    For i = shaps.Count To 1 Step -1
        Set sp = shaps.Item(i)
        h = sp.Height
        w = sp.Width
        If (h > 119 And h < 124) And (w > 119 And w < 124) Then
            sp.Delete
            j = j + 1
        End If
    Next
    Set inps = oDoc.InlineShapes
    For i = inps.Count To 1 Step -1
        Set inp = inps.Item(i)
        h = inp.Height
        w = inp.Width
        If (h > 119 And h < 124) And (w > 119 And w < 124) Then
            inp.Delete
            j = j + 1
        End If
    Next
    MsgBox ("已删除公章：" & j & "个，请核对！")
End Sub