'对文档中所有图片加盖公章
Sub AddOfficialSealImages()
    Dim i As Long, j As Integer, h As Integer, w As Integer, oDoc As Document
    Dim sp As Shape, shaps As Shapes, inps As InlineShapes, inp As InlineShape
    Dim filePath As String, book_name as String, book_basename as String, suffix as String
    Set oDoc = ActiveDocument
    book_name = oDoc.Name
    book_basename = CreateObject("scripting.filesystemobject").getbasename(book_name)
    suffix = Replace(book_name, book_basename, "")
    If suffix <> ".docx" Then
        MsgBox "不支持.doc格式，请先另存为docx格式"
        Exit Sub
    End If
    s = MsgBox("请先清除图片上公章，避免重复盖章", vbYesNoCancel)
    If s = vbNo Or s = vbCancel Then
        Exit Sub
    End If
    Application.ScreenUpdating = False
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "请选择文件"
        .Filters.Clear
        .Filters.Add "公章图片文件", "*.png,*.jpg,*.bmp,*.jpeg"
        .AllowMultiSelect = False
        If .Show = -1 Then
            filePath = .SelectedItems(1)
        Else
            MsgBox "未选择文件"
            Exit Sub
        End If
    End With
    Set shaps = oDoc.Shapes
    For i = shaps.Count To 1 Step -1
        Set sp = shaps.Item(i)
        h = sp.Height
        w = sp.Width
        If h > 124 And w > 124 Then
            With sp.Parent.Shapes.AddPicture(filePath, False, True, w \ 2, h \ 2)
                .WrapFormat.AllowOverlap = False
                .WrapFormat.Type = wdWrapFront
            End With
            j = j + 1
        End If
    Next
    Set inps = oDoc.InlineShapes
    For i = inps.Count To 1 Step -1
        Set inp = inps.Item(i)
        h = inp.Height
        With inp.Range.InlineShapes.AddPicture(filePath, 0, 1).ConvertToShape
            .WrapFormat.Type = wdWrapFront
            .WrapFormat.AllowOverlap = False
            .Top = h \ 2
        End With
        j = j + 1
    Next
    Application.ScreenUpdating = True
    MsgBox ("已加盖公章：" & j & "个，请核对！")
End Sub