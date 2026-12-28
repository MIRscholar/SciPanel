Option Explicit

' ============================================================
'  SciPanel - 公共工具
' ============================================================

Public Const SF_TITLE As String = "SciPanel"
Public Const SF_VERSION As String = "3.6.0"
Public Const SF_KIND As String = "SciFig_Kind"
Public Const SF_NUM As String = "SciFig_Num"
Public Const SF_UI_FONT As String = "Microsoft YaHei UI"

Public Function SFMin(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then
        SFMin = a
    Else
        SFMin = b
    End If
End Function

Public Function SFMax(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then
        SFMax = a
    Else
        SFMax = b
    End If
End Function

Public Function SFClamp01(ByVal v As Double) As Double
    If v < 0 Then
        SFClamp01 = 0
    ElseIf v > 1 Then
        SFClamp01 = 1
    Else
        SFClamp01 = v
    End If
End Function

Public Function SFActiveSlide() As Slide
    On Error Resume Next
    Set SFActiveSlide = Application.ActiveWindow.View.Slide
End Function

Public Function SFSelectionShapes() As ShapeRange
    On Error Resume Next
    If Not Application.ActiveWindow Is Nothing Then
        If Application.ActiveWindow.Selection.Type = ppSelectionShapes Then
            Set SFSelectionShapes = Application.ActiveWindow.Selection.ShapeRange
        End If
    End If
End Function

Public Function SFIsPrismObject(ByVal sh As Shape) As Boolean
    Dim pid As String
    If sh Is Nothing Then Exit Function
    On Error Resume Next
    If sh.Type <> msoEmbeddedOLEObject And sh.Type <> msoLinkedOLEObject Then Exit Function
    pid = CStr(sh.OLEFormat.ProgID)
    On Error GoTo 0
    If InStr(1, pid, "prism", vbTextCompare) > 0 Then SFIsPrismObject = True
    If InStr(1, pid, "graphpad", vbTextCompare) > 0 Then SFIsPrismObject = True
End Function

Public Function SFIsPicture(ByVal sh As Shape) As Boolean
    If sh Is Nothing Then Exit Function
    On Error Resume Next
    If sh.Type = msoPicture Or sh.Type = msoLinkedPicture Then
        SFIsPicture = True
    ElseIf sh.Type = msoEmbeddedOLEObject Or sh.Type = msoLinkedOLEObject Then
        If SFIsPrismObject(sh) Then SFIsPicture = True
    ElseIf sh.Type = msoPlaceholder Then
        If sh.PlaceholderFormat.ContainedType = msoPicture Then SFIsPicture = True
    End If
End Function

Public Function SFIsLine(ByVal sh As Shape) As Boolean
    If sh Is Nothing Then Exit Function
    On Error Resume Next
    SFIsLine = (sh.Type = msoLine)
End Function

' 可用于组图/排列/标签/图注等版面操作的图项：
' 普通图片、Prism 嵌入对象、已组合的对象、插入的形状/文本框/图表等；
' 排除直线与连接线、本插件生成的标注/辅助对象、不可见或过小对象。
Public Function SFIsFigure(ByVal sh As Shape) As Boolean
    Dim k As String
    If sh Is Nothing Then Exit Function
    If SFIsPicture(sh) Then
        SFIsFigure = True
        Exit Function
    End If
    On Error Resume Next
    If sh.Visible <> msoTrue Then Exit Function
    If sh.Width < 1 Or sh.Height < 1 Then Exit Function
    k = SFGetTag(sh, SF_KIND)
    On Error GoTo 0
    If Len(k) > 0 And k <> "InsetGroup" Then Exit Function
    If sh.Type = msoGroup Then
        SFIsFigure = True
        Exit Function
    End If
    If sh.Type = msoLine Then Exit Function
    Select Case sh.Type
        Case msoAutoShape, msoCallout, msoFreeform, msoTextBox, msoChart, msoTable, msoEmbeddedOLEObject, msoLinkedOLEObject
            SFIsFigure = True
    End Select
End Function

Public Sub SFSortReadingOrder(ByRef arr() As Shape, ByVal n As Long)
    Dim i As Long, j As Long
    Dim tmp As Shape
    For i = 2 To n
        Set tmp = arr(i)
        j = i - 1
        Do While j >= 1
            If SFReadBefore(tmp, arr(j)) Then
                Set arr(j + 1) = arr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        Set arr(j + 1) = tmp
    Next i
End Sub

Private Function SFReadBefore(ByVal a As Shape, ByVal b As Shape) As Boolean
    Dim tol As Double
    tol = 0.5 * SFMin(a.Height, b.Height)
    If Abs(a.Top - b.Top) > tol Then
        SFReadBefore = (a.Top < b.Top)
    Else
        SFReadBefore = (a.Left < b.Left)
    End If
End Function

Public Function SFPicturesFromRange(ByVal sr As ShapeRange, Optional ByVal sortOrder As Boolean = True) As Collection
    Dim col As New Collection
    Dim arr() As Shape, n As Long, i As Long
    If sr Is Nothing Then
        Set SFPicturesFromRange = col
        Exit Function
    End If
    For i = 1 To sr.Count
        If SFIsPicture(sr(i)) Then
            n = n + 1
            ReDim Preserve arr(1 To n)
            Set arr(n) = sr(i)
        End If
    Next i
    If sortOrder And n > 1 Then SFSortReadingOrder arr, n
    For i = 1 To n
        col.Add arr(i)
    Next i
    Set SFPicturesFromRange = col
End Function

Public Function SFSelectedPictures(Optional ByVal sortOrder As Boolean = True) As Collection
    Set SFSelectedPictures = SFPicturesFromRange(SFSelectionShapes(), sortOrder)
End Function

Public Function SFFiguresFromRange(ByVal sr As ShapeRange, Optional ByVal sortOrder As Boolean = True) As Collection
    Dim col As New Collection
    Dim arr() As Shape, n As Long, i As Long
    If sr Is Nothing Then
        Set SFFiguresFromRange = col
        Exit Function
    End If
    For i = 1 To sr.Count
        If SFIsFigure(sr(i)) Then
            n = n + 1
            ReDim Preserve arr(1 To n)
            Set arr(n) = sr(i)
        End If
    Next i
    If sortOrder And n > 1 Then SFSortReadingOrder arr, n
    For i = 1 To n
        col.Add arr(i)
    Next i
    Set SFFiguresFromRange = col
End Function

Public Function SFSelectedFigures(Optional ByVal sortOrder As Boolean = True) As Collection
    Set SFSelectedFigures = SFFiguresFromRange(SFSelectionShapes(), sortOrder)
End Function

' 选中范围内有图片则用选中的；否则用当前幻灯片的全部图片
Public Function SFTargetPictures(Optional ByVal sortOrder As Boolean = True) As Collection
    Dim col As New Collection
    Dim arr() As Shape, n As Long, i As Long
    Dim sr As ShapeRange, s As Slide
    Set sr = SFSelectionShapes()
    If Not sr Is Nothing Then
        For i = 1 To sr.Count
            If SFIsPicture(sr(i)) Then
                n = n + 1
                ReDim Preserve arr(1 To n)
                Set arr(n) = sr(i)
            End If
        Next i
    End If
    If n = 0 Then
        Set s = SFActiveSlide()
        If s Is Nothing Then
            Set SFTargetPictures = col
            Exit Function
        End If
        For i = 1 To s.Shapes.Count
            If SFIsPicture(s.Shapes(i)) Then
                n = n + 1
                ReDim Preserve arr(1 To n)
                Set arr(n) = s.Shapes(i)
            End If
        Next i
    End If
    If sortOrder And n > 1 Then SFSortReadingOrder arr, n
    For i = 1 To n
        col.Add arr(i)
    Next i
    Set SFTargetPictures = col
End Function

' 选中范围内有图项则用选中的；否则用当前幻灯片的全部顶层图项（图片/组合/形状）
Public Function SFTargetFigures(Optional ByVal sortOrder As Boolean = True) As Collection
    Dim col As New Collection
    Dim arr() As Shape, n As Long, i As Long
    Dim sr As ShapeRange, s As Slide
    Set sr = SFSelectionShapes()
    If Not sr Is Nothing Then
        For i = 1 To sr.Count
            If SFIsFigure(sr(i)) Then
                n = n + 1
                ReDim Preserve arr(1 To n)
                Set arr(n) = sr(i)
            End If
        Next i
    End If
    If n = 0 Then
        Set s = SFActiveSlide()
        If s Is Nothing Then
            Set SFTargetFigures = col
            Exit Function
        End If
        For i = 1 To s.Shapes.Count
            If SFIsFigure(s.Shapes(i)) Then
                n = n + 1
                ReDim Preserve arr(1 To n)
                Set arr(n) = s.Shapes(i)
            End If
        Next i
    End If
    If sortOrder And n > 1 Then SFSortReadingOrder arr, n
    For i = 1 To n
        col.Add arr(i)
    Next i
    Set SFTargetFigures = col
End Function

Public Function SFSelectedLine() As Shape
    Dim sr As ShapeRange, i As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then Exit Function
    For i = 1 To sr.Count
        If SFIsLine(sr(i)) Then
            Set SFSelectedLine = sr(i)
            Exit Function
        End If
    Next i
End Function

Public Function SFGetTag(ByVal sh As Shape, ByVal key As String) As String
    On Error Resume Next
    SFGetTag = CStr(sh.Tags(key))
End Function

Public Sub SFSetTag(ByVal sh As Shape, ByVal key As String, ByVal val As String)
    On Error Resume Next
    sh.Tags.Add key, val
End Sub

Public Function SFToDbl(ByVal s As String, ByVal def As Double) As Double
    Dim t As String
    t = Trim$(s)
    t = Replace(t, ",", ".")
    If Len(t) = 0 Then
        SFToDbl = def
    ElseIf IsNumeric(t) Then
        SFToDbl = CDbl(t)
    Else
        SFToDbl = def
    End If
End Function

Public Function SFNumStr(ByVal v As Double) As String
    Dim r As Double, s As String
    r = Round(v, 2)
    If Abs(r - CLng(r)) < 0.0001 Then
        SFNumStr = CStr(CLng(r))
    Else
        s = CStr(r)
        s = Replace(s, ",", ".")
        Do While Right$(s, 1) = "0"
            s = Left$(s, Len(s) - 1)
        Loop
        If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
        SFNumStr = s
    End If
End Function

Public Function SFColorFromName(ByVal nm As String) As Long
    Select Case nm
        Case "白色", "white"
            SFColorFromName = RGB(255, 255, 255)
        Case "黑色", "black"
            SFColorFromName = RGB(0, 0, 0)
        Case "红色", "red"
            SFColorFromName = RGB(220, 40, 40)
        Case "蓝色", "blue"
            SFColorFromName = RGB(0, 90, 200)
        Case "灰色", "gray"
            SFColorFromName = RGB(120, 120, 120)
        Case "黄色", "yellow"
            SFColorFromName = RGB(230, 180, 0)
        Case Else
            SFColorFromName = RGB(0, 0, 0)
    End Select
End Function

Public Sub SFInitForm(ByVal frm As Object)
    Dim c As Object
    On Error Resume Next
    For Each c In frm.Controls
        If TypeName(c) = "ComboBox" Then SFInitComboFromTag c
        c.Font.Name = SF_UI_FONT
        c.Font.Size = 9
    Next c
    On Error GoTo 0
    On Error Resume Next
    frm.lblTitle.Font.Bold = True
    frm.lblTitle.Font.Size = 11
    For Each c In frm.Controls
        If Left$(c.Name, 7) = "lblHead" Then
            c.Font.Bold = True
        End If
    Next c
    On Error GoTo 0
End Sub

' 在运行时从控件的 Tag 恢复下拉列表项（设计器 AddItem 的项目不会随窗体保存）
Private Sub SFInitComboFromTag(ByVal c As Object)
    Dim tg As String, items() As String, i As Long
    Dim sel As String, found As Boolean
    tg = CStr(c.Tag)
    If Left$(tg, 8) <> "SFITEMS:" Then Exit Sub
    If c.ListCount > 0 Then Exit Sub
    sel = CStr(c.Text)
    items = Split(Mid$(tg, 9), "|")
    For i = LBound(items) To UBound(items)
        c.AddItem items(i)
    Next i
    If c.ListCount > 0 Then
        For i = 0 To c.ListCount - 1
            If CStr(c.List(i)) = sel Then
                c.ListIndex = i
                found = True
                Exit For
            End If
        Next i
        If Not found Then c.ListIndex = 0
    End If
End Sub

' 临时创建一个自动适应文字的文本框，用于测量文字尺寸（调用方负责删除）
Public Function SFMeasureText(ByVal sld As Slide, ByVal txt As String, ByVal fontName As String, ByVal fontSize As Single, ByVal bold As Boolean) As Shape
    Dim tb As Shape
    Set tb = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, 10, 10)
    With tb.TextFrame
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .WordWrap = msoFalse
        .AutoSize = ppAutoSizeShapeToFitText
        .TextRange.Text = txt
        With .TextRange.Font
            .Name = fontName
            .Size = fontSize
            If bold Then
                .Bold = msoTrue
            Else
                .Bold = msoFalse
            End If
            .Color.RGB = RGB(0, 0, 0)
        End With
    End With
    Set SFMeasureText = tb
End Function

Public Function SFAutoLabelSize(ByVal picHeight As Single) As Single
    Dim v As Single
    v = CSng(Round(picHeight * 0.06))
    If v < 9 Then v = 9
    If v > 16 Then v = 16
    SFAutoLabelSize = v
End Function

Public Function SFPngSize(ByVal path As String, ByRef w As Long, ByRef h As Long) As Boolean
    Dim f As Integer, b(0 To 23) As Byte
    On Error GoTo Eh
    f = FreeFile
    Open path For Binary As #f
    Get #f, , b
    Close #f
    If b(0) = 137 And b(1) = 80 And b(2) = 78 And b(3) = 71 Then
        w = CLng(CLng(b(16)) * 16777216# + CLng(b(17)) * 65536# + CLng(b(18)) * 256# + b(19))
        h = CLng(CLng(b(20)) * 16777216# + CLng(b(21)) * 65536# + CLng(b(22)) * 256# + b(23))
        If w > 0 And h > 0 Then SFPngSize = True
    End If
    Exit Function
Eh:
    On Error Resume Next
    Close #f
End Function

Public Sub SFMsg(ByVal msg As String)
    MsgBox msg, vbInformation, SF_TITLE
End Sub

Public Sub SFErr(ByVal msg As String)
    MsgBox msg, vbExclamation, SF_TITLE
End Sub
