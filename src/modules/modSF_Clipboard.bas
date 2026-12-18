Option Explicit

' ============================================================
'  SciPanel - 位置/尺寸/格式剪贴板、图文同缩、全选对象
' ============================================================

Private mHasPos As Boolean
Private mPosL As Single, mPosT As Single

Private mHasRelPos As Boolean
Private mRelX As Single, mRelY As Single

Private mHasW As Boolean, mSavedW As Single
Private mHasH As Boolean, mSavedH As Single

Private mHasShapeFmt As Boolean
Private mSFillVis As Long, mSFillRgb As Long, mSFillTrans As Single
Private mSLineVis As Long, mSLineRgb As Long, mSLineW As Single, mSLineDash As Long, mSLineTrans As Single
Private mHasTextFmt As Boolean
Private mTxtName As String, mTxtSize As Single
Private mTxtBold As Long, mTxtItalic As Long, mTxtUnder As Long
Private mTxtColor As Long, mTxtAlign As Long

Private mHasGrpFmt As Boolean
Private mGrpSrc As Shape

Private Function SFClip_FirstSelected() As Shape
    Dim sr As ShapeRange
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then Exit Function
    If sr.Count >= 1 Then Set SFClip_FirstSelected = sr(1)
End Function

Public Sub SFClip_CopyPosition()
    Dim sh As Shape
    Set sh = SFClip_FirstSelected()
    If sh Is Nothing Then
        SFMsg "请先选中一个对象，再复制位置。"
        Exit Sub
    End If
    mPosL = sh.Left
    mPosT = sh.Top
    mHasPos = True
    SFMsg "已复制位置：" & vbCrLf & "左 " & SFNumStr(mPosL) & " pt，上 " & SFNumStr(mPosT) & " pt"
End Sub

Public Sub SFClip_PastePosition()
    Dim sr As ShapeRange, i As Long, cnt As Long
    If Not mHasPos Then
        SFMsg "还没有复制的位置。请先对对象执行『复制位置』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴位置的对象。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        On Error Resume Next
        sr(i).Left = mPosL
        sr(i).Top = mPosT
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已将位置粘贴到 " & CStr(cnt) & " 个对象。"
End Sub

Public Sub SFClip_SwapPosition()
    Dim sr As ShapeRange
    Dim s1 As Shape, s2 As Shape
    Dim l1 As Single, t1 As Single, l2 As Single, t2 As Single
    Dim c1x As Single, c1y As Single, c2x As Single, c2y As Single
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中 2 个对象，再执行『交换位置』。"
        Exit Sub
    End If
    If sr.Count <> 2 Then
        SFMsg "『交换位置』需要正好选中 2 个对象。"
        Exit Sub
    End If
    Set s1 = sr(1)
    Set s2 = sr(2)
    l1 = s1.Left: t1 = s1.Top
    l2 = s2.Left: t2 = s2.Top
    c1x = l1 + s1.Width / 2: c1y = t1 + s1.Height / 2
    c2x = l2 + s2.Width / 2: c2y = t2 + s2.Height / 2
    s1.Left = c2x - s1.Width / 2
    s1.Top = c2y - s1.Height / 2
    s2.Left = c1x - s2.Width / 2
    s2.Top = c1y - s2.Height / 2
    SFMsg "已交换 2 个对象的位置（按中心对齐）。"
End Sub

Public Sub SFClip_CopyRelPosition()
    Dim sh As Shape
    Dim sw As Single, shh As Single
    Set sh = SFClip_FirstSelected()
    If sh Is Nothing Then
        SFMsg "请先选中一个对象，再复制相对位置。"
        Exit Sub
    End If
    sw = Application.ActivePresentation.PageSetup.SlideWidth
    shh = Application.ActivePresentation.PageSetup.SlideHeight
    If sw <= 0 Or shh <= 0 Then Exit Sub
    mRelX = sh.Left / sw
    mRelY = sh.Top / shh
    mHasRelPos = True
    SFMsg "已复制相对页面的位置：" & vbCrLf & "水平 " & SFNumStr(mRelX * 100) & "%，垂直 " & SFNumStr(mRelY * 100) & "%"
End Sub

Public Sub SFClip_PasteRelPosition()
    Dim sr As ShapeRange, i As Long, cnt As Long
    Dim sw As Single, shh As Single
    If Not mHasRelPos Then
        SFMsg "还没有复制的相对位置。请先执行『复制相对位置』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴相对位置的对象。"
        Exit Sub
    End If
    sw = Application.ActivePresentation.PageSetup.SlideWidth
    shh = Application.ActivePresentation.PageSetup.SlideHeight
    For i = 1 To sr.Count
        On Error Resume Next
        sr(i).Left = mRelX * sw
        sr(i).Top = mRelY * shh
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已按相对页面位置放置 " & CStr(cnt) & " 个对象。"
End Sub

Public Sub SFClip_CopyWidth()
    Dim sh As Shape
    Set sh = SFClip_FirstSelected()
    If sh Is Nothing Then
        SFMsg "请先选中一个对象，再复制宽度。"
        Exit Sub
    End If
    mSavedW = sh.Width
    mHasW = True
    SFMsg "已复制宽度：" & SFNumStr(mSavedW) & " pt"
End Sub

Public Sub SFClip_PasteWidth()
    Dim sr As ShapeRange, i As Long, cnt As Long, wasLocked As Long
    If Not mHasW Then
        SFMsg "还没有复制的宽度。请先执行『复制宽度』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴宽度的对象。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        On Error Resume Next
        wasLocked = sr(i).LockAspectRatio
        sr(i).LockAspectRatio = msoFalse
        sr(i).Width = mSavedW
        sr(i).LockAspectRatio = wasLocked
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已将宽度粘贴到 " & CStr(cnt) & " 个对象（仅改宽度）。"
End Sub

Public Sub SFClip_CopyHeight()
    Dim sh As Shape
    Set sh = SFClip_FirstSelected()
    If sh Is Nothing Then
        SFMsg "请先选中一个对象，再复制高度。"
        Exit Sub
    End If
    mSavedH = sh.Height
    mHasH = True
    SFMsg "已复制高度：" & SFNumStr(mSavedH) & " pt"
End Sub

Public Sub SFClip_PasteHeight()
    Dim sr As ShapeRange, i As Long, cnt As Long, wasLocked As Long
    If Not mHasH Then
        SFMsg "还没有复制的高度。请先执行『复制高度』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴高度的对象。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        On Error Resume Next
        wasLocked = sr(i).LockAspectRatio
        sr(i).LockAspectRatio = msoFalse
        sr(i).Height = mSavedH
        sr(i).LockAspectRatio = wasLocked
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已将高度粘贴到 " & CStr(cnt) & " 个对象（仅改高度）。"
End Sub

Private Sub SFClip_ReadShapeFmt(ByVal sh As Shape)
    On Error Resume Next
    mSFillVis = sh.Fill.Visible
    mSFillRgb = sh.Fill.ForeColor.RGB
    mSFillTrans = sh.Fill.Transparency
    If Err.Number <> 0 Then Err.Clear: mSFillTrans = 0
    mSLineVis = sh.Line.Visible
    mSLineRgb = sh.Line.ForeColor.RGB
    mSLineW = sh.Line.Weight
    mSLineDash = sh.Line.DashStyle
    mSLineTrans = sh.Line.Transparency
    If Err.Number <> 0 Then Err.Clear: mSLineTrans = 0
    On Error GoTo 0
End Sub

Private Sub SFClip_WriteShapeFmt(ByVal sh As Shape)
    On Error Resume Next
    sh.Fill.Visible = mSFillVis
    If mSFillVis = msoTrue Then
        sh.Fill.Solid
        sh.Fill.ForeColor.RGB = mSFillRgb
        sh.Fill.Transparency = mSFillTrans
    End If
    sh.Line.Visible = mSLineVis
    If mSLineVis = msoTrue Then
        sh.Line.ForeColor.RGB = mSLineRgb
        sh.Line.Weight = mSLineW
        sh.Line.DashStyle = mSLineDash
        sh.Line.Transparency = mSLineTrans
    End If
    On Error GoTo 0
End Sub

Public Sub SFClip_CopyShapeFmt()
    Dim sh As Shape, i As Long, sr As ShapeRange
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中一个形状，再复制形状格式。"
        Exit Sub
    End If
    ' 优先取非图片形状
    For i = 1 To sr.Count
        If Not SFIsPicture(sr(i)) Then
            Set sh = sr(i)
            Exit For
        End If
    Next i
    If sh Is Nothing Then Set sh = sr(1)
    SFClip_ReadShapeFmt sh
    mHasShapeFmt = True
    SFMsg "已复制形状格式（填充、线条、透明度、虚线）。选中其他形状后执行『粘贴形状格式』即可套用。"
End Sub

Public Sub SFClip_PasteShapeFmt()
    Dim sr As ShapeRange, i As Long, cnt As Long, skipped As Long
    If Not mHasShapeFmt Then
        SFMsg "还没有复制的形状格式。请先执行『复制形状格式』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴形状格式的对象。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        If SFIsPicture(sr(i)) Then
            skipped = skipped + 1
        Else
            On Error Resume Next
            SFClip_WriteShapeFmt sr(i)
            If Err.Number = 0 Then cnt = cnt + 1
            Err.Clear
            On Error GoTo 0
        End If
    Next i
    SFMsg "已将形状格式粘贴到 " & CStr(cnt) & " 个对象。" & IIf(skipped > 0, vbCrLf & "跳过 " & CStr(skipped) & " 张图片（图片格式请用裁剪与格式组）。", "")
End Sub

Public Sub SFClip_CopyTextFmt()
    Dim sr As ShapeRange, i As Long, sh As Shape
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中一个含文字的对象，再复制文字格式。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        Set sh = sr(i)
        On Error Resume Next
        If sh.HasTextFrame Then
            If sh.TextFrame2.HasText = msoTrue Then
                mTxtName = sh.TextFrame2.TextRange.Font.Name
                mTxtSize = sh.TextFrame2.TextRange.Font.Size
                If mTxtSize <= 0 Then mTxtSize = 12
                mTxtBold = sh.TextFrame2.TextRange.Font.Bold
                mTxtItalic = sh.TextFrame2.TextRange.Font.Italic
                mTxtUnder = sh.TextFrame2.TextRange.Font.UnderlineStyle
                mTxtColor = sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB
                mTxtAlign = sh.TextFrame2.TextRange.ParagraphFormat.Alignment
                mHasTextFmt = True
                Exit For
            End If
        End If
        On Error GoTo 0
    Next i
    If Not mHasTextFmt Then
        SFMsg "所选对象中没有可复制的文字。"
    Else
        SFMsg "已复制文字格式（字体、字号、颜色、加粗/斜体/下划线、对齐）。"
    End If
End Sub

Public Sub SFClip_PasteTextFmt()
    Dim sr As ShapeRange, i As Long, cnt As Long
    If Not mHasTextFmt Then
        SFMsg "还没有复制的文字格式。请先执行『复制文字格式』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴文字格式的对象。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        On Error Resume Next
        If sr(i).HasTextFrame Then
            If sr(i).TextFrame2.HasText = msoTrue Then
                With sr(i).TextFrame2.TextRange.Font
                    If Len(mTxtName) > 0 Then .Name = mTxtName
                    .Size = mTxtSize
                    .Bold = mTxtBold
                    .Italic = mTxtItalic
                    .UnderlineStyle = mTxtUnder
                    .Fill.ForeColor.RGB = mTxtColor
                End With
                sr(i).TextFrame2.TextRange.ParagraphFormat.Alignment = mTxtAlign
                If Err.Number = 0 Then cnt = cnt + 1
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已将文字格式粘贴到 " & CStr(cnt) & " 个对象。"
End Sub

Public Sub SFClip_CopyGroupFmt()
    Dim sr As ShapeRange, i As Long, sh As Shape
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中一个组合对象，再复制组格式。"
        Exit Sub
    End If
    For i = 1 To sr.Count
        If sr(i).Type = msoGroup Then
            Set sh = sr(i)
            Exit For
        End If
    Next i
    If sh Is Nothing Then
        SFMsg "未选中组合对象。请先选中一个组合再复制组格式。"
        Exit Sub
    End If
    Set mGrpSrc = sh
    mHasGrpFmt = True
    SFMsg "已复制组格式（" & CStr(sh.GroupItems.Count) & " 个子对象）。请选中目标组合后执行『粘贴组格式』。"
End Sub

Public Sub SFClip_PasteGroupFmt()
    Dim sr As ShapeRange, i As Long, j As Long, cnt As Long, m As Long
    Dim tgt As Shape, src As Shape
    If Not mHasGrpFmt Then
        SFMsg "还没有复制的组格式。请先执行『复制组格式』。"
        Exit Sub
    End If
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要粘贴组格式的组合。"
        Exit Sub
    End If
    Set src = mGrpSrc
    On Error Resume Next
    m = src.GroupItems.Count
    If Err.Number <> 0 Or m = 0 Then
        Err.Clear
        SFErr "原组合已不存在，请重新复制组格式。"
        Exit Sub
    End If
    On Error GoTo 0
    For i = 1 To sr.Count
        If sr(i).Type = msoGroup Then
            Set tgt = sr(i)
            If tgt.GroupItems.Count = m Then
                For j = 1 To m
                    On Error Resume Next
                    SFClip_ReadShapeFmt src.GroupItems(j)
                    SFClip_WriteShapeFmt tgt.GroupItems(j)
                    Err.Clear
                    On Error GoTo 0
                Next j
                cnt = cnt + 1
            End If
        End If
    Next i
    SFMsg "已将组格式粘贴到 " & CStr(cnt) & " 个组合（子对象数量需一致）。"
End Sub

Public Sub SFClip_ScaleAsk()
    Dim s As String
    s = InputBox("请输入缩放比例（%，例如 80 表示缩小到 80%，120 表示放大到 120%）：", SF_TITLE, "80")
    If Trim$(s) = "" Then Exit Sub
    If Not IsNumeric(Trim$(s)) Then
        SFErr "请输入数字百分比。"
        Exit Sub
    End If
    SFClip_ScaleSelection CDbl(Trim$(s))
End Sub

Public Function SFClip_ScaleSelection(ByVal pct As Double) As Long
    Dim sr As ShapeRange, i As Long, cnt As Long
    Dim x0 As Single, y0 As Single, f As Single
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要缩放的图片/文字/组合对象。"
        SFClip_ScaleSelection = 0
        Exit Function
    End If
    If pct < 5 Or pct > 500 Then
        SFErr "缩放比例需在 5% ~ 500% 之间。"
        SFClip_ScaleSelection = 0
        Exit Function
    End If
    f = CSng(pct / 100)
    x0 = sr(1).Left: y0 = sr(1).Top
    For i = 2 To sr.Count
        If sr(i).Left < x0 Then x0 = sr(i).Left
        If sr(i).Top < y0 Then y0 = sr(i).Top
    Next i
    For i = 1 To sr.Count
        SFClip_ScaleShape sr(i), x0, y0, f
        cnt = cnt + 1
    Next i
    SFMsg "已按 " & SFNumStr(pct) & "% 同步缩放 " & CStr(cnt) & " 个对象（图片/文字字号/线宽）。"
    SFClip_ScaleSelection = cnt
End Function

Private Sub SFClip_ScaleShape(ByVal sh As Shape, ByVal x0 As Single, ByVal y0 As Single, ByVal f As Single)
    Dim wasLocked As Long
    On Error Resume Next
    sh.Left = x0 + (sh.Left - x0) * f
    sh.Top = y0 + (sh.Top - y0) * f
    wasLocked = sh.LockAspectRatio
    sh.LockAspectRatio = msoFalse
    sh.Width = sh.Width * f
    sh.Height = sh.Height * f
    sh.LockAspectRatio = wasLocked
    SFClip_ScaleInner sh, f
    On Error GoTo 0
End Sub

' 组合对象的几何已由组合整体缩放完成，这里只同步字号与线宽
Private Sub SFClip_ScaleInner(ByVal sh As Shape, ByVal f As Single)
    Dim i As Long, c As Shape
    On Error Resume Next
    If sh.Type = msoGroup Then
        For i = 1 To sh.GroupItems.Count
            Set c = sh.GroupItems(i)
            SFClip_ScaleInner c, f
        Next i
    Else
        If sh.HasTextFrame Then
            If sh.TextFrame2.HasText = msoTrue Then
                If sh.TextFrame2.TextRange.Font.Size > 0 Then
                    sh.TextFrame2.TextRange.Font.Size = sh.TextFrame2.TextRange.Font.Size * f
                End If
            End If
        End If
        If sh.Line.Visible = msoTrue Then sh.Line.Weight = sh.Line.Weight * f
    End If
    On Error GoTo 0
End Sub

Public Sub SFSelect_AllText()
    Dim sld As Slide, i As Long, n As Long
    Dim names() As Variant
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Sub
    For i = 1 To sld.Shapes.Count
        If sld.Shapes(i).Type = msoTextBox Then
            n = n + 1
            ReDim Preserve names(1 To n)
            names(n) = sld.Shapes(i).Name
        End If
    Next i
    If n = 0 Then
        SFMsg "当前页没有文本框。"
        Exit Sub
    End If
    sld.Shapes.Range(names).Select
End Sub

Public Sub SFSelect_AllPictures()
    Dim sld As Slide, i As Long, n As Long
    Dim names() As Variant
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Sub
    For i = 1 To sld.Shapes.Count
        If SFIsPicture(sld.Shapes(i)) Then
            n = n + 1
            ReDim Preserve names(1 To n)
            names(n) = sld.Shapes(i).Name
        End If
    Next i
    If n = 0 Then
        SFMsg "当前页没有图片。"
        Exit Sub
    End If
    sld.Shapes.Range(names).Select
End Sub
