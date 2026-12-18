Option Explicit

' ============================================================
'  SciPanel - 制作放大图（局部放大插图）
'  用法：选中 1 张图片 → 在对话窗预览图上拖动框选放大区域
'        可选自动匹配（左右同高/上下同宽）或手动倍数
' ============================================================

Public Function SFInset_AutoFactor(ByVal selW As Single, ByVal selH As Single, ByVal dirKey As String) As Single
    ' selW/selH 为选区占图片可见区域的比例（0~1）
    If selW <= 0.0001 Or selH <= 0.0001 Then Exit Function
    If dirKey = "left" Or dirKey = "right" Then
        SFInset_AutoFactor = CSng(1# / selH)
    Else
        SFInset_AutoFactor = CSng(1# / selW)
    End If
End Function

Public Function SFInset_ResolveSelection(ByRef pic As Shape, ByRef roi As Shape) As Boolean
    Dim sr As ShapeRange, i As Long, nPic As Long
    Set pic = Nothing
    Set roi = Nothing
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then Exit Function
    For i = 1 To sr.Count
        If SFIsPicture(sr(i)) Then
            nPic = nPic + 1
            If nPic = 1 Then Set pic = sr(i)
        ElseIf Not SFIsLine(sr(i)) Then
            If roi Is Nothing Then Set roi = sr(i)
        End If
    Next i
    If nPic <> 1 Then
        Set pic = Nothing
        Set roi = Nothing
        Exit Function
    End If
    SFInset_ResolveSelection = True
End Function

Public Function SFInset_PreparePreview(ByVal pic As Shape, ByVal outImg As String) As Boolean
    Dim tmpP As Presentation, tmpSld As Slide, pr As ShapeRange
    Dim sc As Single, pxW As Long, pxH As Long
    On Error GoTo Eh
    If pic Is Nothing Then Exit Function
    If pic.Width <= 0.01 Or pic.Height <= 0.01 Then Exit Function
    sc = 1#
    If pic.Width > 1400 Or pic.Height > 1400 Then
        sc = 1400 / SFMax(pic.Width, pic.Height)
    End If
    Set tmpP = Presentations.Add(msoFalse)
    tmpP.PageSetup.SlideWidth = pic.Width * sc
    tmpP.PageSetup.SlideHeight = pic.Height * sc
    Set tmpSld = tmpP.Slides.Add(1, 12)
    pic.Copy
    Set pr = tmpSld.Shapes.Paste
    If pr Is Nothing Then GoTo Clean
    If pr.Count = 0 Then GoTo Clean
    pr(1).Left = 0
    pr(1).Top = 0
    pr(1).Width = pic.Width * sc
    pr(1).Height = pic.Height * sc
    tmpSld.FollowMasterBackground = msoFalse
    tmpSld.Background.Fill.Solid
    tmpSld.Background.Fill.Transparency = 0
    tmpSld.Background.Fill.ForeColor.RGB = RGB(255, 255, 255)
    If Len(Dir$(outImg)) > 0 Then Kill outImg
    If pic.Width >= pic.Height Then
        pxW = 900
        pxH = CLng(Int(900# * pic.Height / pic.Width + 0.5))
    Else
        pxH = 900
        pxW = CLng(Int(900# * pic.Width / pic.Height + 0.5))
    End If
    If pxW < 10 Then pxW = 10
    If pxH < 10 Then pxH = 10
    tmpSld.Export outImg, "JPG", pxW, pxH
    SFInset_PreparePreview = (Len(Dir$(outImg)) > 0)
Clean:
    On Error Resume Next
    If Not tmpP Is Nothing Then
        tmpP.Saved = msoTrue
        tmpP.Close
    End If
    Exit Function
Eh:
    On Error Resume Next
    If Not tmpP Is Nothing Then
        tmpP.Saved = msoTrue
        tmpP.Close
    End If
End Function

Public Function SFInset_ApplyFromDialog(ByVal pic As Shape, ByVal initRoi As Shape, ByVal selX As Single, ByVal selY As Single, ByVal selW As Single, ByVal selH As Single, ByVal autoMode As Boolean, ByVal factor As Single, ByVal dirKey As String, ByVal gap As Single, ByVal colorName As String, ByVal lineW As Single, ByVal drawLines As Boolean, ByVal keepROI As Boolean, ByVal addLabel As Boolean) As Long
    Dim sld As Slide, roi As Shape
    Dim roiL As Single, roiT As Single, roiW As Single, roiH As Single
    Dim effFactor As Single, labelFactor As Single
    On Error GoTo Eh
    If pic Is Nothing Then Exit Function
    If selX < 0 Then selX = 0
    If selY < 0 Then selY = 0
    If selX + selW > 1 Then selW = 1 - selX
    If selY + selH > 1 Then selH = 1 - selY
    If selW <= 0.001 Or selH <= 0.001 Then
        SFErr "选区太小，请重新框选要放大的区域。"
        Exit Function
    End If
    If autoMode Then
        effFactor = SFInset_AutoFactor(selW, selH, dirKey)
        labelFactor = effFactor
        addLabel = True
    Else
        If factor <= 0 Then factor = 2
        effFactor = factor
        labelFactor = factor
    End If
    If effFactor <= 0.01 Then
        SFErr "无法计算放大倍数，请重新框选区域或改用手动倍数。"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    roiL = pic.Left + selX * pic.Width
    roiT = pic.Top + selY * pic.Height
    roiW = selW * pic.Width
    roiH = selH * pic.Height
    Set roi = sld.Shapes.AddShape(msoShapeRectangle, roiL, roiT, roiW, roiH)
    roi.Name = "SciFig_ROI_" & CStr(roi.Id)
    On Error Resume Next
    roi.Fill.Visible = msoFalse
    roi.Line.Visible = msoTrue
    If Not initRoi Is Nothing Then
        If initRoi.Name <> roi.Name Then initRoi.Delete
    End If
    On Error GoTo Eh
    SFInset_ApplyFromDialog = SFInset_ApplyCore(pic, roi, effFactor, labelFactor, dirKey, gap, colorName, lineW, drawLines, keepROI, addLabel)
    Exit Function
Eh:
    SFErr "操作失败：" & Err.Description
End Function

Public Sub SFInset_Apply(ByVal factor As Single, ByVal dirKey As String, ByVal gap As Single, ByVal colorName As String, ByVal lineW As Single, ByVal drawLines As Boolean, ByVal keepROI As Boolean, ByVal addLabel As Boolean)
    Dim pic As Shape, roi As Shape
    If factor <= 0 Then factor = 2
    If Not SFInset_ResolveSelection(pic, roi) Or roi Is Nothing Then
        SFMsg "请先同时选中 1 张图片和 1 个矩形选区框（按住 Ctrl 依次点击），再执行『制作放大图』。"
        Exit Sub
    End If
    SFInset_ApplyCore pic, roi, factor, factor, dirKey, gap, colorName, lineW, drawLines, keepROI, addLabel
End Sub

Private Function SFInset_ApplyCore(ByVal pic As Shape, ByVal roi As Shape, ByVal factor As Single, ByVal labelFactor As Single, ByVal dirKey As String, ByVal gap As Single, ByVal colorName As String, ByVal lineW As Single, ByVal drawLines As Boolean, ByVal keepROI As Boolean, ByVal addLabel As Boolean) As Long
    Dim sld As Slide
    Dim inset As Shape, grp As Shape
    Dim dupR As ShapeRange
    Dim i As Long
    Dim nw As Single, nh As Single
    Dim cl As Single, ct As Single, cr As Single, cb As Single
    Dim visW As Single, visH As Single
    Dim xu1 As Single, xu2 As Single, yu1 As Single, yu2 As Single
    Dim rNL As Single, rNR As Single, rNT As Single, rNB As Single
    Dim newCL As Single, newCR As Single, newCT As Single, newCB As Single
    Dim targetW As Single, targetH As Single
    Dim newL As Single, newT As Single
    Dim sw As Single, shh As Single, mg As Single
    Dim lineRGB As Long, roiRGB As Long, noBorder As Boolean
    Dim names() As Variant, k As Long
    Dim ln As Shape, lb As Shape, tb As Shape
    Dim wasLocked As Long

    If factor <= 0 Then factor = 2
    If pic Is Nothing Or roi Is Nothing Then Exit Function
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function

    If roi.Left < pic.Left - 1.5 Or roi.Top < pic.Top - 1.5 Or roi.Left + roi.Width > pic.Left + pic.Width + 1.5 Or roi.Top + roi.Height > pic.Top + pic.Height + 1.5 Then
        SFErr "选区框必须完全位于图片范围内。"
        Exit Function
    End If

    SFPic_GetCropPoint pic, nw, nh, cl, ct, cr, cb
    visW = nw - cl - cr
    visH = nh - ct - cb
    If visW <= 0.01 Or visH <= 0.01 Then
        SFErr "图片当前裁剪范围无效，无法制作放大图。"
        Exit Function
    End If
    xu1 = CSng(SFClamp01((roi.Left - pic.Left) / pic.Width))
    xu2 = CSng(SFClamp01((roi.Left + roi.Width - pic.Left) / pic.Width))
    yu1 = CSng(SFClamp01((roi.Top - pic.Top) / pic.Height))
    yu2 = CSng(SFClamp01((roi.Top + roi.Height - pic.Top) / pic.Height))
    If xu2 - xu1 < 0.01 Or yu2 - yu1 < 0.01 Then
        SFErr "选区框太小，请重新框选要放大的区域。"
        Exit Function
    End If
    ' 把选区框换算为原始图片原生坐标下的裁剪范围
    rNL = cl + xu1 * visW
    rNR = cl + xu2 * visW
    rNT = ct + yu1 * visH
    rNB = ct + yu2 * visH
    newCL = rNL
    newCR = nw - rNR
    newCT = rNT
    newCB = nh - rNB

    targetW = roi.Width * factor
    targetH = roi.Height * factor

    Set dupR = pic.Duplicate
    Set inset = dupR(1)
    ' 只保留选区框内的画面，再放大到 选区×倍数
    SFPic_SetCropPoint inset, newCL, newCT, newCR, newCB, nw, nh, False
    wasLocked = inset.LockAspectRatio
    inset.LockAspectRatio = msoFalse
    inset.Width = targetW
    inset.Height = targetH
    inset.LockAspectRatio = wasLocked

    noBorder = (colorName = "无边框")
    If noBorder Then
        lineRGB = RGB(120, 120, 120)
        inset.Line.Visible = msoFalse
    Else
        lineRGB = SFColorFromName(colorName)
        inset.Line.Visible = msoTrue
        inset.Line.ForeColor.RGB = lineRGB
        inset.Line.Weight = SFMax(0.25, lineW)
        inset.Line.DashStyle = msoLineSolid
    End If

    Select Case dirKey
        Case "left"
            newL = pic.Left - gap - targetW
            newT = pic.Top
        Case "bottom"
            newL = pic.Left + (pic.Width - targetW) / 2
            newT = pic.Top + pic.Height + gap
        Case "top"
            newL = pic.Left + (pic.Width - targetW) / 2
            newT = pic.Top - gap - targetH
        Case Else
            newL = pic.Left + pic.Width + gap
            newT = pic.Top
    End Select

    sw = Application.ActivePresentation.PageSetup.SlideWidth
    shh = Application.ActivePresentation.PageSetup.SlideHeight
    mg = 6
    If newL + targetW > sw - mg Then newL = SFMax(mg, sw - mg - targetW)
    If newL < mg Then newL = mg
    If newT + targetH > shh - mg Then newT = SFMax(mg, shh - mg - targetH)
    If newT < mg Then newT = mg
    inset.Left = newL
    inset.Top = newT
    inset.Name = "SciFig_Inset_" & CStr(inset.Id)
    SFSetTag inset, SF_KIND, "InsetGroup"
    SFSetTag inset, "SciFig_Factor", SFNumStr(labelFactor)

    ' 把选区框样式统一为透明无填充 + 细边框
    On Error Resume Next
    roi.Fill.Visible = msoFalse
    If noBorder Then
        roiRGB = RGB(120, 120, 120)
    Else
        roiRGB = lineRGB
    End If
    roi.Line.Visible = msoTrue
    roi.Line.ForeColor.RGB = roiRGB
    roi.Line.Weight = 1.25
    roi.Line.DashStyle = msoLineSolid
    On Error GoTo 0

    ReDim names(1 To 12)
    k = 1
    names(k) = inset.Name

    If drawLines Then
        Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single
        For i = 1 To 2
            If dirKey = "left" Then
                If i = 1 Then
                    x1 = roi.Left: y1 = roi.Top: x2 = inset.Left + inset.Width: y2 = inset.Top
                Else
                    x1 = roi.Left: y1 = roi.Top + roi.Height: x2 = inset.Left + inset.Width: y2 = inset.Top + inset.Height
                End If
            ElseIf dirKey = "bottom" Then
                If i = 1 Then
                    x1 = roi.Left: y1 = roi.Top + roi.Height: x2 = inset.Left: y2 = inset.Top
                Else
                    x1 = roi.Left + roi.Width: y1 = roi.Top + roi.Height: x2 = inset.Left + inset.Width: y2 = inset.Top
                End If
            ElseIf dirKey = "top" Then
                If i = 1 Then
                    x1 = roi.Left: y1 = roi.Top: x2 = inset.Left: y2 = inset.Top + inset.Height
                Else
                    x1 = roi.Left + roi.Width: y1 = roi.Top: x2 = inset.Left + inset.Width: y2 = inset.Top + inset.Height
                End If
            Else
                If i = 1 Then
                    x1 = roi.Left + roi.Width: y1 = roi.Top: x2 = inset.Left: y2 = inset.Top
                Else
                    x1 = roi.Left + roi.Width: y1 = roi.Top + roi.Height: x2 = inset.Left: y2 = inset.Top + inset.Height
                End If
            End If
            Set ln = sld.Shapes.AddLine(x1, y1, x2, y2)
            ln.Line.Visible = msoTrue
            ln.Line.ForeColor.RGB = lineRGB
            ln.Line.Weight = 0.75
            ln.Line.DashStyle = msoLineDash
            ln.Name = "SciFig_InsetLine_" & CStr(ln.Id)
            k = k + 1
            names(k) = ln.Name
        Next i
    End If

    If addLabel Then
        Dim fs As Single, lf As Single
        lf = labelFactor
        If lf <= 0 Then lf = factor
        fs = SFMax(9, SFMin(16, CSng(Round(inset.Height * 0.06))))
        Set tb = SFMeasureText(sld, "×" & SFNumStr(lf), "Arial", fs, True)
        tb.TextFrame.TextRange.Font.Color.RGB = RGB(0, 0, 0)
        tb.Left = inset.Left
        tb.Top = inset.Top - tb.Height - 2
        If tb.Top < 0 Then tb.Top = inset.Top + 4
        If tb.Top < 0 Then tb.Top = 0
        tb.Name = "SciFig_InsetLabel_" & CStr(tb.Id)
        k = k + 1
        names(k) = tb.Name
    End If

    If keepROI Then
        SFSetTag roi, SF_KIND, "ROI"
    Else
        roi.Delete
    End If

    If k >= 2 Then
        ReDim Preserve names(1 To k)
        On Error Resume Next
        Set grp = sld.Shapes.Range(names).Group
        If Not grp Is Nothing Then
            grp.Name = "SciFig_InsetGroup_" & CStr(grp.Id)
            SFSetTag grp, SF_KIND, "InsetGroup"
        End If
        On Error GoTo 0
    End If
    SFInset_ApplyCore = 1
End Function
