Option Explicit

' ============================================================
'  SciPanel - 面板标签
' ============================================================

Public Function SFLabel_SeqText(ByVal idx As Long, ByVal seqType As String, ByVal prefix As String) As String
    Dim nm As String
    Select Case seqType
        Case "upper"
            nm = SFAlpha(idx, True)
        Case "lower"
            nm = SFAlpha(idx, False)
        Case "num2"
            nm = Format$(idx, "00")
        Case Else
            nm = CStr(idx)
    End Select
    SFLabel_SeqText = prefix & nm
End Function

Private Function SFAlpha(ByVal n As Long, ByVal upper As Boolean) As String
    Dim s As String, r As Long, c As Long
    r = n
    Do While r > 0
        r = r - 1
        c = (r Mod 26) + 1
        s = Chr$(64 + c) & s
        r = r \ 26
    Loop
    If Not upper Then s = LCase$(s)
    SFAlpha = s
End Function

Public Function SFLabel_Create(ByVal sld As Slide, ByVal pic As Shape, ByVal txt As String, ByVal posKey As String, ByVal styleKey As String, ByVal fontName As String, ByVal fontSize As Single, ByVal offset As Single) As Shape
    Dim sh As Shape
    Dim vSize As Single
    If fontSize <= 0 Then vSize = SFAutoLabelSize(pic.Height) Else vSize = fontSize
    If Len(fontName) = 0 Then fontName = "Arial"

    If styleKey = "badgeWhite" Or styleKey = "badgeBlack" Then
        Set sh = SFLabel_CreateBadge(sld, txt, styleKey, fontName, vSize)
    Else
        Set sh = SFMeasureText(sld, txt, fontName, vSize, True)
        With sh.TextFrame
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .WordWrap = msoFalse
            .AutoSize = ppAutoSizeShapeToFitText
            If styleKey = "plainWhite" Then
                .TextRange.Font.Color.RGB = RGB(255, 255, 255)
            Else
                .TextRange.Font.Color.RGB = RGB(0, 0, 0)
            End If
        End With
        sh.Fill.Visible = msoFalse
        sh.Line.Visible = msoFalse
    End If

    Dim l As Single, t As Single
    Select Case posKey
        Case "outTL"
            l = pic.Left
            t = pic.Top - sh.Height - offset
        Case "inTL"
            l = pic.Left + offset
            t = pic.Top + offset
        Case "inTR"
            l = pic.Left + pic.Width - sh.Width - offset
            t = pic.Top + offset
        Case "inBL"
            l = pic.Left + offset
            t = pic.Top + pic.Height - sh.Height - offset
        Case Else
            l = pic.Left + offset
            t = pic.Top + offset
    End Select
    If t < 0 Then t = 0
    If l < 0 Then l = 0
    sh.Left = l
    sh.Top = t
    sh.Name = "SciFig_Label_" & Format$(Now, "hhnnss") & "_" & CStr(sld.Shapes.Count) & "_" & CStr(Int(Rnd() * 10000))
    SFSetTag sh, SF_KIND, "PanelLabel"
    SFSetTag sh, "SciFig_Pos", posKey
    SFSetTag sh, "SciFig_Style", styleKey
    SFSetTag sh, "SciFig_Font", fontName
    SFSetTag sh, "SciFig_Size", CStr(vSize)
    SFSetTag sh, "SciFig_Off", CStr(offset)
    Set SFLabel_Create = sh
End Function

Private Function SFLabel_CreateBadge(ByVal sld As Slide, ByVal txt As String, ByVal styleKey As String, ByVal fontName As String, ByVal vSize As Single) As Shape
    Dim tb As Shape, sh As Shape
    Dim tw As Single, th As Single
    Dim bw As Single, bh As Single
    Dim txtColor As Long, fillColor As Long
    Dim useOval As Boolean

    Set tb = SFMeasureText(sld, txt, fontName, vSize, True)
    tw = tb.Width
    th = tb.Height
    tb.Delete

    If styleKey = "badgeWhite" Then
        fillColor = RGB(255, 255, 255)
        txtColor = RGB(0, 0, 0)
        bw = tw + vSize * 0.75
        bh = SFMax(th + vSize * 0.45, vSize * 1.6)
        useOval = False
    Else
        fillColor = RGB(0, 0, 0)
        txtColor = RGB(255, 255, 255)
        If Len(txt) <= 1 Then
            bw = SFMax(vSize * 1.8, tw + vSize * 0.7)
            bh = SFMax(vSize * 1.8, th + vSize * 0.45)
            useOval = True
        Else
            bw = tw + vSize * 0.85
            bh = SFMax(th + vSize * 0.5, vSize * 1.7)
            useOval = False
        End If
    End If

    If useOval Then
        Set sh = sld.Shapes.AddShape(msoShapeOval, 0, 0, bw, bh)
    Else
        Set sh = sld.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, bw, bh)
        sh.Adjustments.Item(1) = 0.28
    End If
    sh.Fill.Visible = msoTrue
    sh.Fill.ForeColor.RGB = fillColor
    sh.Fill.Transparency = 0
    sh.Line.Visible = msoFalse
    With sh.TextFrame2
        .WordWrap = msoFalse
        .AutoSize = 0
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        With .TextRange.Font
            .Name = fontName
            .Size = vSize
            .Bold = msoTrue
            .Fill.ForeColor.RGB = txtColor
        End With
    End With
    sh.Width = bw
    sh.Height = bh
    Set SFLabel_CreateBadge = sh
End Function

Public Function SFLabel_AddToPictures(ByVal pics As Collection, ByVal seqType As String, ByVal startIdx As Long, ByVal prefix As String, ByVal posKey As String, ByVal styleKey As String, ByVal fontName As String, ByVal fontSize As Single, ByVal offset As Single, Optional ByVal targetSlide As Slide = Nothing) As Collection
    Dim col As New Collection
    Dim sld As Slide, pic As Shape, sh As Shape
    Dim i As Long, idx As Long
    If pics.Count = 0 Then
        Set SFLabel_AddToPictures = col
        Exit Function
    End If
    If targetSlide Is Nothing Then Set sld = SFActiveSlide() Else Set sld = targetSlide
    If sld Is Nothing Then
        Set SFLabel_AddToPictures = col
        Exit Function
    End If
    idx = startIdx
    For i = 1 To pics.Count
        Set pic = pics(i)
        Set sh = SFLabel_Create(sld, pic, SFLabel_SeqText(idx, seqType, prefix), posKey, styleKey, fontName, fontSize, offset)
        SFSetTag sh, "SciFig_Seq", seqType
        SFSetTag sh, "SciFig_Pfx", prefix
        col.Add sh
        idx = idx + 1
    Next i
    Set SFLabel_AddToPictures = col
End Function

Private Sub SFLabel_Collect(ByVal shapes As Object, ByVal pics As Collection, ByVal lbls As Collection)
    Dim i As Long, sh As Shape
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If SFGetTag(sh, SF_KIND) = "PanelLabel" Then
            lbls.Add sh
        ElseIf SFIsFigure(sh) Then
            pics.Add sh
        End If
        If sh.Type = msoGroup Then SFLabel_CollectLabels sh.GroupItems, lbls
    Next i
End Sub

Private Sub SFLabel_CollectLabels(ByVal shapes As Object, ByVal lbls As Collection)
    Dim i As Long, sh As Shape
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If SFGetTag(sh, SF_KIND) = "PanelLabel" Then lbls.Add sh
        If sh.Type = msoGroup Then SFLabel_CollectLabels sh.GroupItems, lbls
    Next i
End Sub

Private Function SFLabel_InferSeq(ByVal txt As String, ByRef pfx As String) As String
    Dim t As String, i As Long, k As Long
    t = Trim$(txt)
    pfx = ""
    If Len(t) = 0 Then
        SFLabel_InferSeq = "upper"
        Exit Function
    End If
    ' 分离末尾的字母/数字流水号
    i = Len(t)
    Do While i >= 1
        If InStr(1, "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz", Mid$(t, i, 1), vbBinaryCompare) > 0 Then
            i = i - 1
        Else
            Exit Do
        End If
    Loop
    pfx = Left$(t, i)
    k = Len(t) - i
    If k = 0 Then
        SFLabel_InferSeq = "upper"
        Exit Function
    End If
    t = Mid$(t, i + 1)
    If IsNumeric(t) Then
        If Len(t) >= 2 And Left$(t, 1) = "0" Then
            SFLabel_InferSeq = "num2"
        Else
            SFLabel_InferSeq = "num"
        End If
    ElseIf t = LCase$(t) Then
        SFLabel_InferSeq = "lower"
    Else
        SFLabel_InferSeq = "upper"
    End If
End Function

' 按图片阅读顺序重新编号已有面板标签（不改变样式、位置与前缀）
Public Sub SFLabel_Update()
    Dim sld As Slide
    Dim pics As New Collection, lbls As New Collection
    Dim arr() As Shape, n As Long, i As Long, j As Long
    Dim lblArr() As Shape, nl As Long
    Dim used() As Boolean
    Dim pic As Shape, lb As Shape
    Dim best As Long, bestD As Double, dx As Double, dy As Double, d As Double
    Dim cxl As Single, cyl As Single
    Dim seqType As String, pfx As String, newTxt As String
    Dim idx As Long, cnt As Long
    Dim txt As String

    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Sub
    SFLabel_Collect sld.Shapes, pics, lbls
    If lbls.Count = 0 Then
        SFMsg "当前页没有由本插件添加的面板标签。"
        Exit Sub
    End If
    If pics.Count = 0 Then
        SFMsg "当前页没有图片，无法按图片顺序更新标签。"
        Exit Sub
    End If
    n = pics.Count
    ReDim arr(1 To n)
    For i = 1 To n
        Set arr(i) = pics(i)
    Next i
    SFSortReadingOrder arr, n
    nl = lbls.Count
    ReDim lblArr(1 To nl)
    ReDim used(1 To nl)
    For i = 1 To nl
        Set lblArr(i) = lbls(i)
    Next i

    idx = 1
    For i = 1 To n
        Set pic = arr(i)
        best = 0
        bestD = 0
        For j = 1 To nl
            If Not used(j) Then
                Set lb = lblArr(j)
                cxl = lb.Left + lb.Width / 2
                cyl = lb.Top + lb.Height / 2
                ' 计算标签中心到图片矩形的距离
                If cxl < pic.Left Then
                    dx = pic.Left - cxl
                ElseIf cxl > pic.Left + pic.Width Then
                    dx = cxl - (pic.Left + pic.Width)
                Else
                    dx = 0
                End If
                If cyl < pic.Top Then
                    dy = pic.Top - cyl
                ElseIf cyl > pic.Top + pic.Height Then
                    dy = cyl - (pic.Top + pic.Height)
                Else
                    dy = 0
                End If
                d = dx * dx + dy * dy
                If best = 0 Or d < bestD Then
                    best = j: bestD = d
                End If
            End If
        Next j
        ' 该标签归属最近图片；若距离在合理范围（不超过图片最大边 60%）
        If best > 0 Then
            If bestD <= (SFMax(pic.Width, pic.Height) * 0.6) ^ 2 Then
                Set lb = lblArr(best)
                used(best) = True
                seqType = SFGetTag(lb, "SciFig_Seq")
                pfx = SFGetTag(lb, "SciFig_Pfx")
                If Len(seqType) = 0 Then
                    txt = ""
                    On Error Resume Next
                    txt = lb.TextFrame.TextRange.Text
                    On Error GoTo 0
                    seqType = SFLabel_InferSeq(txt, pfx)
                End If
                newTxt = SFLabel_SeqText(idx, seqType, pfx)
                On Error Resume Next
                lb.TextFrame.TextRange.Text = newTxt
                On Error GoTo 0
                idx = idx + 1
                cnt = cnt + 1
            End If
        End If
    Next i
    SFMsg "已按图片阅读顺序更新 " & CStr(cnt) & " 个面板标签。"
End Sub

Public Sub SFLabel_Apply(ByVal seqType As String, ByVal startIdx As Long, ByVal prefix As String, ByVal posKey As String, ByVal styleKey As String, ByVal fontName As String, ByVal fontSize As Single, ByVal offset As Single)
    Dim pics As Collection
    Set pics = SFTargetFigures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片、组合或形状。请选中要处理的对象，或切换到包含图片/形状的幻灯片。"
        Exit Sub
    End If
    SFLabel_AddToPictures pics, seqType, startIdx, prefix, posKey, styleKey, fontName, fontSize, offset
End Sub
