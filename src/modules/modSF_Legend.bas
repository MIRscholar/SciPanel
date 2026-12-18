Option Explicit

' ============================================================
'  SciPanel - 图例生成
'  来源：选中形状填充色 / 期刊配色 / 荧光通道配色
' ============================================================

Private Sub SFLegend_Collect(ByVal shapes As Object, ByRef arr() As Shape, ByRef n As Long)
    Dim i As Long, sh As Shape, c As Long
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If sh.Type = msoGroup Then
            SFLegend_Collect sh.GroupItems, arr, n
        ElseIf SFIsPicture(sh) Or SFIsLine(sh) Then
            ' 跳过图片与线条
        ElseIf sh.Type = msoTextBox Then
            ' 跳过文本框
        Else
            On Error Resume Next
            If sh.Fill.Visible = msoTrue Then
                c = sh.Fill.ForeColor.RGB
                If Err.Number = 0 Then
                    n = n + 1
                    ReDim Preserve arr(1 To n)
                    Set arr(n) = sh
                End If
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next i
End Sub

Private Sub SFLegend_ChannelInfo(ByVal key As String, ByRef cols() As Long, ByRef defs() As String, ByRef n As Long)
    Select Case LCase$(Trim$(key))
        Case "dapi_gfp_mcherry"
            n = 3: ReDim cols(1 To 3): ReDim defs(1 To 3)
            cols(1) = RGB(0, 0, 255): cols(2) = RGB(0, 255, 0): cols(3) = RGB(255, 0, 0)
            defs(1) = "DAPI": defs(2) = "GFP": defs(3) = "mCherry"
        Case "cfp_yfp_rfp"
            n = 3: ReDim cols(1 To 3): ReDim defs(1 To 3)
            cols(1) = RGB(0, 255, 255): cols(2) = RGB(255, 255, 0): cols(3) = RGB(255, 0, 0)
            defs(1) = "CFP": defs(2) = "YFP": defs(3) = "RFP"
        Case "dapi_gfp_cy5"
            n = 3: ReDim cols(1 To 3): ReDim defs(1 To 3)
            cols(1) = RGB(0, 0, 255): cols(2) = RGB(0, 255, 0): cols(3) = RGB(255, 0, 255)
            defs(1) = "DAPI": defs(2) = "GFP": defs(3) = "Cy5"
        Case "dapi_rfp"
            n = 2: ReDim cols(1 To 2): ReDim defs(1 To 2)
            cols(1) = RGB(0, 0, 255): cols(2) = RGB(255, 0, 0)
            defs(1) = "DAPI": defs(2) = "RFP"
        Case "gfp_rfp"
            n = 2: ReDim cols(1 To 2): ReDim defs(1 To 2)
            cols(1) = RGB(0, 255, 0): cols(2) = RGB(255, 0, 0)
            defs(1) = "GFP": defs(2) = "RFP"
        Case "yfp_mcherry"
            n = 2: ReDim cols(1 To 2): ReDim defs(1 To 2)
            cols(1) = RGB(255, 255, 0): cols(2) = RGB(255, 0, 0)
            defs(1) = "YFP": defs(2) = "mCherry"
        Case Else
            n = 3: ReDim cols(1 To 3): ReDim defs(1 To 3)
            cols(1) = RGB(0, 0, 255): cols(2) = RGB(0, 255, 0): cols(3) = RGB(255, 0, 0)
            defs(1) = "DAPI": defs(2) = "GFP": defs(3) = "RFP"
    End Select
End Sub

Private Function SFLegend_IsNearWhite(ByVal c As Long) As Boolean
    Dim r As Long, g As Long, b As Long
    r = c And 255
    g = (c \ 256) And 255
    b = (c \ 65536) And 255
    SFLegend_IsNearWhite = (r > 240 And g > 240 And b > 240)
End Function

Public Function SFLegend_Apply(ByVal sourceKey As String, ByVal labelsRaw As String, ByVal paletteKey As String, ByVal channelKey As String, ByVal count As Long, ByVal orient As String, ByVal posKey As String, ByVal markerKey As String, ByVal fontSize As Single, ByVal fontName As String, ByVal showBorder As Boolean, ByVal showBack As Boolean) As Long
    Dim sld As Slide, p As Presentation
    Dim sr As ShapeRange, shArr() As Shape, nSh As Long
    Dim colArr() As Long, defArr() As String, nCol As Long
    Dim i As Long, j As Long
    Dim labArr() As String, nLab As Long
    Dim lab() As String
    Dim tb As Shape, tbArr() As Shape
    Dim tw() As Single, th() As Single
    Dim fs As Single, fn As String
    Dim ms As Single, markerW As Single, maxMarkerW As Single, maxTw As Single
    Dim rowH As Single, maxTh As Single, gapMT As Single, itemGapH As Single, rowGap As Single
    Dim totalW As Single, totalH As Single, pad As Single
    Dim x As Single, y As Single, rowTop As Single, rowCenter As Single
    Dim mLeft As Single, mTop As Single, tLeft As Single, tTop As Single
    Dim ox As Single, oy As Single, slideW As Single, slideH As Single
    Dim selL As Single, selT As Single, selR As Single, selB As Single
    Dim names() As Variant, nNames As Long
    Dim bg As Shape, mk As Shape, ln As Shape, grp As Shape
    Dim bgName As String
    Dim txt As String, labels() As String, lineCount As Long

    Set sr = SFSelectionShapes()
    sourceKey = LCase$(Trim$(sourceKey))
    If Len(sourceKey) = 0 Then sourceKey = "shapes"
    Select Case sourceKey
        Case "palette"
            nCol = count
            If nCol < 1 Then nCol = 4
            If nCol > 20 Then nCol = 20
            ReDim colArr(1 To nCol)
            For i = 1 To nCol
                colArr(i) = SFColor_PaletteColor(paletteKey, i - 1)
            Next i
        Case "channels"
            SFLegend_ChannelInfo channelKey, colArr, defArr, nCol
        Case Else
            sourceKey = "shapes"
            If sr Is Nothing Or sr.Count = 0 Then
                SFMsg "请先选中带填充色的形状（可多选），再生成图例。"
                Exit Function
            End If
            nSh = 0
            SFLegend_Collect sr, shArr, nSh
            If nSh = 0 Then
                SFErr "选中的对象中没有带填充色的形状（图片、文本框和线条会被跳过）。"
                Exit Function
            End If
            If nSh > 1 Then SFSortReadingOrder shArr, nSh
            nCol = nSh
            ReDim colArr(1 To nCol)
            For i = 1 To nCol
                On Error Resume Next
                colArr(i) = shArr(i).Fill.ForeColor.RGB
                If Err.Number <> 0 Then colArr(i) = RGB(120, 120, 120)
                Err.Clear
                On Error GoTo 0
            Next i
    End Select
    If nCol < 1 Then Exit Function

    ' 解析图例文字（每行一项）
    txt = Replace(labelsRaw, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    nLab = 0
    If Len(Trim$(txt)) > 0 Then
        labels = Split(txt, vbLf)
        For i = LBound(labels) To UBound(labels)
            If Len(Trim$(labels(i))) > 0 Then
                nLab = nLab + 1
                ReDim Preserve labArr(1 To nLab)
                labArr(nLab) = Trim$(labels(i))
            End If
        Next i
    End If

    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    Set p = Application.ActivePresentation
    slideW = p.PageSetup.SlideWidth
    slideH = p.PageSetup.SlideHeight

    If fontSize <= 0 Then fs = 10 Else fs = fontSize
    fn = Trim$(fontName)
    If Len(fn) = 0 Then fn = "Arial"

    ' 创建文本框并测量尺寸
    ReDim tbArr(1 To nCol)
    ReDim tw(1 To nCol)
    ReDim th(1 To nCol)
    maxTh = 0
    For i = 1 To nCol
        If i <= nLab Then
            txt = labArr(i)
        ElseIf sourceKey = "channels" Then
            If i <= UBound(defArr) Then
                txt = defArr(i)
            Else
                txt = "通道" & CStr(i)
            End If
        Else
            txt = "组" & CStr(i)
        End If
        Set tb = SFMeasureText(sld, txt, fn, fs, False)
        Set tbArr(i) = tb
        tw(i) = tb.Width: th(i) = tb.Height
        If th(i) > maxTh Then maxTh = th(i)
    Next i

    gapMT = 4
    itemGapH = 16
    rowGap = 3
    If fs * 0.95 < 6 Then ms = 6 Else ms = fs * 0.95
    markerKey = LCase$(Trim$(markerKey))
    If markerKey = "line" Then markerW = fs * 1.8 Else markerW = ms
    maxMarkerW = markerW
    rowH = fs * 1.7
    If rowH < maxTh + 1 Then rowH = maxTh + 1

    maxTw = 0
    For i = 1 To nCol
        If tw(i) > maxTw Then maxTw = tw(i)
    Next i

    If LCase$(orient) = "vertical" Then
        totalW = maxMarkerW + gapMT + maxTw
        totalH = nCol * rowH + (nCol - 1) * rowGap
    Else
        totalW = 0
        For i = 1 To nCol
            totalW = totalW + markerW + gapMT + tw(i)
        Next i
        totalW = totalW + (nCol - 1) * itemGapH
        totalH = rowH
    End If
    pad = 0
    If showBorder Or showBack Then pad = 6
    totalW = totalW + 2 * pad
    totalH = totalH + 2 * pad

    ' 计算放置原点
    Select Case LCase$(Trim$(posKey))
        Case "bl"
            ox = 16: oy = slideH - 16 - totalH
        Case "tr"
            ox = slideW - 16 - totalW: oy = 16
        Case "tl"
            ox = 16: oy = 16
        Case "center"
            ox = (slideW - totalW) / 2: oy = (slideH - totalH) / 2
        Case "right"
            If sr Is Nothing Or sr.Count = 0 Then
                ox = slideW - 16 - totalW: oy = slideH - 16 - totalH
            Else
                selL = sr(1).Left: selT = sr(1).Top
                selR = sr(1).Left + sr(1).Width: selB = sr(1).Top + sr(1).Height
                For i = 2 To sr.Count
                    If sr(i).Left < selL Then selL = sr(i).Left
                    If sr(i).Top < selT Then selT = sr(i).Top
                    If sr(i).Left + sr(i).Width > selR Then selR = sr(i).Left + sr(i).Width
                    If sr(i).Top + sr(i).Height > selB Then selB = sr(i).Top + sr(i).Height
                Next i
                ox = selR + 12: oy = selT
                If ox + totalW > slideW - 8 Then
                    ox = selL
                    oy = selB + 12
                End If
            End If
        Case Else
            ox = slideW - 16 - totalW: oy = slideH - 16 - totalH
    End Select
    If ox < 4 Then ox = 4
    If oy < 4 Then oy = 4
    If ox + totalW > slideW - 4 Then ox = slideW - 4 - totalW
    If oy + totalH > slideH - 4 Then oy = slideH - 4 - totalH
    If ox < 0 Then ox = 0
    If oy < 0 Then oy = 0

    nNames = 0
    On Error GoTo Eh
    If showBorder Or showBack Then
        Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, ox, oy, totalW, totalH)
        On Error Resume Next
        bg.Adjustments.Item(1) = 0.12
        On Error GoTo Eh
        If showBack Then
            bg.Fill.Visible = msoTrue
            bg.Fill.ForeColor.RGB = RGB(255, 255, 255)
        Else
            bg.Fill.Visible = msoFalse
        End If
        If showBorder Then
            bg.Line.Visible = msoTrue
            bg.Line.ForeColor.RGB = RGB(90, 90, 90)
            bg.Line.Weight = 0.75
        Else
            bg.Line.Visible = msoFalse
        End If
        bg.Name = "SciFig_LegendBG_" & CStr(bg.Id)
        bgName = bg.Name
        nNames = nNames + 1
        ReDim Preserve names(1 To nNames)
        names(nNames) = bg.Name
    End If

    If LCase$(orient) = "vertical" Then
        For i = 1 To nCol
            rowTop = oy + pad + (i - 1) * (rowH + rowGap)
            rowCenter = rowTop + rowH / 2
            mLeft = ox + pad + (maxMarkerW - markerW) / 2
            mTop = rowCenter - ms / 2
            tLeft = ox + pad + maxMarkerW + gapMT
            tTop = rowCenter - th(i) / 2
            SFLegend_MakeMarker sld, markerKey, mLeft, mTop, markerW, ms, rowCenter, colArr(i), mk
            mk.Name = "SciFig_LegendMark_" & CStr(mk.Id)
            nNames = nNames + 1: ReDim Preserve names(1 To nNames): names(nNames) = mk.Name
            Set tb = tbArr(i)
            tb.Left = tLeft: tb.Top = tTop
            tb.Name = "SciFig_LegendTxt_" & CStr(tb.Id)
            nNames = nNames + 1: ReDim Preserve names(1 To nNames): names(nNames) = tb.Name
        Next i
    Else
        x = ox + pad
        rowCenter = oy + pad + rowH / 2
        For i = 1 To nCol
            mLeft = x
            mTop = rowCenter - ms / 2
            SFLegend_MakeMarker sld, markerKey, mLeft, mTop, markerW, ms, rowCenter, colArr(i), mk
            mk.Name = "SciFig_LegendMark_" & CStr(mk.Id)
            nNames = nNames + 1: ReDim Preserve names(1 To nNames): names(nNames) = mk.Name
            tLeft = x + markerW + gapMT
            tTop = rowCenter - th(i) / 2
            Set tb = tbArr(i)
            tb.Left = tLeft: tb.Top = tTop
            tb.Name = "SciFig_LegendTxt_" & CStr(tb.Id)
            nNames = nNames + 1: ReDim Preserve names(1 To nNames): names(nNames) = tb.Name
            x = x + markerW + gapMT + tw(i) + itemGapH
        Next i
    End If

    On Error Resume Next
    If Not bg Is Nothing Then bg.ZOrder msoSendToBack
    If nNames > 1 Then
        Set grp = sld.Shapes.Range(names).Group
        If Not grp Is Nothing Then
            grp.Name = "SciFig_Legend_" & CStr(grp.Id)
            SFSetTag grp, SF_KIND, "Legend"
            grp.Select
        End If
    Else
        tbArr(1).Select
    End If
    On Error GoTo 0
    SFLegend_Apply = nCol
    Exit Function
Eh:
    On Error Resume Next
    For i = 1 To nCol
        If Not tbArr(i) Is Nothing Then tbArr(i).Delete
    Next i
    SFLegend_Apply = 0
End Function

Private Sub SFLegend_MakeMarker(ByVal sld As Slide, ByVal markerKey As String, ByVal mL As Single, ByVal mT As Single, ByVal mW As Single, ByVal mS As Single, ByVal rowCenterY As Single, ByVal col As Long, ByRef outSh As Shape)
    Dim sh As Shape, ln As Shape
    Select Case markerKey
        Case "line"
            Set ln = sld.Shapes.AddLine(mL, rowCenterY, mL + mW, rowCenterY)
            ln.Line.ForeColor.RGB = col
            ln.Line.Weight = 2
            Set outSh = ln
        Case "circle"
            Set sh = sld.Shapes.AddShape(msoShapeOval, mL, mT, mS, mS)
            sh.Fill.Visible = msoTrue
            sh.Fill.ForeColor.RGB = col
            sh.Fill.Transparency = 0
            If SFLegend_IsNearWhite(col) Then
                sh.Line.Visible = msoTrue
                sh.Line.ForeColor.RGB = RGB(120, 120, 120)
                sh.Line.Weight = 0.5
            Else
                sh.Line.Visible = msoFalse
            End If
            Set outSh = sh
        Case Else
            Set sh = sld.Shapes.AddShape(msoShapeRoundedRectangle, mL, mT, mS, mS)
            On Error Resume Next
            sh.Adjustments.Item(1) = 0.18
            On Error GoTo 0
            sh.Fill.Visible = msoTrue
            sh.Fill.ForeColor.RGB = col
            sh.Fill.Transparency = 0
            If SFLegend_IsNearWhite(col) Then
                sh.Line.Visible = msoTrue
                sh.Line.ForeColor.RGB = RGB(120, 120, 120)
                sh.Line.Weight = 0.5
            Else
                sh.Line.Visible = msoFalse
            End If
            Set outSh = sh
    End Select
End Sub
