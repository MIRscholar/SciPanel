Option Explicit

' ============================================================
'  SciPanel - 图片标尺（比例尺）
'  两种定标方式：
'   1) 按选中参考线条：需同时选中 1 张图片 + 1 条直线，线条长度代表 refLen
'   2) 按图片宽度比例：整幅图片宽度代表 refLen
' ============================================================

Public Sub SFScale_Apply(ByVal useLine As Boolean, ByVal refLen As Double, ByVal barLen As Double, ByVal unitName As String, ByVal posKey As String, ByVal colorName As String, ByVal thick As Single, ByVal fontSize As Single, ByVal showText As Boolean, ByVal showTicks As Boolean, ByVal backText As Boolean)
    Dim pics As Collection, lnRef As Shape
    Dim i As Long, cnt As Long, skipped As Long
    Dim lineLen As Double, dispLen As Single
    Dim refPics As Collection

    If refLen <= 0 Or barLen <= 0 Then
        SFErr "参考长度和标尺长度必须大于 0。"
        Exit Sub
    End If
    If Len(unitName) = 0 Then unitName = "μm"
    If thick <= 0 Then thick = 3

    Set pics = SFSelectedFigures(True)
    If useLine Then
        Set lnRef = SFSelectedLine()
        If lnRef Is Nothing Or pics.Count <> 1 Then
            SFMsg "使用『参考线条校准』时，请同时选中 1 个图片/组合/形状和 1 条直线（按住 Ctrl 依次点击）。"
            Exit Sub
        End If
        lineLen = Sqr(lnRef.Width * lnRef.Width + lnRef.Height * lnRef.Height)
        If lineLen < 1 Then
            SFErr "参考线条太短，无法用于定标。"
            Exit Sub
        End If
        Set refPics = New Collection
        refPics.Add pics(1)
    Else
        If pics.Count = 0 Then
            SFMsg "请先选中要添加标尺的图片、组合或形状（可多选）。"
            Exit Sub
        End If
        Set refPics = pics
    End If

    For i = 1 To refPics.Count
        If useLine Then
            dispLen = CSng(lineLen * barLen / refLen)
        Else
            dispLen = CSng(refPics(i).Width * barLen / refLen)
        End If
        If dispLen <= 1 Or dispLen > refPics(i).Width * 0.92 Then
            skipped = skipped + 1
        Else
            If SFScale_BuildOne(refPics(i), dispLen, barLen, unitName, posKey, colorName, thick, fontSize, showText, showTicks, backText) Then
                cnt = cnt + 1
            End If
        End If
    Next i

    If cnt = 0 Then
        If skipped > 0 Then
            SFErr "标尺长度超过图片宽度的 92%，或比例设置有误。请减小『标尺长度』或检查参考长度。"
        Else
            SFErr "未能创建标尺，请检查选择的对象。"
        End If
    ElseIf skipped > 0 Then
        SFMsg "已添加 " & CStr(cnt) & " 个标尺；有 " & CStr(skipped) & " 张图片因标尺过长被跳过。"
    End If
End Sub

Private Function SFScale_BuildOne(ByVal pic As Shape, ByVal dispLen As Single, ByVal barLen As Double, ByVal unitName As String, ByVal posKey As String, ByVal colorName As String, ByVal thick As Single, ByVal fontSize As Single, ByVal showText As Boolean, ByVal showTicks As Boolean, ByVal backText As Boolean) As Boolean
    On Error GoTo Eh
    Dim sld As Slide
    Dim vSize As Single, mg As Single
    Dim x1 As Single, x2 As Single, barY As Single
    Dim colRGB As Long, txtRGB As Long, txtIsWhite As Boolean
    Dim names() As Variant, k As Long
    Dim barLn As Shape, tickLn As Shape, txtSh As Shape, tb As Shape, grp As Shape
    Dim tickH As Single, tw As Single, th As Single, tx As Single, ty As Single
    Dim lac As Single
    Dim lbl As String

    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    If fontSize <= 0 Then
        vSize = CSng(SFMax(9, SFMin(16, Round(pic.Height * 0.055))))
    Else
        vSize = fontSize
    End If

    txtIsWhite = (colorName = "白色" Or colorName = "white")
    If txtIsWhite Then
        colRGB = RGB(255, 255, 255)
        txtRGB = RGB(255, 255, 255)
    Else
        colRGB = RGB(0, 0, 0)
        txtRGB = RGB(0, 0, 0)
    End If

    mg = CSng(SFMin(pic.Width, pic.Height) * 0.05)
    If mg < 5 Then mg = 5

    Select Case posKey
        Case "lb"
            x1 = pic.Left + mg
            x2 = x1 + dispLen
            barY = pic.Top + pic.Height - mg
            lac = 0
        Case "rt"
            x2 = pic.Left + pic.Width - mg
            x1 = x2 - dispLen
            barY = pic.Top + mg
            lac = 1
        Case "lt"
            x1 = pic.Left + mg
            x2 = x1 + dispLen
            barY = pic.Top + mg
            lac = 1
        Case Else
            x2 = pic.Left + pic.Width - mg
            x1 = x2 - dispLen
            barY = pic.Top + pic.Height - mg
            lac = 0
    End Select

    ReDim names(1 To 8)
    k = 1

    Set barLn = sld.Shapes.AddLine(x1, barY, x2, barY)
    barLn.Line.Visible = msoTrue
    barLn.Line.ForeColor.RGB = colRGB
    barLn.Line.Weight = thick
    barLn.Line.DashStyle = msoLineSolid
    barLn.Name = "SciFig_ScaleBarLine_" & CStr(barLn.Id)
    names(k) = barLn.Name
    k = k + 1

    If showTicks Then
        tickH = SFMax(thick * 2.2, vSize * 1.1)
        Set tickLn = sld.Shapes.AddLine(x1, barY - tickH / 2, x1, barY + tickH / 2)
        tickLn.Line.Visible = msoTrue
        tickLn.Line.ForeColor.RGB = colRGB
        tickLn.Line.Weight = SFMax(0.75, thick * 0.6)
        tickLn.Line.DashStyle = msoLineSolid
        tickLn.Name = "SciFig_ScaleTick_" & CStr(tickLn.Id)
        names(k) = tickLn.Name
        k = k + 1
        Set tickLn = sld.Shapes.AddLine(x2, barY - tickH / 2, x2, barY + tickH / 2)
        tickLn.Line.Visible = msoTrue
        tickLn.Line.ForeColor.RGB = colRGB
        tickLn.Line.Weight = SFMax(0.75, thick * 0.6)
        tickLn.Line.DashStyle = msoLineSolid
        tickLn.Name = "SciFig_ScaleTick_" & CStr(tickLn.Id)
        names(k) = tickLn.Name
        k = k + 1
    End If

    If showText Then
        lbl = SFNumStr(barLen) & " " & unitName
        If backText Then
            Set tb = SFMeasureText(sld, lbl, "Arial", vSize, True)
            tw = tb.Width
            th = tb.Height
            tb.Delete
            Set txtSh = sld.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, tw + vSize * 0.8, th + vSize * 0.45)
            txtSh.Adjustments.Item(1) = 0.25
            With txtSh
                .Fill.Visible = msoTrue
                If txtIsWhite Then
                    .Fill.ForeColor.RGB = RGB(0, 0, 0)
                Else
                    .Fill.ForeColor.RGB = RGB(255, 255, 255)
                End If
                .Fill.Transparency = 0.35
                .Line.Visible = msoFalse
                .Width = tw + vSize * 0.8
                .Height = th + vSize * 0.45
            End With
            With txtSh.TextFrame2
                .WordWrap = msoFalse
                .AutoSize = 0
                .MarginLeft = 0
                .MarginRight = 0
                .MarginTop = 0
                .MarginBottom = 0
                .VerticalAnchor = msoAnchorMiddle
                .TextRange.Text = lbl
                .TextRange.ParagraphFormat.Alignment = msoAlignCenter
                With .TextRange.Font
                    .Name = "Arial"
                    .Size = vSize
                    .Bold = msoTrue
                    .Fill.ForeColor.RGB = txtRGB
                End With
            End With
        Else
            Set txtSh = SFMeasureText(sld, lbl, "Arial", vSize, True)
            txtSh.TextFrame.TextRange.Font.Color.RGB = txtRGB
            txtSh.Fill.Visible = msoFalse
            txtSh.Line.Visible = msoFalse
        End If
        tx = (x1 + x2) / 2 - txtSh.Width / 2
        If lac = 0 Then
            ty = barY - thick / 2 - vSize * 0.35 - txtSh.Height
            If ty < pic.Top + 2 Then ty = barY + thick / 2 + vSize * 0.35
        Else
            ty = barY + thick / 2 + vSize * 0.35
            If ty + txtSh.Height > pic.Top + pic.Height - 2 Then ty = barY - thick / 2 - vSize * 0.35 - txtSh.Height
        End If
        txtSh.Left = tx
        txtSh.Top = ty
        txtSh.Name = "SciFig_ScaleText_" & CStr(txtSh.Id)
        names(k) = txtSh.Name
        k = k + 1
    End If

    ReDim Preserve names(1 To k - 1)
    If k - 1 >= 2 Then
        Set grp = sld.Shapes.Range(names).Group
        grp.Name = "SciFig_ScaleBar_" & CStr(grp.Id)
        SFSetTag grp, SF_KIND, "ScaleBar"
    Else
        SFSetTag barLn, SF_KIND, "ScaleBar"
    End If
    SFScale_BuildOne = True
    Exit Function
Eh:
    SFScale_BuildOne = False
End Function
