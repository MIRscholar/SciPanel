Option Explicit

' ============================================================
'  SciPanel - 一键组图 / 网格重排
' ============================================================

Private Sub SFGrid_SetBounds(ByVal pic As Shape, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim wasLocked As Long
    wasLocked = pic.LockAspectRatio
    pic.LockAspectRatio = msoFalse
    pic.Width = w
    pic.Height = h
    pic.Left = l
    pic.Top = t
    pic.LockAspectRatio = wasLocked
End Sub

Public Sub SFGrid_Apply(ByVal cols As Long, ByVal gap As Single, ByVal pad As Single, ByVal autoSize As Boolean, ByVal addLabels As Boolean, ByVal labelSeq As String, ByVal groupAll As Boolean, Optional ByVal gapY As Single = -1, Optional ByVal targetWidthCm As Single = 0)
    Dim pics As Collection
    Set pics = SFSelectedFigures(True)
    If pics.Count < 2 Then
        SFMsg "请先按住 Ctrl 多选至少 2 个图片、组合或形状，再执行『一键组图』。"
        Exit Sub
    End If
    If gapY < 0 Then gapY = gap
    SFGrid_ApplyPics pics, cols, gap, gapY, pad, autoSize, targetWidthCm, addLabels, labelSeq, groupAll
End Sub

Public Function SFGrid_ApplyPics(ByVal pics As Collection, ByVal cols As Long, ByVal gapX As Single, ByVal gapY As Single, ByVal pad As Single, ByVal autoSize As Boolean, Optional ByVal targetWidthCm As Single = 0, Optional ByVal addLabels As Boolean = False, Optional ByVal labelSeq As String = "upper", Optional ByVal groupAll As Boolean = False) As Boolean
    Dim sld As Slide, pic As Shape
    Dim n As Long, rows As Long, i As Long
    Dim minL As Single, minT As Single, maxR As Single, maxB As Single
    Dim L As Single, T As Single, R As Single, B As Single
    Dim cellW As Single, cellH As Single, sc As Single
    Dim newW As Single, newH As Single
    Dim cx As Single, cy As Single
    Dim rowIdx As Long, colIdx As Long
    Dim innerW As Single, totalH As Single
    Dim rowH() As Single, imgH() As Single
    Dim rowTop() As Single, curTop As Single
    Dim totalW As Single

    n = pics.Count
    If n < 2 Then SFGrid_ApplyPics = False: Exit Function
    Set sld = SFActiveSlide()
    If sld Is Nothing Then SFGrid_ApplyPics = False: Exit Function
    If gapX < 0 Then gapX = 0
    If gapY < 0 Then gapY = 0
    If pad < 0 Then pad = 0

    If cols <= 0 Then cols = CLng(Int(Sqr(n - 0.0001)) + 1)
    If cols > n Then cols = n
    If cols < 1 Then cols = 1
    rows = (n + cols - 1) \ cols

    Set pic = pics(1)
    minL = pic.Left
    minT = pic.Top
    maxR = pic.Left + pic.Width
    maxB = pic.Top + pic.Height
    For i = 2 To n
        Set pic = pics(i)
        If pic.Left < minL Then minL = pic.Left
        If pic.Top < minT Then minT = pic.Top
        If pic.Left + pic.Width > maxR Then maxR = pic.Left + pic.Width
        If pic.Top + pic.Height > maxB Then maxB = pic.Top + pic.Height
    Next i

    If autoSize And targetWidthCm > 0 Then
        ' 指定组图总宽(cm)：按列宽等比缩放每张图，行高取该行最高图片
        innerW = targetWidthCm * 28.3464567
        cellW = (innerW - (cols - 1) * gapX) / cols
        If cellW <= 2 Then
            SFErr "目标宽度太小或列数/间距过大，无法排版。"
            SFGrid_ApplyPics = False
            Exit Function
        End If
        ReDim rowH(1 To rows)
        ReDim imgH(1 To n)
        For i = 1 To n
            Set pic = pics(i)
            sc = cellW / pic.Width
            imgH(i) = pic.Height * sc
            rowIdx = (i - 1) \ cols + 1
            If imgH(i) > rowH(rowIdx) Then rowH(rowIdx) = imgH(i)
        Next i
        totalH = 0
        For i = 1 To rows
            totalH = totalH + rowH(i)
            If i > 1 Then totalH = totalH + gapY
        Next i
        ReDim rowTop(1 To rows)
        L = minL - pad
        T = minT - pad
        curTop = T + pad
        For i = 1 To rows
            rowTop(i) = curTop
            curTop = curTop + rowH(i) + gapY
        Next i
        For i = 1 To n
            Set pic = pics(i)
            rowIdx = (i - 1) \ cols + 1
            colIdx = (i - 1) Mod cols
            cx = L + pad + colIdx * (cellW + gapX)
            cy = rowTop(rowIdx) + (rowH(rowIdx) - imgH(i)) / 2
            SFGrid_SetBounds pic, cx, cy, cellW, imgH(i)
        Next i
        totalW = innerW
    ElseIf autoSize Then
        L = minL - pad
        T = minT - pad
        R = maxR + pad
        B = maxB + pad
        cellW = (R - L - (cols - 1) * gapX) / cols
        cellH = (B - T - (rows - 1) * gapY) / rows
        If cellW <= 2 Or cellH <= 2 Then
            SFErr "列数过多或间距过大，无法完成排版。请减小列数或间距。"
            SFGrid_ApplyPics = False
            Exit Function
        End If
        For i = 1 To n
            Set pic = pics(i)
            sc = SFMin(cellW / pic.Width, cellH / pic.Height)
            newW = pic.Width * sc
            newH = pic.Height * sc
            rowIdx = (i - 1) \ cols
            colIdx = (i - 1) Mod cols
            cx = L + colIdx * (cellW + gapX) + (cellW - newW) / 2
            cy = T + rowIdx * (cellH + gapY) + (cellH - newH) / 2
            SFGrid_SetBounds pic, cx, cy, newW, newH
        Next i
    Else
        cellW = 0
        cellH = 0
        For i = 1 To n
            Set pic = pics(i)
            If pic.Width > cellW Then cellW = pic.Width
            If pic.Height > cellH Then cellH = pic.Height
        Next i
        L = minL
        T = minT
        For i = 1 To n
            Set pic = pics(i)
            rowIdx = (i - 1) \ cols
            colIdx = (i - 1) Mod cols
            cx = L + colIdx * (cellW + gapX) + (cellW - pic.Width) / 2
            cy = T + rowIdx * (cellH + gapY) + (cellH - pic.Height) / 2
            pic.Left = cx
            pic.Top = cy
        Next i
    End If

    Dim labels As Collection
    Set labels = New Collection
    If addLabels Then
        Set labels = SFLabel_AddToPictures(pics, labelSeq, 1, "", "inTL", "badgeWhite", "Arial", 0, 4)
    End If

    If groupAll Then
        Dim names() As Variant
        Dim k As Long
        ReDim names(1 To n + labels.Count)
        For i = 1 To n
            k = k + 1
            names(k) = pics(i).Name
        Next i
        For i = 1 To labels.Count
            k = k + 1
            names(k) = labels(i).Name
        Next i
        On Error Resume Next
        sld.Shapes.Range(names).Group
        On Error GoTo 0
    End If
    SFGrid_ApplyPics = True
End Function

' ============================================================
'  拼图模板布局：网格 / 单行 / 单列 / 主图在左 / 主图在上
' ============================================================
Public Function SFGrid_ApplyTemplate(ByVal layoutKey As String, ByVal gap As Single, ByVal pad As Single, ByVal widthCm As Single, ByVal addLabels As Boolean, ByVal labelSeq As String, ByVal groupAll As Boolean) As Boolean
    Dim pics As Collection, sld As Slide, p As Presentation, pic As Shape
    Dim n As Long, m As Long, i As Long, j As Long, r As Long, c As Long
    Dim sw As Single, shh As Single, totalW As Single, left0 As Single, top0 As Single
    Dim minL As Single, minT As Single, maxR As Single, maxB As Single
    Dim sideCols As Long, sideRows As Long, cellW As Single, cellH As Single
    Dim mainW As Single, mainH As Single, sideW As Single
    Dim rowH() As Single, itemH() As Single, rowTop() As Single
    Dim sideTotalH As Single, curTop As Single, x As Single, y As Single
    Dim rowW As Single, rowL As Single, cntInRow As Long
    Dim labels As Collection, names() As Variant, k As Long

    Set pics = SFSelectedFigures(True)
    If pics.Count < 2 Then
        SFMsg "请先按住 Ctrl 多选至少 2 个图片、组合或形状，再套用拼图模板。"
        Exit Function
    End If
    n = pics.Count
    If gap < 0 Then gap = 0
    If pad < 0 Then pad = 0
    Set sld = SFActiveSlide()
    If sld Is Nothing Then
        SFMsg "请先切换到要排版的幻灯片。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    sw = p.PageSetup.SlideWidth
    shh = p.PageSetup.SlideHeight

    Select Case LCase$(Trim$(layoutKey))
        Case "grid"
            SFGrid_ApplyTemplate = SFGrid_ApplyPics(pics, 0, gap, gap, pad, True, widthCm, addLabels, labelSeq, groupAll)
            Exit Function
        Case "row"
            SFGrid_ApplyTemplate = SFGrid_ApplyPics(pics, n, gap, gap, pad, True, widthCm, addLabels, labelSeq, groupAll)
            Exit Function
        Case "col"
            SFGrid_ApplyTemplate = SFGrid_ApplyPics(pics, 1, gap, gap, pad, True, widthCm, addLabels, labelSeq, groupAll)
            Exit Function
    End Select

    Set pic = pics(1)
    minL = pic.Left: minT = pic.Top
    maxR = pic.Left + pic.Width: maxB = pic.Top + pic.Height
    For i = 2 To n
        Set pic = pics(i)
        If pic.Left < minL Then minL = pic.Left
        If pic.Top < minT Then minT = pic.Top
        If pic.Left + pic.Width > maxR Then maxR = pic.Left + pic.Width
        If pic.Top + pic.Height > maxB Then maxB = pic.Top + pic.Height
    Next i
    If widthCm > 0 Then
        totalW = widthCm * 28.3464567
        left0 = (sw - totalW) / 2
        If left0 < 0 Then left0 = 0
    Else
        totalW = maxR - minL
        left0 = minL
    End If
    top0 = minT
    If totalW < 30 Then
        SFErr "组图总宽太小，无法排版。"
        Exit Function
    End If
    m = n - 1

    Select Case LCase$(Trim$(layoutKey))
        Case "mainright"
            If m >= 4 Then sideCols = 2 Else sideCols = 1
            If sideCols = 2 Then
                mainW = totalW * 0.58
            Else
                mainW = totalW * 0.62
            End If
            sideW = totalW - mainW - gap
            If sideW < 10 Then
                SFErr "图片过多或间距过大，右侧小图区域空间不足。"
                Exit Function
            End If
            cellW = (sideW - (sideCols - 1) * gap) / sideCols
            If cellW < 5 Then
                SFErr "间距过大，无法排版。"
                Exit Function
            End If
            sideRows = (m + sideCols - 1) \ sideCols
            ReDim rowH(1 To sideRows)
            ReDim itemH(1 To m)
            For j = 1 To m
                Set pic = pics(j + 1)
                itemH(j) = cellW * pic.Height / pic.Width
                r = (j - 1) \ sideCols + 1
                If itemH(j) > rowH(r) Then rowH(r) = itemH(j)
            Next j
            Set pic = pics(1)
            mainH = mainW * pic.Height / pic.Width
            SFGrid_SetBounds pic, left0, top0, mainW, mainH
            ReDim rowTop(1 To sideRows)
            curTop = top0
            For r = 1 To sideRows
                rowTop(r) = curTop
                curTop = curTop + rowH(r) + gap
            Next r
            For j = 1 To m
                Set pic = pics(j + 1)
                r = (j - 1) \ sideCols + 1
                c = (j - 1) Mod sideCols
                x = left0 + mainW + gap + c * (cellW + gap)
                y = rowTop(r) + (rowH(r) - itemH(j)) / 2
                SFGrid_SetBounds pic, x, y, cellW, itemH(j)
            Next j

        Case "maintop"
            sideCols = m
            If sideCols > 4 Then sideCols = 4
            sideRows = (m + sideCols - 1) \ sideCols
            cellW = (totalW - (sideCols - 1) * gap) / sideCols
            If cellW < 5 Then
                SFErr "间距过大，无法排版。"
                Exit Function
            End If
            ReDim rowH(1 To sideRows)
            ReDim itemH(1 To m)
            For j = 1 To m
                Set pic = pics(j + 1)
                itemH(j) = cellW * pic.Height / pic.Width
                r = (j - 1) \ sideCols + 1
                If itemH(j) > rowH(r) Then rowH(r) = itemH(j)
            Next j
            Set pic = pics(1)
            If m = 1 Then
                mainW = totalW * 0.55
            Else
                mainW = totalW * 0.72
            End If
            mainH = mainW * pic.Height / pic.Width
            SFGrid_SetBounds pic, left0 + (totalW - mainW) / 2, top0, mainW, mainH
            ReDim rowTop(1 To sideRows)
            curTop = top0 + mainH + gap
            For r = 1 To sideRows
                rowTop(r) = curTop
                curTop = curTop + rowH(r) + gap
            Next r
            For j = 1 To m
                Set pic = pics(j + 1)
                r = (j - 1) \ sideCols + 1
                c = (j - 1) Mod sideCols
                cntInRow = sideCols
                If r = sideRows Then cntInRow = m - (sideRows - 1) * sideCols
                rowW = cntInRow * cellW + (cntInRow - 1) * gap
                rowL = left0 + (totalW - rowW) / 2
                x = rowL + c * (cellW + gap)
                y = rowTop(r) + (rowH(r) - itemH(j)) / 2
                SFGrid_SetBounds pic, x, y, cellW, itemH(j)
            Next j

        Case Else
            SFGrid_ApplyTemplate = SFGrid_ApplyPics(pics, 0, gap, gap, pad, True, widthCm, addLabels, labelSeq, groupAll)
            Exit Function
    End Select

    Set labels = New Collection
    If addLabels Then
        Set labels = SFLabel_AddToPictures(pics, labelSeq, 1, "", "inTL", "badgeWhite", "Arial", 0, 4)
    End If
    If groupAll Then
        ReDim names(1 To n + labels.Count)
        k = 0
        For i = 1 To n
            k = k + 1
            names(k) = pics(i).Name
        Next i
        For i = 1 To labels.Count
            k = k + 1
            names(k) = labels(i).Name
        Next i
        On Error Resume Next
        sld.Shapes.Range(names).Group
        On Error GoTo 0
    End If
    SFGrid_ApplyTemplate = True
End Function
