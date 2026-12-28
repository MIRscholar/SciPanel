Option Explicit

' ============================================================
'  SciPanel - 图注 / 图片标题
' ============================================================

Public Function SFCaption_NextNumber() As Long
    Dim p As Presentation, s As Slide
    Dim m As Long
    Set p = Application.ActivePresentation
    m = 0
    For Each s In p.Slides
        SFScanCaptionNums s.Shapes, m
    Next s
    SFCaption_NextNumber = m + 1
End Function

Private Sub SFScanCaptionNums(ByVal shapes As Object, ByRef m As Long)
    Dim sh As Shape, i As Long, v As Long
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If SFGetTag(sh, SF_KIND) = "Caption" Then
            v = CLng(SFToDbl(SFGetTag(sh, SF_NUM), 0))
            If v > m Then m = v
        End If
        If sh.Type = msoGroup Then SFScanCaptionNums sh.GroupItems, m
    Next i
End Sub

Private Function SFCaption_AutoText(ByVal prefix As String, ByVal n As Long) As String
    Dim p As String
    p = Trim$(prefix)
    If Len(p) = 0 Then p = "Figure"
    If AscW(Right$(p, 1)) > 255 Then
        SFCaption_AutoText = p & CStr(n)
    Else
        SFCaption_AutoText = p & " " & CStr(n)
    End If
End Function

Public Function SFCaption_Apply(ByVal captionText As String, ByVal prefix As String, ByVal posKey As String, ByVal fontName As String, ByVal fontSize As Single, ByVal bold As Boolean, ByVal gap As Single, ByVal doGroup As Boolean, Optional ByVal colorName As String = "黑色") As Long
    Dim pics As Collection
    Dim sld As Slide, pic As Shape, tb As Shape
    Dim i As Long, n As Long, cnt As Long
    Dim raw As String, txt As String, useNum As Boolean
    Dim w As Single, h As Single
    Dim isAbove As Boolean, alignLeft As Boolean

    Set pics = SFTargetFigures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片、组合或形状。请选中要处理的对象，或切换到包含图片/形状的幻灯片。"
        SFCaption_Apply = 0
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then
        SFCaption_Apply = 0
        Exit Function
    End If
    If fontSize <= 0 Then fontSize = 10
    If Len(fontName) = 0 Then fontName = "Arial"
    If Len(Trim$(colorName)) = 0 Then colorName = "黑色"
    isAbove = (posKey = "above" Or posKey = "above_left")
    alignLeft = (posKey = "below_left" Or posKey = "above_left")

    n = SFCaption_NextNumber()
    raw = Trim$(captionText)
    For i = 1 To pics.Count
        Set pic = pics(i)
        If Len(raw) = 0 Then
            useNum = True
            txt = SFCaption_AutoText(prefix, n)
        ElseIf InStr(1, raw, "{n}") > 0 Then
            useNum = True
            txt = Replace(raw, "{n}", CStr(n))
        Else
            useNum = False
            txt = raw
        End If

        w = SFMax(pic.Width, 60)
        Set tb = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, pic.Left, 0, w, 20)
        With tb.TextFrame
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .WordWrap = msoTrue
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
                .Color.RGB = SFColorFromName(colorName)
            End With
            If alignLeft Then
                .TextRange.ParagraphFormat.Alignment = ppAlignLeft
            Else
                .TextRange.ParagraphFormat.Alignment = ppAlignCenter
            End If
        End With
        tb.Fill.Visible = msoFalse
        tb.Line.Visible = msoFalse
        h = tb.Height
        tb.Left = pic.Left
        If isAbove Then
            tb.Top = pic.Top - gap - h
        Else
            tb.Top = pic.Top + pic.Height + gap
        End If
        If tb.Top < 0 Then tb.Top = 0
        tb.Name = "SciFig_Caption_" & CStr(tb.Id)
        SFSetTag tb, SF_KIND, "Caption"
        If useNum Then
            SFSetTag tb, SF_NUM, CStr(n)
            If Len(raw) = 0 Then
                SFSetTag tb, "SciFig_CapTpl", "AUTO"
            Else
                SFSetTag tb, "SciFig_CapTpl", raw
            End If
            SFSetTag tb, "SciFig_CapPfx", prefix
            n = n + 1
        End If
        If doGroup Then
            On Error Resume Next
            sld.Shapes.Range(Array(pic.Name, tb.Name)).Group
            On Error GoTo 0
        End If
        cnt = cnt + 1
    Next i
    SFCaption_Apply = cnt
End Function

Private Sub SFCaption_Collect(ByVal shapes As Object, ByVal col As Collection)
    Dim i As Long, sh As Shape
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If SFGetTag(sh, SF_KIND) = "Caption" Then col.Add sh
        If sh.Type = msoGroup Then SFCaption_Collect sh.GroupItems, col
    Next i
End Sub

' 全篇按幻灯片与阅读顺序重新编号由本插件创建的自动编号图注
Public Sub SFCaption_Renumber()
    Dim p As Presentation, s As Slide
    Dim col As Collection
    Dim arr() As Shape, n As Long, i As Long
    Dim sh As Shape
    Dim tpl As String, pfx As String, txt As String
    Dim nxt As Long, cnt As Long
    Set p = Application.ActivePresentation
    nxt = 1
    For Each s In p.Slides
        Set col = New Collection
        SFCaption_Collect s.Shapes, col
        n = col.Count
        If n > 0 Then
            ReDim arr(1 To n)
            For i = 1 To n
                Set arr(i) = col(i)
            Next i
            SFSortReadingOrder arr, n
            For i = 1 To n
                Set sh = arr(i)
                If CLng(SFToDbl(SFGetTag(sh, SF_NUM), 0)) > 0 Then
                    tpl = SFGetTag(sh, "SciFig_CapTpl")
                    pfx = SFGetTag(sh, "SciFig_CapPfx")
                    If Len(tpl) > 0 Then
                        If tpl = "AUTO" Then
                            txt = SFCaption_AutoText(pfx, nxt)
                        Else
                            txt = Replace(tpl, "{n}", CStr(nxt))
                        End If
                        On Error Resume Next
                        sh.TextFrame.TextRange.Text = txt
                        On Error GoTo 0
                        SFSetTag sh, SF_NUM, CStr(nxt)
                        nxt = nxt + 1
                        cnt = cnt + 1
                    End If
                End If
            Next i
        End If
    Next s
    SFMsg "已按全文顺序重新编号 " & CStr(cnt) & " 条自动编号图注。"
End Sub
