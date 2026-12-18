Option Explicit

' ============================================================
'  SciPanel - 科研配色与色盲模拟
' ============================================================

Public Function SFColor_PaletteColor(ByVal paletteKey As String, ByVal idx As Long) As Long
    Dim k As Long
    If idx < 0 Then idx = 0
    Select Case LCase$(paletteKey)
        Case "nature"
            k = (idx Mod 9) + 1
            SFColor_PaletteColor = Choose(k, RGB(230, 75, 53), RGB(77, 187, 213), RGB(0, 160, 135), RGB(60, 84, 136), RGB(243, 155, 127), RGB(132, 145, 180), RGB(145, 209, 194), RGB(220, 0, 0), RGB(126, 97, 72))
        Case "science"
            k = (idx Mod 7) + 1
            SFColor_PaletteColor = Choose(k, RGB(59, 73, 146), RGB(238, 0, 0), RGB(0, 139, 69), RGB(99, 24, 121), RGB(0, 130, 128), RGB(187, 0, 33), RGB(95, 85, 155))
        Case "cell"
            k = (idx Mod 9) + 1
            SFColor_PaletteColor = Choose(k, RGB(0, 114, 181), RGB(212, 90, 90), RGB(225, 135, 39), RGB(32, 133, 78), RGB(120, 118, 177), RGB(111, 153, 173), RGB(255, 220, 145), RGB(188, 60, 41), RGB(238, 76, 151))
        Case "lancet"
            k = (idx Mod 9) + 1
            SFColor_PaletteColor = Choose(k, RGB(0, 70, 139), RGB(237, 0, 0), RGB(66, 182, 237), RGB(0, 153, 180), RGB(146, 94, 159), RGB(253, 175, 145), RGB(173, 0, 42), RGB(173, 182, 182), RGB(27, 25, 25))
        Case "okabe"
            k = (idx Mod 8) + 1
            SFColor_PaletteColor = Choose(k, RGB(0, 0, 0), RGB(230, 159, 0), RGB(86, 180, 233), RGB(0, 158, 115), RGB(240, 228, 66), RGB(0, 114, 178), RGB(213, 94, 0), RGB(204, 121, 167))
        Case "tolbright"
            k = (idx Mod 7) + 1
            SFColor_PaletteColor = Choose(k, RGB(68, 119, 170), RGB(238, 102, 119), RGB(34, 136, 51), RGB(204, 187, 68), RGB(102, 204, 238), RGB(170, 51, 119), RGB(187, 187, 187))
        Case "gray"
            k = (idx Mod 8) + 1
            SFColor_PaletteColor = Choose(k, RGB(30, 30, 30), RGB(60, 60, 60), RGB(90, 90, 90), RGB(120, 120, 120), RGB(150, 150, 150), RGB(180, 180, 180), RGB(210, 210, 210), RGB(240, 240, 240))
        Case Else
            k = (idx Mod 9) + 1
            SFColor_PaletteColor = Choose(k, RGB(230, 75, 53), RGB(77, 187, 213), RGB(0, 160, 135), RGB(60, 84, 136), RGB(243, 155, 127), RGB(132, 145, 180), RGB(145, 209, 194), RGB(220, 0, 0), RGB(126, 97, 72))
    End Select
End Function

Public Function SFColor_PaletteLabel(ByVal paletteKey As String) As String
    Select Case LCase$(paletteKey)
        Case "nature": SFColor_PaletteLabel = "Nature / NPG"
        Case "science": SFColor_PaletteLabel = "Science / AAAS"
        Case "cell": SFColor_PaletteLabel = "Cell Press"
        Case "lancet": SFColor_PaletteLabel = "Lancet"
        Case "okabe": SFColor_PaletteLabel = "Okabe-Ito 色盲安全"
        Case "tolbright": SFColor_PaletteLabel = "Tol Bright 色盲安全"
        Case "gray": SFColor_PaletteLabel = "灰度渐变"
        Case Else: SFColor_PaletteLabel = paletteKey
    End Select
End Function

Private Function SFColor_FillShapes(ByVal shapes As Object, ByVal paletteKey As String, ByRef idx As Long) As Long
    Dim i As Long, sh As Shape, cnt As Long
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If sh.Type = msoGroup Then
            cnt = cnt + SFColor_FillShapes(sh.GroupItems, paletteKey, idx)
        ElseIf Not SFIsPicture(sh) Then
            If sh.Type <> msoTextBox And sh.Type <> msoLine Then
                On Error Resume Next
                sh.Fill.Visible = msoTrue
                sh.Fill.Solid
                sh.Fill.ForeColor.RGB = SFColor_PaletteColor(paletteKey, idx)
                If Err.Number = 0 Then
                    idx = idx + 1
                    cnt = cnt + 1
                End If
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next i
    SFColor_FillShapes = cnt
End Function

Public Function SFColor_ApplyFill(ByVal paletteKey As String) As Long
    Dim sr As ShapeRange, cnt As Long, idx As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要套用配色的形状（可多选；图片会被跳过）。"
        Exit Function
    End If
    cnt = SFColor_FillShapes(sr, paletteKey, idx)
    If cnt > 0 Then
        SFMsg "已为 " & CStr(cnt) & " 个形状套用 " & SFColor_PaletteLabel(paletteKey) & " 配色。"
    Else
        SFMsg "选中的对象中没有可填充的形状（已跳过图片、文本框与线条）。"
    End If
    SFColor_ApplyFill = cnt
End Function

Private Function SFColor_TextShapes(ByVal shapes As Object, ByVal paletteKey As String, ByRef idx As Long) As Long
    Dim i As Long, sh As Shape, cnt As Long
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If sh.Type = msoGroup Then
            cnt = cnt + SFColor_TextShapes(sh.GroupItems, paletteKey, idx)
        ElseIf Not SFIsPicture(sh) Then
            On Error Resume Next
            If sh.HasTextFrame Then
                If sh.TextFrame.HasText Then
                    sh.TextFrame.TextRange.Font.Color.RGB = SFColor_PaletteColor(paletteKey, idx)
                    If Err.Number = 0 Then
                        idx = idx + 1
                        cnt = cnt + 1
                    End If
                    Err.Clear
                End If
            End If
            On Error GoTo 0
        End If
    Next i
    SFColor_TextShapes = cnt
End Function

Public Function SFColor_ApplyText(ByVal paletteKey As String) As Long
    Dim sr As ShapeRange, cnt As Long, idx As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中文本框、标签或图注（可多选）。"
        Exit Function
    End If
    cnt = SFColor_TextShapes(sr, paletteKey, idx)
    If cnt > 0 Then
        SFMsg "已为 " & CStr(cnt) & " 个文字对象套用 " & SFColor_PaletteLabel(paletteKey) & " 字体配色。"
    Else
        SFMsg "选中的对象中没有可修改颜色的文字。"
    End If
    SFColor_ApplyText = cnt
End Function
