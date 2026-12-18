Option Explicit

' ============================================================
'  SciPanel - Markdown / 富文本 / LaTeX 公式 / 黑底白字
' ============================================================

Private Function SFRich_IsAlnum(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    If ch >= "0" And ch <= "9" Then SFRich_IsAlnum = True: Exit Function
    If ch >= "A" And ch <= "Z" Then SFRich_IsAlnum = True: Exit Function
    If ch >= "a" And ch <= "z" Then SFRich_IsAlnum = True: Exit Function
    If AscW(ch) > 127 Then SFRich_IsAlnum = True
End Function

Private Sub SFRich_WriteUtf8(ByVal path As String, ByVal txt As String)
    Dim st As Object
    On Error GoTo Eh
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText txt
    st.SaveToFile path, 2
    st.Close
    Exit Sub
Eh:
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open path For Output As #f
    Print #f, txt;
    Close #f
End Sub

Private Sub SFRich_PushChar(ByVal ch As String, ByRef plain As String, ByRef segStart() As Long, ByRef segLen() As Long, ByRef segBold() As Boolean, ByRef segItalic() As Boolean, ByRef segCode() As Boolean, ByRef segCount As Long, ByVal bB As Boolean, ByVal bI As Boolean, ByVal bC As Boolean)
    If segCount = 0 Then
        ReDim segStart(1 To 1): ReDim segLen(1 To 1)
        ReDim segBold(1 To 1): ReDim segItalic(1 To 1): ReDim segCode(1 To 1)
        segCount = 1
        segStart(1) = 1
        segLen(1) = 0
        segBold(1) = bB
        segItalic(1) = bI
        segCode(1) = bC
    ElseIf bB <> segBold(segCount) Or bI <> segItalic(segCount) Or bC <> segCode(segCount) Then
        segCount = segCount + 1
        ReDim Preserve segStart(1 To segCount): ReDim Preserve segLen(1 To segCount)
        ReDim Preserve segBold(1 To segCount): ReDim Preserve segItalic(1 To segCount)
        ReDim Preserve segCode(1 To segCount)
        segStart(segCount) = Len(plain) + 1
        segLen(segCount) = 0
        segBold(segCount) = bB
        segItalic(segCount) = bI
        segCode(segCount) = bC
    End If
    plain = plain & ch
    segLen(segCount) = segLen(segCount) + 1
End Sub

Private Sub SFRich_ParseInline(ByVal raw As String, ByRef plain As String, ByRef segStart() As Long, ByRef segLen() As Long, ByRef segBold() As Boolean, ByRef segItalic() As Boolean, ByRef segCode() As Boolean, ByRef segCount As Long)
    Dim i As Long, n As Long, ch As String
    Dim bB As Boolean, bI As Boolean, bC As Boolean
    n = Len(raw)
    plain = ""
    segCount = 0
    i = 1
    Do While i <= n
        ch = Mid$(raw, i, 1)
        If ch = "\" And i < n Then
            i = i + 1
            SFRich_PushChar Mid$(raw, i, 1), plain, segStart, segLen, segBold, segItalic, segCode, segCount, bB, bI, bC
            i = i + 1
        ElseIf ch = "*" Then
            If Mid$(raw, i, 2) = "**" Then
                bB = Not bB
                i = i + 2
            Else
                bI = Not bI
                i = i + 1
            End If
        ElseIf ch = "_" Then
            If (i = 1 Or Not SFRich_IsAlnum(Mid$(raw, i - 1, 1))) And (i = n Or Not SFRich_IsAlnum(Mid$(raw, i + 1, 1))) Then
                bI = Not bI
                i = i + 1
            Else
                SFRich_PushChar ch, plain, segStart, segLen, segBold, segItalic, segCode, segCount, bB, bI, bC
                i = i + 1
            End If
        ElseIf ch = "`" Then
            bC = Not bC
            i = i + 1
        Else
            SFRich_PushChar ch, plain, segStart, segLen, segBold, segItalic, segCode, segCount, bB, bI, bC
            i = i + 1
        End If
    Loop
End Sub

Private Sub SFRich_ParseLines(ByVal md As String, ByRef rawLines() As String, ByRef plainLines() As String, ByRef headLv() As Long, ByRef bulletKind() As Long, ByRef lineCount As Long)
    Dim norm As String, parts() As String
    Dim i As Long, t As String, lv As Long, bk As Long, j As Long, k As Long
    Dim dummyS() As Long, dummyL() As Long
    Dim dummyB() As Boolean, dummyI() As Boolean, dummyC() As Boolean
    Dim cnt As Long

    norm = Replace(md, vbCrLf, vbCr)
    norm = Replace(norm, vbLf, vbCr)
    norm = Replace(norm, vbTab, "    ")
    parts = Split(norm, vbCr)
    lineCount = UBound(parts) - LBound(parts) + 1
    ' 去末尾空行，避免 PowerPoint 多出空段落
    Do While lineCount > 1
        If Len(Trim$(parts(lineCount - 1))) = 0 Then lineCount = lineCount - 1 Else Exit Do
    Loop
    If lineCount < 1 Then lineCount = 1
    ReDim rawLines(1 To lineCount)
    ReDim plainLines(1 To lineCount)
    ReDim headLv(1 To lineCount)
    ReDim bulletKind(1 To lineCount)

    For i = 1 To lineCount
        t = Trim$(parts(i - 1))
        lv = 0: bk = 0
        j = 0
        Do While j < Len(t) And Mid$(t, j + 1, 1) = "#" And j < 3
            j = j + 1
        Loop
        If j > 0 And (j = Len(t) Or Mid$(t, j + 1, 1) = " ") Then
            lv = j
            t = Trim$(Mid$(t, j + 1))
            Do While Right$(t, 1) = "#"
                t = Trim$(Left$(t, Len(t) - 1))
            Loop
        ElseIf Left$(t, 2) = "- " Or Left$(t, 2) = "* " Or Left$(t, 2) = "+ " Then
            bk = 1
            t = Trim$(Mid$(t, 3))
        Else
            k = 1
            Do While k <= Len(t)
                If Mid$(t, k, 1) >= "0" And Mid$(t, k, 1) <= "9" Then
                    k = k + 1
                Else
                    Exit Do
                End If
            Loop
            If k >= 2 And Mid$(t, k, 2) = ". " Then
                bk = 2
                t = Trim$(Mid$(t, k + 2))
            ElseIf Left$(t, 2) = "> " Then
                t = Trim$(Mid$(t, 3))
            End If
        End If
        rawLines(i) = t
        headLv(i) = lv
        bulletKind(i) = bk
        SFRich_ParseInline t, plainLines(i), dummyS, dummyL, dummyB, dummyI, dummyC, cnt
    Next i
End Sub

Private Sub SFRich_FormatShape(ByVal tb As Shape, ByVal md As String, ByVal fontName As String, ByVal baseSize As Single, ByVal widthPt As Single)
    Dim raw() As String, plain() As String, head() As Long, bkind() As Long, lineCount As Long
    Dim full As String, i As Long, s As Long, pos As Long, ln As Long
    Dim lv As Long, bk As Long, pSize As Single, sc As Long
    Dim segS() As Long, segL() As Long
    Dim segB() As Boolean, segI() As Boolean, segC() As Boolean
    Dim pTxt As String
    Dim trAll As Object, para As Object, cr As Object

    SFRich_ParseLines md, raw, plain, head, bkind, lineCount
    full = plain(1)
    For i = 2 To lineCount
        full = full & vbCr & plain(i)
    Next i
    If baseSize < 4 Then baseSize = 12
    If Len(fontName) = 0 Then fontName = "Arial"

    With tb.TextFrame
        .MarginLeft = 6
        .MarginRight = 6
        .MarginTop = 4
        .MarginBottom = 4
        .WordWrap = msoTrue
        .AutoSize = ppAutoSizeShapeToFitText
        .VerticalAnchor = msoAnchorTop
        .TextRange.Text = full
    End With
    If widthPt > 5 Then
        On Error Resume Next
        tb.LockAspectRatio = msoFalse
        tb.Width = widthPt
        On Error GoTo 0
    End If

    Set trAll = tb.TextFrame.TextRange
    With trAll.Font
        .Name = fontName
        .Size = baseSize
        .Bold = msoFalse
        .Italic = msoFalse
        .Color.RGB = RGB(25, 25, 25)
    End With
    trAll.ParagraphFormat.Alignment = msoAlignLeft

    pos = 1
    On Error Resume Next
    For i = 1 To lineCount
        ln = Len(plain(i))
        lv = head(i)
        bk = bkind(i)
        pSize = baseSize
        Select Case lv
            Case 1: pSize = baseSize * 2#
            Case 2: pSize = baseSize * 1.55
            Case 3: pSize = baseSize * 1.25
        End Select
        Set para = trAll.Paragraphs(i, 1)
        If Not para Is Nothing Then
            If lv > 0 Then
                para.Font.Bold = msoTrue
                para.Font.Size = pSize
            End If
            If bk > 0 Then
                With para.ParagraphFormat.Bullet
                    .Visible = msoTrue
                    If bk = 2 Then
                        .Type = msoBulletNumbered
                    Else
                        .Type = msoBulletUnnumbered
                    End If
                    .RelativeSize = 0.9
                End With
            End If
            If ln > 0 Then
                SFRich_ParseInline raw(i), pTxt, segS, segL, segB, segI, segC, sc
                For s = 1 To sc
                    Set cr = trAll.Characters(pos + segS(s) - 1, segL(s))
                    If Not cr Is Nothing Then
                        If segB(s) Or lv > 0 Then cr.Font.Bold = msoTrue
                        If segI(s) Then cr.Font.Italic = msoTrue
                        If lv > 0 Then cr.Font.Size = pSize
                        If segC(s) Then
                            cr.Font.Name = "Consolas"
                            cr.Font.Color.RGB = RGB(185, 40, 50)
                            If lv = 0 Then cr.Font.Size = baseSize * 0.92
                        End If
                    End If
                Next s
            End If
        End If
        pos = pos + ln + 1
    Next i
    On Error GoTo 0
End Sub

Public Function SFRich_InsertMarkdown(ByVal mdText As String, ByVal fontName As String, ByVal baseSize As Single, ByVal widthCm As Single) As Long
    Dim sld As Slide, tb As Shape, p As Presentation
    Dim widthPt As Single
    Set sld = SFActiveSlide()
    If sld Is Nothing Then
        SFMsg "请先切换到要插入 Markdown 的幻灯片。"
        Exit Function
    End If
    If Len(Trim$(mdText)) = 0 Then
        SFErr "请输入 Markdown 内容。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    widthPt = widthCm * 28.3464567
    If widthPt < 60 Then widthPt = 340
    Set tb = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, widthPt, 60)
    tb.Name = "SciFig_Markdown"
    SFRich_FormatShape tb, mdText, fontName, baseSize, widthPt
    tb.Left = (p.PageSetup.SlideWidth - tb.Width) / 2
    If tb.Left < 10 Then tb.Left = 10
    tb.Top = p.PageSetup.SlideHeight * 0.12
    SFSetTag tb, SF_KIND, "Markdown"
    tb.Select
    SFRich_InsertMarkdown = 1
    SFMsg "已插入 Markdown 富文本框。"
End Function

Public Function SFRich_ConvertSelection(ByVal fontName As String, ByVal baseSize As Single) As Long
    Dim sr As ShapeRange, i As Long, cnt As Long
    Dim arr() As Shape, n As Long, sh As Shape
    Dim txt As String
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要转换为富文本的文本框。"
        Exit Function
    End If
    For i = 1 To sr.Count
        If sr(i).HasTextFrame Then
            If sr(i).TextFrame.HasText Then
                n = n + 1
                ReDim Preserve arr(1 To n)
                Set arr(n) = sr(i)
            End If
        End If
    Next i
    For i = 1 To n
        Set sh = arr(i)
        txt = sh.TextFrame.TextRange.Text
        SFRich_FormatShape sh, txt, fontName, baseSize, sh.Width
        cnt = cnt + 1
    Next i
    If cnt > 0 Then
        SFMsg "已将 " & CStr(cnt) & " 个文本框转换为富文本格式。"
    Else
        SFMsg "选中的对象中没有包含文字的文本框。"
    End If
    SFRich_ConvertSelection = cnt
End Function

Private Sub SFRich_BlackShape(ByVal sh As Shape, ByRef cnt As Long)
    Dim i As Long, ch As Shape
    Dim isText As Boolean
    If sh.Type = msoGroup Then
        For i = 1 To sh.GroupItems.Count
            SFRich_BlackShape sh.GroupItems(i), cnt
        Next i
        Exit Sub
    End If
    If SFIsPicture(sh) Then Exit Sub
    isText = False
    On Error Resume Next
    If sh.HasTextFrame Then
        If sh.TextFrame.HasText Then isText = True
    End If
    On Error GoTo 0
    If Not isText Then Exit Sub
    On Error Resume Next
    sh.Fill.Visible = msoTrue
    sh.Fill.Solid
    sh.Fill.ForeColor.RGB = RGB(18, 18, 18)
    sh.Fill.Transparency = 0
    sh.TextFrame.TextRange.Font.Color.RGB = RGB(245, 245, 245)
    On Error GoTo 0
    cnt = cnt + 1
End Sub

Public Function SFRich_BlackBackground() As Long
    Dim sr As ShapeRange, i As Long, cnt As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要改为黑底白字的文本框或标签。"
        Exit Function
    End If
    For i = 1 To sr.Count
        SFRich_BlackShape sr(i), cnt
    Next i
    If cnt > 0 Then
        SFMsg "已将 " & CStr(cnt) & " 个文本框/标签设为黑底白字。"
    Else
        SFMsg "选中的对象中没有可设置的文字对象。"
    End If
    SFRich_BlackBackground = cnt
End Function

Private Function SFRich_Q(ByVal s As String) As String
    SFRich_Q = Chr$(34) & s & Chr$(34)
End Function

Private Function SFRich_ColorHex(ByVal nm As String) As String
    Select Case LCase$(Trim$(nm))
        Case "red", "红色": SFRich_ColorHex = "#c82020"
        Case "blue", "蓝色": SFRich_ColorHex = "#005ac8"
        Case "green", "绿色": SFRich_ColorHex = "#1a8a3a"
        Case "gray", "grey", "灰色": SFRich_ColorHex = "#666666"
        Case "white", "白色": SFRich_ColorHex = "#ffffff"
        Case Else: SFRich_ColorHex = "#111111"
    End Select
End Function

Private Sub SFRich_EnsureScript(ByVal scriptPath As String)
    Dim s As String
    If Len(Dir$(scriptPath)) > 0 Then Exit Sub
    s = "import sys" & vbCrLf
    s = s & "try:" & vbCrLf
    s = s & "    import matplotlib" & vbCrLf
    s = s & "    matplotlib.use('Agg')" & vbCrLf
    s = s & "    import matplotlib.pyplot as plt" & vbCrLf
    s = s & "    tex_file, out_file, fontsize, color, dpi = sys.argv[1], sys.argv[2], float(sys.argv[3]), sys.argv[4], int(sys.argv[5])" & vbCrLf
    s = s & "    tex = open(tex_file, 'r', encoding='utf-8').read().strip()" & vbCrLf
    s = s & "    if not (tex.startswith('$') and tex.endswith('$')):" & vbCrLf
    s = s & "        tex = '$' + tex + '$'" & vbCrLf
    s = s & "    fig = plt.figure(figsize=(0.01, 0.01))" & vbCrLf
    s = s & "    fig.text(0.0, 0.0, tex, fontsize=fontsize, color=color)" & vbCrLf
    s = s & "    fig.savefig(out_file, dpi=dpi, transparent=True, bbox_inches='tight', pad_inches=0.06)" & vbCrLf
    s = s & "    sys.exit(0)" & vbCrLf
    s = s & "except Exception as e:" & vbCrLf
    s = s & "    open(out_file + '.err', 'w', encoding='utf-8').write(str(e))" & vbCrLf
    s = s & "    sys.exit(1)" & vbCrLf
    SFRich_WriteUtf8 scriptPath, s
End Sub

Private Function SFRich_ReadText(ByVal path As String) As String
    Dim st As Object, res As String
    On Error GoTo Eh
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    res = st.ReadText
    st.Close
    res = Replace(res, vbCrLf, " ")
    res = Replace(res, vbCr, " ")
    res = Replace(res, vbLf, " ")
    If Len(res) > 240 Then res = Left$(res, 240) & "…"
    SFRich_ReadText = res
    Exit Function
Eh:
    SFRich_ReadText = ""
End Function

Public Function SFRich_InsertLatex(ByVal tex As String, ByVal fontSize As Single, ByVal colorName As String) As Boolean
    Dim sld As Slide, p As Presentation, sh As Shape
    Dim tempDir As String, scriptPath As String, texPath As String, outPng As String
    Dim hexColor As String
    Dim exes() As String, k As Long, cmd As String, rc As Long
    Dim w As Long, h As Long, wpt As Single, hpt As Single, f As Single
    Dim msg As String

    tex = Trim$(tex)
    If Len(tex) = 0 Then
        SFErr "请输入 LaTeX 公式，例如：\frac{a}{b}+\sqrt{x^2+y^2}"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then
        SFErr "请先切换到要插入公式的幻灯片。"
        Exit Function
    End If
    If fontSize <= 0 Then fontSize = 16
    tempDir = Environ$("TEMP") & "\SciFig_Latex"
    If Not SFEnsureFolder(tempDir) Then
        SFErr "无法创建临时文件夹：" & tempDir
        Exit Function
    End If
    scriptPath = tempDir & "\render_latex.py"
    texPath = tempDir & "\formula.tex"
    outPng = tempDir & "\formula.png"
    On Error Resume Next
    If Len(Dir$(outPng)) > 0 Then Kill outPng
    If Len(Dir$(outPng & ".err")) > 0 Then Kill outPng & ".err"
    On Error GoTo 0
    SFRich_EnsureScript scriptPath
    SFRich_WriteUtf8 texPath, tex
    hexColor = SFRich_ColorHex(colorName)

    ReDim exes(1 To 8)
    exes(1) = "python"
    exes(2) = "py -3"
    exes(3) = SFRich_Q(Environ$("LOCALAPPDATA") & "\Programs\Python\Python310\python.exe")
    exes(4) = SFRich_Q(Environ$("LOCALAPPDATA") & "\Programs\Python\Python311\python.exe")
    exes(5) = SFRich_Q(Environ$("LOCALAPPDATA") & "\Programs\Python\Python312\python.exe")
    exes(6) = SFRich_Q(Environ$("LOCALAPPDATA") & "\Programs\Python\Python313\python.exe")
    exes(7) = SFRich_Q("C:\Python310\python.exe")
    exes(8) = SFRich_Q("C:\Python311\python.exe")

    For k = 1 To UBound(exes)
        cmd = exes(k) & " " & SFRich_Q(scriptPath) & " " & SFRich_Q(texPath) & " " & SFRich_Q(outPng) & " " & Replace(CStr(fontSize), ",", ".") & " " & SFRich_Q(hexColor) & " 300"
        rc = -1
        On Error Resume Next
        rc = CreateObject("WScript.Shell").Run(cmd, 0, True)
        If Err.Number = 0 Then
            If rc = 0 And Len(Dir$(outPng)) > 0 Then Exit For
        End If
        Err.Clear
        On Error GoTo 0
        If Len(Dir$(outPng)) > 0 Then Exit For
    Next k

    If Len(Dir$(outPng)) = 0 Then
        msg = SFRich_ReadText(outPng & ".err")
        If Len(msg) > 0 Then
            SFErr "LaTeX 公式渲染失败：" & vbCrLf & msg & vbCrLf & "请检查公式语法；需要本机可用的 Python + matplotlib。"
        Else
            SFErr "未找到可用的 Python + matplotlib，无法渲染 LaTeX 公式。" & vbCrLf & "请安装 Python 与 matplotlib，或改用普通文本框 / Markdown 文本。"
        End If
        Exit Function
    End If

    If Not SFPngSize(outPng, w, h) Then
        SFErr "LaTeX 公式图片生成异常。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    Set sh = sld.Shapes.AddPicture(outPng, msoFalse, msoTrue, 0, 0)
    On Error Resume Next
    sh.LockAspectRatio = msoFalse
    wpt = w * 72# / 300#
    hpt = h * 72# / 300#
    If wpt > p.PageSetup.SlideWidth * 0.8 Then
        f = p.PageSetup.SlideWidth * 0.8 / wpt
        wpt = wpt * f
        hpt = hpt * f
    End If
    If wpt < 1 Then wpt = 1
    If hpt < 1 Then hpt = 1
    sh.Width = wpt
    sh.Height = hpt
    sh.Left = (p.PageSetup.SlideWidth - wpt) / 2
    sh.Top = (p.PageSetup.SlideHeight - hpt) / 2
    If sh.Left < 0 Then sh.Left = 0
    If sh.Top < 0 Then sh.Top = 0
    On Error GoTo 0
    sh.Name = "SciFig_Latex"
    SFSetTag sh, SF_KIND, "Latex"
    SFSetTag sh, "SciFig_Latex", tex
    sh.Select
    SFMsg "已插入 LaTeX 公式（透明背景 PNG，300 DPI）。"
    SFRich_InsertLatex = True
End Function
