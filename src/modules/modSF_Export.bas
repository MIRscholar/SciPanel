Option Explicit

' ============================================================
'  SciPanel - 高清导出（整页/选中/原图/PDF/复制大图）
' ============================================================

#If VBA7 Then
    Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function LoadImageW Lib "user32" (ByVal hInst As LongPtr, ByVal lpszName As LongPtr, ByVal uType As Long, ByVal cx As Long, ByVal cy As Long, ByVal fuLoad As Long) As LongPtr
    Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
#Else
    Private Declare Function OpenClipboard Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function EmptyClipboard Lib "user32" () As Long
    Private Declare Function CloseClipboard Lib "user32" () As Long
    Private Declare Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As Long) As Long
    Private Declare Function LoadImageW Lib "user32" (ByVal hInst As Long, ByVal lpszName As Long, ByVal uType As Long, ByVal cx As Long, ByVal cy As Long, ByVal fuLoad As Long) As Long
    Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
#End If

' 把单个对象按指定 DPI（相对其当前显示尺寸）导出为图片
Public Function SFExport_ShapeHighRes(ByVal sh As Shape, ByVal outPath As String, ByVal fmt As String, ByVal dpi As Long) As Boolean
    Dim p As Presentation
    Dim passW As Long, passH As Long, filter As Long
    Dim ext As String
    Set p = Application.ActivePresentation
    If Len(outPath) = 0 Then Exit Function
    On Error Resume Next
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    On Error GoTo 0
    Select Case UCase$(fmt)
        Case "JPEG", "JPG"
            filter = 1
            ext = "jpg"
        Case "BMP"
            filter = 3
            ext = "bmp"
        Case Else
            filter = 2
            ext = "png"
    End Select
    ' 去掉扩展名不匹配的兜底：仍按 outPath 写出
    passW = CLng(p.PageSetup.SlideWidth / 96 * dpi)
    passH = CLng(p.PageSetup.SlideHeight / 96 * dpi)
    If passW < 1 Then passW = 1
    If passH < 1 Then passH = 1
    On Error Resume Next
    sh.Export outPath, filter, passW, passH
    If Err.Number = 0 Then
        SFExport_ShapeHighRes = (Len(Dir$(outPath)) > 0)
    Else
        Err.Clear
        SFExport_ShapeHighRes = False
    End If
    On Error GoTo 0
End Function

Private Function SFPutBmpClipboard(ByVal bmpPath As String) As Boolean
    Dim hBmp As LongPtr
    Dim ok As Boolean
    On Error GoTo Eh
    hBmp = LoadImageW(0, StrPtr(bmpPath), 0, 0, 0, &H10)
    If hBmp = 0 Then Exit Function
    If OpenClipboard(0) = 0 Then
        DeleteObject hBmp
        Exit Function
    End If
    EmptyClipboard
    If SetClipboardData(2, hBmp) <> 0 Then ok = True Else DeleteObject hBmp
    CloseClipboard
    SFPutBmpClipboard = ok
    Exit Function
Eh:
    On Error Resume Next
    CloseClipboard
    SFPutBmpClipboard = False
End Function

' 复制当前页高分辨率大图到剪贴板
Public Function SFExport_CopyBigImage(Optional ByVal dpi As Long = 300) As Boolean
    Dim p As Presentation, s As Slide
    Dim tempDir As String, bmpPath As String
    Dim pxW As Long, pxH As Long
    Dim ok As Boolean
    Set p = Application.ActivePresentation
    Set s = SFActiveSlide()
    If s Is Nothing Then
        SFMsg "请先切换到要复制的幻灯片。"
        Exit Function
    End If
    If dpi < 96 Then dpi = 96
    If dpi > 1200 Then dpi = 1200
    tempDir = Environ$("TEMP") & "\SciFig_Clip"
    If Not SFEnsureFolder(tempDir) Then
        SFErr "无法创建临时文件夹：" & tempDir
        Exit Function
    End If
    bmpPath = tempDir & "\SciFig_Clip_" & Format$(Now, "yyyymmdd_hhnnss") & ".bmp"
    pxW = CLng(p.PageSetup.SlideWidth / 72 * dpi)
    pxH = CLng(p.PageSetup.SlideHeight / 72 * dpi)
    On Error Resume Next
    If Len(Dir$(bmpPath)) > 0 Then Kill bmpPath
    s.Export bmpPath, "BMP", pxW, pxH
    If Err.Number <> 0 Then
        Err.Clear
        SFErr "复制大图失败：无法生成临时图像。"
        Exit Function
    End If
    On Error GoTo 0
    ok = SFPutBmpClipboard(bmpPath)
    On Error Resume Next
    Kill bmpPath
    On Error GoTo 0
    If ok Then
        SFMsg "已复制当前页大图到剪贴板（" & CStr(dpi) & " DPI，" & CStr(pxW) & "×" & CStr(pxH) & " 像素）。" & vbCrLf & "可直接粘贴到微信、Word、邮件或其它软件。"
    Else
        SFErr "复制到剪贴板失败，请尝试使用『高清导出』保存为文件。"
    End If
    SFExport_CopyBigImage = ok
End Function

' 导出选中对象为矢量 PDF（原生复制到临时演示文稿，按选区紧凑页面保存）
Private Function SFExport_SelectionPDF(ByVal marginPt As Single, ByVal widthMm As Single, ByVal outPath As String) As Long
    Dim sld As Slide, sr As ShapeRange, p As Presentation
    Dim tmpP As Presentation, tmpSld As Slide, pr As ShapeRange, grp As Shape
    Dim i As Long, l As Single, t As Single, r As Single, b As Single
    Dim l1 As Single, t1 As Single, r1 As Single, b1 As Single
    Dim sw As Single, shh As Single
    Dim leftPt As Single, topPt As Single, rightPt As Single, bottomPt As Single
    Dim regionW As Single, regionH As Single
    Dim pageW As Single, pageH As Single, canvasW As Single, canvasH As Single
    Dim padX As Single, padY As Single
    Dim pl As Single, pt As Single, prr As Single, pb As Single
    Dim sc As Double, dx As Single, dy As Single
    Dim targetL As Single, targetT As Single
    Dim cancelled As Boolean, ok As Long
    Dim eDesc As String

    On Error GoTo Eh
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    Set sr = SFSelectionShapes()
    If sr Is Nothing Or sr.Count = 0 Then
        SFMsg "请先选中要导出 PDF 的对象（图片、形状、组合或标注）。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    sw = p.PageSetup.SlideWidth: shh = p.PageSetup.SlideHeight
    If marginPt < 0 Then marginPt = 0
    SFExp_ShapeBounds sr(1), l, t, r, b
    For i = 2 To sr.Count
        SFExp_ShapeBounds sr(i), l1, t1, r1, b1
        If l1 < l Then l = l1
        If t1 < t Then t = t1
        If r1 > r Then r = r1
        If b1 > b Then b = b1
    Next i
    leftPt = l - marginPt: topPt = t - marginPt
    rightPt = r + marginPt: bottomPt = b + marginPt
    If leftPt < 0 Then leftPt = 0
    If topPt < 0 Then topPt = 0
    If rightPt > sw Then rightPt = sw
    If bottomPt > shh Then bottomPt = shh
    regionW = rightPt - leftPt
    regionH = bottomPt - topPt
    If regionW <= 0.1 Or regionH <= 0.1 Then Exit Function
    pageW = regionW: pageH = regionH
    If widthMm > 0.01 Then
        pageW = widthMm / 25.4 * 72#
        pageH = pageW * regionH / regionW
    End If
    canvasW = pageW: canvasH = pageH
    If canvasW < 72 Then canvasW = 72
    If canvasH < 72 Then canvasH = 72
    padX = (canvasW - pageW) / 2
    padY = (canvasH - pageH) / 2

    SFProg_Start "导出选中 PDF", 100
    If SFProg_Update(10, "准备页面…") Then
        cancelled = True
        GoTo Clean
    End If
    Set tmpP = Presentations.Add(msoFalse)
    tmpP.PageSetup.SlideWidth = canvasW
    tmpP.PageSetup.SlideHeight = canvasH
    Set tmpSld = tmpP.Slides.Add(1, 12)
    sr.Copy
    Set pr = tmpSld.Shapes.Paste
    If pr Is Nothing Then GoTo Clean
    If pr.Count = 0 Then GoTo Clean
    SFExp_ShapeBounds pr(1), pl, pt, prr, pb
    For i = 2 To pr.Count
        SFExp_ShapeBounds pr(i), l1, t1, r1, b1
        If l1 < pl Then pl = l1
        If t1 < pt Then pt = t1
        If r1 > prr Then prr = r1
        If b1 > pb Then pb = b1
    Next i
    If SFProg_Update(40, "排布选中对象…") Then
        cancelled = True
        GoTo Clean
    End If
    sc = 1#
    If widthMm > 0.01 Then sc = pageW / regionW
    If sc <> 1# Then
        If pr.Count > 1 Then
            Set grp = pr.Group
        Else
            Set grp = pr(1)
        End If
        grp.LockAspectRatio = msoFalse
        grp.Width = CSng((prr - pl) * sc)
        grp.Height = CSng((pb - pt) * sc)
        targetL = padX + (l - leftPt) * sc
        targetT = padY + (t - topPt) * sc
        grp.Left = targetL
        grp.Top = targetT
    Else
        targetL = padX + (l - leftPt)
        targetT = padY + (t - topPt)
        dx = targetL - pl
        dy = targetT - pt
        For i = 1 To pr.Count
            pr(i).Left = pr(i).Left + dx
            pr(i).Top = pr(i).Top + dy
        Next i
    End If
    If SFProg_Update(70, "保存 PDF…") Then
        cancelled = True
        GoTo Clean
    End If
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    tmpP.SaveAs outPath, 32
    If Len(Dir$(outPath)) > 0 Then ok = 1
Clean:
    On Error Resume Next
    If Not tmpP Is Nothing Then
        tmpP.Saved = msoTrue
        tmpP.Close
    End If
    SFProg_End
    If cancelled Then
        SFMsg "已取消导出。"
        SFExport_SelectionPDF = 0
    ElseIf ok = 1 Then
        SFMsg "已导出选中对象 PDF：" & vbCrLf & outPath
        SFExport_SelectionPDF = 1
    Else
        SFErr "选中对象 PDF 导出失败，未生成文件。"
        SFExport_SelectionPDF = 0
    End If
    Exit Function
Eh:
    eDesc = Err.Description
    On Error Resume Next
    If Not tmpP Is Nothing Then
        tmpP.Saved = msoTrue
        tmpP.Close
    End If
    SFProg_End
    SFErr "选中对象 PDF 导出失败：" & eDesc
    SFExport_SelectionPDF = 0
End Function

Private Function SFExport_PDF(ByVal scopeKey As String, ByVal sDir As String, ByVal pfx As String, Optional ByVal widthMm As Single = 0, Optional ByVal marginPt As Single = 4) As Long
    Dim p As Presentation, cur As Slide
    Dim outPath As String
    Dim newP As Presentation
    Dim ok As Boolean
    If scopeKey = "selection" Then
        outPath = sDir & pfx & "_Selection.pdf"
        SFExport_PDF = SFExport_SelectionPDF(marginPt, widthMm, outPath)
        Exit Function
    End If
    If scopeKey = "original" Or scopeKey = "tight" Or scopeKey = "transparent" Then
        SFErr "PDF 导出仅支持『当前幻灯片』『所有幻灯片』或『选中对象』。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    On Error GoTo Eh
    If scopeKey = "current" Then
        Set cur = SFActiveSlide()
        If cur Is Nothing Then
            SFMsg "请先切换到要导出的幻灯片。"
            Exit Function
        End If
        outPath = sDir & pfx & "_Slide" & Format$(cur.SlideIndex, "00") & ".pdf"
        Set newP = Presentations.Add(msoFalse)
        newP.PageSetup.SlideWidth = p.PageSetup.SlideWidth
        newP.PageSetup.SlideHeight = p.PageSetup.SlideHeight
        cur.Copy
        newP.Slides.Paste
        If Len(Dir$(outPath)) > 0 Then Kill outPath
        newP.SaveAs outPath, 32
        newP.Saved = msoTrue
        newP.Close
        Set newP = Nothing
    Else
        outPath = sDir & pfx & ".pdf"
        If Len(Dir$(outPath)) > 0 Then Kill outPath
        p.SaveCopyAs outPath, 32
    End If
    If Len(Dir$(outPath)) > 0 Then ok = True
    If ok Then
        SFMsg "已导出 PDF：" & vbCrLf & outPath
        SFExport_PDF = 1
    Else
        SFErr "PDF 导出失败，未生成文件。"
    End If
    Exit Function
Eh:
    On Error Resume Next
    If Not newP Is Nothing Then newP.Close
    SFErr "PDF 导出失败：" & Err.Description
End Function

Public Function SFExport_LastFolderFile() As String
    Dim d As String
    d = Environ$("APPDATA") & "\Microsoft\AddIns"
    If Not SFEnsureFolder(d) Then d = Environ$("TEMP")
    SFExport_LastFolderFile = d & "\SciPanel_last_export_dir.txt"
End Function

Private Function SFExp_ReadSetting(ByVal path As String) As String
    Dim st As Object, txt As String
    On Error GoTo Eh
    If Len(Dir$(path)) = 0 Then Exit Function
    If FileLen(path) = 0 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    txt = st.ReadText
    st.Close
    SFExp_ReadSetting = txt
    Exit Function
Eh:
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open path For Input As #f
    If LOF(f) > 0 Then txt = Input$(LOF(f), f)
    Close #f
    SFExp_ReadSetting = txt
End Function

Private Sub SFExp_WriteSetting(ByVal path As String, ByVal txt As String)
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

Public Function SFExport_DefaultFolder() As String
    Dim p As String, saved As String
    saved = ""
    On Error Resume Next
    saved = Trim$(SFExp_ReadSetting(SFExport_LastFolderFile()))
    On Error GoTo 0
    If Len(saved) > 0 Then
        SFExport_DefaultFolder = saved
        Exit Function
    End If
    p = ""
    On Error Resume Next
    p = Application.ActivePresentation.Path
    On Error GoTo 0
    If Len(p) > 0 Then
        SFExport_DefaultFolder = p & "\SciPanel导出"
    Else
        SFExport_DefaultFolder = Environ("USERPROFILE") & "\Desktop\SciPanel导出"
    End If
End Function

Public Sub SFExport_RememberFolder(ByVal folder As String)
    Dim s As String, old As String
    s = Trim$(folder)
    Do While Len(s) > 3 And Right$(s, 1) = "\"
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) = 0 Then Exit Sub
    If InStr(s, ":") = 0 And Left$(s, 2) <> "\\" Then Exit Sub
    On Error Resume Next
    old = Trim$(SFExp_ReadSetting(SFExport_LastFolderFile()))
    If old = s Then Exit Sub
    SFExp_WriteSetting SFExport_LastFolderFile(), s
    On Error GoTo 0
End Sub

Private Function SFSanitizeName(ByVal s As String, ByVal def As String) As String
    Dim t As String, i As Long, ch As String, res As String
    t = Trim$(s)
    If Len(t) = 0 Then t = def
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If InStr(1, "\/:*?""<>|", ch) > 0 Then
            res = res & "_"
        Else
            res = res & ch
        End If
    Next i
    SFSanitizeName = res
End Function

Public Function SFEnsureFolder(ByVal folder As String) As Boolean
    Dim p As String, parent As String
    p = folder
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    If Len(p) = 0 Then Exit Function
    If Len(Dir$(p, vbDirectory)) > 0 Then
        SFEnsureFolder = True
        Exit Function
    End If
    If InStrRev(p, "\") > 3 Then
        parent = Left$(p, InStrRev(p, "\") - 1)
        SFEnsureFolder parent
    End If
    On Error Resume Next
    MkDir p
    On Error GoTo 0
    SFEnsureFolder = (Len(Dir$(p, vbDirectory)) > 0)
End Function

Private Sub SFExp_ShapeBounds(ByVal sh As Shape, ByRef l As Single, ByRef t As Single, ByRef r As Single, ByRef b As Single)
    Dim cx As Single, cy As Single, hw As Single, hh As Single
    Dim rad As Double, dx As Double, dy As Double
    cx = sh.Left + sh.Width / 2
    cy = sh.Top + sh.Height / 2
    hw = sh.Width / 2
    hh = sh.Height / 2
    If Abs(sh.Rotation) < 0.01 Then
        l = sh.Left: t = sh.Top: r = sh.Left + sh.Width: b = sh.Top + sh.Height
        Exit Sub
    End If
    rad = sh.Rotation * 3.14159265358979 / 180#
    dx = Abs(hw * Cos(rad)) + Abs(hh * Sin(rad))
    dy = Abs(hw * Sin(rad)) + Abs(hh * Cos(rad))
    l = cx - dx: t = cy - dy: r = cx + dx: b = cy + dy
End Sub

Private Sub SFExp_PutLong(ByRef arr() As Byte, ByVal off As Long, ByVal v As Long)
    arr(off) = CByte(v And 255)
    arr(off + 1) = CByte((v \ 256) And 255)
    arr(off + 2) = CByte((v \ 65536) And 255)
    arr(off + 3) = CByte((v \ 16777216) And 255)
End Sub

Private Function SFExp_CropBmp(ByVal srcBmp As String, ByVal dstBmp As String, ByVal x0 As Long, ByVal y0 As Long, ByVal cw As Long, ByVal ch As Long) As Boolean
    Dim w As Long, h As Long, offBits As Long
    Dim data() As Byte, outData() As Byte
    Dim srcStride As Long, dstStride As Long
    Dim y As Long, b As Long, srcOff As Long, dstOff As Long
    Dim fileSize As Long, imgSize As Long
    If Not SFProc_ReadBmp(srcBmp, w, h, offBits, data) Then Exit Function
    If x0 < 0 Or y0 < 0 Or cw < 1 Or ch < 1 Then Exit Function
    If x0 + cw > w Or y0 + ch > h Then Exit Function
    srcStride = ((w * 3 + 3) \ 4) * 4
    dstStride = ((cw * 3 + 3) \ 4) * 4
    imgSize = dstStride * ch
    fileSize = offBits + imgSize
    ReDim outData(0 To fileSize - 1)
    For b = 0 To offBits - 1
        outData(b) = data(b)
    Next b
    SFExp_PutLong outData, 2, fileSize
    SFExp_PutLong outData, 18, cw
    SFExp_PutLong outData, 22, ch
    SFExp_PutLong outData, 34, imgSize
    For y = 0 To ch - 1
        srcOff = offBits + (h - y0 - ch + y) * srcStride + x0 * 3
        dstOff = offBits + y * dstStride
        For b = 0 To cw * 3 - 1
            outData(dstOff + b) = data(srcOff + b)
        Next b
    Next y
    SFExp_CropBmp = SFProc_WriteBytes(dstBmp, outData)
End Function

' 选区拼图紧凑裁剪导出：按选区外接矩形(+边距)从页面高分辨率导出中裁剪
Public Function SFExport_SelectionTight(ByVal dpi As Long, ByVal marginPt As Single, ByVal fmt As String, ByVal outPath As String, Optional ByVal widthMm As Single = 0) As Boolean
    Dim s As Slide, sr As ShapeRange, p As Presentation
    Dim i As Long, l As Single, t As Single, r As Single, b As Single
    Dim l1 As Single, t1 As Single, r1 As Single, b1 As Single
    Dim sw As Single, shh As Single
    Dim leftPt As Single, topPt As Single, rightPt As Single, bottomPt As Single
    Dim regionW As Single, regionH As Single
    Dim dpiUse As Double
    Dim targetW As Long
    Dim pxW As Long, pxH As Long, x0 As Long, y0 As Long, x1 As Long, y1 As Long
    Dim cw As Long, ch As Long
    Dim slideBmp As String, cropBmp As String
    Dim tmp As Shape, ok As Boolean
    Dim cancelled As Boolean, attempted As Boolean

    Set s = SFActiveSlide()
    If s Is Nothing Then Exit Function
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then Exit Function
    If sr.Count = 0 Then Exit Function
    Set p = Application.ActivePresentation
    sw = p.PageSetup.SlideWidth
    shh = p.PageSetup.SlideHeight
    If marginPt < 0 Then marginPt = 0
    If dpi < 36 Then dpi = 72
    If dpi > 2400 Then dpi = 2400
    SFExp_ShapeBounds sr(1), l, t, r, b
    For i = 2 To sr.Count
        SFExp_ShapeBounds sr(i), l1, t1, r1, b1
        If l1 < l Then l = l1
        If t1 < t Then t = t1
        If r1 > r Then r = r1
        If b1 > b Then b = b1
    Next i
    leftPt = l - marginPt: topPt = t - marginPt
    rightPt = r + marginPt: bottomPt = b + marginPt
    If leftPt < 0 Then leftPt = 0
    If topPt < 0 Then topPt = 0
    If rightPt > sw Then rightPt = sw
    If bottomPt > shh Then bottomPt = shh
    regionW = rightPt - leftPt
    regionH = bottomPt - topPt
    If regionW <= 0.1 Or regionH <= 0.1 Then Exit Function

    dpiUse = dpi
    targetW = 0
    If widthMm > 0.01 Then
        dpiUse = (widthMm / 25.4 * dpi) * 72# / regionW
        If dpiUse < 24 Then dpiUse = 24
        If dpiUse > 4800 Then dpiUse = 4800
        targetW = CLng(Int(regionW / 72# * dpiUse + 0.5))
        If targetW < 1 Then targetW = 1
    End If
    pxW = CLng(Int(sw / 72# * dpiUse + 0.5))
    pxH = CLng(Int(shh / 72# * dpiUse + 0.5))
    If pxW < 1 Or pxH < 1 Then Exit Function
    x0 = CLng(Int(leftPt * dpiUse / 72#))
    y0 = CLng(Int(topPt * dpiUse / 72#))
    x1 = CLng(Int(rightPt * dpiUse / 72# + 0.999))
    y1 = CLng(Int(bottomPt * dpiUse / 72# + 0.999))
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 > pxW - 1 Then x1 = pxW - 1
    If y1 > pxH - 1 Then y1 = pxH - 1
    cw = x1 - x0 + 1
    ch = y1 - y0 + 1
    If targetW > 0 Then
        If targetW > pxW Then targetW = pxW
        cw = targetW
        If x0 + cw - 1 > pxW - 1 Then x0 = pxW - cw
        If x0 < 0 Then x0 = 0
        ch = CLng(Int(cw * regionH / regionW + 0.5))
        If ch < 1 Then ch = 1
        If y0 + ch - 1 > pxH - 1 Then y0 = pxH - ch
        If y0 < 0 Then y0 = 0
    End If
    If cw < 1 Or ch < 1 Then Exit Function

    slideBmp = SFProc_TempFile("_tight_slide.bmp")
    cropBmp = SFProc_TempFile("_tight_crop.bmp")
    SFProg_Start "选区拼图导出", 100
    On Error GoTo Eh
    If SFProg_Update(15, "渲染选区页面…") Then cancelled = True: GoTo Clean
    If Len(Dir$(slideBmp)) > 0 Then Kill slideBmp
    s.Export slideBmp, "BMP", pxW, pxH
    If Len(Dir$(slideBmp)) = 0 Then GoTo Clean
    If SFProg_Update(50, "裁剪选区…") Then cancelled = True: GoTo Clean
    If SFProg_Check() Then cancelled = True: GoTo Clean
    If Not SFExp_CropBmp(slideBmp, cropBmp, x0, y0, cw, ch) Then GoTo Clean
    If SFProg_Update(75, "保存 " & UCase$(fmt) & " 图像…") Then cancelled = True: GoTo Clean
    If SFProg_Check() Then cancelled = True: GoTo Clean
    attempted = True
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    Set tmp = s.Shapes.AddPicture(cropBmp, msoFalse, msoTrue, 0, 0)
    tmp.LockAspectRatio = msoFalse
    tmp.Width = cw * 0.75
    tmp.Height = ch * 0.75
    ok = SFExport_ShapeHighRes(tmp, outPath, fmt, 96)
    tmp.Delete
    Set tmp = Nothing
Clean:
    On Error Resume Next
    If Not tmp Is Nothing Then tmp.Delete
    If Len(slideBmp) > 0 Then Kill slideBmp
    If Len(cropBmp) > 0 Then Kill cropBmp
    If Not ok And attempted Then
        If Len(outPath) > 0 Then
            If Len(Dir$(outPath)) > 0 Then Kill outPath
        End If
    End If
    SFProg_End
    SFExport_SelectionTight = (ok And Not cancelled)
    Exit Function
Eh:
    On Error Resume Next
    If Not tmp Is Nothing Then tmp.Delete
    If Len(slideBmp) > 0 Then Kill slideBmp
    If Len(cropBmp) > 0 Then Kill cropBmp
    SFProg_End
    SFExport_SelectionTight = False
End Function

Public Function SFExport_Run(ByVal scopeKey As String, ByVal dpi As Long, ByVal fmt As String, ByVal folder As String, ByVal prefix As String, ByVal openAfter As Boolean, Optional ByVal marginPt As Single = 4, Optional ByVal widthMm As Single = 0) As Long
    Dim p As Presentation, s As Slide, curSlide As Slide
    Dim sr As ShapeRange, sh As Shape
    Dim pxW As Long, pxH As Long, w As Long, h As Long
    Dim ext As String, slideFilter As String, shapeFilter As Long
    Dim sDir As String, pfx As String
    Dim cnt As Long, fail As Long
    Dim i As Long
    Dim effDpi As Double

    If dpi < 36 Then dpi = 72
    If dpi > 2400 Then dpi = 2400
    If widthMm < 0.01 Then widthMm = 0
    If widthMm > 2000 Then widthMm = 2000
    SFProg_ResetLast
    pfx = SFSanitizeName(prefix, "SciPanel")
    sDir = Trim$(folder)
    If Len(sDir) = 0 Then sDir = SFExport_DefaultFolder()
    If Not SFEnsureFolder(sDir) Then
        SFErr "无法创建输出文件夹：" & vbCrLf & sDir
        SFExport_Run = 0
        Exit Function
    End If
    If Right$(sDir, 1) <> "\" Then sDir = sDir & "\"

    If UCase$(fmt) = "PDF" Then
        SFExport_Run = SFExport_PDF(scopeKey, sDir, pfx, widthMm, marginPt)
        Exit Function
    End If

    fmt = UCase$(Trim$(fmt))
    Select Case fmt
        Case "JPEG", "JPG"
            fmt = "JPEG"
            ext = "jpg"
            slideFilter = "JPG"
            shapeFilter = 1
        Case "TIFF", "TIF"
            fmt = "TIFF"
            ext = "tif"
            slideFilter = "TIF"
            shapeFilter = 0
        Case Else
            fmt = "PNG"
            ext = "png"
            slideFilter = "PNG"
            shapeFilter = 2
    End Select

    Set p = Application.ActivePresentation

    If scopeKey = "transparent" Then
        If fmt <> "PNG" Then
            SFErr "透明背景导出仅支持 PNG 格式，请将格式改为 PNG。"
            SFExport_Run = 0
            Exit Function
        End If
        Set sr = SFSelectionShapes()
        If sr Is Nothing Then
            SFMsg "请先选中要以透明背景导出的对象（图片、形状、组合或标注）。"
            SFExport_Run = 0
            Exit Function
        End If
        If SFExport_TransparentSelection(dpi, marginPt, sDir & pfx & "_SelectionTransparent.png", widthMm) Then
            cnt = 1
        Else
            fail = 1
        End If
    ElseIf scopeKey = "selection" Then
        If fmt = "TIFF" Then
            SFErr "导出选中对象暂不支持 TIFF 格式，请选择 PNG、JPEG 或 PDF，或使用『所有幻灯片/当前幻灯片』导出 TIFF。"
            SFExport_Run = 0
            Exit Function
        End If
        Set sr = SFSelectionShapes()
        If sr Is Nothing Then
            SFMsg "请先选中要导出的对象（图片、组合或形状），或把范围改为整页导出。"
            SFExport_Run = 0
            Exit Function
        End If
        ' Shape.Export 的缩放参数按 96 DPI 的整页像素换算，选中对象按其在页面上的相对大小导出
        pxW = CLng(p.PageSetup.SlideWidth / 96 * dpi)
        pxH = CLng(p.PageSetup.SlideHeight / 96 * dpi)
        If pxW < 1 Then pxW = 1
        If pxH < 1 Then pxH = 1
        For i = 1 To sr.Count
            Set sh = sr(i)
            If widthMm > 0 Then
                effDpi = widthMm / 25.4 * dpi
                If sh.Width > 0.1 And p.PageSetup.SlideWidth > 0.1 Then
                    pxW = CLng(Int(effDpi * p.PageSetup.SlideWidth / sh.Width + 0.5))
                    pxH = CLng(Int(p.PageSetup.SlideHeight / p.PageSetup.SlideWidth * pxW + 0.5))
                End If
                If pxW < 1 Then pxW = 1
                If pxH < 1 Then pxH = 1
                If pxW > 30000 Then pxW = 30000
                If pxH > 30000 Then pxH = 30000
            Else
                pxW = CLng(p.PageSetup.SlideWidth / 96 * dpi)
                pxH = CLng(p.PageSetup.SlideHeight / 96 * dpi)
                If pxW < 1 Then pxW = 1
                If pxH < 1 Then pxH = 1
            End If
            On Error Resume Next
            sh.Export sDir & pfx & "_" & Format$(i, "00") & "." & ext, shapeFilter, pxW, pxH
            If Err.Number = 0 Then
                cnt = cnt + 1
            Else
                Err.Clear
                fail = fail + 1
            End If
            On Error GoTo 0
        Next i
    ElseIf scopeKey = "tight" Then
        If fmt = "TIFF" Then
            SFErr "选区拼图紧凑导出暂不支持 TIFF，请选择 PNG 或 JPEG。"
            SFExport_Run = 0
            Exit Function
        End If
        Set sr = SFSelectionShapes()
        If sr Is Nothing Then
            SFMsg "请先选中要拼图导出的对象（图片、组合、文本框等），再选择『选区拼图』。"
            SFExport_Run = 0
            Exit Function
        End If
        If SFExport_SelectionTight(dpi, marginPt, fmt, sDir & pfx & "_SelectionTight." & ext, widthMm) Then
            cnt = 1
        Else
            fail = 1
        End If
    ElseIf scopeKey = "original" Then
        Dim pics As Collection, pic As Shape, tmp As Shape, dupR As ShapeRange
        Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
        If fmt = "TIFF" Then
            SFErr "导出原图暂不支持 TIFF，请选择 PNG 或 JPEG。"
            SFExport_Run = 0
            Exit Function
        End If
        Set pics = SFSelectedPictures(True)
        If pics.Count = 0 Then
            SFMsg "请先选中要导出原图的图片（可多选）。"
            SFExport_Run = 0
            Exit Function
        End If
        For i = 1 To pics.Count
            Set pic = pics(i)
            On Error Resume Next
            SFPic_GetCropPoint pic, nw, nh, cl, ct, cr, cb
            Set dupR = pic.Duplicate
            Set tmp = dupR(1)
            With tmp.PictureFormat
                .CropLeft = 0: .CropTop = 0: .CropRight = 0: .CropBottom = 0
                .Brightness = 0.5: .Contrast = 0.5
                Err.Clear
                .ColorType = msoPictureAutomatic
                Err.Clear
            End With
            tmp.LockAspectRatio = msoFalse
            tmp.Width = nw
            tmp.Height = nh
            If SFExport_ShapeHighRes(tmp, sDir & pfx & "_" & Format$(i, "00") & "." & ext, fmt, 96) Then
                cnt = cnt + 1
            Else
                fail = fail + 1
            End If
            tmp.Delete
            Err.Clear
            On Error GoTo 0
        Next i
    Else
        If widthMm > 0 Then
            pxW = CLng(Int(widthMm / 25.4 * dpi + 0.5))
            If pxW < 1 Then pxW = 1
            pxH = CLng(Int(pxW * p.PageSetup.SlideHeight / p.PageSetup.SlideWidth + 0.5))
            If pxH < 1 Then pxH = 1
        Else
            pxW = CLng(p.PageSetup.SlideWidth / 72 * dpi)
            pxH = CLng(p.PageSetup.SlideHeight / 72 * dpi)
            If pxW < 1 Then pxW = 1
            If pxH < 1 Then pxH = 1
        End If
        Set curSlide = SFActiveSlide()
        If scopeKey = "current" And curSlide Is Nothing Then
            SFMsg "请先切换到要导出的幻灯片。"
            SFExport_Run = 0
            Exit Function
        End If
        For Each s In p.Slides
            If scopeKey <> "current" Or (Not curSlide Is Nothing And s.SlideIndex = curSlide.SlideIndex) Then
                On Error Resume Next
                s.Export sDir & pfx & "_Slide" & Format$(s.SlideIndex, "00") & "." & ext, slideFilter, pxW, pxH
                If Err.Number = 0 Then
                    cnt = cnt + 1
                Else
                    Err.Clear
                    fail = fail + 1
                End If
                On Error GoTo 0
            End If
        Next s
    End If

    If cnt > 0 And openAfter Then
        On Error Resume Next
        Shell "explorer.exe """ & sDir & """", vbNormalFocus
        On Error GoTo 0
    End If
    If cnt > 0 Then
        Dim msg As String
        If scopeKey = "transparent" Then
            msg = "已导出透明背景 PNG（" & CStr(dpi) & " DPI）：" & vbCrLf & sDir & pfx & "_SelectionTransparent.png"
        Else
            msg = "已导出 " & CStr(cnt) & " 个文件（" & CStr(dpi) & " DPI）：" & vbCrLf & sDir
            If fail > 0 Then msg = msg & vbCrLf & "另有 " & CStr(fail) & " 个对象导出失败。"
        End If
        SFMsg msg
    ElseIf SFProg_WasCancelled() Then
        SFMsg "已取消导出。"
    Else
        SFErr "导出失败，未生成任何文件。"
    End If
    SFExport_Run = cnt
End Function
