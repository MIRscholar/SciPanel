Option Explicit

' ============================================================
'  SciPanel - 选区透明背景 PNG 导出
'  做法：把选区复制到临时幻灯片，分别在白底与黑底渲染，
'  通过双背景抠像计算每个像素的 Alpha，再写出 32 位 RGBA PNG。
' ============================================================

#If VBA7 Then
    Private Declare PtrSafe Sub SFPng_CopyMem Lib "kernel32" Alias "RtlMoveMemory" (ByVal dst As LongPtr, ByVal src As LongPtr, ByVal length As LongPtr)
#Else
    Private Declare Sub SFPng_CopyMem Lib "kernel32" Alias "RtlMoveMemory" (ByVal dst As Long, ByVal src As Long, ByVal length As Long)
#End If

Private mPngCrcHi(0 To 255) As Long
Private mPngCrcLo(0 To 255) As Long
Private mPngCrcReady As Boolean

Private Sub SFPng_Bounds(ByVal sh As Shape, ByRef l As Single, ByRef t As Single, ByRef r As Single, ByRef b As Single)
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

Private Sub SFPng_InitCrc()
    Dim i As Long, j As Long, cHi As Long, cLo As Long
    Dim shifted As Long, sHi As Long, sLo As Long
    If mPngCrcReady Then Exit Sub
    For i = 0 To 255
        cHi = 0: cLo = i
        For j = 1 To 8
            If (cLo And 1) = 1 Then
                shifted = cHi * 32768 + (cLo \ 2)
                sHi = shifted \ 65536
                sLo = shifted Mod 65536
                cHi = sHi Xor 60856
                cLo = sLo Xor 33568
            Else
                shifted = cHi * 32768 + (cLo \ 2)
                cHi = shifted \ 65536
                cLo = shifted Mod 65536
            End If
        Next j
        mPngCrcHi(i) = cHi
        mPngCrcLo(i) = cLo
    Next i
    mPngCrcReady = True
End Sub

Private Sub SFPng_CrcArray(ByRef arr() As Byte, ByVal start As Long, ByVal length As Long, ByRef outHi As Long, ByRef outLo As Long)
    Dim cHi As Long, cLo As Long
    Dim i As Long, tempLo As Long, idx As Long, shifted As Long, sHi As Long, sLo As Long
    cHi = 65535: cLo = 65535
    For i = start To start + length - 1
        tempLo = cLo Xor CLng(arr(i))
        idx = tempLo And 255
        shifted = cHi * 256 + (tempLo \ 256)
        sHi = shifted \ 65536
        sLo = shifted Mod 65536
        cHi = sHi Xor mPngCrcHi(idx)
        cLo = sLo Xor mPngCrcLo(idx)
    Next i
    outHi = 65535 Xor cHi
    outLo = 65535 Xor cLo
End Sub

Private Sub SFPng_PutLong(ByRef arr() As Byte, ByVal off As Long, ByVal v As Long)
    arr(off) = CByte((v \ 16777216) And 255)
    arr(off + 1) = CByte((v \ 65536) And 255)
    arr(off + 2) = CByte((v \ 256) And 255)
    arr(off + 3) = CByte(v And 255)
End Sub

Private Sub SFPng_PutHiLo(ByRef arr() As Byte, ByVal off As Long, ByVal vHi As Long, ByVal vLo As Long)
    arr(off) = CByte((vHi \ 256) And 255)
    arr(off + 1) = CByte(vHi And 255)
    arr(off + 2) = CByte((vLo \ 256) And 255)
    arr(off + 3) = CByte(vLo And 255)
End Sub

Private Function SFPng_WriteRGBA(ByVal path As String, ByVal w As Long, ByVal h As Long, ByRef raw() As Byte) As Boolean
    Dim rawLen As Long, nBlocks As Long, idatLen As Long, fileLen As Long
    Dim out() As Byte, pos As Long, i As Long, blkLen As Long, isFinal As Boolean
    Dim nlen As Long, chunkStart As Long, dataStart As Long
    Dim cHi As Long, cLo As Long, fHi As Long, fLo As Long
    Dim s1 As Long, s2 As Long, chunkEnd As Long, j As Long
    Dim blkArr() As Byte

    On Error GoTo Eh
    SFPng_InitCrc
    rawLen = UBound(raw) - LBound(raw) + 1
    If rawLen <= 0 Then Exit Function
    nBlocks = (rawLen + 65534) \ 65535
    idatLen = 2 + nBlocks * 5 + rawLen + 4
    fileLen = 8 + 25 + 12 + idatLen + 12
    ReDim out(0 To fileLen - 1)

    ' PNG signature
    out(0) = 137: out(1) = 80: out(2) = 78: out(3) = 71
    out(4) = 13: out(5) = 10: out(6) = 26: out(7) = 10
    pos = 8

    ' IHDR chunk
    chunkStart = pos
    SFPng_PutLong out, pos, 13
    pos = pos + 4
    out(pos) = 73: out(pos + 1) = 72: out(pos + 2) = 68: out(pos + 3) = 82
    pos = pos + 4
    dataStart = pos
    SFPng_PutLong out, pos, w
    SFPng_PutLong out, pos + 4, h
    out(pos + 8) = 8: out(pos + 9) = 6: out(pos + 10) = 0: out(pos + 11) = 0: out(pos + 12) = 0
    pos = pos + 13
    SFPng_CrcArray out, dataStart, 13, cHi, cLo
    SFPng_PutHiLo out, pos, cHi, cLo
    pos = pos + 4

    ' IDAT chunk
    chunkStart = pos
    SFPng_PutLong out, pos, idatLen
    pos = pos + 4
    out(pos) = 73: out(pos + 1) = 68: out(pos + 2) = 65: out(pos + 3) = 84
    pos = pos + 4
    dataStart = pos
    out(pos) = &H78: out(pos + 1) = &H1
    pos = pos + 2
    i = 0
    Do While i < rawLen
        blkLen = rawLen - i
        If blkLen > 65535 Then blkLen = 65535
        isFinal = (i + blkLen >= rawLen)
        If isFinal Then out(pos) = 1 Else out(pos) = 0
        pos = pos + 1
        out(pos) = CByte(blkLen And 255)
        out(pos + 1) = CByte((blkLen \ 256) And 255)
        nlen = 65535 - blkLen
        out(pos + 2) = CByte(nlen And 255)
        out(pos + 3) = CByte((nlen \ 256) And 255)
        pos = pos + 4
        SFPng_CopyMem VarPtr(out(pos)), VarPtr(raw(LBound(raw) + i)), blkLen
        pos = pos + blkLen
        i = i + blkLen
    Loop
    ' Adler-32
    s1 = 1: s2 = 0
    i = LBound(raw)
    Do While i <= UBound(raw)
        chunkEnd = i + 2047
        If chunkEnd > UBound(raw) Then chunkEnd = UBound(raw)
        For j = i To chunkEnd
            s1 = s1 + raw(j)
            s2 = s2 + s1
        Next j
        s1 = s1 Mod 65521
        s2 = s2 Mod 65521
        i = chunkEnd + 1
    Loop
    out(pos) = CByte((s2 \ 256) And 255)
    out(pos + 1) = CByte(s2 And 255)
    out(pos + 2) = CByte((s1 \ 256) And 255)
    out(pos + 3) = CByte(s1 And 255)
    pos = pos + 4
    SFPng_CrcArray out, dataStart, idatLen, cHi, cLo
    fHi = cHi: fLo = cLo
    SFPng_PutHiLo out, pos, fHi, fLo
    pos = pos + 4

    ' IEND chunk
    SFPng_PutLong out, pos, 0
    pos = pos + 4
    out(pos) = 73: out(pos + 1) = 69: out(pos + 2) = 78: out(pos + 3) = 68
    pos = pos + 4
    out(pos) = &HAE: out(pos + 1) = &H42: out(pos + 2) = &H60: out(pos + 3) = &H82
    pos = pos + 4

    If pos <> fileLen Then Exit Function
    SFPng_WriteRGBA = SFProc_WriteBytes(path, out)
    Exit Function
Eh:
    SFPng_WriteRGBA = False
End Function

Public Function SFExport_TransparentSelection(ByVal dpi As Long, ByVal marginPt As Single, ByVal outPath As String, Optional ByVal widthMm As Single = 0) As Boolean
    Dim sld As Slide, sr As ShapeRange, p As Presentation
    Dim tmpP As Presentation, tmpSld As Slide, pr As ShapeRange
    Dim i As Long
    Dim l As Single, t As Single, r As Single, b As Single
    Dim l1 As Single, t1 As Single, r1 As Single, b1 As Single
    Dim sw As Single, shh As Single
    Dim leftPt As Single, topPt As Single, rightPt As Single, bottomPt As Single
    Dim regionW As Single, regionH As Single
    Dim targetW As Long, targetH As Long
    Dim dpiEff As Double
    Dim canvasW As Single, canvasH As Single
    Dim padX As Single, padY As Single
    Dim renderW As Long, renderH As Long
    Dim cropX0 As Long, cropY0 As Long
    Dim bmpW As String, bmpB As String
    Dim w As Long, h As Long, offBits As Long
    Dim dataW() As Byte, dataB() As Byte
    Dim wW As Long, hW As Long, wB As Long, hB As Long, offW As Long, offB As Long
    Dim stride As Long
    Dim raw() As Byte, rawLen As Long, rowBytes As Long
    Dim yy As Long, xx As Long, dst As Long, srcRowW As Long, srcRowB As Long, bmpRow As Long
    Dim iw As Long, ib As Long
    Dim bw As Long, bg As Long, br As Long
    Dim kb As Long, kg As Long, kr As Long
    Dim dsum As Long
    Dim alpha As Double, inv As Double
    Dim rr As Long, gg As Long, bb As Long
    Dim aa As Long
    Dim dx As Single, dy As Single
    Dim pl As Single, pt As Single, prr As Single, pb As Single
    Dim targetLeft As Single, targetTop As Single
    Dim cancelled As Boolean, ok As Boolean, attempted As Boolean
    Dim detail As String

    On Error GoTo Eh
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    Set sr = SFSelectionShapes()
    If sr Is Nothing Or sr.Count = 0 Then
        SFMsg "请先选中要以透明背景导出的对象（图片、形状、组合或标注）。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    sw = p.PageSetup.SlideWidth
    shh = p.PageSetup.SlideHeight
    If marginPt < 0 Then marginPt = 0
    If dpi < 36 Then dpi = 72
    If dpi > 2400 Then dpi = 2400

    SFPng_Bounds sr(1), l, t, r, b
    For i = 2 To sr.Count
        SFPng_Bounds sr(i), l1, t1, r1, b1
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

    If widthMm > 0.01 Then
        targetW = CLng(Int(widthMm / 25.4 * dpi + 0.5))
        If targetW < 1 Then targetW = 1
        targetH = CLng(Int(targetW * regionH / regionW + 0.5))
        If targetH < 1 Then targetH = 1
        dpiEff = targetW * 72# / regionW
    Else
        targetW = CLng(Int(regionW / 72# * dpi + 0.5))
        If targetW < 1 Then targetW = 1
        targetH = CLng(Int(regionH / 72# * dpi + 0.5))
        If targetH < 1 Then targetH = 1
        dpiEff = dpi
    End If
    If targetW > 20000 Or targetH > 20000 Then GoTo Clean

    canvasW = regionW
    canvasH = regionH
    If canvasW < 72 Then canvasW = 72
    If canvasH < 72 Then canvasH = 72
    padX = (canvasW - regionW) / 2
    padY = (canvasH - regionH) / 2
    renderW = CLng(Int(canvasW / regionW * targetW + 0.5))
    renderH = CLng(Int(canvasH / regionH * targetH + 0.5))
    If renderW < 1 Then renderW = 1
    If renderH < 1 Then renderH = 1
    cropX0 = CLng(Int(padX / 72# * dpiEff + 0.5))
    cropY0 = CLng(Int(padY / 72# * dpiEff + 0.5))
    If cropX0 + targetW > renderW Then renderW = cropX0 + targetW + 2
    If cropY0 + targetH > renderH Then renderH = cropY0 + targetH + 2

    SFProg_Start "透明背景导出", 100
    If SFProg_Update(5, "复制选中对象…") Then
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
    SFPng_Bounds pr(1), pl, pt, prr, pb
    For i = 2 To pr.Count
        SFPng_Bounds pr(i), l1, t1, r1, b1
        If l1 < pl Then pl = l1
        If t1 < pt Then pt = t1
        If r1 > prr Then prr = r1
        If b1 > pb Then pb = b1
    Next i
    targetLeft = padX + (l - leftPt)
    targetTop = padY + (t - topPt)
    dx = targetLeft - pl
    dy = targetTop - pt
    For i = 1 To pr.Count
        pr(i).Left = pr(i).Left + dx
        pr(i).Top = pr(i).Top + dy
    Next i

    tmpSld.FollowMasterBackground = msoFalse
    tmpSld.Background.Fill.Solid
    tmpSld.Background.Fill.Transparency = 0
    tmpSld.Background.Fill.ForeColor.RGB = RGB(255, 255, 255)
    bmpW = SFProc_TempFile("_trans_w.bmp")
    bmpB = SFProc_TempFile("_trans_b.bmp")
    If SFProg_Update(20, "渲染白色背景…") Then
        cancelled = True
        GoTo Clean
    End If
    If Len(Dir$(bmpW)) > 0 Then Kill bmpW
    tmpSld.Export bmpW, "BMP", renderW, renderH
    If Len(Dir$(bmpW)) = 0 Then GoTo Clean
    If SFProg_Check() Then
        cancelled = True
        GoTo Clean
    End If
    tmpSld.Background.Fill.ForeColor.RGB = RGB(0, 0, 0)
    If SFProg_Update(35, "渲染黑色背景…") Then
        cancelled = True
        GoTo Clean
    End If
    If Len(Dir$(bmpB)) > 0 Then Kill bmpB
    tmpSld.Export bmpB, "BMP", renderW, renderH
    If Len(Dir$(bmpB)) = 0 Then GoTo Clean

    If Not SFProc_ReadBmp(bmpW, wW, hW, offW, dataW) Then GoTo Clean
    If Not SFProc_ReadBmp(bmpB, wB, hB, offB, dataB) Then GoTo Clean
    If wW <> wB Or hW <> hB Then GoTo Clean
    w = wW: h = hW
    If cropX0 < 0 Then cropX0 = 0
    If cropY0 < 0 Then cropY0 = 0
    If cropX0 + targetW > w Then targetW = w - cropX0
    If cropY0 + targetH > h Then targetH = h - cropY0
    If targetW < 1 Or targetH < 1 Then GoTo Clean
    stride = ((w * 3 + 3) \ 4) * 4

    rowBytes = targetW * 4
    rawLen = targetH * (1 + rowBytes)
    ReDim raw(0 To rawLen - 1)
    For yy = 0 To targetH - 1
        If (yy Mod 8) = 0 Then
            If SFProg_Check() Then cancelled = True: GoTo Clean
            detail = "计算透明通道 " & CStr(yy + 1) & "/" & CStr(targetH)
            SFProg_Update 40 + CLng(yy * 48 / targetH), detail
        End If
        dst = yy * (1 + rowBytes)
        raw(dst) = 0
        bmpRow = h - 1 - (cropY0 + yy)
        srcRowW = offW + bmpRow * stride + cropX0 * 3
        srcRowB = offB + bmpRow * stride + cropX0 * 3
        For xx = 0 To targetW - 1
            iw = srcRowW + xx * 3
            ib = srcRowB + xx * 3
            bw = dataW(iw): bg = dataW(iw + 1): br = dataW(iw + 2)
            kb = dataB(ib): kg = dataB(ib + 1): kr = dataB(ib + 2)
            dsum = (br - kr) + (bg - kg) + (bw - kb)
            alpha = 1# - dsum / 765#
            If alpha <= 0.004 Then
                rr = 0: gg = 0: bb = 0: aa = 0
            ElseIf alpha >= 0.996 Then
                rr = br: gg = bg: bb = bw: aa = 255
            Else
                inv = 1# / alpha
                rr = CLng(Int(kr * inv + 0.5))
                gg = CLng(Int(kg * inv + 0.5))
                bb = CLng(Int(kb * inv + 0.5))
                If rr > 255 Then rr = 255
                If gg > 255 Then gg = 255
                If bb > 255 Then bb = 255
                If rr < 0 Then rr = 0
                If gg < 0 Then gg = 0
                If bb < 0 Then bb = 0
                aa = CLng(Int(alpha * 255# + 0.5))
                If aa > 255 Then aa = 255
                If aa < 0 Then aa = 0
            End If
            dst = yy * (1 + rowBytes) + 1 + xx * 4
            raw(dst) = CByte(rr)
            raw(dst + 1) = CByte(gg)
            raw(dst + 2) = CByte(bb)
            raw(dst + 3) = CByte(aa)
        Next xx
    Next yy

    If SFProg_Update(90, "写入 PNG 文件…") Then cancelled = True: GoTo Clean
    If SFProg_Check() Then cancelled = True: GoTo Clean
    attempted = True
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    ok = SFPng_WriteRGBA(outPath, targetW, targetH, raw)
Clean:
    On Error Resume Next
    If Not tmpP Is Nothing Then
        tmpP.Saved = msoTrue
        tmpP.Close
    End If
    If Len(bmpW) > 0 Then Kill bmpW
    If Len(bmpB) > 0 Then Kill bmpB
    If Not ok And attempted Then
        If Len(outPath) > 0 Then
            If Len(Dir$(outPath)) > 0 Then Kill outPath
        End If
    End If
    SFProg_End
    SFExport_TransparentSelection = (ok And Not cancelled)
    Exit Function
Eh:
    On Error Resume Next
    If Not tmpP Is Nothing Then
        tmpP.Saved = msoTrue
        tmpP.Close
    End If
    If Len(bmpW) > 0 Then Kill bmpW
    If Len(bmpB) > 0 Then Kill bmpB
    If Not ok And attempted Then
        If Len(outPath) > 0 Then
            If Len(Dir$(outPath)) > 0 Then Kill outPath
        End If
    End If
    SFProg_End
    SFExport_TransparentSelection = False
End Function
