Option Explicit

' ============================================================
'  SciPanel - 图像处理：伪彩 LUT、多通道合并
'  依赖将图片导出为 24 位 BMP 后逐像素处理，再插回幻灯片
' ============================================================

Public Function SFProc_TempDir() As String
    Dim d As String
    d = Environ$("TEMP") & "\SciFig_Proc"
    If Not SFEnsureFolder(d) Then d = Environ$("TEMP")
    If Right$(d, 1) <> "\" Then d = d & "\"
    SFProc_TempDir = d
End Function

Public Function SFProc_TempFile(ByVal suffix As String) As String
    Dim k As Long
    k = CLng(Timer * 100) Mod 100000
    SFProc_TempFile = SFProc_TempDir() & "sf_" & Format$(Now, "hhnnss") & "_" & CStr(k) & "_" & CStr(Int(Rnd * 10000)) & suffix
End Function

Public Function SFProc_ReadInt(ByRef data() As Byte, ByVal off As Long) As Long
    SFProc_ReadInt = CLng(data(off)) + CLng(data(off + 1)) * 256#
End Function

Public Function SFProc_ReadLong(ByRef data() As Byte, ByVal off As Long) As Long
    Dim v As Double
    v = CDbl(data(off)) + CDbl(data(off + 1)) * 256# + CDbl(data(off + 2)) * 65536# + CDbl(data(off + 3)) * 16777216#
    If v > 2147483647# Then v = v - 4294967296#
    SFProc_ReadLong = CLng(v)
End Function

Public Function SFProc_ReadBmp(ByVal path As String, ByRef w As Long, ByRef h As Long, ByRef offBits As Long, ByRef data() As Byte) As Boolean
    Dim f As Integer, n As Long
    Dim bpp As Long, comp As Long
    On Error GoTo Eh
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n < 54 Then Close #f: Exit Function
    ReDim data(0 To n - 1)
    Get #f, , data
    Close #f
    If data(0) <> &H42 Or data(1) <> &H4D Then Exit Function
    offBits = SFProc_ReadLong(data, 10)
    w = SFProc_ReadLong(data, 18)
    h = SFProc_ReadLong(data, 22)
    bpp = SFProc_ReadInt(data, 28)
    comp = SFProc_ReadLong(data, 30)
    If w <= 0 Or h <= 0 Or bpp <> 24 Or comp <> 0 Then Exit Function
    If offBits < 54 Or offBits >= n Then Exit Function
    SFProc_ReadBmp = True
    Exit Function
Eh:
    On Error Resume Next
    Close #f
    SFProc_ReadBmp = False
End Function

Public Function SFProc_WriteBytes(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Integer
    On Error GoTo Eh
    If Len(Dir$(path, vbNormal)) > 0 Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , data
    Close #f
    SFProc_WriteBytes = True
    Exit Function
Eh:
    On Error Resume Next
    Close #f
    SFProc_WriteBytes = False
End Function

' 导出一张图片忽略裁剪/调色的原始像素为 BMP（同时返回原生磅尺寸与当前裁剪值）
Public Function SFImg_ExportRaw(ByVal pic As Shape, ByVal bmpPath As String, ByRef nw As Single, ByRef nh As Single, ByRef cl As Single, ByRef ct As Single, ByRef cr As Single, ByRef cb As Single) As Boolean
    Dim dupR As ShapeRange, tmp As Shape
    On Error GoTo Eh
    SFPic_GetCropPoint pic, nw, nh, cl, ct, cr, cb
    Set dupR = pic.Duplicate
    Set tmp = dupR(1)
    On Error Resume Next
    With tmp.PictureFormat
        .CropLeft = 0: .CropTop = 0: .CropRight = 0: .CropBottom = 0
        .Brightness = 0.5: .Contrast = 0.5
        .ColorType = msoPictureAutomatic
    End With
    On Error GoTo Eh
    tmp.LockAspectRatio = msoFalse
    tmp.Width = nw
    tmp.Height = nh
    SFImg_ExportRaw = SFExport_ShapeHighRes(tmp, bmpPath, "BMP", 96)
    tmp.Delete
    Exit Function
Eh:
    On Error Resume Next
    If Not tmp Is Nothing Then tmp.Delete
    SFImg_ExportRaw = False
End Function

' 用处理后的 BMP 替换原图，保持原位置/大小/裁剪/边框与名称
Public Function SFImg_ReplacePicture(ByVal sld As Slide, ByVal oldPic As Shape, ByVal bmpPath As String, ByVal nw As Single, ByVal nh As Single, ByVal cl As Single, ByVal ct As Single, ByVal cr As Single, ByVal cb As Single, ByVal newName As String, Optional ByVal extraKey As String = "", Optional ByVal extraVal As String = "") As Shape
    Dim L0 As Single, T0 As Single, W0 As Single, H0 As Single, rot As Single
    Dim lineVis As Long, lineColor As Long, lineW As Single, lineDash As Long
    Dim srcPath As String
    Dim np As Shape
    On Error GoTo Eh
    L0 = oldPic.Left: T0 = oldPic.Top: W0 = oldPic.Width: H0 = oldPic.Height
    rot = oldPic.Rotation
    On Error Resume Next
    lineVis = oldPic.Line.Visible
    lineColor = oldPic.Line.ForeColor.RGB
    lineW = oldPic.Line.Weight
    lineDash = oldPic.Line.DashStyle
    srcPath = SFGetTag(oldPic, "SciFig_Src")
    Err.Clear
    On Error GoTo Eh

    Set np = sld.Shapes.AddPicture(bmpPath, msoFalse, msoTrue, L0, T0, W0, H0)
    SFPic_SetCropPoint np, cl, ct, cr, cb, nw, nh, False
    np.LockAspectRatio = msoFalse
    np.Left = L0: np.Top = T0
    np.Width = W0: np.Height = H0
    np.Rotation = rot
    If lineVis = msoTrue Then
        np.Line.Visible = msoTrue
        np.Line.ForeColor.RGB = lineColor
        np.Line.Weight = lineW
        np.Line.DashStyle = lineDash
    End If
    If Len(newName) > 0 Then np.Name = newName
    If Len(srcPath) > 0 Then SFSetTag np, "SciFig_Src", srcPath
    If Len(extraKey) > 0 Then SFSetTag np, extraKey, extraVal
    oldPic.Delete
    Set SFImg_ReplacePicture = np
    Exit Function
Eh:
    SFImg_ReplacePicture = Nothing
End Function

Private Sub SFProc_LutHex(ByVal t As Single, ByVal stops As String, ByVal n As Long, ByRef r As Long, ByRef g As Long, ByRef b As Long)
    Dim pos As Single, k As Long, f As Single
    Dim s1 As String, s2 As String
    Dim r1 As Long, g1 As Long, b1 As Long, r2 As Long, g2 As Long, b2 As Long
    t = SFClamp01(t)
    pos = t * (n - 1)
    k = Int(pos)
    If k >= n - 1 Then
        k = n - 2
        f = 1
    Else
        f = pos - k
    End If
    s1 = Mid$(stops, k * 7 + 1, 7)
    s2 = Mid$(stops, (k + 1) * 7 + 1, 7)
    r1 = CLng(Val("&H" & Mid$(s1, 2, 2)))
    g1 = CLng(Val("&H" & Mid$(s1, 4, 2)))
    b1 = CLng(Val("&H" & Mid$(s1, 6, 2)))
    r2 = CLng(Val("&H" & Mid$(s2, 2, 2)))
    g2 = CLng(Val("&H" & Mid$(s2, 4, 2)))
    b2 = CLng(Val("&H" & Mid$(s2, 6, 2)))
    r = CLng(r1 + (r2 - r1) * f)
    g = CLng(g1 + (g2 - g1) * f)
    b = CLng(b1 + (b2 - b1) * f)
End Sub

' 生成 256 级调色板
Private Sub SFProc_LutColor(ByVal lutName As String, ByVal t As Single, ByRef r As Long, ByRef g As Long, ByRef b As Long)
    Dim pos As Single
    t = SFClamp01(t)
    Select Case lutName
        Case "Plasma"
            SFProc_LutHex t, "#0D0887#46039F#7201A8#9C179E#BD3786#D8576B#ED7953#FB9F3A#FDCA26#F0F921", 10, r, g, b
        Case "Inferno"
            SFProc_LutHex t, "#000004#1B0C41#4A0C6B#781C6D#A52C60#CF4446#ED6925#FB9B06#F7D13D#FCFFA4", 10, r, g, b
        Case "Magma"
            SFProc_LutHex t, "#000004#180F3D#440F76#721F81#9E2F7F#CD4071#F1605D#FD9668#FECA8D#FCFDBF", 10, r, g, b
        Case "Cividis"
            SFProc_LutHex t, "#00224E#123570#3B496C#575D6D#707173#8A8678#A59C74#C3B369#E1CC55#FEE838", 10, r, g, b
        Case "Turbo"
            SFProc_LutHex t, "#30123B#4145AB#4675ED#39A2FC#1BCFD4#24ECA6#61FC6C#A4FC3B#D1E834#F3C63A#FE9B2D#F36315#D93806#B11901#7A0403", 15, r, g, b
        Case "Hot"
            If t < 0.375 Then
                pos = t / 0.375: r = CInt(255 * pos): g = 0: b = 0
            ElseIf t < 0.75 Then
                pos = (t - 0.375) / 0.375: r = 255: g = CInt(255 * pos): b = 0
            Else
                pos = (t - 0.75) / 0.25: r = 255: g = 255: b = CInt(255 * pos)
            End If
        Case "Fire"
            If t < 0.25 Then
                pos = t / 0.25: r = CInt(120 * pos): g = 0: b = 0
            ElseIf t < 0.5 Then
                pos = (t - 0.25) / 0.25: r = 120 + CInt(120 * pos): g = CInt(50 * pos): b = 0
            ElseIf t < 0.75 Then
                pos = (t - 0.5) / 0.25: r = 240 + CInt(15 * pos): g = 50 + CInt(170 * pos): b = CInt(60 * pos)
            Else
                pos = (t - 0.75) / 0.25: r = 255: g = 220 + CInt(35 * pos): b = 60 + CInt(195 * pos)
            End If
        Case "Viridis"
            If t < 0.25 Then
                pos = t / 0.25: r = 68 + CInt(-9 * pos): g = 1 + CInt(81 * pos): b = 84 + CInt(55 * pos)
            ElseIf t < 0.5 Then
                pos = (t - 0.25) / 0.25: r = 59 + CInt(-26 * pos): g = 82 + CInt(63 * pos): b = 139 + CInt(1 * pos)
            ElseIf t < 0.75 Then
                pos = (t - 0.5) / 0.25: r = 33 + CInt(61 * pos): g = 145 + CInt(56 * pos): b = 140 + CInt(-42 * pos)
            Else
                pos = (t - 0.75) / 0.25: r = 94 + CInt(159 * pos): g = 201 + CInt(30 * pos): b = 98 + CInt(-61 * pos)
            End If
        Case "Jet"
            If t < 0.125 Then
                pos = t / 0.125: r = 0: g = 0: b = 131 + CInt(124 * pos)
            ElseIf t < 0.375 Then
                pos = (t - 0.125) / 0.25: r = 0: g = CInt(255 * pos): b = 255
            ElseIf t < 0.625 Then
                pos = (t - 0.375) / 0.25: r = CInt(255 * pos): g = 255: b = 255 - CInt(255 * pos)
            ElseIf t < 0.875 Then
                pos = (t - 0.625) / 0.25: r = 255: g = 255 - CInt(255 * pos): b = 0
            Else
                pos = (t - 0.875) / 0.125: r = 255 - CInt(127 * pos): g = 0: b = 0
            End If
        Case "Rainbow"
            If t < 0.2 Then
                pos = t / 0.2: r = 110 + CInt(-50 * pos): g = 0: b = 160 + CInt(95 * pos)
            ElseIf t < 0.4 Then
                pos = (t - 0.2) / 0.2: r = 60: g = CInt(220 * pos): b = 255
            ElseIf t < 0.6 Then
                pos = (t - 0.4) / 0.2: r = 60 + CInt(20 * pos): g = 220 + CInt(35 * pos): b = 255 - CInt(175 * pos)
            ElseIf t < 0.8 Then
                pos = (t - 0.6) / 0.2: r = 80 + CInt(175 * pos): g = 255 - CInt(35 * pos): b = 80 - CInt(80 * pos)
            Else
                pos = (t - 0.8) / 0.2: r = 255: g = 220 - CInt(220 * pos): b = 0
            End If
        Case "CoolWarm"
            If t < 0.5 Then
                pos = t / 0.5: r = 40 + CInt(195 * pos): g = 60 + CInt(175 * pos): b = 190 + CInt(45 * pos)
            Else
                pos = (t - 0.5) / 0.5: r = 235 + CInt(-45 * pos): g = 235 - CInt(195 * pos): b = 235 - CInt(195 * pos)
            End If
        Case "InvertGray"
            r = CInt(255 * (1 - t)): g = r: b = r
        Case Else
            r = CInt(255 * t): g = r: b = r
    End Select
End Sub

Private Sub SFProc_BuildPalette(ByVal lutName As String, ByVal invert As Boolean, ByVal minPct As Double, ByVal maxPct As Double, ByRef pr() As Integer, ByRef pg() As Integer, ByRef pb() As Integer)
    Dim i As Long, r As Long, g As Long, b As Long
    Dim lo As Double, hi As Double, t As Double
    ReDim pr(0 To 255): ReDim pg(0 To 255): ReDim pb(0 To 255)
    lo = SFClamp01(minPct / 100) * 255
    hi = SFClamp01(maxPct / 100) * 255
    If hi <= lo Then hi = lo + 1
    For i = 0 To 255
        If i <= lo Then
            t = 0
        ElseIf i >= hi Then
            t = 1
        Else
            t = (i - lo) / (hi - lo)
        End If
        If invert Then t = 1 - t
        SFProc_LutColor lutName, CSng(t), r, g, b
        pr(i) = CInt(SFMax(0, SFMin(255, r)))
        pg(i) = CInt(SFMax(0, SFMin(255, g)))
        pb(i) = CInt(SFMax(0, SFMin(255, b)))
    Next i
End Sub

' 返回 1=成功 0=失败 -1=取消
Private Function SFImg_PseudoOne(ByVal sld As Slide, ByVal pic As Shape, ByVal lutName As String, ByVal invert As Boolean, ByVal minPct As Double, ByVal maxPct As Double, ByVal curIdx As Long, ByVal total As Long) As Long
    Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
    Dim bmp As String, w As Long, h As Long, offBits As Long
    Dim data() As Byte
    Dim stride As Long, rowOff As Long, idx As Long, x As Long, y As Long
    Dim lum As Long, rr As Long, gg As Long, bb As Long
    Dim pr() As Integer, pg() As Integer, pb() As Integer
    Dim oldName As String, np As Shape
    On Error GoTo Eh
    oldName = pic.Name
    bmp = SFProc_TempFile(".bmp")
    If Not SFImg_ExportRaw(pic, bmp, nw, nh, cl, ct, cr, cb) Then GoTo Fail
    If Not SFProc_ReadBmp(bmp, w, h, offBits, data) Then GoTo Fail
    stride = ((w * 3 + 3) \ 4) * 4
    SFProc_BuildPalette lutName, invert, minPct, maxPct, pr, pg, pb
    For y = 0 To h - 1
        If (y Mod 64) = 0 Then
            If SFProg_Check() Then GoTo Cancelled
            SFProg_Update curIdx - 1, "伪彩处理 " & CStr(curIdx) & "/" & CStr(total) & "（" & lutName & "，" & CStr(y + 1) & "/" & CStr(h) & "）"
        End If
        rowOff = offBits + (h - 1 - y) * stride
        For x = 0 To w - 1
            idx = rowOff + x * 3
            bb = data(idx): gg = data(idx + 1): rr = data(idx + 2)
            lum = CLng(0.299 * rr + 0.587 * gg + 0.114 * bb + 0.5)
            If lum < 0 Then lum = 0
            If lum > 255 Then lum = 255
            data(idx) = CByte(pb(lum))
            data(idx + 1) = CByte(pg(lum))
            data(idx + 2) = CByte(pr(lum))
        Next x
    Next y
    If SFProg_Check() Then GoTo Cancelled
    If Not SFProc_WriteBytes(bmp, data) Then GoTo Fail
    Set np = SFImg_ReplacePicture(sld, pic, bmp, nw, nh, cl, ct, cr, cb, oldName, "SciFig_LUT", lutName)
    If np Is Nothing Then GoTo Fail
    On Error Resume Next
    Kill bmp
    On Error GoTo 0
    SFImg_PseudoOne = 1
    Exit Function
Cancelled:
    On Error Resume Next
    If Len(bmp) > 0 Then Kill bmp
    SFImg_PseudoOne = -1
    Exit Function
Fail:
    On Error Resume Next
    If Len(bmp) > 0 Then Kill bmp
    SFImg_PseudoOne = 0
    Exit Function
Eh:
    On Error Resume Next
    If Len(bmp) > 0 Then Kill bmp
    SFImg_PseudoOne = 0
End Function

Public Function SFImg_PseudoColor(ByVal lutName As String, ByVal invert As Boolean, ByVal minPct As Double, ByVal maxPct As Double) As Long
    Dim pics As Collection, pic As Shape
    Dim sld As Slide, i As Long, cnt As Long, fail As Long, rr As Long
    Dim cancelled As Boolean
    Set pics = SFSelectedPictures(True)
    If pics.Count = 0 Then
        SFMsg "请先选中要处理的图片（可多选），再执行伪彩。"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    SFProg_Start "伪彩处理", pics.Count
    For i = 1 To pics.Count
        If SFProg_Update(i - 1, "准备处理 " & CStr(i) & "/" & CStr(pics.Count)) Then
            cancelled = True
            Exit For
        End If
        Set pic = pics(i)
        rr = SFImg_PseudoOne(sld, pic, lutName, invert, minPct, maxPct, i, pics.Count)
        If rr = 1 Then
            cnt = cnt + 1
        ElseIf rr = -1 Then
            cancelled = True
            Exit For
        Else
            fail = fail + 1
        End If
    Next i
    SFProg_End
    If cancelled Then
        If cnt > 0 Then
            SFMsg "已取消伪彩处理：已完成 " & CStr(cnt) & " 张（" & lutName & "）。"
        Else
            SFMsg "已取消伪彩处理。"
        End If
    ElseIf cnt = 0 Then
        SFErr "伪彩处理失败，请检查所选图片。"
    Else
        SFMsg "已完成 " & CStr(cnt) & " 张图片的伪彩处理（" & lutName & "）。" & IIf(fail > 0, vbCrLf & "另有 " & CStr(fail) & " 张处理失败。", "")
    End If
    SFImg_PseudoColor = cnt
End Function

Private Sub SFProc_ColorVec(ByVal nm As String, ByRef r As Single, ByRef g As Single, ByRef b As Single)
    r = 0: g = 0: b = 0
    Select Case nm
        Case "红", "red"
            r = 1
        Case "绿", "green"
            g = 1
        Case "蓝", "blue"
            b = 1
        Case "青", "cyan"
            g = 1: b = 1
        Case "品红", "magenta"
            r = 1: b = 1
        Case "黄", "yellow"
            r = 1: g = 1
        Case Else
            r = 1: g = 1: b = 1
    End Select
End Sub

Public Function SFImg_MergeChannels(ByVal c1 As String, ByVal w1 As Double, ByVal c2 As String, ByVal w2 As Double, ByVal c3 As String, ByVal w3 As Double, ByVal posKey As String) As Long
    Dim pics As Collection
    Dim i As Long, n As Long, k As Long
    Dim bmp(1 To 3) As String
    Dim nw(1 To 3) As Single, nh(1 To 3) As Single
    Dim cl(1 To 3) As Single, ct(1 To 3) As Single, cr(1 To 3) As Single, cb(1 To 3) As Single
    Dim d1() As Byte, d2() As Byte, d3() As Byte
    Dim w As Long, h As Long, wi As Long, hi As Long
    Dim offB(1 To 3) As Long, offOut As Long
    Dim outData() As Byte
    Dim stride As Long, row1 As Long, row2 As Long, row3 As Long
    Dim r1 As Single, g1 As Single, b1 As Single
    Dim r2 As Single, g2 As Single, b2 As Single
    Dim r3 As Single, g3 As Single, b3 As Single
    Dim x As Long, y As Long, idx As Long
    Dim l1 As Single, l2 As Single, l3 As Single
    Dim rr As Single, gg As Single, bb As Single
    Dim outBmp As String
    Dim sld As Slide, pic As Shape, np As Shape
    Dim bboxL As Single, bboxT As Single, bboxR As Single, bboxB As Single
    Dim dispW As Single, dispH As Single, newL As Single, newT As Single
    Dim sw As Single, shh As Single, sc As Single
    Dim oldName As String
    Dim cancelled As Boolean, errMsg As String

    Set pics = SFSelectedPictures(True)
    n = pics.Count
    If n < 2 Or n > 3 Then
        SFMsg "通道合并请按住 Ctrl 选中 2 张或 3 张图片（按阅读顺序对应通道 1/2/3）。"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    SFProc_ColorVec c1, r1, g1, b1
    SFProc_ColorVec c2, r2, g2, b2
    SFProc_ColorVec c3, r3, g3, b3
    If w1 <= 0 Then w1 = 100
    If w2 <= 0 Then w2 = 100
    If w3 <= 0 Then w3 = 100

    SFProg_Start "通道合并", 100
    On Error GoTo ErrH
    For i = 1 To n
        If SFProg_Update(CLng(i - 1) * 4, "读取通道 " & CStr(i) & "/" & CStr(n) & "…") Then
            cancelled = True
            GoTo CleanFail
        End If
        bmp(i) = SFProc_TempFile("_ch" & CStr(i) & ".bmp")
        Set pic = pics(i)
        If Not SFImg_ExportRaw(pic, bmp(i), nw(i), nh(i), cl(i), ct(i), cr(i), cb(i)) Then GoTo CleanFail
        If i = 1 Then
            If Not SFProc_ReadBmp(bmp(1), w, h, offB(1), d1) Then GoTo CleanFail
        ElseIf i = 2 Then
            If Not SFProc_ReadBmp(bmp(2), wi, hi, offB(2), d2) Then GoTo CleanFail
            If wi <> w Or hi <> h Then
                errMsg = "所选图片的像素尺寸不一致，无法合并通道。"
                GoTo CleanFail
            End If
        Else
            If Not SFProc_ReadBmp(bmp(3), wi, hi, offB(3), d3) Then GoTo CleanFail
            If wi <> w Or hi <> h Then
                errMsg = "所选图片的像素尺寸不一致，无法合并通道。"
                GoTo CleanFail
            End If
        End If
    Next i
    stride = ((w * 3 + 3) \ 4) * 4
    ReDim outData(0 To UBound(d1))
    For k = 0 To UBound(d1)
        outData(k) = d1(k)
    Next k
    offOut = offB(1)

    For y = 0 To h - 1
        If (y Mod 16) = 0 Then
            If SFProg_Check() Then
                cancelled = True
                GoTo CleanFail
            End If
            SFProg_Update 15 + CLng((y + 1) * 75 / h), "合成像素 " & CStr(y + 1) & "/" & CStr(h)
        End If
        row1 = offOut + (h - 1 - y) * stride
        row2 = offB(2) + (h - 1 - y) * stride
        row3 = offB(3) + (h - 1 - y) * stride
        For x = 0 To w - 1
            idx = row1 + x * 3
            l1 = (0.299 * d1(idx + 2) + 0.587 * d1(idx + 1) + 0.114 * d1(idx)) * w1 / 100
            If n >= 2 Then
                l2 = (0.299 * d2(idx + 2) + 0.587 * d2(idx + 1) + 0.114 * d2(idx)) * w2 / 100
            Else
                l2 = 0
            End If
            If n >= 3 Then
                l3 = (0.299 * d3(idx + 2) + 0.587 * d3(idx + 1) + 0.114 * d3(idx)) * w3 / 100
            Else
                l3 = 0
            End If
            rr = l1 * r1 + l2 * r2 + l3 * r3
            gg = l1 * g1 + l2 * g2 + l3 * g3
            bb = l1 * b1 + l2 * b2 + l3 * b3
            If rr > 255 Then rr = 255
            If gg > 255 Then gg = 255
            If bb > 255 Then bb = 255
            outData(idx) = CByte(Int(bb + 0.5))
            outData(idx + 1) = CByte(Int(gg + 0.5))
            outData(idx + 2) = CByte(Int(rr + 0.5))
        Next x
    Next y
    If SFProg_Check() Then
        cancelled = True
        GoTo CleanFail
    End If
    SFProg_Update 92, "写入合并图像…"
    outBmp = SFProc_TempFile("_merged.bmp")
    If Not SFProc_WriteBytes(outBmp, outData) Then GoTo CleanFail

    Set pic = pics(1)
    bboxL = pic.Left: bboxT = pic.Top
    bboxR = pic.Left + pic.Width: bboxB = pic.Top + pic.Height
    For i = 2 To n
        Set pic = pics(i)
        If pic.Left < bboxL Then bboxL = pic.Left
        If pic.Top < bboxT Then bboxT = pic.Top
        If pic.Left + pic.Width > bboxR Then bboxR = pic.Left + pic.Width
        If pic.Top + pic.Height > bboxB Then bboxB = pic.Top + pic.Height
    Next i
    Set pic = pics(1)
    dispW = pic.Width
    dispH = dispW * h / w
    Select Case posKey
        Case "bottom"
            newL = bboxL
            newT = bboxB + 12
        Case "center"
            sw = Application.ActivePresentation.PageSetup.SlideWidth
            shh = Application.ActivePresentation.PageSetup.SlideHeight
            newL = (sw - dispW) / 2
            newT = (shh - dispH) / 2
        Case Else
            newL = bboxR + 12
            newT = bboxT
    End Select
    sw = Application.ActivePresentation.PageSetup.SlideWidth
    shh = Application.ActivePresentation.PageSetup.SlideHeight
    If newL + dispW > sw - 8 Then
        sc = (sw - 8 - newL) / dispW
        If sc > 0 And sc < 1 Then
            dispW = dispW * sc: dispH = dispH * sc
            If newL < 8 Then newL = 8
        End If
    End If
    If newT + dispH > shh - 8 Then
        sc = (shh - 8 - newT) / dispH
        If sc > 0 And sc < 1 Then
            dispW = dispW * sc: dispH = dispH * sc
        End If
    End If
    If newL < 0 Then newL = 0
    If newT < 0 Then newT = 0
    oldName = "SciFig_Merged_" & CStr(sld.Shapes.Count + 1)
    Set np = sld.Shapes.AddPicture(outBmp, msoFalse, msoTrue, newL, newT, dispW, dispH)
    np.Name = oldName
    SFSetTag np, "SciFig_Merge", "Channels"
    SFProg_Update 98, "完成合并…"
    SFProg_End
    On Error Resume Next
    np.Select
    For i = 1 To n
        If Len(bmp(i)) > 0 Then Kill bmp(i)
    Next i
    Kill outBmp
    On Error GoTo 0
    SFMsg "已生成通道合并图（" & CStr(n) & " 通道），源图片已保留。"
    SFImg_MergeChannels = 1
    Exit Function
ErrH:
    errMsg = Err.Description
    Resume CleanFail
CleanFail:
    On Error Resume Next
    For i = 1 To 3
        If Len(bmp(i)) > 0 Then Kill bmp(i)
    Next i
    If Len(outBmp) > 0 Then Kill outBmp
    If Not np Is Nothing Then np.Delete
    SFProg_End
    If cancelled Then
        SFMsg "已取消通道合并。"
    ElseIf Len(errMsg) > 0 Then
        SFErr "通道合并失败：" & errMsg
    Else
        SFErr "通道合并失败，请检查所选图片。"
    End If
    SFImg_MergeChannels = 0
End Function

' ============================================================
'  色盲模拟：保留原图，在右侧/下方生成模拟副本
' ============================================================

Private Function SFBlind_Label(ByVal modeKey As String) As String
    Select Case LCase$(modeKey)
        Case "protan": SFBlind_Label = "红色盲（Protanopia）"
        Case "deutan": SFBlind_Label = "绿色盲（Deuteranopia）"
        Case "tritan": SFBlind_Label = "蓝色盲（Tritanopia）"
        Case "gray", "achro": SFBlind_Label = "全色盲（灰度）"
        Case Else: SFBlind_Label = modeKey
    End Select
End Function

Private Sub SFBlind_Pixel(ByVal modeKey As String, ByVal r As Long, ByVal g As Long, ByVal b As Long, ByRef nr As Long, ByRef ng As Long, ByRef nb As Long)
    Dim v As Double
    Select Case LCase$(modeKey)
        Case "protan"
            nr = CLng(0.567 * r + 0.433 * g)
            ng = CLng(0.558 * r + 0.442 * g)
            nb = CLng(0.242 * g + 0.758 * b)
        Case "deutan"
            nr = CLng(0.625 * r + 0.375 * g)
            ng = CLng(0.7 * r + 0.3 * g)
            nb = CLng(0.3 * g + 0.7 * b)
        Case "tritan"
            nr = CLng(0.95 * r + 0.05 * g)
            ng = CLng(0.433 * g + 0.567 * b)
            nb = CLng(0.475 * g + 0.525 * b)
        Case Else
            v = 0.299 * r + 0.587 * g + 0.114 * b
            nr = CLng(v): ng = CLng(v): nb = CLng(v)
    End Select
    If nr < 0 Then nr = 0
    If nr > 255 Then nr = 255
    If ng < 0 Then ng = 0
    If ng > 255 Then ng = 255
    If nb < 0 Then nb = 0
    If nb > 255 Then nb = 255
End Sub

Public Function SFImg_ColorBlind(ByVal modeKey As String) As Long
    Dim pics As Collection, pic As Shape, np As Shape
    Dim sld As Slide, p As Presentation
    Dim bmpSrc As String, bmpOut As String
    Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
    Dim w As Long, h As Long, offBits As Long
    Dim data() As Byte, outData() As Byte
    Dim stride As Long, row As Long, x As Long, idx As Long, j As Long
    Dim r As Long, g As Long, b As Long, nr As Long, ng As Long, nb As Long
    Dim sw As Single, shh As Single, newL As Single, newT As Single
    Dim cnt As Long, fail As Long, i As Long
    Dim cancelled As Boolean

    Set pics = SFSelectedPictures(True)
    If pics.Count = 0 Then
        SFMsg "请先选中要做色盲模拟的图片（可多选）。"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then
        SFMsg "请先切换到目标幻灯片。"
        Exit Function
    End If
    Set p = Application.ActivePresentation
    sw = p.PageSetup.SlideWidth
    shh = p.PageSetup.SlideHeight
    modeKey = LCase$(Trim$(modeKey))
    If Len(modeKey) = 0 Then modeKey = "deutan"

    SFProg_Start "色盲模拟", pics.Count
    For i = 1 To pics.Count
        If SFProg_Update(i - 1, "准备处理 " & CStr(i) & "/" & CStr(pics.Count)) Then
            cancelled = True
            Exit For
        End If
        Set pic = pics(i)
        Set np = Nothing
        bmpSrc = ""
        bmpOut = ""
        On Error GoTo IterErr
        bmpSrc = SFProc_TempFile("_blind_src.bmp")
        bmpOut = SFProc_TempFile("_blind_out.bmp")
        If Not SFImg_ExportRaw(pic, bmpSrc, nw, nh, cl, ct, cr, cb) Then GoTo IterErr
        If Not SFProc_ReadBmp(bmpSrc, w, h, offBits, data) Then GoTo IterErr
        ReDim outData(0 To UBound(data))
        For j = 0 To UBound(data)
            outData(j) = data(j)
        Next j
        stride = ((w * 3 + 3) \ 4) * 4
        For row = 0 To h - 1
            If (row Mod 64) = 0 Then
                If SFProg_Check() Then
                    cancelled = True
                    GoTo IterCancel
                End If
                SFProg_Update i - 1, "色盲模拟 " & CStr(i) & "/" & CStr(pics.Count) & "（" & CStr(row + 1) & "/" & CStr(h) & "）"
            End If
            For x = 0 To w - 1
                idx = offBits + row * stride + x * 3
                b = data(idx)
                g = data(idx + 1)
                r = data(idx + 2)
                SFBlind_Pixel modeKey, r, g, b, nr, ng, nb
                outData(idx) = CByte(nb)
                outData(idx + 1) = CByte(ng)
                outData(idx + 2) = CByte(nr)
            Next x
        Next row
        If SFProg_Check() Then
            cancelled = True
            GoTo IterCancel
        End If
        If Not SFProc_WriteBytes(bmpOut, outData) Then GoTo IterErr
        Set np = sld.Shapes.AddPicture(bmpOut, msoFalse, msoTrue, pic.Left, pic.Top, 100, 100)
        np.LockAspectRatio = msoFalse
        SFPic_SetCropPoint np, cl, ct, cr, cb, nw, nh, False
        newL = pic.Left + pic.Width + 12
        newT = pic.Top
        If newL + pic.Width > sw - 6 Then
            newL = pic.Left
            newT = pic.Top + pic.Height + 12
        End If
        If newL < 0 Then newL = 0
        If newT < 0 Then newT = 0
        np.Left = newL
        np.Top = newT
        np.Width = pic.Width
        np.Height = pic.Height
        np.Rotation = pic.Rotation
        np.Name = pic.Name & "_" & modeKey
        SFSetTag np, "SciFig_Blind", modeKey
        cnt = cnt + 1
        On Error Resume Next
        Kill bmpSrc
        Kill bmpOut
        On Error GoTo 0
        GoTo IterNext
IterCancel:
        On Error Resume Next
        If Not np Is Nothing Then np.Delete
        If Len(bmpSrc) > 0 Then Kill bmpSrc
        If Len(bmpOut) > 0 Then Kill bmpOut
        On Error GoTo 0
        Exit For
IterErr:
        fail = fail + 1
        On Error Resume Next
        If Not np Is Nothing Then np.Delete
        If Len(bmpSrc) > 0 Then Kill bmpSrc
        If Len(bmpOut) > 0 Then Kill bmpOut
        On Error GoTo 0
IterNext:
    Next i
    SFProg_End

    If cancelled Then
        If cnt > 0 Then
            SFMsg "已取消色盲模拟：已生成 " & CStr(cnt) & " 张副本，原图保留。"
        Else
            SFMsg "已取消色盲模拟。"
        End If
        SFImg_ColorBlind = cnt
    ElseIf cnt > 0 Then
        SFMsg "已生成 " & CStr(cnt) & " 张" & SFBlind_Label(modeKey) & "模拟副本（位于原图右侧/下方），原图保留。"
        SFImg_ColorBlind = cnt
    Else
        SFErr "色盲模拟失败，未能生成副本。"
        SFImg_ColorBlind = 0
    End If
    Exit Function
End Function
