Option Explicit

' ============================================================
'  SciPanel - 复制/粘贴裁剪、图片格式刷、统一裁剪比例
'  注意：PowerPoint 的 PictureFormat.CropLeft/Top/Right/Bottom 单位是
'  “原始图片 96dpi 下的磅值”，并且裁剪会改变 Shape 的 Left/Top/Width/Height。
'  本模块统一用原生尺寸探针 + 分数换算来处理裁剪。
' ============================================================

Private mHasCrop As Boolean
Private mCLF As Single, mCTF As Single, mCRF As Single, mCBF As Single

Private mHasFormat As Boolean
Private mFB As Single, mFC As Single
Private mFLineVis As Long
Private mFLineColor As Long
Private mFLineWeight As Single

' 读取图片的原生尺寸（磅）与四边裁剪值（磅）
Public Sub SFPic_GetCropPoint(ByVal pic As Shape, ByRef nw As Single, ByRef nh As Single, ByRef cl As Single, ByRef ct As Single, ByRef cr As Single, ByRef cb As Single)
    Dim L0 As Single, T0 As Single, W0 As Single, H0 As Single
    Dim W1 As Single, H1 As Single, d As Single, sW As Single, sH As Single

    With pic.PictureFormat
        cl = .CropLeft
        ct = .CropTop
        cr = .CropRight
        cb = .CropBottom
    End With
    L0 = pic.Left: T0 = pic.Top: W0 = pic.Width: H0 = pic.Height

    ' 探针：临时增加 1pt 裁剪，形状宽度减少量 = 每原生磅对应的幻灯片磅数
    d = 1
    If W0 < 10 Then d = 0.1
    On Error Resume Next
    pic.PictureFormat.CropLeft = cl + d
    W1 = pic.Width
    pic.PictureFormat.CropLeft = cl
    sW = (W0 - W1) / d
    If Err.Number <> 0 Or sW <= 0.0001 Then
        Err.Clear
        pic.PictureFormat.CropLeft = cl
        sW = 0
    End If
    On Error GoTo 0

    d = 1
    If H0 < 10 Then d = 0.1
    On Error Resume Next
    pic.PictureFormat.CropTop = ct + d
    H1 = pic.Height
    pic.PictureFormat.CropTop = ct
    sH = (H0 - H1) / d
    If Err.Number <> 0 Or sH <= 0.0001 Then
        Err.Clear
        pic.PictureFormat.CropTop = ct
        sH = 0
    End If
    On Error GoTo 0

    ' 还原几何
    On Error Resume Next
    pic.Left = L0: pic.Top = T0
    pic.Width = W0: pic.Height = H0
    On Error GoTo 0

    If sW > 0.0001 Then
        nw = W0 / sW + cl + cr
    Else
        nw = W0 + cl + cr
    End If
    If sH > 0.0001 Then
        nh = H0 / sH + ct + cb
    Else
        nh = H0 + ct + cb
    End If
    If nw < 1 Then nw = 1
    If nh < 1 Then nh = 1
End Sub

' 以原生磅坐标设置四边裁剪（自动限制不裁空），可选恢复左上角位置
Public Function SFPic_SetCropPoint(ByVal pic As Shape, ByVal cl As Single, ByVal ct As Single, ByVal cr As Single, ByVal cb As Single, ByVal nw As Single, ByVal nh As Single, Optional ByVal keepTopLeft As Boolean = False) As Boolean
    Dim L0 As Single, T0 As Single
    Dim maxW As Single, maxH As Single, k As Single

    On Error GoTo Eh
    L0 = pic.Left: T0 = pic.Top
    cl = CSng(SFMax(0, cl)): ct = CSng(SFMax(0, ct))
    cr = CSng(SFMax(0, cr)): cb = CSng(SFMax(0, cb))
    maxW = nw * 0.99
    maxH = nh * 0.99
    If cl + cr > maxW Then
        k = maxW / (cl + cr)
        cl = cl * k: cr = cr * k
    End If
    If ct + cb > maxH Then
        k = maxH / (ct + cb)
        ct = ct * k: cb = cb * k
    End If

    With pic.PictureFormat
        .CropLeft = 0
        .CropTop = 0
        .CropRight = 0
        .CropBottom = 0
        .CropLeft = cl
        .CropTop = ct
        .CropRight = cr
        .CropBottom = cb
    End With
    If keepTopLeft Then
        pic.Left = L0
        pic.Top = T0
    End If
    SFPic_SetCropPoint = True
    Exit Function
Eh:
    SFPic_SetCropPoint = False
End Function

' 读取四边裁剪占原始图片的比例（0~1）
Public Sub SFPic_GetCropFrac(ByVal pic As Shape, ByRef fL As Single, ByRef fT As Single, ByRef fR As Single, ByRef fB As Single)
    Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
    SFPic_GetCropPoint pic, nw, nh, cl, ct, cr, cb
    fL = cl / nw: fT = ct / nh: fR = cr / nw: fB = cb / nh
End Sub

' 按原始图片的比例套用裁剪，保持目标图片左上角位置不变
Public Function SFPic_ApplyCropFrac(ByVal pic As Shape, ByVal fL As Single, ByVal fT As Single, ByVal fR As Single, ByVal fB As Single) As Boolean
    Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
    On Error GoTo Eh
    SFPic_GetCropPoint pic, nw, nh, cl, ct, cr, cb
    SFPic_ApplyCropFrac = SFPic_SetCropPoint(pic, CSng(fL * nw), CSng(fT * nh), CSng(fR * nw), CSng(fB * nh), nw, nh, True)
    Exit Function
Eh:
    SFPic_ApplyCropFrac = False
End Function

Public Sub SFCrop_Copy()
    Dim pics As Collection, pic As Shape
    Set pics = SFSelectedPictures(True)
    If pics.Count = 0 Then
        SFMsg "请先选中一张图片，再执行『复制裁剪』。"
        Exit Sub
    End If
    Set pic = pics(1)
    On Error Resume Next
    SFPic_GetCropFrac pic, mCLF, mCTF, mCRF, mCBF
    If Err.Number <> 0 Then
        Err.Clear
        SFErr "所选对象不是可裁剪的图片。"
        Exit Sub
    End If
    On Error GoTo 0
    mHasCrop = True
    SFMsg "已复制裁剪范围：" & vbCrLf & _
        "左 " & SFNumStr(mCLF * 100) & "%  右 " & SFNumStr(mCRF * 100) & "%  " & _
        "上 " & SFNumStr(mCTF * 100) & "%  下 " & SFNumStr(mCBF * 100) & "%" & vbCrLf & _
        "请选中目标图片后执行『粘贴裁剪』。"
End Sub

Public Sub SFCrop_Paste()
    Dim pics As Collection, pic As Shape
    Dim i As Long, cnt As Long
    If Not mHasCrop Then
        SFMsg "还没有复制的裁剪范围。请先对一张图片执行『复制裁剪』。"
        Exit Sub
    End If
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        If SFPic_ApplyCropFrac(pic, mCLF, mCTF, mCRF, mCBF) Then cnt = cnt + 1
    Next i
    SFMsg "已将裁剪范围粘贴到 " & CStr(cnt) & " 张图片。"
End Sub

Public Sub SFCrop_CopyFormat()
    Dim pics As Collection, pic As Shape
    Set pics = SFSelectedPictures(True)
    If pics.Count = 0 Then
        SFMsg "请先选中一张图片，再执行『复制图片格式』。"
        Exit Sub
    End If
    Set pic = pics(1)
    On Error Resume Next
    SFPic_GetCropFrac pic, mCLF, mCTF, mCRF, mCBF
    mFB = pic.PictureFormat.Brightness
    mFC = pic.PictureFormat.Contrast
    mFLineVis = pic.Line.Visible
    mFLineColor = pic.Line.ForeColor.RGB
    mFLineWeight = pic.Line.Weight
    If Err.Number <> 0 Then
        Err.Clear
        SFErr "所选对象不是图片，无法复制图片格式。"
        Exit Sub
    End If
    On Error GoTo 0
    mHasCrop = True
    mHasFormat = True
    SFMsg "已复制图片格式（裁剪范围、亮度/对比度、边框）。" & vbCrLf & "可选中多张图片后执行『粘贴图片格式』。"
End Sub

Public Sub SFCrop_PasteFormat()
    Dim pics As Collection, pic As Shape
    Dim i As Long, cnt As Long
    If Not mHasFormat Then
        SFMsg "还没有复制的图片格式。请先对一张图片执行『复制图片格式』。"
        Exit Sub
    End If
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        SFPic_ApplyCropFrac pic, mCLF, mCTF, mCRF, mCBF
        pic.PictureFormat.Brightness = mFB
        pic.PictureFormat.Contrast = mFC
        pic.Line.Visible = mFLineVis
        If mFLineVis <> msoFalse Then
            pic.Line.ForeColor.RGB = mFLineColor
            pic.Line.Weight = mFLineWeight
        End If
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已将图片格式粘贴到 " & CStr(cnt) & " 张图片。"
End Sub

Public Function SFCrop_ApplyRatio(ByVal rw As Double, ByVal rh As Double, ByVal anchor As String) As Long
    Dim pics As Collection, pic As Shape
    Dim i As Long, cnt As Long
    Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
    Dim vw As Double, vh As Double, a As Double, r As Double
    Dim frac As Double, rmv As Double, av As Double, add As Double, add2 As Double

    If rw <= 0 Or rh <= 0 Then
        SFErr "宽高比无效，请输入类似 1:1、4:3、16:9 的比例。"
        SFCrop_ApplyRatio = 0
        Exit Function
    End If
    r = rw / rh
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        SFCrop_ApplyRatio = 0
        Exit Function
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        SFPic_GetCropPoint pic, nw, nh, cl, ct, cr, cb
        If Err.Number = 0 And pic.Width > 0 And pic.Height > 0 And nw > 0 And nh > 0 Then
            vw = (nw - cl - cr) / nw
            vh = (nh - ct - cb) / nh
            a = pic.Width / pic.Height
            av = a
            If Abs(av - r) > 0.0005 Then
                If av > r Then
                    frac = r / av
                    rmv = (1 - frac) * vw     ' 需从宽度方向裁掉的原生比例
                    add = CSng(rmv * nw)      ' 转换为原生磅
                    Select Case anchor
                        Case "left"
                            cr = CSng(cr + add)
                        Case "right"
                            cl = CSng(cl + add)
                        Case Else
                            add2 = add / 2
                            cl = CSng(cl + add2)
                            cr = CSng(cr + add2)
                    End Select
                Else
                    frac = av / r
                    rmv = (1 - frac) * vh
                    add = CSng(rmv * nh)
                    Select Case anchor
                        Case "top"
                            cb = CSng(cb + add)
                        Case "bottom"
                            ct = CSng(ct + add)
                        Case Else
                            add2 = add / 2
                            ct = CSng(ct + add2)
                            cb = CSng(cb + add2)
                    End Select
                End If
                If SFPic_SetCropPoint(pic, cl, ct, cr, cb, nw, nh, False) Then cnt = cnt + 1
            Else
                cnt = cnt + 1
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next i
    SFMsg "已将 " & CStr(cnt) & " 张图片裁剪为 " & SFNumStr(rw) & ":" & SFNumStr(rh) & " 比例。"
    SFCrop_ApplyRatio = cnt
End Function
