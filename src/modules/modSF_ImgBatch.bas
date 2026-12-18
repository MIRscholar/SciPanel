Option Explicit

' ============================================================
'  SciPanel - 批量图像变换
'  旋转/翻转、灰度化、反相、自动对比度（色阶拉伸）、白平衡（灰度世界）
' ============================================================

Private Sub SFImgBatch_Xform(ByVal sh As Shape, ByVal angle As Single, ByVal fH As Boolean, ByVal fV As Boolean)
    Dim nx As Single
    If sh Is Nothing Then Exit Sub
    On Error Resume Next
    If fH Then
        sh.Flip msoFlipHorizontal
    End If
    If fV Then
        sh.Flip msoFlipVertical
    End If
    If Abs(angle) > 0.001 Then
        nx = sh.Rotation + angle
        nx = nx - Int(nx / 360#) * 360#
        If nx < 0 Then
            nx = nx + 360#
        End If
        If nx >= 360 Then
            nx = nx - 360#
        End If
        sh.Rotation = nx
    End If
    On Error GoTo 0
End Sub

Private Function SFImgBatch_ClampByte(ByVal v As Double) As Byte
    If v < 0 Then
        SFImgBatch_ClampByte = 0
    ElseIf v > 255 Then
        SFImgBatch_ClampByte = 255
    Else
        SFImgBatch_ClampByte = CByte(Int(v + 0.5))
    End If
End Function

' 返回 1=成功 0=失败 -1=取消
Private Function SFImgBatch_OnePixel(ByVal sld As Slide, ByVal pic As Shape, ByVal doGray As Boolean, _
        ByVal doInvert As Boolean, ByVal doAuto As Boolean, ByVal doWB As Boolean, _
        ByVal curIdx As Long, ByVal total As Long, ByRef outPic As Shape) As Long
    Dim nw As Single, nh As Single, cl As Single, ct As Single, cr As Single, cb As Single
    Dim bmp As String, w As Long, h As Long, offBits As Long
    Dim data() As Byte
    Dim stride As Long, rowOff As Long, idx As Long, x As Long, y As Long
    Dim r As Double, g As Double, b As Double
    Dim sumR As Double, sumG As Double, sumB As Double, nPix As Long
    Dim meanR As Double, meanG As Double, meanB As Double, avgM As Double
    Dim gainR As Double, gainG As Double, gainB As Double
    Dim hist(0 To 255) As Long
    Dim totalPix As Long, lo As Long, hi As Long
    Dim acc As Long, lowTarget As Long, highTarget As Long
    Dim i As Long, sc As Double, lum As Long
    Dim oldName As String, np As Shape
    Dim detail As String

    On Error GoTo Eh
    Set outPic = Nothing
    oldName = pic.Name
    bmp = SFProc_TempFile(".bmp")
    If Not SFImg_ExportRaw(pic, bmp, nw, nh, cl, ct, cr, cb) Then GoTo Fail
    If Not SFProc_ReadBmp(bmp, w, h, offBits, data) Then GoTo Fail
    If w < 1 Or h < 1 Then GoTo Fail
    stride = ((w * 3 + 3) \ 4) * 4
    totalPix = w * h

    gainR = 1#
    gainG = 1#
    gainB = 1#
    If doWB Then
        sumR = 0
        sumG = 0
        sumB = 0
        nPix = 0
        For y = 0 To h - 1
            rowOff = offBits + y * stride
            For x = 0 To w - 1
                idx = rowOff + x * 3
                b = data(idx)
                g = data(idx + 1)
                r = data(idx + 2)
                If r > 8 Or g > 8 Or b > 8 Then
                    sumR = sumR + r
                    sumG = sumG + g
                    sumB = sumB + b
                    nPix = nPix + 1
                End If
            Next x
            If (y Mod 64) = 0 Then
                If SFProg_Check() Then GoTo Cancelled
                SFProg_Update curIdx - 1, "白平衡分析 " & CStr(curIdx) & "/" & CStr(total) & "（" & CStr(y + 1) & "/" & CStr(h) & "）"
            End If
        Next y
        If nPix < 1 Then
            nPix = totalPix
            sumR = 0
            sumG = 0
            sumB = 0
            For y = 0 To h - 1
                rowOff = offBits + y * stride
                For x = 0 To w - 1
                    idx = rowOff + x * 3
                    sumB = sumB + data(idx)
                    sumG = sumG + data(idx + 1)
                    sumR = sumR + data(idx + 2)
                Next x
            Next y
        End If
        meanR = sumR / nPix
        meanG = sumG / nPix
        meanB = sumB / nPix
        avgM = (meanR + meanG + meanB) / 3#
        If meanR > 0.5 Then
            gainR = avgM / meanR
        Else
            gainR = 1#
        End If
        If meanG > 0.5 Then
            gainG = avgM / meanG
        Else
            gainG = 1#
        End If
        If meanB > 0.5 Then
            gainB = avgM / meanB
        Else
            gainB = 1#
        End If
        If gainR < 0.2 Then gainR = 0.2
        If gainR > 5 Then gainR = 5
        If gainG < 0.2 Then gainG = 0.2
        If gainG > 5 Then gainG = 5
        If gainB < 0.2 Then gainB = 0.2
        If gainB > 5 Then gainB = 5
    End If

    lo = 0
    hi = 255
    sc = 1#
    If doAuto Then
        For i = 0 To 255
            hist(i) = 0
        Next i
        For y = 0 To h - 1
            rowOff = offBits + y * stride
            For x = 0 To w - 1
                idx = rowOff + x * 3
                lum = CLng(0.299 * data(idx + 2) + 0.587 * data(idx + 1) + 0.114 * data(idx) + 0.5)
                If lum < 0 Then lum = 0
                If lum > 255 Then lum = 255
                hist(lum) = hist(lum) + 1
            Next x
            If (y Mod 64) = 0 Then
                If SFProg_Check() Then GoTo Cancelled
                SFProg_Update curIdx - 1, "自动对比度分析 " & CStr(curIdx) & "/" & CStr(total) & "（" & CStr(y + 1) & "/" & CStr(h) & "）"
            End If
        Next y
        lowTarget = CLng(totalPix * 0.005)
        highTarget = CLng(totalPix * 0.995)
        acc = 0
        lo = 0
        For i = 0 To 255
            acc = acc + hist(i)
            If acc >= lowTarget Then
                lo = i
                Exit For
            End If
        Next i
        acc = 0
        hi = 255
        For i = 0 To 255
            acc = acc + hist(i)
            If acc >= highTarget Then
                hi = i
                Exit For
            End If
        Next i
        If hi <= lo + 1 Then
            lo = 0
            hi = 255
        End If
        sc = 255# / (hi - lo)
    End If

    For y = 0 To h - 1
        rowOff = offBits + y * stride
        For x = 0 To w - 1
            idx = rowOff + x * 3
            b = data(idx)
            g = data(idx + 1)
            r = data(idx + 2)
            If doWB Then
                r = r * gainR
                g = g * gainG
                b = b * gainB
            End If
            If doAuto Then
                r = (r - lo) * sc
                g = (g - lo) * sc
                b = (b - lo) * sc
            End If
            If r < 0 Then r = 0
            If r > 255 Then r = 255
            If g < 0 Then g = 0
            If g > 255 Then g = 255
            If b < 0 Then b = 0
            If b > 255 Then b = 255
            If doGray Then
                lum = CLng(0.299 * r + 0.587 * g + 0.114 * b + 0.5)
                If lum < 0 Then lum = 0
                If lum > 255 Then lum = 255
                r = lum
                g = lum
                b = lum
            End If
            If doInvert Then
                r = 255 - r
                g = 255 - g
                b = 255 - b
            End If
            data(idx) = SFImgBatch_ClampByte(b)
            data(idx + 1) = SFImgBatch_ClampByte(g)
            data(idx + 2) = SFImgBatch_ClampByte(r)
        Next x
        If (y Mod 48) = 0 Then
            If SFProg_Check() Then GoTo Cancelled
            detail = "图像变换 " & CStr(curIdx) & "/" & CStr(total) & "（" & CStr(y + 1) & "/" & CStr(h) & "）"
            SFProg_Update curIdx - 1, detail
        End If
    Next y
    If SFProg_Check() Then GoTo Cancelled
    If Not SFProc_WriteBytes(bmp, data) Then GoTo Fail
    Set np = SFImg_ReplacePicture(sld, pic, bmp, nw, nh, cl, ct, cr, cb, oldName, "SciFig_Batch", "1")
    If np Is Nothing Then GoTo Fail
    Set outPic = np
    On Error Resume Next
    Kill bmp
    On Error GoTo 0
    SFImgBatch_OnePixel = 1
    Exit Function
Cancelled:
    On Error Resume Next
    If Len(bmp) > 0 Then Kill bmp
    SFImgBatch_OnePixel = -1
    Exit Function
Fail:
    On Error Resume Next
    If Len(bmp) > 0 Then Kill bmp
    SFImgBatch_OnePixel = 0
    Exit Function
Eh:
    On Error Resume Next
    If Len(bmp) > 0 Then Kill bmp
    SFImgBatch_OnePixel = 0
End Function

Public Function SFImgBatch_Apply(ByVal angle As Single, ByVal flipH As Boolean, ByVal flipV As Boolean, _
        ByVal doGray As Boolean, ByVal doInvert As Boolean, ByVal doAuto As Boolean, ByVal doWB As Boolean) As Long
    Dim pics As Collection, pic As Shape, workPic As Shape
    Dim sld As Slide
    Dim i As Long, cnt As Long, fail As Long, rr As Long
    Dim cancelled As Boolean, doPixel As Boolean, doXform As Boolean

    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        SFImgBatch_Apply = 0
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    doPixel = (doGray Or doInvert Or doAuto Or doWB)
    doXform = (Abs(angle) > 0.001 Or flipH Or flipV)
    If Not doPixel And Not doXform Then
        SFMsg "请至少选择一项变换（旋转/翻转/灰度/反相/自动对比度/白平衡）。"
        SFImgBatch_Apply = 0
        Exit Function
    End If

    SFProg_Start "批量图像变换", pics.Count
    For i = 1 To pics.Count
        If SFProg_Update(i - 1, "处理 " & CStr(i) & "/" & CStr(pics.Count)) Then
            cancelled = True
            Exit For
        End If
        Set pic = pics(i)
        Set workPic = pic
        If doPixel Then
            rr = SFImgBatch_OnePixel(sld, pic, doGray, doInvert, doAuto, doWB, i, pics.Count, workPic)
            If rr = -1 Then
                cancelled = True
                Exit For
            ElseIf rr = 0 Then
                fail = fail + 1
                GoTo NextPic
            End If
        End If
        If doXform Then
            SFImgBatch_Xform workPic, angle, flipH, flipV
        End If
        cnt = cnt + 1
NextPic:
    Next i
    SFProg_End

    If cancelled Then
        If cnt > 0 Then
            SFMsg "已取消：已完成 " & CStr(cnt) & " 张图片的变换。"
        Else
            SFMsg "已取消。"
        End If
    ElseIf cnt > 0 Then
        SFMsg "已完成 " & CStr(cnt) & " 张图片的批量变换。" & IIf(fail > 0, vbCrLf & "另有 " & CStr(fail) & " 张处理失败。", "")
    Else
        SFErr "批量变换失败，请检查所选图片。"
    End If
    SFImgBatch_Apply = cnt
End Function
