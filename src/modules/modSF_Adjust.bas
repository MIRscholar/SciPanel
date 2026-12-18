Option Explicit

' ============================================================
'  SciPanel - 批量亮度 / 对比度调整与重置
'  PowerPoint 的 PictureFormat.Brightness / Contrast 取值范围 0~1，0.5 为原始值
' ============================================================

Public Function SFAdjust_Apply(ByVal brightPct As Double, ByVal contrastPct As Double, ByVal absolute As Boolean) As Long
    Dim pics As Collection, pic As Shape
    Dim i As Long, cnt As Long
    Dim nb As Single, nc As Single
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        SFAdjust_Apply = 0
        Exit Function
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        If absolute Then
            nb = CSng(SFClamp01(0.5 + brightPct / 100))
            nc = CSng(SFClamp01(0.5 + contrastPct / 100))
        Else
            nb = CSng(SFClamp01(pic.PictureFormat.Brightness + brightPct / 100))
            nc = CSng(SFClamp01(pic.PictureFormat.Contrast + contrastPct / 100))
        End If
        pic.PictureFormat.Brightness = nb
        pic.PictureFormat.Contrast = nc
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
    SFAdjust_Apply = cnt
End Function

Public Sub SFAdjust_Quick(ByVal which As String)
    Dim pics As Collection, pic As Shape
    Dim i As Long, cnt As Long
    Dim nb As Single, nc As Single
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        nb = pic.PictureFormat.Brightness
        nc = pic.PictureFormat.Contrast
        Select Case which
            Case "b+"
                nb = CSng(SFClamp01(nb + 0.05))
            Case "b-"
                nb = CSng(SFClamp01(nb - 0.05))
            Case "c+"
                nc = CSng(SFClamp01(nc + 0.05))
            Case "c-"
                nc = CSng(SFClamp01(nc - 0.05))
        End Select
        pic.PictureFormat.Brightness = nb
        pic.PictureFormat.Contrast = nc
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
End Sub

Public Sub SFAdjust_Reset()
    Dim pics As Collection, pic As Shape
    Dim i As Long
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        pic.PictureFormat.Brightness = 0.5
        pic.PictureFormat.Contrast = 0.5
        On Error GoTo 0
    Next i
End Sub

Public Sub SFAdjust_ResetPicture()
    Dim pics As Collection, pic As Shape
    Dim i As Long, cnt As Long
    Set pics = SFTargetPictures(True)
    If pics.Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    For i = 1 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        With pic.PictureFormat
            .CropLeft = 0
            .CropRight = 0
            .CropTop = 0
            .CropBottom = 0
            .Brightness = 0.5
            .Contrast = 0.5
            .ColorType = msoPictureAutomatic
        End With
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
End Sub
