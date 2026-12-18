Option Explicit

' ============================================================
'  SciPanel - 批量插入图片（自动网格 + 记录原图路径）与打开原图
' ============================================================

Private Function SFNatLess(ByVal a As String, ByVal b As String) As Boolean
    Dim i As Long, j As Long, da As Long, db As Long
    Dim ca As String, cb As String
    Dim sa As String, sb As String
    i = 1: j = 1
    Do While i <= Len(a) And j <= Len(b)
        ca = Mid$(a, i, 1): cb = Mid$(b, j, 1)
        If ca >= "0" And ca <= "9" And cb >= "0" And cb <= "9" Then
            sa = "": sb = ""
            Do While i <= Len(a) And Mid$(a, i, 1) >= "0" And Mid$(a, i, 1) <= "9"
                sa = sa & Mid$(a, i, 1): i = i + 1
            Loop
            Do While j <= Len(b) And Mid$(b, j, 1) >= "0" And Mid$(b, j, 1) <= "9"
                sb = sb & Mid$(b, j, 1): j = j + 1
            Loop
            da = CLng(SFToDbl(sa, 0)): db = CLng(SFToDbl(sb, 0))
            If da <> db Then
                SFNatLess = (da < db)
                Exit Function
            End If
        Else
            If LCase$(ca) <> LCase$(cb) Then
                SFNatLess = (LCase$(ca) < LCase$(cb))
                Exit Function
            End If
            i = i + 1: j = j + 1
        End If
    Loop
    SFNatLess = (Len(a) < Len(b))
End Function

Private Sub SFOpenWithDefault(ByVal path As String)
    On Error Resume Next
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    wsh.Run """" & path & """", 1, False
    If Err.Number <> 0 Then
        Err.Clear
        Shell "explorer.exe """ & path & """", vbNormalFocus
    End If
    On Error GoTo 0
End Sub

Public Sub SFInsert_Batch(ByVal cols As Long, ByVal gap As Single, ByVal margin As Single)
    Dim fd As FileDialog
    Dim files() As String, n As Long, i As Long, j As Long
    Dim tmp As String
    Dim sld As Slide, pic As Shape, shp As Shape
    Dim sw As Single, shh As Single
    Dim rows As Long, cellW As Single, cellH As Single, sc As Single
    Dim rowIdx As Long, colIdx As Long
    Dim x As Single, y As Single
    Dim names() As Variant, cnt As Long
    Dim fPath As String

    Set sld = SFActiveSlide()
    If sld Is Nothing Then
        SFMsg "请先切换到要插入图片的幻灯片。"
        Exit Sub
    End If
    On Error GoTo Eh
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "选择要批量插入的图片（可多选）"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "图片文件", "*.png; *.jpg; *.jpeg; *.bmp; *.gif; *.tif; *.tiff; *.emf; *.wmf"
        .Filters.Add "所有文件", "*.*"
        If .Show <> -1 Then Exit Sub
    End With
    n = fd.SelectedItems.Count
    If n = 0 Then Exit Sub
    ReDim files(1 To n)
    For i = 1 To n
        files(i) = CStr(fd.SelectedItems(i))
    Next i
    ' 按文件名自然排序（panel1、panel2…panel10）
    For i = 2 To n
        tmp = files(i)
        j = i - 1
        Do While j >= 1
            If SFNatLess(Mid$(tmp, InStrRev(tmp, "\") + 1), Mid$(files(j), InStrRev(files(j), "\") + 1)) Then
                files(j + 1) = files(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        files(j + 1) = tmp
    Next i

    sw = Application.ActivePresentation.PageSetup.SlideWidth
    shh = Application.ActivePresentation.PageSetup.SlideHeight
    If margin < 0 Then margin = 0
    If gap < 0 Then gap = 0
    If cols <= 0 Then cols = CLng(Int(Sqr(n - 0.0001)) + 1)
    If cols > n Then cols = n
    If cols < 1 Then cols = 1
    rows = (n + cols - 1) \ cols
    cellW = (sw - 2 * margin - (cols - 1) * gap) / cols
    cellH = (shh - 2 * margin - (rows - 1) * gap) / rows
    If cellW <= 5 Or cellH <= 5 Then
        SFErr "列数太多或边距/间距过大，无法排版。请减小列数或边距。"
        Exit Sub
    End If
    ReDim names(1 To n)
    For i = 1 To n
        fPath = files(i)
        Set pic = sld.Shapes.AddPicture(fPath, msoFalse, msoTrue, 0, 0, 100, 75)
        sc = SFMin(cellW / pic.Width, cellH / pic.Height)
        rowIdx = (i - 1) \ cols
        colIdx = (i - 1) Mod cols
        x = margin + colIdx * (cellW + gap) + (cellW - pic.Width * sc) / 2
        y = margin + rowIdx * (cellH + gap) + (cellH - pic.Height * sc) / 2
        pic.LockAspectRatio = msoFalse
        pic.Width = pic.Width * sc
        pic.Height = pic.Height * sc
        pic.Left = x
        pic.Top = y
        pic.Name = "SciFig_Batch_" & CStr(i)
        SFSetTag pic, "SciFig_Src", fPath
        names(i) = pic.Name
        cnt = cnt + 1
    Next i
    sld.Shapes.Range(names).Select
    SFMsg "已批量插入并自动排版 " & CStr(cnt) & " 张图片。" & vbCrLf & "已记录原图路径：选中图片后点击『打开原图』即可打开源文件。"
    Exit Sub
Eh:
    SFErr "批量插入失败：" & Err.Description
End Sub

Public Sub SFInsert_OpenOriginal()
    Dim pics As Collection, pic As Shape, i As Long
    Dim path As String, outPath As String
    Dim tempDir As String
    Set pics = SFSelectedPictures(True)
    If pics.Count = 0 Then
        SFMsg "请先选中一张图片，再执行『打开原图』。"
        Exit Sub
    End If
    Set pic = pics(1)
    path = Trim$(SFGetTag(pic, "SciFig_Src"))
    If Len(path) = 0 Then
        On Error Resume Next
        path = pic.LinkFormat.SourceFullName
        If Err.Number <> 0 Then
            Err.Clear
            path = ""
        End If
        On Error GoTo 0
    End If
    If Len(path) > 0 Then
        If Len(Dir$(path, vbNormal)) > 0 Then
            SFOpenWithDefault path
            Exit Sub
        End If
    End If
    ' 没有记录路径时，导出当前图片渲染图并打开
    tempDir = Environ$("TEMP") & "\SciFig_Open"
    If Not SFEnsureFolder(tempDir) Then
        SFErr "无法创建临时文件夹：" & tempDir
        Exit Sub
    End If
    tempDir = tempDir & "\"
    outPath = tempDir & "SciFig_Preview_" & Format$(Now, "yyyymmdd_hhnnss") & ".png"
    On Error Resume Next
    If Not SFExport_ShapeHighRes(pic, outPath, "PNG", 300) Then
        Err.Clear
        ' 兜底：直接导出
        pic.Export outPath, 2, Application.ActivePresentation.PageSetup.SlideWidth, Application.ActivePresentation.PageSetup.SlideHeight
    End If
    If Err.Number <> 0 Or Len(Dir$(outPath)) = 0 Then
        SFErr "打开原图失败：无法导出或定位源文件。"
        Exit Sub
    End If
    On Error GoTo 0
    SFOpenWithDefault outPath
    SFMsg "该图片未记录原始文件路径（用『批量插入图片』导入的图片会记录原图路径）。" & vbCrLf & "已打开当前图片的 300 DPI 渲染图。"
End Sub
