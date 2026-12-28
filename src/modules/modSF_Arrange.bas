Option Explicit

' ============================================================
'  SciPanel - 快捷排列：对齐、分布、同尺寸、行列、组合、层级
' ============================================================

Public Sub SFArrange_Align(ByVal modeKey As String)
    Dim sr As ShapeRange
    Dim i As Long, n As Long
    Dim L As Single, T As Single, R As Single, B As Single
    Dim sh As Shape
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要对齐的对象（可多选）。"
        Exit Sub
    End If
    n = sr.Count
    If n >= 2 Then
        Set sh = sr(1)
        L = sh.Left
        T = sh.Top
        R = sh.Left + sh.Width
        B = sh.Top + sh.Height
        For i = 2 To n
            Set sh = sr(i)
            If sh.Left < L Then L = sh.Left
            If sh.Top < T Then T = sh.Top
            If sh.Left + sh.Width > R Then R = sh.Left + sh.Width
            If sh.Top + sh.Height > B Then B = sh.Top + sh.Height
        Next i
    Else
        L = 0
        T = 0
        R = Application.ActivePresentation.PageSetup.SlideWidth
        B = Application.ActivePresentation.PageSetup.SlideHeight
    End If
    For i = 1 To n
        Set sh = sr(i)
        Select Case modeKey
            Case "left"
                sh.Left = L
            Case "centerH"
                sh.Left = (L + R) / 2 - sh.Width / 2
            Case "right"
                sh.Left = R - sh.Width
            Case "top"
                sh.Top = T
            Case "centerV"
                sh.Top = (T + B) / 2 - sh.Height / 2
            Case "bottom"
                sh.Top = B - sh.Height
        End Select
    Next i
End Sub

Public Sub SFArrange_Distribute(ByVal horizontal As Boolean)
    Dim sr As ShapeRange
    Dim arr() As Shape, n As Long, i As Long, j As Long, k As Long
    Dim tmp As Shape
    Dim span As Double, total As Double, gap As Double, pos As Double
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中至少 3 个对象，再执行等距分布。"
        Exit Sub
    End If
    n = sr.Count
    If n < 3 Then
        SFMsg "等距分布至少需要选中 3 个对象。"
        Exit Sub
    End If
    ReDim arr(1 To n)
    For i = 1 To n
        Set arr(i) = sr(i)
    Next i
    For i = 2 To n
        Set tmp = arr(i)
        j = i - 1
        Do While j >= 1
            If (horizontal And tmp.Left < arr(j).Left) Or ((Not horizontal) And tmp.Top < arr(j).Top) Then
                Set arr(j + 1) = arr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        Set arr(j + 1) = tmp
    Next i
    total = 0
    For i = 1 To n
        If horizontal Then
            total = total + arr(i).Width
        Else
            total = total + arr(i).Height
        End If
    Next i
    If horizontal Then
        span = (arr(n).Left + arr(n).Width) - arr(1).Left
    Else
        span = (arr(n).Top + arr(n).Height) - arr(1).Top
    End If
    gap = (span - total) / (n - 1)
    If horizontal Then
        pos = arr(1).Left
        For i = 1 To n
            arr(i).Left = pos
            pos = pos + arr(i).Width + gap
        Next i
    Else
        pos = arr(1).Top
        For i = 1 To n
            arr(i).Top = pos
            pos = pos + arr(i).Height + gap
        Next i
    End If
End Sub

Public Sub SFArrange_CenterSlide()
    Dim sr As ShapeRange
    Dim i As Long, n As Long
    Dim L As Single, T As Single, R As Single, B As Single
    Dim sw As Single, shh As Single, dx As Single, dy As Single
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要居中的对象。"
        Exit Sub
    End If
    n = sr.Count
    L = sr(1).Left
    T = sr(1).Top
    R = sr(1).Left + sr(1).Width
    B = sr(1).Top + sr(1).Height
    For i = 2 To n
        If sr(i).Left < L Then L = sr(i).Left
        If sr(i).Top < T Then T = sr(i).Top
        If sr(i).Left + sr(i).Width > R Then R = sr(i).Left + sr(i).Width
        If sr(i).Top + sr(i).Height > B Then B = sr(i).Top + sr(i).Height
    Next i
    sw = Application.ActivePresentation.PageSetup.SlideWidth
    shh = Application.ActivePresentation.PageSetup.SlideHeight
    dx = (sw - (R - L)) / 2 - L
    dy = (shh - (B - T)) / 2 - T
    For i = 1 To n
        sr(i).Left = sr(i).Left + dx
        sr(i).Top = sr(i).Top + dy
    Next i
End Sub

Public Sub SFArrange_SameSize(ByVal modeKey As String)
    Dim pics As Collection, refPic As Shape, pic As Shape
    Dim i As Long, cnt As Long
    Dim newW As Single, newH As Single, sc As Single
    Dim wasLocked As Long
    Set pics = SFSelectedFigures(True)
    If pics.Count < 2 Then
        SFMsg "请先按住 Ctrl 多选至少 2 个图片、组合或形状。"
        Exit Sub
    End If
    Set refPic = pics(1)
    For i = 2 To pics.Count
        Set pic = pics(i)
        On Error Resume Next
        Select Case modeKey
            Case "width"
                newW = refPic.Width
                sc = newW / pic.Width
                newH = pic.Height * sc
            Case "height"
                newH = refPic.Height
                sc = newH / pic.Height
                newW = pic.Width * sc
            Case Else
                newW = refPic.Width
                newH = refPic.Height
        End Select
        wasLocked = pic.LockAspectRatio
        pic.LockAspectRatio = msoFalse
        pic.Width = newW
        pic.Height = newH
        pic.LockAspectRatio = wasLocked
        If Err.Number = 0 Then cnt = cnt + 1
        Err.Clear
        On Error GoTo 0
    Next i
End Sub

Public Sub SFArrange_Row(ByVal horizontal As Boolean)
    Dim sr As ShapeRange
    Dim arr() As Shape, n As Long, i As Long
    Dim sGap As String, gap As Single
    Dim cur As Single, refPos As Single
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中至少 2 个对象。"
        Exit Sub
    End If
    n = sr.Count
    If n < 2 Then
        SFMsg "请先选中至少 2 个对象。"
        Exit Sub
    End If
    sGap = InputBox("请输入排列间距（磅，1 磅 ≈ 0.35 mm）：", SF_TITLE, "8")
    If Trim$(sGap) = "" Then Exit Sub
    gap = CSng(SFToDbl(sGap, 8))
    If gap < 0 Then gap = 0
    ReDim arr(1 To n)
    For i = 1 To n
        Set arr(i) = sr(i)
    Next i
    SFSortReadingOrder arr, n
    If horizontal Then
        refPos = arr(1).Top
        cur = arr(1).Left
        For i = 1 To n
            arr(i).Top = refPos
            arr(i).Left = cur
            cur = cur + arr(i).Width + gap
        Next i
    Else
        refPos = arr(1).Left
        cur = arr(1).Top
        For i = 1 To n
            arr(i).Left = refPos
            arr(i).Top = cur
            cur = cur + arr(i).Height + gap
        Next i
    End If
End Sub

Public Sub SFArrange_Group()
    Dim sr As ShapeRange
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中至少 2 个对象。"
        Exit Sub
    End If
    If sr.Count < 2 Then
        SFMsg "请先选中至少 2 个对象。"
        Exit Sub
    End If
    On Error Resume Next
    sr.Group
    If Err.Number <> 0 Then
        SFErr "组合失败：" & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
End Sub

Public Sub SFArrange_Ungroup()
    Dim sr As ShapeRange
    Dim arr() As Shape, n As Long, i As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要取消组合的对象。"
        Exit Sub
    End If
    n = sr.Count
    ReDim arr(1 To n)
    For i = 1 To n
        Set arr(i) = sr(i)
    Next i
    For i = 1 To n
        If arr(i).Type = msoGroup Then
            On Error Resume Next
            arr(i).Ungroup
            On Error GoTo 0
        End If
    Next i
End Sub

Public Sub SFArrange_ZOrder(ByVal toFront As Boolean)
    Dim sr As ShapeRange
    Dim i As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中对象。"
        Exit Sub
    End If
    If toFront Then
        For i = 1 To sr.Count
            sr(i).ZOrder msoBringToFront
        Next i
    Else
        For i = sr.Count To 1 Step -1
            sr(i).ZOrder msoSendToBack
        Next i
    End If
End Sub
