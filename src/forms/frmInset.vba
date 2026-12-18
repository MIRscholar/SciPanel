Option Explicit

Private mPic As Shape
Private mInitRoi As Shape
Private mPreviewFile As String
Private mInitializing As Boolean
Private mDragging As Boolean
Private mHasSel As Boolean
Private mSelX1 As Single, mSelY1 As Single, mSelX2 As Single, mSelY2 As Single
Private mDragStartX As Single, mDragStartY As Single
Private mManualFactor As Single
Private mCanvasW As Single, mCanvasH As Single
Private mUpdatingInputs As Boolean
Private mPrevHasSel As Boolean
Private mPrevX1 As Single, mPrevY1 As Single, mPrevX2 As Single, mPrevY2 As Single

Private Sub UserForm_Initialize()
    mInitializing = True
    SFInitForm Me
    mManualFactor = CSng(SFToDbl(Me.cboFactor.Text, 2))
    If mManualFactor <= 0 Then mManualFactor = 2
    mHasSel = False
    mDragging = False
    mPreviewFile = ""
    Set mPic = Nothing
    Set mInitRoi = Nothing
    On Error GoTo Eh

    If Not SFInset_ResolveSelection(mPic, mInitRoi) Then
        mInitializing = False
        SFMsg "请先选中 1 张要放大的图片，再点击『制作放大图』。"
        Me.Hide
        Exit Sub
    End If

    Me.lblSel.BackStyle = 0
    Me.lblSel.BorderStyle = 1
    Me.lblSel.BorderColor = RGB(230, 50, 50)
    Me.lblSel.Visible = False
    Me.imgCanvas.BackStyle = 1
    Me.imgCanvas.BackColor = RGB(245, 245, 245)
    Me.imgCanvas.BorderStyle = 1
    Me.imgCanvas.BorderColor = RGB(170, 170, 170)
    Me.imgCanvas.PictureSizeMode = 3

    Dim areaL As Single, areaT As Single, areaW As Single, areaH As Single
    areaL = 20
    areaT = 54
    areaW = 620
    areaH = 210
    If mPic.Width <= 0.01 Or mPic.Height <= 0.01 Then GoTo BadPic

    Dim dirTmp As String, fn As String
    dirTmp = Environ$("TEMP") & "\SciPanel_Inset"
    If Not SFEnsureFolder(dirTmp) Then dirTmp = Environ$("TEMP")
    Randomize
    fn = dirTmp & "\preview_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Rnd() * 1000000#)) & ".jpg"
    If Not SFInset_PreparePreview(mPic, fn) Then GoTo BadPic
    mPreviewFile = fn
    Me.imgCanvas.Picture = LoadPicture(mPreviewFile)

    Dim sc As Single, cw As Single, ch As Single
    sc = areaW / mPic.Width
    If areaH / mPic.Height < sc Then sc = areaH / mPic.Height
    If sc <= 0 Then sc = 1
    cw = mPic.Width * sc
    ch = mPic.Height * sc
    If cw < 40 Then cw = 40
    If ch < 40 Then ch = 40
    mCanvasW = cw
    mCanvasH = ch
    Me.imgCanvas.Left = areaL + (areaW - cw) / 2
    Me.imgCanvas.Top = areaT + (areaH - ch) / 2
    Me.imgCanvas.Width = cw
    Me.imgCanvas.Height = ch

    If Not mInitRoi Is Nothing Then
        Dim nx1 As Single, ny1 As Single, nx2 As Single, ny2 As Single
        nx1 = (mInitRoi.Left - mPic.Left) / mPic.Width
        ny1 = (mInitRoi.Top - mPic.Top) / mPic.Height
        nx2 = (mInitRoi.Left + mInitRoi.Width - mPic.Left) / mPic.Width
        ny2 = (mInitRoi.Top + mInitRoi.Height - mPic.Top) / mPic.Height
        If nx1 < 0 Then nx1 = 0
        If ny1 < 0 Then ny1 = 0
        If nx2 > 1 Then nx2 = 1
        If ny2 > 1 Then ny2 = 1
        If nx2 - nx1 >= 0.01 And ny2 - ny1 >= 0.01 Then
            mSelX1 = nx1
            mSelY1 = ny1
            mSelX2 = nx2
            mSelY2 = ny2
            mHasSel = True
            RenderSelBox
        End If
    End If

    Me.cboMode.ListIndex = 0
    mInitializing = False
    UpdateFactorUI
    SyncInputsFromSel
    Exit Sub

BadPic:
    mInitializing = False
    CleanupPreview
    SFErr "无法生成图片预览，请确认选中的是有效图片后重试。"
    Me.Hide
    Exit Sub
Eh:
    mInitializing = False
    CleanupPreview
    SFErr "初始化失败：" & Err.Description
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    CleanupPreview
End Sub

Private Sub UserForm_Terminate()
    CleanupPreview
End Sub

Private Sub CleanupPreview()
    On Error Resume Next
    If Len(mPreviewFile) > 0 Then
        If Len(Dir$(mPreviewFile)) > 0 Then Kill mPreviewFile
        mPreviewFile = ""
    End If
End Sub

Private Function DirKeyFromCombo() As String
    Select Case Me.cboDir.ListIndex
        Case 1
            DirKeyFromCombo = "left"
        Case 2
            DirKeyFromCombo = "bottom"
        Case 3
            DirKeyFromCombo = "top"
        Case Else
            DirKeyFromCombo = "right"
    End Select
End Function

Private Sub RenderSelBox()
    If Not mHasSel Or mCanvasW <= 0 Or mCanvasH <= 0 Then
        Me.lblSel.Visible = False
        Exit Sub
    End If
    Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single
    Dim t As Single, w As Single, h As Single
    x1 = mSelX1
    y1 = mSelY1
    x2 = mSelX2
    y2 = mSelY2
    If x1 > x2 Then
        t = x1
        x1 = x2
        x2 = t
    End If
    If y1 > y2 Then
        t = y1
        y1 = y2
        y2 = t
    End If
    w = (x2 - x1) * mCanvasW
    h = (y2 - y1) * mCanvasH
    If w < 1 Then w = 1
    If h < 1 Then h = 1
    Me.lblSel.Left = Me.imgCanvas.Left + x1 * mCanvasW
    Me.lblSel.Top = Me.imgCanvas.Top + y1 * mCanvasH
    Me.lblSel.Width = w
    Me.lblSel.Height = h
    Me.lblSel.Visible = True
End Sub

Private Sub UpdateFactorUI()
    If mInitializing Then Exit Sub
    Dim autoMode As Boolean
    autoMode = (Me.cboMode.ListIndex = 0)
    If autoMode Then
        Me.lblFactor.Caption = "自动倍数"
        Me.cboFactor.Locked = True
        Me.chkLabel.Value = True
        Me.chkLabel.Enabled = False
        If mHasSel Then
            Dim f As Single
            f = SFInset_AutoFactor(Abs(mSelX2 - mSelX1), Abs(mSelY2 - mSelY1), DirKeyFromCombo())
            Me.cboFactor.Text = SFNumStr(f)
        Else
            Me.cboFactor.Text = "请先框选"
        End If
    Else
        Me.lblFactor.Caption = "放大倍数"
        Me.cboFactor.Locked = False
        Me.chkLabel.Enabled = True
        Me.cboFactor.Text = SFNumStr(mManualFactor)
    End If
    UpdateSelInfo
End Sub

Private Sub UpdateSelInfo()
    If mInitializing Then Exit Sub
    If Not mHasSel Then
        Me.lblSelInfo.Caption = "选区：尚未框选（可在预览图拖动，或直接输入宽/高）"
        Exit Sub
    End If
    Dim wu As Single, hu As Single, f As Single, modeTxt As String, dimTxt As String
    wu = Abs(mSelX2 - mSelX1)
    hu = Abs(mSelY2 - mSelY1)
    dimTxt = "宽 " & Format$(wu * mPic.Width, "0.0") & " × 高 " & Format$(hu * mPic.Height, "0.0") & " pt（" & Format$(wu * 100, "0.0") & "% × " & Format$(hu * 100, "0.0") & "%）"
    If Me.cboMode.ListIndex = 0 Then
        f = SFInset_AutoFactor(wu, hu, DirKeyFromCombo())
        If DirKeyFromCombo() = "left" Or DirKeyFromCombo() = "right" Then
            modeTxt = "左右同高"
        Else
            modeTxt = "上下同宽"
        End If
        Me.lblSelInfo.Caption = "选区：" & dimTxt & " ｜ 自动放大 ×" & SFNumStr(f) & "（" & modeTxt & "）"
    Else
        f = CSng(SFToDbl(Me.cboFactor.Text, mManualFactor))
        If f <= 0 Then f = mManualFactor
        Me.lblSelInfo.Caption = "选区：" & dimTxt & " ｜ 手动放大 ×" & SFNumStr(f)
    End If
End Sub

Private Sub StartDrag(ByVal nx As Single, ByVal ny As Single)
    nx = CSng(SFClamp01(nx))
    ny = CSng(SFClamp01(ny))
    mPrevHasSel = mHasSel
    mPrevX1 = mSelX1
    mPrevY1 = mSelY1
    mPrevX2 = mSelX2
    mPrevY2 = mSelY2
    mDragging = True
    mHasSel = False
    mDragStartX = nx
    mDragStartY = ny
    mSelX1 = nx
    mSelY1 = ny
    mSelX2 = nx
    mSelY2 = ny
    Me.lblSel.Visible = False
End Sub

Private Sub UpdateDrag(ByVal nx As Single, ByVal ny As Single)
    nx = CSng(SFClamp01(nx))
    ny = CSng(SFClamp01(ny))
    If Me.chkSquare.Value Then
        Dim dxPx As Single, dyPx As Single, side As Single
        Dim sx As Single, sy As Single, maxX As Single, maxY As Single, maxSide As Single
        dxPx = (nx - mDragStartX) * mCanvasW
        dyPx = (ny - mDragStartY) * mCanvasH
        side = Abs(dxPx)
        If Abs(dyPx) > side Then side = Abs(dyPx)
        sx = 1
        If dxPx < 0 Then sx = -1
        sy = 1
        If dyPx < 0 Then sy = -1
        If sx > 0 Then
            maxX = (1 - mDragStartX) * mCanvasW
        Else
            maxX = mDragStartX * mCanvasW
        End If
        If sy > 0 Then
            maxY = (1 - mDragStartY) * mCanvasH
        Else
            maxY = mDragStartY * mCanvasH
        End If
        If maxX < maxY Then
            maxSide = maxX
        Else
            maxSide = maxY
        End If
        If side > maxSide Then side = maxSide
        nx = mDragStartX + sx * side / mCanvasW
        ny = mDragStartY + sy * side / mCanvasH
        nx = CSng(SFClamp01(nx))
        ny = CSng(SFClamp01(ny))
    End If
    mSelX1 = mDragStartX
    mSelY1 = mDragStartY
    mSelX2 = nx
    mSelY2 = ny
    mHasSel = True
    RenderSelBox
    Me.lblSelInfo.Caption = "选区：宽 " & Format$(Abs(mSelX2 - mSelX1) * mPic.Width, "0.0") & " × 高 " & Format$(Abs(mSelY2 - mSelY1) * mPic.Height, "0.0") & " pt"
End Sub

Private Sub FinishDrag()
    mDragging = False
    If Not mHasSel Then Exit Sub
    Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single
    Dim t As Single
    x1 = mSelX1
    y1 = mSelY1
    x2 = mSelX2
    y2 = mSelY2
    If x1 > x2 Then
        t = x1
        x1 = x2
        x2 = t
    End If
    If y1 > y2 Then
        t = y1
        y1 = y2
        y2 = t
    End If
    If (x2 - x1) * mCanvasW < 4 Or (y2 - y1) * mCanvasH < 4 Then
        If mPrevHasSel Then
            mSelX1 = mPrevX1
            mSelY1 = mPrevY1
            mSelX2 = mPrevX2
            mSelY2 = mPrevY2
            mHasSel = True
            RenderSelBox
            UpdateFactorUI
            SyncInputsFromSel
        Else
            mHasSel = False
            Me.lblSel.Visible = False
            UpdateFactorUI
            SyncInputsFromSel
        End If
        Exit Sub
    End If
    mSelX1 = x1
    mSelY1 = y1
    mSelX2 = x2
    mSelY2 = y2
    RenderSelBox
    UpdateFactorUI
    SyncInputsFromSel
End Sub

Private Sub SyncInputsFromSel()
    If mPic Is Nothing Then Exit Sub
    mUpdatingInputs = True
    If mHasSel Then
        Dim sw As String, sh As String
        sw = SFNumStr(CSng(Abs(mSelX2 - mSelX1) * mPic.Width))
        sh = SFNumStr(CSng(Abs(mSelY2 - mSelY1) * mPic.Height))
        If Me.txtSelW.Text <> sw Then Me.txtSelW.Text = sw
        If Me.txtSelH.Text <> sh Then Me.txtSelH.Text = sh
    Else
        If Len(Me.txtSelW.Text) > 0 Then Me.txtSelW.Text = ""
        If Len(Me.txtSelH.Text) > 0 Then Me.txtSelH.Text = ""
    End If
    mUpdatingInputs = False
End Sub

Private Sub ApplySelSize(ByVal w As Single, ByVal h As Single)
    If mPic Is Nothing Then Exit Sub
    If w <= 0 Or h <= 0 Then Exit Sub
    If w > mPic.Width Then w = mPic.Width
    If h > mPic.Height Then h = mPic.Height
    If Me.chkSquare.Value Then
        Dim side As Single
        side = w
        If side > mPic.Height Then side = mPic.Height
        If side > mPic.Width Then side = mPic.Width
        w = side
        h = side
    End If
    Dim wu As Single, hu As Single
    wu = w / mPic.Width
    hu = h / mPic.Height
    If wu > 1 Then wu = 1
    If hu > 1 Then hu = 1
    If wu < 0.005 Or hu < 0.005 Then Exit Sub
    Dim cx As Single, cy As Single
    If mHasSel Then
        cx = (mSelX1 + mSelX2) / 2
        cy = (mSelY1 + mSelY2) / 2
    Else
        cx = 0.5
        cy = 0.5
    End If
    Dim x1 As Single, y1 As Single
    x1 = cx - wu / 2
    y1 = cy - hu / 2
    If x1 < 0 Then x1 = 0
    If y1 < 0 Then y1 = 0
    If x1 + wu > 1 Then x1 = 1 - wu
    If y1 + hu > 1 Then y1 = 1 - hu
    mSelX1 = x1
    mSelY1 = y1
    mSelX2 = x1 + wu
    mSelY2 = y1 + hu
    mHasSel = True
    RenderSelBox
    UpdateFactorUI
    SyncInputsFromSel
End Sub

Private Sub txtSelW_Change()
    If mInitializing Or mUpdatingInputs Then Exit Sub
    If mPic Is Nothing Then Exit Sub
    Dim w As Single, h As Single
    w = CSng(SFToDbl(Me.txtSelW.Text, 0))
    If w <= 0 Then Exit Sub
    If Me.chkSquare.Value Then
        ApplySelSize w, w
        Exit Sub
    End If
    If mHasSel Then
        h = Abs(mSelY2 - mSelY1) * mPic.Height
    Else
        h = CSng(SFToDbl(Me.txtSelH.Text, 0))
    End If
    If h <= 0 Then Exit Sub
    ApplySelSize w, h
End Sub

Private Sub txtSelH_Change()
    If mInitializing Or mUpdatingInputs Then Exit Sub
    If mPic Is Nothing Then Exit Sub
    Dim w As Single, h As Single
    h = CSng(SFToDbl(Me.txtSelH.Text, 0))
    If h <= 0 Then Exit Sub
    If Me.chkSquare.Value Then
        ApplySelSize h, h
        Exit Sub
    End If
    If mHasSel Then
        w = Abs(mSelX2 - mSelX1) * mPic.Width
    Else
        w = CSng(SFToDbl(Me.txtSelW.Text, 0))
    End If
    If w <= 0 Then Exit Sub
    ApplySelSize w, h
End Sub

Private Sub chkSquare_Click()
    If mInitializing Then Exit Sub
    If mPic Is Nothing Then Exit Sub
    If Me.chkSquare.Value Then
        If mHasSel Then
            Dim side As Single
            side = Abs(mSelX2 - mSelX1) * mPic.Width
            If side <= 0 Then side = Abs(mSelY2 - mSelY1) * mPic.Height
            ApplySelSize side, side
        Else
            Dim w As Single
            w = CSng(SFToDbl(Me.txtSelW.Text, 0))
            If w > 0 Then ApplySelSize w, w
        End If
    End If
End Sub

Private Sub imgCanvas_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    If mCanvasW <= 0 Or mCanvasH <= 0 Then Exit Sub
    StartDrag X / mCanvasW, Y / mCanvasH
End Sub

Private Sub imgCanvas_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mDragging Then Exit Sub
    If Button <> 1 Then
        FinishDrag
        Exit Sub
    End If
    UpdateDrag X / mCanvasW, Y / mCanvasH
End Sub

Private Sub imgCanvas_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDragging Then FinishDrag
End Sub

Private Function SelToCanvasX(ByVal x As Single) As Single
    If mCanvasW <= 0 Then
        SelToCanvasX = 0
    Else
        SelToCanvasX = ((Me.lblSel.Left - Me.imgCanvas.Left) + x) / mCanvasW
    End If
End Function

Private Function SelToCanvasY(ByVal y As Single) As Single
    If mCanvasH <= 0 Then
        SelToCanvasY = 0
    Else
        SelToCanvasY = ((Me.lblSel.Top - Me.imgCanvas.Top) + y) / mCanvasH
    End If
End Function

Private Sub lblSel_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    If mCanvasW <= 0 Or mCanvasH <= 0 Then Exit Sub
    StartDrag SelToCanvasX(X), SelToCanvasY(Y)
End Sub

Private Sub lblSel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mDragging Then Exit Sub
    If Button <> 1 Then
        FinishDrag
        Exit Sub
    End If
    UpdateDrag SelToCanvasX(X), SelToCanvasY(Y)
End Sub

Private Sub lblSel_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDragging Then FinishDrag
End Sub

Private Sub cboMode_Change()
    If mInitializing Then Exit Sub
    UpdateFactorUI
End Sub

Private Sub cboDir_Change()
    If mInitializing Then Exit Sub
    UpdateFactorUI
End Sub

Private Sub cboFactor_Change()
    If mInitializing Then Exit Sub
    If Me.cboMode.ListIndex <> 1 Then Exit Sub
    Dim v As Single
    v = CSng(SFToDbl(Me.cboFactor.Text, 0))
    If v > 0 Then mManualFactor = v
    UpdateSelInfo
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    If mPic Is Nothing Then
        Me.Hide
        Exit Sub
    End If
    If Not mHasSel Then
        SFMsg "请先在预览图上按住鼠标左键拖动，框选要放大的区域。"
        Exit Sub
    End If
    Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single, t As Single
    x1 = mSelX1
    y1 = mSelY1
    x2 = mSelX2
    y2 = mSelY2
    If x1 > x2 Then
        t = x1
        x1 = x2
        x2 = t
    End If
    If y1 > y2 Then
        t = y1
        y1 = y2
        y2 = t
    End If
    If x2 - x1 < 0.01 Or y2 - y1 < 0.01 Then
        SFMsg "选区太小，请重新框选要放大的区域。"
        Exit Sub
    End If

    Dim autoMode As Boolean
    autoMode = (Me.cboMode.ListIndex = 0)
    Dim dirKey As String
    dirKey = DirKeyFromCombo()
    Dim f As Single, addLabel As Boolean
    If autoMode Then
        f = SFInset_AutoFactor(x2 - x1, y2 - y1, dirKey)
        addLabel = True
    Else
        f = CSng(SFToDbl(Me.cboFactor.Text, 0))
        If f <= 1# Then
            SFMsg "手动放大倍数必须大于 1（例如 1.5、2、3）。"
            Exit Sub
        End If
        mManualFactor = f
        addLabel = Me.chkLabel.Value
    End If

    Dim gap As Single, lw As Single
    gap = CSng(SFToDbl(Me.txtGap.Text, 12))
    If gap < 0 Then gap = 0
    lw = CSng(SFToDbl(Me.txtLineW.Text, 1.25))
    If lw <= 0 Then lw = 1.25
    Dim colorName As String
    colorName = Trim$(Me.cboColor.Text)
    If Len(colorName) = 0 Then colorName = "黑色"

    Me.Hide
    SFInset_ApplyFromDialog mPic, mInitRoi, x1, y1, x2 - x1, y2 - y1, autoMode, f, dirKey, gap, colorName, lw, Me.chkLines.Value, Me.chkKeep.Value, addLabel
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
