Option Explicit

Private mLoading As Boolean

Private Sub EnsureItems(ByVal cbo As Object, ByVal items As Variant)
    Dim i As Long
    If cbo.ListCount > 0 Then Exit Sub
    For i = LBound(items) To UBound(items)
        cbo.AddItem items(i)
    Next i
End Sub

Private Sub SetIdx(ByVal cbo As Object, ByVal idx As Long)
    If cbo.ListCount > idx Then cbo.ListIndex = idx
End Sub

Private Sub UserForm_Initialize()
    SFInitForm Me
    Dim names As String, arr() As String, i As Long
    mLoading = True
    EnsureItems Me.cboSeq, Array("A, B, C", "a, b, c", "1, 2, 3", "01, 02, 03")
    EnsureItems Me.cboLStyle, Array("黑色粗体（无底）", "白色粗体（无底）", "白底黑字·圆角标签", "黑底白字·圆形徽章")
    EnsureItems Me.cboLSize, Array("自动", "9", "10", "11", "12", "14", "16", "18")
    EnsureItems Me.cboLPos, Array("左上角（外侧）", "左上角（内侧）", "右上角（内侧）", "左下角（内侧）")
    EnsureItems Me.cboCapFont, Array("Arial", "Times New Roman", "Microsoft YaHei UI", "宋体")
    EnsureItems Me.cboCapSize, Array("8", "9", "10", "11", "12", "14", "16")
    EnsureItems Me.cboScope, Array("当前幻灯片", "所有幻灯片")
    names = SFPreset_Names()
    If Len(names) > 0 Then
        arr = Split(names, vbLf)
        For i = LBound(arr) To UBound(arr)
            If Len(Trim$(arr(i))) > 0 Then Me.cboName.AddItem Trim$(arr(i))
        Next i
    End If
    Me.txtCols.Text = "0"
    Me.txtGap.Text = "8"
    Me.txtGapY.Text = "8"
    Me.txtPad.Text = "4"
    SetIdx Me.cboSeq, 0
    SetIdx Me.cboLStyle, 2
    SetIdx Me.cboLSize, 0
    SetIdx Me.cboLPos, 0
    Me.txtLOff.Text = "4"
    SetIdx Me.cboCapFont, 0
    SetIdx Me.cboCapSize, 2
    Me.chkCapBold.Value = True
    SetIdx Me.cboScope, 0
    If Me.cboName.ListCount > 0 Then
        Me.cboName.ListIndex = 0
        LoadPresetToControls Me.cboName.Text
    Else
        Me.cboName.Text = "论文默认"
    End If
    mLoading = False
End Sub

Private Sub LoadPresetToControls(ByVal nm As String)
    Dim cols As Long, gap As Single, gapY As Single, pad As Single
    Dim seqType As String, lstyle As String, lpos As String, capFont As String
    Dim lsize As Single, loff As Single, capSize As Single, capBold As Boolean
    If Not SFPreset_Load(nm, cols, gap, gapY, pad, seqType, lstyle, lsize, lpos, loff, capFont, capSize, capBold) Then Exit Sub
    Me.txtCols.Text = CStr(cols)
    Me.txtGap.Text = CStr(SFToDbl(CStr(gap), 8))
    Me.txtGapY.Text = CStr(SFToDbl(CStr(gapY), 8))
    Me.txtPad.Text = CStr(SFToDbl(CStr(pad), 4))
    Select Case seqType
        Case "lower"
            Me.cboSeq.ListIndex = 1
        Case "num"
            Me.cboSeq.ListIndex = 2
        Case "num2"
            Me.cboSeq.ListIndex = 3
        Case Else
            Me.cboSeq.ListIndex = 0
    End Select
    Select Case lstyle
        Case "plainBlack"
            Me.cboLStyle.ListIndex = 0
        Case "plainWhite"
            Me.cboLStyle.ListIndex = 1
        Case "badgeBlack"
            Me.cboLStyle.ListIndex = 3
        Case Else
            Me.cboLStyle.ListIndex = 2
    End Select
    Select Case lpos
        Case "inTL"
            Me.cboLPos.ListIndex = 1
        Case "inTR"
            Me.cboLPos.ListIndex = 2
        Case "inBL"
            Me.cboLPos.ListIndex = 3
        Case Else
            Me.cboLPos.ListIndex = 0
    End Select
    If lsize <= 0 Then
        Me.cboLSize.ListIndex = 0
    Else
        Me.cboLSize.ListIndex = -1
        Me.cboLSize.Text = CStr(lsize)
    End If
    Me.txtLOff.Text = CStr(SFToDbl(CStr(loff), 4))
    Me.cboCapFont.Text = capFont
    Me.cboCapSize.Text = CStr(capSize)
    Me.chkCapBold.Value = capBold
End Sub

Private Sub cboName_Change()
    If mLoading Then Exit Sub
    If Me.cboName.ListIndex >= 0 Then
        mLoading = True
        LoadPresetToControls Me.cboName.Text
        mLoading = False
    End If
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Function ReadControls(ByRef nm As String, ByRef cols As Long, ByRef gap As Single, ByRef gapY As Single, ByRef pad As Single, ByRef seqType As String, ByRef lstyle As String, ByRef lsize As Single, ByRef lpos As String, ByRef loff As Single, ByRef capFont As String, ByRef capSize As Single, ByRef capBold As Boolean) As Boolean
    nm = Trim$(Me.cboName.Text)
    If Len(nm) = 0 Then
        SFErr "请输入方案名称。"
        Exit Function
    End If
    cols = CLng(SFToDbl(Me.txtCols.Text, 0))
    If cols < 0 Then cols = 0
    gap = CSng(SFToDbl(Me.txtGap.Text, 8))
    If gap < 0 Then gap = 0
    gapY = CSng(SFToDbl(Me.txtGapY.Text, SFToDbl(Me.txtGap.Text, 8)))
    If gapY < 0 Then gapY = 0
    pad = CSng(SFToDbl(Me.txtPad.Text, 4))
    If pad < 0 Then pad = 0
    Select Case Me.cboSeq.ListIndex
        Case 1
            seqType = "lower"
        Case 2
            seqType = "num"
        Case 3
            seqType = "num2"
        Case Else
            seqType = "upper"
    End Select
    Select Case Me.cboLStyle.ListIndex
        Case 0
            lstyle = "plainBlack"
        Case 1
            lstyle = "plainWhite"
        Case 3
            lstyle = "badgeBlack"
        Case Else
            lstyle = "badgeWhite"
    End Select
    If Me.cboLSize.ListIndex = 0 Then
        lsize = 0
    Else
        lsize = CSng(SFToDbl(Me.cboLSize.Text, 0))
    End If
    Select Case Me.cboLPos.ListIndex
        Case 1
            lpos = "inTL"
        Case 2
            lpos = "inTR"
        Case 3
            lpos = "inBL"
        Case Else
            lpos = "outTL"
    End Select
    loff = CSng(SFToDbl(Me.txtLOff.Text, 4))
    If loff < 0 Then loff = 0
    capFont = Trim$(Me.cboCapFont.Text)
    If Len(capFont) = 0 Then capFont = "Arial"
    capSize = CSng(SFToDbl(Me.cboCapSize.Text, 10))
    If capSize <= 0 Then capSize = 10
    capBold = Me.chkCapBold.Value
    ReadControls = True
End Function

Private Sub btnSave_Click()
    On Error GoTo Eh
    Dim nm As String, cols As Long, gap As Single, gapY As Single, pad As Single
    Dim seqType As String, lstyle As String, lpos As String, capFont As String
    Dim lsize As Single, loff As Single, capSize As Single, capBold As Boolean
    If Not ReadControls(nm, cols, gap, gapY, pad, seqType, lstyle, lsize, lpos, loff, capFont, capSize, capBold) Then Exit Sub
    If SFPreset_Save(nm, cols, gap, gapY, pad, seqType, lstyle, lsize, lpos, loff, capFont, capSize, capBold) Then
        Dim i As Long, found As Boolean
        For i = 0 To Me.cboName.ListCount - 1
            If Me.cboName.List(i) = nm Then found = True
        Next i
        mLoading = True
        If Not found Then Me.cboName.AddItem nm
        Me.cboName.ListIndex = -1
        Me.cboName.Text = nm
        mLoading = False
        SFMsg "样式方案已保存：" & nm
    Else
        SFErr "保存样式方案失败。"
    End If
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Private Sub btnApply_Click()
    On Error GoTo Eh
    Dim nm As String, cols As Long, gap As Single, gapY As Single, pad As Single
    Dim seqType As String, lstyle As String, lpos As String, capFont As String
    Dim lsize As Single, loff As Single, capSize As Single, capBold As Boolean
    If Not ReadControls(nm, cols, gap, gapY, pad, seqType, lstyle, lsize, lpos, loff, capFont, capSize, capBold) Then Exit Sub
    If Not SFPreset_Save(nm, cols, gap, gapY, pad, seqType, lstyle, lsize, lpos, loff, capFont, capSize, capBold) Then
        SFErr "保存临时方案失败。"
        Exit Sub
    End If
    Me.Hide
    SFPreset_Apply nm, (Me.cboScope.ListIndex = 1)
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
