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
    mLoading = True
    SFInitForm Me
    EnsureItems Me.cboPreset, Array("自定义（手动设置）", "DAPI（蓝）+ GFP（绿）+ RFP（红）", "DAPI（蓝）+ GFP（绿）+ mCherry（红）", "CFP（青）+ YFP（黄）+ RFP（红）", "DAPI（蓝）+ GFP（绿）+ Cy5（品红）", "DAPI（蓝）+ RFP（红）（2 通道）", "GFP（绿）+ RFP（红）（2 通道）", "YFP（黄）+ mCherry（红）（2 通道）")
    EnsureItems Me.cboC1, Array("红", "绿", "蓝", "青", "品红", "黄")
    EnsureItems Me.cboC2, Array("红", "绿", "蓝", "青", "品红", "黄")
    EnsureItems Me.cboC3, Array("红", "绿", "蓝", "青", "品红", "黄")
    EnsureItems Me.cboPos, Array("原图右侧", "原图下方", "页面中央")
    SetIdx Me.cboPreset, 0
    SetIdx Me.cboC1, 0
    SetIdx Me.cboC2, 1
    SetIdx Me.cboC3, 2
    SetIdx Me.cboPos, 0
    mLoading = False
End Sub

Private Sub ApplyPreset(ByVal idx As Long)
    ' 颜色索引：红0 绿1 蓝2 青3 品红4 黄5
    Dim c1 As Long, c2 As Long, c3 As Long
    Select Case idx
        Case 1
            c1 = 2: c2 = 1: c3 = 0   ' DAPI / GFP / RFP
        Case 2
            c1 = 2: c2 = 1: c3 = 0   ' DAPI / GFP / mCherry
        Case 3
            c1 = 3: c2 = 5: c3 = 0   ' CFP / YFP / RFP
        Case 4
            c1 = 2: c2 = 1: c3 = 4   ' DAPI / GFP / Cy5
        Case 5
            c1 = 2: c2 = 0: c3 = 0   ' DAPI / RFP
        Case 6
            c1 = 1: c2 = 0: c3 = 0   ' GFP / RFP
        Case 7
            c1 = 5: c2 = 0: c3 = 0   ' YFP / mCherry
        Case Else
            Exit Sub
    End Select
    mLoading = True
    SetIdx Me.cboC1, c1
    SetIdx Me.cboC2, c2
    SetIdx Me.cboC3, c3
    Me.txtW1.Text = "100"
    Me.txtW2.Text = "100"
    Me.txtW3.Text = "100"
    mLoading = False
End Sub

Private Sub cboPreset_Change()
    If mLoading Then Exit Sub
    ApplyPreset Me.cboPreset.ListIndex
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim posKey As String
    Select Case Me.cboPos.ListIndex
        Case 1
            posKey = "bottom"
        Case 2
            posKey = "center"
        Case Else
            posKey = "right"
    End Select
    Me.Hide
    SFImg_MergeChannels Me.cboC1.Text, SFToDbl(Me.txtW1.Text, 100), _
                         Me.cboC2.Text, SFToDbl(Me.txtW2.Text, 100), _
                         Me.cboC3.Text, SFToDbl(Me.txtW3.Text, 100), posKey
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
