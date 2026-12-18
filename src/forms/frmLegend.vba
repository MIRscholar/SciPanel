Option Explicit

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
    EnsureItems Me.cboSource, Array("选中形状的填充色", "期刊配色方案", "荧光通道配色")
    EnsureItems Me.cboPalette, Array("Nature / NPG（9色）", "Science / AAAS（7色）", "Cell Press（9色）", "Lancet（9色）", "Okabe-Ito 色盲安全（8色）", "Tol Bright 色盲安全（7色）", "灰度渐变（8色）")
    EnsureItems Me.cboChannel, Array("DAPI + GFP + RFP", "DAPI + GFP + mCherry", "CFP + YFP + RFP", "DAPI + GFP + Cy5", "DAPI + RFP（2 通道）", "GFP + RFP（2 通道）", "YFP + mCherry（2 通道）")
    EnsureItems Me.cboOrient, Array("横向", "纵向")
    EnsureItems Me.cboPos, Array("右下角", "左下角", "右上角", "左上角", "选中对象右侧", "页面中央")
    EnsureItems Me.cboMarker, Array("圆角方块", "圆形", "短线")
    EnsureItems Me.cboFont, Array("Arial", "Arial Narrow", "Times New Roman", "Microsoft YaHei UI")
    EnsureItems Me.cboSize, Array("8", "9", "10", "11", "12", "14", "16")
    SetIdx Me.cboSource, 0
    SetIdx Me.cboPalette, 0
    SetIdx Me.cboChannel, 0
    SetIdx Me.cboOrient, 0
    SetIdx Me.cboPos, 0
    SetIdx Me.cboMarker, 0
    SetIdx Me.cboFont, 0
    SetIdx Me.cboSize, 2
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim sourceKey As String, paletteKey As String, channelKey As String
    Dim orient As String, posKey As String, markerKey As String
    Dim fontName As String
    Dim cnt As Long, fs As Single

    Select Case Me.cboSource.ListIndex
        Case 1
            sourceKey = "palette"
        Case 2
            sourceKey = "channels"
        Case Else
            sourceKey = "shapes"
    End Select
    Select Case Me.cboPalette.ListIndex
        Case 1: paletteKey = "science"
        Case 2: paletteKey = "cell"
        Case 3: paletteKey = "lancet"
        Case 4: paletteKey = "okabe"
        Case 5: paletteKey = "tolbright"
        Case 6: paletteKey = "gray"
        Case Else: paletteKey = "nature"
    End Select
    Select Case Me.cboChannel.ListIndex
        Case 1: channelKey = "dapi_gfp_mcherry"
        Case 2: channelKey = "cfp_yfp_rfp"
        Case 3: channelKey = "dapi_gfp_cy5"
        Case 4: channelKey = "dapi_rfp"
        Case 5: channelKey = "gfp_rfp"
        Case 6: channelKey = "yfp_mcherry"
        Case Else: channelKey = "dapi_gfp_rfp"
    End Select
    If Me.cboOrient.ListIndex = 1 Then orient = "vertical" Else orient = "horizontal"
    Select Case Me.cboPos.ListIndex
        Case 1: posKey = "bl"
        Case 2: posKey = "tr"
        Case 3: posKey = "tl"
        Case 4: posKey = "right"
        Case 5: posKey = "center"
        Case Else: posKey = "br"
    End Select
    Select Case Me.cboMarker.ListIndex
        Case 1: markerKey = "circle"
        Case 2: markerKey = "line"
        Case Else: markerKey = "box"
    End Select
    fontName = Trim$(Me.cboFont.Text)
    If Len(fontName) = 0 Then fontName = "Arial"
    fs = CSng(SFToDbl(Me.cboSize.Text, 10))
    If fs <= 0 Then fs = 10
    cnt = CLng(SFToDbl(Me.txtCount.Text, 4))
    If cnt < 1 Then cnt = 4
    Me.Hide
    SFLegend_Apply sourceKey, Me.txtLabels.Text, paletteKey, channelKey, cnt, orient, posKey, markerKey, fs, fontName, Me.chkBorder.Value, Me.chkBack.Value
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
