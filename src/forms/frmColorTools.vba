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
    EnsureItems Me.cboAction, Array("填充选中形状（期刊配色）", "文本 / 标签字体配色", "色盲模拟：红色盲（Protanopia）", "色盲模拟：绿色盲（Deuteranopia）", "色盲模拟：蓝色盲（Tritanopia）", "色盲模拟：全色盲（灰度）")
    EnsureItems Me.cboPalette, Array("Nature / NPG（9色）", "Science / AAAS（7色）", "Cell Press（9色）", "Lancet（9色）", "Okabe-Ito 色盲安全（8色）", "Tol Bright 色盲安全（7色）", "灰度渐变（8色）")
    SetIdx Me.cboAction, 0
    SetIdx Me.cboPalette, 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim actionIdx As Long, paletteKey As String, modeKey As String
    actionIdx = Me.cboAction.ListIndex
    If actionIdx < 0 Then actionIdx = 0
    Select Case Me.cboPalette.ListIndex
        Case 1: paletteKey = "science"
        Case 2: paletteKey = "cell"
        Case 3: paletteKey = "lancet"
        Case 4: paletteKey = "okabe"
        Case 5: paletteKey = "tolbright"
        Case 6: paletteKey = "gray"
        Case Else: paletteKey = "nature"
    End Select
    Me.Hide
    Select Case actionIdx
        Case 0
            SFColor_ApplyFill paletteKey
        Case 1
            SFColor_ApplyText paletteKey
        Case 2
            modeKey = "protan"
            SFImg_ColorBlind modeKey
        Case 3
            modeKey = "deutan"
            SFImg_ColorBlind modeKey
        Case 4
            modeKey = "tritan"
            SFImg_ColorBlind modeKey
        Case 5
            modeKey = "gray"
            SFImg_ColorBlind modeKey
    End Select
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
