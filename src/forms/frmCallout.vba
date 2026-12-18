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
    EnsureItems Me.cboStyle, Array("圆角标注框", "箭头（指向选中对象）", "圆角标注框 + 箭头")
    EnsureItems Me.cboDir, Array("右侧", "左侧", "上方", "下方")
    EnsureItems Me.cboColor, Array("黑色", "白色", "红色", "蓝色", "灰色", "黄色")
    EnsureItems Me.cboSize, Array("自动", "9", "10", "11", "12", "14", "16", "18")
    SetIdx Me.cboStyle, 0
    SetIdx Me.cboDir, 0
    SetIdx Me.cboColor, 0
    SetIdx Me.cboSize, 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim styleKey As String, dirKey As String, colorName As String
    Dim fs As Single, off As Single, lw As Single
    Select Case Me.cboStyle.ListIndex
        Case 1
            styleKey = "arrow"
        Case 2
            styleKey = "both"
        Case Else
            styleKey = "box"
    End Select
    Select Case Me.cboDir.ListIndex
        Case 1
            dirKey = "left"
        Case 2
            dirKey = "top"
        Case 3
            dirKey = "bottom"
        Case Else
            dirKey = "right"
    End Select
    Select Case Me.cboColor.ListIndex
        Case 1
            colorName = "白色"
        Case 2
            colorName = "红色"
        Case 3
            colorName = "蓝色"
        Case 4
            colorName = "灰色"
        Case 5
            colorName = "黄色"
        Case Else
            colorName = "黑色"
    End Select
    If Me.cboSize.ListIndex <= 0 Then
        fs = 0
    Else
        fs = CSng(SFToDbl(Me.cboSize.Text, 12))
    End If
    off = CSng(SFToDbl(Me.txtOffset.Text, 8))
    If off < 0 Then off = 0
    lw = CSng(SFToDbl(Me.txtLineW.Text, 1.5))
    If lw <= 0.25 Then lw = 1.5
    Me.Hide
    SFCallout_Apply styleKey, Me.txtText.Text, dirKey, colorName, fs, off, lw
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
