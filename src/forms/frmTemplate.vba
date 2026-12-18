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
    EnsureItems Me.cboLayout, Array("等分网格（自动列数）", "单行等宽排列", "单列等宽排列", "主图在左 + 右侧小图栏", "主图在上 + 下方小图行")
    EnsureItems Me.cboSeq, Array("A, B, C", "a, b, c", "1, 2, 3", "01, 02, 03")
    SetIdx Me.cboLayout, 0
    SetIdx Me.cboSeq, 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim layoutKey As String, seqType As String
    Dim gap As Single, pad As Single, widthCm As Single
    gap = CSng(SFToDbl(Me.txtGap.Text, 10))
    pad = CSng(SFToDbl(Me.txtPad.Text, 4))
    widthCm = CSng(SFToDbl(Me.txtWidth.Text, 0))
    If gap < 0 Then gap = 0
    If pad < 0 Then pad = 0
    If widthCm < 0 Then widthCm = 0
    Select Case Me.cboLayout.ListIndex
        Case 1: layoutKey = "row"
        Case 2: layoutKey = "col"
        Case 3: layoutKey = "mainRight"
        Case 4: layoutKey = "mainTop"
        Case Else: layoutKey = "grid"
    End Select
    Select Case Me.cboSeq.ListIndex
        Case 1: seqType = "lower"
        Case 2: seqType = "num"
        Case 3: seqType = "num2"
        Case Else: seqType = "upper"
    End Select
    Me.Hide
    If SFGrid_ApplyTemplate(layoutKey, gap, pad, widthCm, Me.chkLabels.Value, seqType, Me.chkGroup.Value) Then
        SFMsg "已按所选模板完成拼图排版。"
    End If
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
