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
    EnsureItems Me.cboRot, Array("不旋转", "顺时针 90°", "逆时针 90°", "旋转 180°", "自定义角度（用右侧输入）")
    SetIdx Me.cboRot, 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim angle As Single
    Dim flipH As Boolean, flipV As Boolean
    Dim doGray As Boolean, doInvert As Boolean, doAuto As Boolean, doWB As Boolean
    Select Case Me.cboRot.ListIndex
        Case 1
            angle = 90
        Case 2
            angle = -90
        Case 3
            angle = 180
        Case 4
            angle = CSng(SFToDbl(Me.txtAngle.Text, 0))
        Case Else
            angle = 0
    End Select
    flipH = Me.chkFlipH.Value
    flipV = Me.chkFlipV.Value
    doGray = Me.chkGray.Value
    doInvert = Me.chkInvert.Value
    doAuto = Me.chkAuto.Value
    doWB = Me.chkWb.Value
    If Abs(angle) < 0.001 And Not flipH And Not flipV And Not doGray And Not doInvert And Not doAuto And Not doWB Then
        SFMsg "请至少选择一项变换后再确定。"
        Exit Sub
    End If
    Me.Hide
    SFImgBatch_Apply angle, flipH, flipV, doGray, doInvert, doAuto, doWB
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
