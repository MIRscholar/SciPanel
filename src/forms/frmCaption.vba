Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim posKey As String
    Dim fontName As String, colorName As String
    Dim fSize As Single, gap As Single
    Select Case Me.cboPos.ListIndex
        Case 1
            posKey = "above"
        Case 2
            posKey = "below_left"
        Case 3
            posKey = "above_left"
        Case Else
            posKey = "below"
    End Select
    fontName = Trim$(Me.cboFont.Text)
    If Len(fontName) = 0 Then fontName = "Arial"
    colorName = Trim$(Me.cboColor.Text)
    If Len(colorName) = 0 Then colorName = "黑色"
    fSize = CSng(SFToDbl(Me.cboSize.Text, 10))
    If fSize <= 0 Then fSize = 10
    gap = CSng(SFToDbl(Me.txtGap.Text, 4))
    Me.Hide
    SFCaption_Apply Me.txtCaption.Text, Trim$(Me.txtPrefix.Text), posKey, fontName, fSize, Me.chkBold.Value, gap, Me.chkGroup.Value, colorName
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
