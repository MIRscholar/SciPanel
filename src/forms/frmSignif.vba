Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim styleKey As String, posKey As String, colorName As String
    Dim fs As Single, off As Single
    Select Case Me.cboStyle.ListIndex
        Case 1
            styleKey = "text"
        Case 2
            styleKey = "arrow"
        Case Else
            styleKey = "bracket"
    End Select
    If Me.cboPos.ListIndex = 1 Then posKey = "bottom" Else posKey = "top"
    Select Case Me.cboColor.ListIndex
        Case 1
            colorName = "白色"
        Case 2
            colorName = "红色"
        Case 3
            colorName = "蓝色"
        Case Else
            colorName = "黑色"
    End Select
    off = CSng(SFToDbl(Me.txtOff.Text, 8))
    If Me.cboSize.ListIndex = 0 Then
        fs = 0
    Else
        fs = CSng(SFToDbl(Me.cboSize.Text, 12))
    End If
    Me.Hide
    SFSignif_Apply Me.cboText.Text, styleKey, posKey, off, fs, colorName
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
