Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
    ' 如果同时选中了参考线条，默认切换到“按参考线条校准”
    On Error Resume Next
    If Not SFSelectedLine() Is Nothing And SFSelectedPictures(True).Count = 1 Then
        Me.cboMode.ListIndex = 1
    End If
    On Error GoTo 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim useLine As Boolean
    Dim refLen As Double, barLen As Double
    Dim unitName As String, posKey As String, colorName As String
    Dim thick As Single, fSize As Single
    useLine = (Me.cboMode.ListIndex = 1)
    refLen = SFToDbl(Me.txtRefLen.Text, 0)
    barLen = SFToDbl(Me.txtBarLen.Text, 0)
    If refLen <= 0 Or barLen <= 0 Then
        SFErr "参考长度和标尺长度必须大于 0。"
        Exit Sub
    End If
    unitName = Trim$(Me.cboUnit.Text)
    If Len(unitName) = 0 Then unitName = "μm"
    Select Case Me.cboPos.ListIndex
        Case 1
            posKey = "lb"
        Case 2
            posKey = "rt"
        Case 3
            posKey = "lt"
        Case Else
            posKey = "rb"
    End Select
    If Me.cboColor.ListIndex = 1 Then
        colorName = "黑色"
    Else
        colorName = "白色"
    End If
    thick = CSng(SFToDbl(Me.txtThick.Text, 3))
    If thick <= 0 Then thick = 3
    If Trim$(Me.cboFontSize.Text) = "自动" Or Trim$(Me.cboFontSize.Text) = "" Then
        fSize = 0
    Else
        fSize = CSng(SFToDbl(Me.cboFontSize.Text, 0))
    End If
    Me.Hide
    SFScale_Apply useLine, refLen, barLen, unitName, posKey, colorName, thick, fSize, Me.chkText.Value, Me.chkTicks.Value, Me.chkBack.Value
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
