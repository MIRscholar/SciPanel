Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim cols As Long, gap As Single, gapY As Single, pad As Single
    Dim widthCm As Single
    Dim seqType As String
    cols = CLng(SFToDbl(Me.txtCols.Text, 2))
    If cols < 0 Then cols = 0
    gap = CSng(SFToDbl(Me.txtGap.Text, 8))
    gapY = CSng(SFToDbl(Me.txtGapY.Text, SFToDbl(Me.txtGap.Text, 8)))
    If gapY < 0 Then gapY = gap
    pad = CSng(SFToDbl(Me.txtPad.Text, 4))
    widthCm = CSng(SFToDbl(Me.txtWidth.Text, 0))
    If widthCm < 0 Then widthCm = 0
    Select Case Me.cboSeq.ListIndex
        Case 1
            seqType = "lower"
        Case 2
            seqType = "num"
        Case Else
            seqType = "upper"
    End Select
    Me.Hide
    SFGrid_Apply cols, gap, pad, Me.chkAuto.Value, Me.chkLabels.Value, seqType, Me.chkGroup.Value, gapY, widthCm
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
