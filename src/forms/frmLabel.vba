Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim seqType As String, posKey As String, styleKey As String
    Dim startIdx As Long
    Dim fontName As String
    Dim fSize As Single, off As Single
    Select Case Me.cboSeq.ListIndex
        Case 1
            seqType = "lower"
        Case 2
            seqType = "num"
        Case 3
            seqType = "num2"
        Case Else
            seqType = "upper"
    End Select
    startIdx = CLng(SFToDbl(Me.txtStart.Text, 1))
    If startIdx < 1 Then startIdx = 1
    Select Case Me.cboPos.ListIndex
        Case 1
            posKey = "inTL"
        Case 2
            posKey = "inTR"
        Case 3
            posKey = "inBL"
        Case Else
            posKey = "outTL"
    End Select
    Select Case Me.cboStyle.ListIndex
        Case 1
            styleKey = "plainWhite"
        Case 2
            styleKey = "badgeWhite"
        Case 3
            styleKey = "badgeBlack"
        Case Else
            styleKey = "plainBlack"
    End Select
    fontName = Trim$(Me.cboFont.Text)
    If Len(fontName) = 0 Then fontName = "Arial"
    If Trim$(Me.cboSize.Text) = "" Or Trim$(Me.cboSize.Text) = "自动" Then
        fSize = 0
    Else
        fSize = CSng(SFToDbl(Me.cboSize.Text, 0))
        If fSize <= 0 Then fSize = 0
    End If
    off = CSng(SFToDbl(Me.txtOffset.Text, 2))
    Me.Hide
    SFLabel_Apply seqType, startIdx, Trim$(Me.txtPrefix.Text), posKey, styleKey, fontName, fSize, off
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
