Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim cols As Long, gap As Single, mg As Single
    cols = CLng(SFToDbl(Me.txtCols.Text, 0))
    If cols < 0 Then cols = 0
    gap = CSng(SFToDbl(Me.txtGap.Text, 8))
    If gap < 0 Then gap = 0
    mg = CSng(SFToDbl(Me.txtMargin.Text, 24))
    If mg < 0 Then mg = 0
    Me.Hide
    SFInsert_Batch cols, gap, mg
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
