Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim b As Double, c As Double, cnt As Long
    b = SFToDbl(Me.txtBright.Text, 0)
    c = SFToDbl(Me.txtContrast.Text, 0)
    Me.Hide
    cnt = SFAdjust_Apply(b, c, Me.chkAbsolute.Value)
    If cnt > 0 Then
        SFMsg "已调整 " & CStr(cnt) & " 张图片（亮度 " & SFNumStr(b) & "%，对比度 " & SFNumStr(c) & "%）。"
    End If
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
