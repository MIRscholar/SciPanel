Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    SFProg_CancelBtn
    On Error Resume Next
    Me.lblStatus.Caption = "正在取消…"
    On Error GoTo 0
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        SFProg_CancelBtn
        Cancel = True
    End If
End Sub
