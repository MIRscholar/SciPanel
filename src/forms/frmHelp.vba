Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
    On Error Resume Next
    Me.txtHelp.Text = SFHelp_Text()
    Me.txtHelp.SelStart = 0
    On Error GoTo 0
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub
