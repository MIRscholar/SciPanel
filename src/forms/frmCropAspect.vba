Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim t As String, p As Long
    Dim rw As Double, rh As Double
    Dim anchor As String
    t = Trim$(Me.cboRatio.Text)
    t = Replace(t, "：", ":")
    t = Replace(t, "×", ":")
    t = Replace(t, "x", ":")
    t = Replace(t, "X", ":")
    t = Replace(t, "/", ":")
    p = InStr(t, ":")
    If p > 0 Then
        rw = SFToDbl(Left$(t, p - 1), 0)
        rh = SFToDbl(Mid$(t, p + 1), 0)
    Else
        rw = SFToDbl(t, 0)
        rh = 1
    End If
    If rw <= 0 Or rh <= 0 Then
        SFErr "请输入有效的宽高比，例如 1:1、4:3、16:9。"
        Exit Sub
    End If
    Select Case Me.cboAnchor.ListIndex
        Case 1
            anchor = "top"
        Case 2
            anchor = "bottom"
        Case 3
            anchor = "left"
        Case 4
            anchor = "right"
        Case Else
            anchor = "center"
    End Select
    Me.Hide
    SFCrop_ApplyRatio rw, rh, anchor
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
