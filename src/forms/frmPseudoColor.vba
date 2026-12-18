Option Explicit

Private Sub EnsureItems(ByVal cbo As Object, ByVal items As Variant)
    Dim i As Long
    If cbo.ListCount > 0 Then Exit Sub
    For i = LBound(items) To UBound(items)
        cbo.AddItem items(i)
    Next i
End Sub

Private Sub SetIdx(ByVal cbo As Object, ByVal idx As Long)
    If cbo.ListCount > idx Then cbo.ListIndex = idx
End Sub

Private Sub UserForm_Initialize()
    SFInitForm Me
    EnsureItems Me.cboLut, Array("Fire（火焰）", "Viridis（紫-绿-黄）", "Jet（蓝-青-黄-红）", "Rainbow（彩虹）", "CoolWarm（蓝-白-红）", "灰度", "反相灰度", "Plasma（等离子）", "Inferno（熔岩）", "Magma（岩浆）", "Cividis（色盲友好蓝黄）", "Turbo（高对比彩虹）", "Hot（黑-红-黄-白）")
    SetIdx Me.cboLut, 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim lutName As String
    Dim minPct As Double, maxPct As Double
    Select Case Me.cboLut.ListIndex
        Case 0
            lutName = "Fire"
        Case 1
            lutName = "Viridis"
        Case 2
            lutName = "Jet"
        Case 3
            lutName = "Rainbow"
        Case 4
            lutName = "CoolWarm"
        Case 5
            lutName = "Gray"
        Case 6
            lutName = "InvertGray"
        Case 7
            lutName = "Plasma"
        Case 8
            lutName = "Inferno"
        Case 9
            lutName = "Magma"
        Case 10
            lutName = "Cividis"
        Case 11
            lutName = "Turbo"
        Case 12
            lutName = "Hot"
        Case Else
            lutName = "Fire"
    End Select
    minPct = SFToDbl(Me.txtMin.Text, 0)
    maxPct = SFToDbl(Me.txtMax.Text, 100)
    If minPct < 0 Then minPct = 0
    If maxPct > 100 Then maxPct = 100
    If maxPct <= minPct Then
        SFErr "最大值必须大于最小值。"
        Exit Sub
    End If
    Me.Hide
    SFImg_PseudoColor lutName, Me.chkInvert.Value, minPct, maxPct
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
