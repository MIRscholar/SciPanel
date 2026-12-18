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
    EnsureItems Me.cboMode, Array("插入 Markdown 文本框", "选中文本框转富文本", "LaTeX 公式转图片", "文本框/标签转黑底白字")
    EnsureItems Me.cboColor, Array("black", "red", "blue", "green", "gray")
    SetIdx Me.cboMode, 0
    Me.cboColor.Text = "black"
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim modeIdx As Long
    Dim fontName As String, colorName As String
    Dim baseSize As Single, widthCm As Single
    Dim md As String, cnt As Long
    modeIdx = Me.cboMode.ListIndex
    If modeIdx < 0 Then modeIdx = 0
    fontName = Trim$(Me.txtFont.Text)
    If Len(fontName) = 0 Then fontName = "Arial"
    baseSize = CSng(SFToDbl(Me.txtSize.Text, 12))
    widthCm = CSng(SFToDbl(Me.txtWidth.Text, 12))
    colorName = Trim$(Me.cboColor.Text)
    If Len(colorName) = 0 Then colorName = "black"
    md = Me.txtMD.Text
    If modeIdx = 0 Or modeIdx = 2 Then
        If Len(Trim$(md)) = 0 Then
            SFErr "请输入要处理的内容或 LaTeX 公式。"
            Exit Sub
        End If
    End If
    Me.Hide
    Select Case modeIdx
        Case 0
            cnt = SFRich_InsertMarkdown(md, fontName, baseSize, widthCm)
        Case 1
            cnt = SFRich_ConvertSelection(fontName, baseSize)
        Case 2
            SFRich_InsertLatex Trim$(md), baseSize, colorName
        Case 3
            cnt = SFRich_BlackBackground
    End Select
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
