Option Explicit

Private mLoading As Boolean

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

Private Sub LoadPresetList(Optional ByVal selectName As String = "")
    Dim names As String, arr() As String, i As Long, found As Boolean
    mLoading = True
    Me.cboPreset.Clear
    names = SFExpPreset_Names()
    If Len(names) > 0 Then
        arr = Split(names, vbLf)
        For i = LBound(arr) To UBound(arr)
            If Len(Trim$(arr(i))) > 0 Then Me.cboPreset.AddItem Trim$(arr(i))
        Next i
    End If
    If Len(selectName) > 0 Then
        For i = 0 To Me.cboPreset.ListCount - 1
            If Me.cboPreset.List(i) = selectName Then
                Me.cboPreset.ListIndex = i
                found = True
                Exit For
            End If
        Next i
    End If
    If Not found Then
        If Me.cboPreset.ListCount > 0 Then Me.cboPreset.ListIndex = 0
    End If
    mLoading = False
End Sub

Private Sub UserForm_Initialize()
    SFInitForm Me
    EnsureItems Me.cboScope, Array("当前幻灯片", "所有幻灯片", "选中对象（图片/组合，可多选）", "导出原图（选中图片，原始像素）", "选区拼图（紧凑裁剪，白底）", "选区拼图（透明背景 PNG）")
    EnsureItems Me.cboDpi, Array("150", "300", "600", "1200")
    EnsureItems Me.cboFmt, Array("PNG", "JPEG", "TIFF", "PDF")
    SetIdx Me.cboScope, 0
    SetIdx Me.cboDpi, 1
    SetIdx Me.cboFmt, 0
    On Error Resume Next
    Me.txtFolder.Text = SFExport_DefaultFolder()
    On Error GoTo 0
    Me.txtWidthMm.Text = "0"
    LoadPresetList
    If Me.cboPreset.ListCount > 0 Then
        mLoading = True
        Me.cboPreset.ListIndex = 0
        mLoading = False
    End If
End Sub

Private Sub cboPreset_Change()
    Dim w As Double, d As Long
    If mLoading Then Exit Sub
    If Me.cboPreset.ListIndex < 0 Then Exit Sub
    If SFExpPreset_Get(Me.cboPreset.Text, w, d) Then
        mLoading = True
        Me.txtWidthMm.Text = SFNumStr(w)
        If d > 0 Then
            Me.cboDpi.ListIndex = -1
            Me.cboDpi.Text = CStr(d)
        End If
        mLoading = False
    End If
End Sub

Private Sub btnSavePreset_Click()
    On Error GoTo Eh
    Dim nm As String, w As Double, d As Long
    nm = Trim$(Me.txtPresetName.Text)
    If Len(nm) = 0 Then
        SFErr "请输入预设名称。"
        Exit Sub
    End If
    If SFExpPreset_IsBuiltin(nm) Then
        SFErr "不能覆盖内置预设，请换一个名称。"
        Exit Sub
    End If
    w = SFToDbl(Me.txtWidthMm.Text, 0)
    If w < 0 Then w = 0
    d = CLng(SFToDbl(Me.cboDpi.Text, 300))
    If d < 36 Then d = 300
    If SFExpPreset_Save(nm, w, d) Then
        LoadPresetList nm
        SFMsg "已保存导出预设：" & nm & vbCrLf & "宽度 " & SFNumStr(w) & " mm · " & CStr(d) & " DPI"
    Else
        SFErr "保存导出预设失败。"
    End If
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Private Sub btnDelPreset_Click()
    On Error GoTo Eh
    Dim nm As String
    If Me.cboPreset.ListIndex < 0 Then
        SFErr "请先在列表中选择要删除的自定义预设。"
        Exit Sub
    End If
    nm = Me.cboPreset.Text
    If SFExpPreset_IsBuiltin(nm) Then
        SFMsg "内置预设不可删除。"
        Exit Sub
    End If
    If SFExpPreset_Delete(nm) Then
        LoadPresetList
        If Me.cboPreset.ListCount > 0 Then
            mLoading = True
            Me.cboPreset.ListIndex = 0
            mLoading = False
            Me.txtWidthMm.Text = "0"
        End If
        SFMsg "已删除导出预设：" & nm
    Else
        SFErr "删除导出预设失败。"
    End If
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnBrowse_Click()
    On Error GoTo Eh
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        .Title = "选择输出文件夹"
        .AllowMultiSelect = False
        If Len(Trim$(Me.txtFolder.Text)) > 0 Then .InitialFileName = Trim$(Me.txtFolder.Text)
        If .Show = -1 Then
            Me.txtFolder.Text = .SelectedItems(1)
        End If
    End With
    Exit Sub
Eh:
    SFErr "选择文件夹失败：" & Err.Description
End Sub

Private Sub btnOk_Click()
    On Error GoTo Eh
    Dim scopeKey As String, fmt As String
    Dim dpi As Long, marginPt As Single, widthMm As Single
    Dim cnt As Long
    Select Case Me.cboScope.ListIndex
        Case 1
            scopeKey = "all"
        Case 2
            scopeKey = "selection"
        Case 3
            scopeKey = "original"
        Case 4
            scopeKey = "tight"
        Case 5
            scopeKey = "transparent"
        Case Else
            scopeKey = "current"
    End Select
    dpi = CLng(SFToDbl(Me.cboDpi.Text, 300))
    fmt = UCase$(Trim$(Me.cboFmt.Text))
    If Len(fmt) = 0 Then fmt = "PNG"
    marginPt = CSng(SFToDbl(Me.txtMargin.Text, 4))
    If marginPt < 0 Then marginPt = 0
    widthMm = CSng(SFToDbl(Me.txtWidthMm.Text, 0))
    If widthMm < 0 Then widthMm = 0
    If scopeKey = "transparent" And fmt <> "PNG" Then
        SFErr "透明背景导出仅支持 PNG 格式，请将格式改为 PNG。"
        Exit Sub
    End If
    If scopeKey = "tight" And fmt = "PDF" Then
        SFErr "选区拼图（紧凑裁剪）仅支持 PNG/JPEG；导出选中对象 PDF 请将范围改为『选中对象』。"
        Exit Sub
    End If
    Me.Hide
    cnt = SFExport_Run(scopeKey, dpi, fmt, Me.txtFolder.Text, Me.txtPrefix.Text, Me.chkOpen.Value, marginPt, widthMm)
    If cnt > 0 Then SFExport_RememberFolder Me.txtFolder.Text
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
    Me.Hide
End Sub
