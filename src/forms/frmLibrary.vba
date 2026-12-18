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

Private Sub LoadAssets(Optional ByVal selectIdx As Long = 1)
    Dim cnt As Long, i As Long
    Dim nm As String, cat As String, fn As String, dt As String
    Dim w As Long, h As Long
    On Error Resume Next
    Me.cboAsset.Clear
    On Error GoTo 0
    cnt = SFLib_Count()
    For i = 1 To cnt
        If SFLib_GetInfo(i, nm, cat, fn, w, h, dt) Then
            Me.cboAsset.AddItem nm & "  [" & cat & "]"
        End If
    Next i
    If Me.cboAsset.ListCount > 0 Then
        SetIdx Me.cboAsset, 0
        If selectIdx >= 1 And selectIdx <= Me.cboAsset.ListCount Then
            Me.cboAsset.ListIndex = selectIdx - 1
        End If
        RefreshInfo
    Else
        Me.lblInfo.Caption = "暂无素材。可先在幻灯片中选中图片/形状/组合，再点『收藏选中对象』。"
        Me.txtName.Text = ""
    End If
End Sub

Private Sub RefreshInfo()
    Dim idx As Long, nm As String, cat As String, fn As String, dt As String
    Dim w As Long, h As Long
    idx = Me.cboAsset.ListIndex + 1
    If idx < 1 Then Exit Sub
    If Not SFLib_GetInfo(idx, nm, cat, fn, w, h, dt) Then Exit Sub
    Me.lblInfo.Caption = "分类：" & cat & vbCrLf & "像素：" & CStr(w) & " × " & CStr(h) & "    收藏：" & dt
    Me.txtName.Text = nm
    Me.cboCat.Text = cat
End Sub

Private Sub UserForm_Initialize()
    SFInitForm Me
    EnsureItems Me.cboCat, Array("图标", "箭头", "标尺", "示意图", "其他")
    SetIdx Me.cboCat, 0
    LoadAssets
End Sub

Private Sub cboAsset_Change()
    On Error Resume Next
    RefreshInfo
End Sub

Private Sub btnSave_Click()
    On Error GoTo Eh
    Dim nm As String, cat As String, res As Long, n As Long
    If SFSelectionShapes() Is Nothing Then
        SFErr "请先在幻灯片中选中要收藏的图片、形状或组合。"
        Exit Sub
    End If
    nm = Trim$(Me.txtName.Text)
    cat = Trim$(Me.cboCat.Text)
    If Len(cat) = 0 Then cat = "其他"
    Me.Hide
    res = SFLib_AddSelection(nm, cat)
    Me.Show vbModal
    If res > 0 Then
        n = SFLib_Count()
        LoadAssets n
    End If
    Exit Sub
Eh:
    SFErr "收藏失败：" & Err.Description
End Sub

Private Sub btnInsert_Click()
    On Error GoTo Eh
    Dim idx As Long
    idx = Me.cboAsset.ListIndex + 1
    If idx < 1 Then
        SFErr "请先在列表中选中一个素材。"
        Exit Sub
    End If
    Me.Hide
    If SFLib_Insert(idx) Then
        SFMsg "已将素材插入当前幻灯片中央。"
    Else
        SFErr "插入素材失败：文件可能已被删除。"
    End If
    Exit Sub
Eh:
    SFErr "插入素材失败：" & Err.Description
    Me.Hide
End Sub

Private Sub btnDelete_Click()
    On Error GoTo Eh
    Dim idx As Long, nm As String, cat As String, fn As String, dt As String
    Dim w As Long, h As Long
    idx = Me.cboAsset.ListIndex + 1
    If idx < 1 Then
        SFErr "请先在列表中选中要删除的素材。"
        Exit Sub
    End If
    If Not SFLib_GetInfo(idx, nm, cat, fn, w, h, dt) Then Exit Sub
    If MsgBox("确定删除素材：" & nm & " ？" & vbCrLf & "（仅删除素材库副本，不影响幻灯片中的对象）", vbQuestion + vbYesNo, SF_TITLE) = vbNo Then Exit Sub
    SFLib_Delete idx
    LoadAssets
    Exit Sub
Eh:
    SFErr "删除失败：" & Err.Description
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub
