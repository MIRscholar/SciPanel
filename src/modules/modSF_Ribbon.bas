Option Explicit

' ============================================================
'  SciPanel - 功能区回调（onAction 入口）
' ============================================================

Private Function SFRib_HasPicAndROI() As Boolean
    Dim sr As ShapeRange, i As Long, nPic As Long, nRoi As Long
    Set sr = SFSelectionShapes()
    If sr Is Nothing Then Exit Function
    For i = 1 To sr.Count
        If SFIsPicture(sr(i)) Then
            nPic = nPic + 1
        ElseIf Not SFIsLine(sr(i)) Then
            nRoi = nRoi + 1
        End If
    Next i
    SFRib_HasPicAndROI = (nPic = 1 And nRoi >= 1)
End Function

Public Sub SF_OnGrid(control As IRibbonControl)
    On Error GoTo Eh
    If SFSelectedFigures(True).Count < 2 Then
        SFMsg "请先按住 Ctrl 多选至少 2 个图片、组合或形状，再执行『一键组图』。"
        Exit Sub
    End If
    frmGrid.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnLabel(control As IRibbonControl)
    On Error GoTo Eh
    If SFTargetFigures(True).Count = 0 Then
        SFMsg "未找到图片、组合或形状。请选中要处理的对象，或切换到包含图片/形状的幻灯片。"
        Exit Sub
    End If
    frmLabel.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCaption(control As IRibbonControl)
    On Error GoTo Eh
    If SFTargetFigures(True).Count = 0 Then
        SFMsg "未找到图片、组合或形状。请选中要处理的对象，或切换到包含图片/形状的幻灯片。"
        Exit Sub
    End If
    frmCaption.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAdjust(control As IRibbonControl)
    On Error GoTo Eh
    If SFTargetPictures(True).Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    frmAdjust.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnBrightUp(control As IRibbonControl)
    On Error GoTo Eh
    SFAdjust_Quick "b+"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnBrightDown(control As IRibbonControl)
    On Error GoTo Eh
    SFAdjust_Quick "b-"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnContrastUp(control As IRibbonControl)
    On Error GoTo Eh
    SFAdjust_Quick "c+"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnContrastDown(control As IRibbonControl)
    On Error GoTo Eh
    SFAdjust_Quick "c-"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAdjustReset(control As IRibbonControl)
    On Error GoTo Eh
    SFAdjust_Reset
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnResetPicture(control As IRibbonControl)
    On Error GoTo Eh
    SFAdjust_ResetPicture
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnInset(control As IRibbonControl)
    On Error GoTo Eh
    Dim p As Shape, r As Shape
    If Not SFInset_ResolveSelection(p, r) Then
        SFMsg "请先选中 1 张要放大的图片，再执行『制作放大图』。" & vbCrLf & _
              "打开后可直接在预览图中拖动鼠标框选要放大的区域。"
        Exit Sub
    End If
    On Error Resume Next
    Unload frmInset
    On Error GoTo Eh
    frmInset.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnScale(control As IRibbonControl)
    On Error GoTo Eh
    If SFSelectedFigures(True).Count = 0 Then
        SFMsg "请先选中要添加标尺的图片、组合或形状（可多选）。"
        Exit Sub
    End If
    frmScaleBar.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCropCopy(control As IRibbonControl)
    On Error GoTo Eh
    SFCrop_Copy
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCropPaste(control As IRibbonControl)
    On Error GoTo Eh
    SFCrop_Paste
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyFormat(control As IRibbonControl)
    On Error GoTo Eh
    SFCrop_CopyFormat
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteFormat(control As IRibbonControl)
    On Error GoTo Eh
    SFCrop_PasteFormat
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCropAspect(control As IRibbonControl)
    On Error GoTo Eh
    If SFTargetPictures(True).Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    frmCropAspect.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnExport(control As IRibbonControl)
    On Error GoTo Eh
    frmExport.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAlignLeft(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Align "left"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAlignCenterH(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Align "centerH"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAlignRight(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Align "right"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAlignTop(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Align "top"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAlignCenterV(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Align "centerV"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAlignBottom(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Align "bottom"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnDistributeH(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Distribute True
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnDistributeV(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Distribute False
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCenterSlide(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_CenterSlide
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSameWidth(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_SameSize "width"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSameHeight(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_SameSize "height"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSameSize(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_SameSize "size"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnRow(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Row True
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCol(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Row False
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnGroup(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Group
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnUngroup(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_Ungroup
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnBringFront(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_ZOrder True
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSendBack(control As IRibbonControl)
    On Error GoTo Eh
    SFArrange_ZOrder False
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCleanLabels(control As IRibbonControl)
    On Error GoTo Eh
    SFClean_RemoveKind "PanelLabel", "面板标签"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCleanScale(control As IRibbonControl)
    On Error GoTo Eh
    SFClean_RemoveKind "ScaleBar", "图片标尺"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCleanInset(control As IRibbonControl)
    On Error GoTo Eh
    SFClean_Inset
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnHelp(control As IRibbonControl)
    On Error GoTo Eh
    frmHelp.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

' ---------------- 新增：插入 / 原图 / 导出 ----------------
Public Sub SF_OnInsertBatch(control As IRibbonControl)
    On Error GoTo Eh
    frmInsert.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnOpenOriginal(control As IRibbonControl)
    On Error GoTo Eh
    SFInsert_OpenOriginal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyBig(control As IRibbonControl)
    On Error GoTo Eh
    SFExport_CopyBigImage 300
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnExportOriginal(control As IRibbonControl)
    On Error GoTo Eh
    Dim baseDir As String, cnt As Long
    If SFSelectedPictures(True).Count = 0 Then
        SFMsg "请先选中要导出原图的图片（可多选）。"
        Exit Sub
    End If
    baseDir = SFExport_DefaultFolder()
    cnt = SFExport_Run("original", 96, "PNG", baseDir & "\原图", "SciPanel原图", False)
    If cnt > 0 Then SFExport_RememberFolder baseDir
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnExportSelectionPDF(control As IRibbonControl)
    On Error GoTo Eh
    Dim baseDir As String, cnt As Long
    If SFSelectionShapes() Is Nothing Then
        SFMsg "请先选中要导出 PDF 的对象（图片、形状、组合或标注）。"
        Exit Sub
    End If
    baseDir = SFExport_DefaultFolder()
    cnt = SFExport_Run("selection", 300, "PDF", baseDir, "SciPanel", True, 4, 0)
    If cnt > 0 Then SFExport_RememberFolder baseDir
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnExportTransparent(control As IRibbonControl)
    On Error GoTo Eh
    Dim baseDir As String, cnt As Long
    If SFSelectionShapes() Is Nothing Then
        SFMsg "请先选中要以透明背景导出的对象（图片、形状、组合或标注）。"
        Exit Sub
    End If
    baseDir = SFExport_DefaultFolder()
    cnt = SFExport_Run("transparent", 300, "PNG", baseDir, "SciPanel", True, 4, 0)
    If cnt > 0 Then SFExport_RememberFolder baseDir
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnImgBatch(control As IRibbonControl)
    On Error GoTo Eh
    If SFTargetPictures(True).Count = 0 Then
        SFMsg "未找到图片。请选中图片，或切换到包含图片的幻灯片。"
        Exit Sub
    End If
    frmImgBatch.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCallout(control As IRibbonControl)
    On Error GoTo Eh
    If SFSelectionShapes() Is Nothing Then
        SFMsg "请先选中要标注或指向的对象（图片、形状、文本框或组合）。"
        Exit Sub
    End If
    frmCallout.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnLegend(control As IRibbonControl)
    On Error GoTo Eh
    frmLegend.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

' ---------------- 新增：标签 / 图号更新与清理 ----------------
Public Sub SF_OnUpdateLabel(control As IRibbonControl)
    On Error GoTo Eh
    SFLabel_Update
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnRenumberFigure(control As IRibbonControl)
    On Error GoTo Eh
    SFCaption_Renumber
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCleanCaption(control As IRibbonControl)
    On Error GoTo Eh
    SFClean_RemoveKind "Caption", "图注/标题"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCleanSignif(control As IRibbonControl)
    On Error GoTo Eh
    SFClean_RemoveKind "Signif", "显著性标注"
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

' ---------------- 新增：位置/格式剪贴板 ----------------
Public Sub SF_OnCopyPos(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyPosition
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPastePos(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PastePosition
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSwapPos(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_SwapPosition
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyRelPos(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyRelPosition
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteRelPos(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PasteRelPosition
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyWidth(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyWidth
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteWidth(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PasteWidth
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyHeight(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyHeight
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteHeight(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PasteHeight
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyShapeFmt(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyShapeFmt
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteShapeFmt(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PasteShapeFmt
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyTextFmt(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyTextFmt
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteTextFmt(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PasteTextFmt
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnCopyGroupFmt(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_CopyGroupFmt
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPasteGroupFmt(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_PasteGroupFmt
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSelectAllText(control As IRibbonControl)
    On Error GoTo Eh
    SFSelect_AllText
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSelectAllPics(control As IRibbonControl)
    On Error GoTo Eh
    SFSelect_AllPictures
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnScaleTogether(control As IRibbonControl)
    On Error GoTo Eh
    SFClip_ScaleAsk
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

' ---------------- 新增：伪彩 / 通道合并 / 显著性 / 样式方案 / 质检 ----------------
Public Sub SF_OnPseudo(control As IRibbonControl)
    On Error GoTo Eh
    If SFSelectedPictures(True).Count = 0 Then
        SFMsg "请先选中要处理的图片（可多选），再执行伪彩。"
        Exit Sub
    End If
    frmPseudoColor.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnMerge(control As IRibbonControl)
    On Error GoTo Eh
    Dim n As Long
    n = SFSelectedPictures(True).Count
    If n < 2 Or n > 3 Then
        SFMsg "通道合并请按住 Ctrl 选中 2 张或 3 张图片（按阅读顺序对应通道 1/2/3）。"
        Exit Sub
    End If
    frmMerge.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnSignif(control As IRibbonControl)
    On Error GoTo Eh
    If SFSelectionShapes() Is Nothing Then
        SFMsg "请先选中要添加显著性标注的对象（图片/文本框/组合等）。"
        Exit Sub
    End If
    frmSignif.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnPreset(control As IRibbonControl)
    On Error GoTo Eh
    frmPreset.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnQA(control As IRibbonControl)
    On Error GoTo Eh
    frmQA.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

' ---------------- 新增（第3批）：Markdown / 素材库 / 模板 / 配色 / 关于 ----------------
Public Sub SF_OnMarkdown(control As IRibbonControl)
    On Error GoTo Eh
    frmMarkdown.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnLibrary(control As IRibbonControl)
    On Error GoTo Eh
    frmLibrary.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnTemplate(control As IRibbonControl)
    On Error GoTo Eh
    If SFSelectedFigures(True).Count < 2 Then
        SFMsg "请先按住 Ctrl 多选至少 2 个图片、组合或形状，再使用『拼图模板』。"
        Exit Sub
    End If
    frmTemplate.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnColorTools(control As IRibbonControl)
    On Error GoTo Eh
    frmColorTools.Show vbModal
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub

Public Sub SF_OnAbout(control As IRibbonControl)
    On Error GoTo Eh
    Dim s As String
    s = SF_TITLE & "  v" & SF_VERSION & "（第 1–3 批 + P0）" & vbCrLf & _
        "PowerPoint 科研组图插件 · 本地 VBA，无需联网" & vbCrLf & vbCrLf & _
        "【组图与标注】" & vbCrLf & _
        "· 一键组图、拼图模板（网格/单行/单列/主图在左/主图在上）" & vbCrLf & _
        "· 面板标签、图注/标题自动编号、显著性标注" & vbCrLf & _
        "· 箭头 / 圆角标注框（可组合、自动指向选区）、图例生成（形状/期刊配色/通道）" & vbCrLf & _
        "· 制作放大图（ROI）、图片标尺、统一裁剪比例" & vbCrLf & _
        "· 科研配色（Nature/Science/Cell/Lancet/色盲安全/灰度）、色盲模拟" & vbCrLf & _
        "· Markdown 富文本、LaTeX 公式转透明 PNG、文本框/标签黑底白字" & vbCrLf & vbCrLf & _
        "【图像处理】" & vbCrLf & _
        "· 批量调色（亮度/对比度）、批量变换（旋转/翻转/灰度/反相/自动对比度/白平衡）" & vbCrLf & _
        "· 伪彩 LUT（13 种）、多通道合并（DAPI/GFP/RFP/mCherry/CFP/YFP/Cy5 预设）" & vbCrLf & _
        "· 伪彩/合并/色盲模拟/选区导出支持进度提示，可按 Esc 取消并清理临时文件" & vbCrLf & vbCrLf & _
        "【素材与效率】" & vbCrLf & _
        "· 本地素材库、批量插入图片、打开原图" & vbCrLf & _
        "· 高清导出：期刊尺寸预设（宽度 mm + DPI，可编辑）、选区透明背景 PNG、选中对象矢量 PDF" & vbCrLf & _
        "· 样式方案、图版质检报告、位置/尺寸/格式剪贴板、图文同缩、快捷排列与组合" & vbCrLf & vbCrLf & _
        "【快捷键与操作提示】" & vbCrLf & _
        "· 多选对象：按住 Ctrl 依次点击；全选图片/文字可用功能区按钮" & vbCrLf & _
        "· KeyTips：按 Alt 显示功能区按键提示，按 Z 进入 SciPanel 选项卡，" & vbCrLf & _
        "  再按按钮对应字母；常用：G=一键组图，M=Markdown/公式，S=素材库，T=拼图模板，F=科研配色，E=高清导出，H=使用说明，B=关于" & vbCrLf & _
        "· 多数功能支持 Ctrl+Z 撤销；图像处理类（伪彩/合并/色盲模拟/批量变换）建议先备份"
    SFMsg s
    Exit Sub
Eh:
    SFErr "操作失败：" & Err.Description
End Sub
