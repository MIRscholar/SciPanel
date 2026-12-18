Option Explicit

' ============================================================
'  SciPanel - 组图样式方案（预设保存 / 套用）
'  预设保存在 %APPDATA%\Microsoft\AddIns\SciFig_presets.txt
'  每行格式：名称|列数|列间距|行间距|外边距|序列|标签样式|标签字号|标签位置|标签边距|图注字体|图注字号|图注加粗
' ============================================================

Public Function SFPreset_File() As String
    Dim d As String
    d = Environ$("APPDATA") & "\Microsoft\AddIns"
    If Not SFEnsureFolder(d) Then d = Environ$("TEMP")
    SFPreset_File = d & "\SciFig_presets.txt"
End Function

Public Function SFPreset_Names() As String
    Dim path As String, f As Integer, ln As String, res As String
    Dim a0() As String
    path = SFPreset_File()
    If Len(Dir$(path, vbNormal)) = 0 Then Exit Function
    On Error GoTo Eh
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        If Len(Trim$(ln)) > 0 Then
            If InStr(ln, "|") > 0 Then
                If Len(res) > 0 Then res = res & vbLf
                a0 = Split(ln, "|")
                res = res & a0(0)
            End If
        End If
    Loop
    Close #f
    SFPreset_Names = res
    Exit Function
Eh:
    On Error Resume Next
    Close #f
End Function

Public Function SFPreset_Save(ByVal nm As String, ByVal cols As Long, ByVal gap As Single, ByVal gapY As Single, ByVal pad As Single, ByVal seqType As String, ByVal labelStyle As String, ByVal labelSize As Single, ByVal labelPos As String, ByVal labelOff As Single, ByVal capFont As String, ByVal capSize As Single, ByVal capBold As Boolean) As Boolean
    Dim path As String, f As Integer, ln As String, res As String, found As Boolean
    Dim lineNew As String
    Dim arr() As String
    nm = Trim$(nm)
    If Len(nm) = 0 Then
        SFErr "请输入方案名称。"
        Exit Function
    End If
    nm = Replace(nm, "|", "_")
    If Len(seqType) = 0 Then seqType = "upper"
    If Len(labelStyle) = 0 Then labelStyle = "badgeWhite"
    If Len(labelPos) = 0 Then labelPos = "outTL"
    If Len(capFont) = 0 Then capFont = "Arial"
    If cols < 0 Then cols = 0
    If gap < 0 Then gap = 0
    If gapY < 0 Then gapY = 0
    If pad < 0 Then pad = 0
    If labelOff < 0 Then labelOff = 0
    If labelSize < 0 Then labelSize = 0
    If capSize <= 0 Then capSize = 10
    lineNew = nm & "|" & CStr(cols) & "|" & CStr(gap) & "|" & CStr(gapY) & "|" & CStr(pad) & "|" & seqType & "|" & labelStyle & "|" & CStr(labelSize) & "|" & labelPos & "|" & CStr(labelOff) & "|" & capFont & "|" & CStr(capSize) & "|" & IIf(capBold, "1", "0")
    path = SFPreset_File()
    On Error GoTo Eh
    If Len(Dir$(path, vbNormal)) > 0 Then
        f = FreeFile
        Open path For Input As #f
        Do While Not EOF(f)
            Line Input #f, ln
            If Len(Trim$(ln)) > 0 And InStr(ln, "|") > 0 Then
                arr = Split(ln, "|")
                If arr(0) = nm Then
                    ln = lineNew
                    found = True
                End If
                If Len(res) > 0 Then res = res & vbCrLf
                res = res & ln
            End If
        Loop
        Close #f
    End If
    If Not found Then
        If Len(res) > 0 Then res = res & vbCrLf
        res = res & lineNew
    End If
    f = FreeFile
    Open path For Output As #f
    Print #f, res;
    Close #f
    SFPreset_Save = True
    Exit Function
Eh:
    On Error Resume Next
    Close #f
    SFPreset_Save = False
End Function

Public Function SFPreset_Load(ByVal nm As String, ByRef cols As Long, ByRef gap As Single, ByRef gapY As Single, ByRef pad As Single, ByRef seqType As String, ByRef labelStyle As String, ByRef labelSize As Single, ByRef labelPos As String, ByRef labelOff As Single, ByRef capFont As String, ByRef capSize As Single, ByRef capBold As Boolean) As Boolean
    Dim path As String, f As Integer, ln As String
    Dim arr() As String
    path = SFPreset_File()
    If Len(Dir$(path, vbNormal)) = 0 Then Exit Function
    On Error GoTo Eh
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        If Len(Trim$(ln)) > 0 And InStr(ln, "|") > 0 Then
            arr = Split(ln, "|")
            If UBound(arr) >= 12 Then
                If arr(0) = Trim$(nm) Then
                    cols = CLng(SFToDbl(arr(1), 0))
                    gap = CSng(SFToDbl(arr(2), 8))
                    gapY = CSng(SFToDbl(arr(3), 8))
                    pad = CSng(SFToDbl(arr(4), 4))
                    seqType = arr(5)
                    labelStyle = arr(6)
                    labelSize = CSng(SFToDbl(arr(7), 0))
                    labelPos = arr(8)
                    labelOff = CSng(SFToDbl(arr(9), 4))
                    capFont = arr(10)
                    capSize = CSng(SFToDbl(arr(11), 10))
                    capBold = (arr(12) = "1")
                    Close #f
                    SFPreset_Load = True
                    Exit Function
                End If
            End If
        End If
    Loop
    Close #f
    Exit Function
Eh:
    On Error Resume Next
    Close #f
End Function

Private Sub SFPreset_StyleCaption(ByVal shapes As Object, ByVal fontName As String, ByVal fontSize As Single, ByVal bold As Boolean, ByRef cnt As Long)
    Dim i As Long, sh As Shape
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        If SFGetTag(sh, SF_KIND) = "Caption" Then
            On Error Resume Next
            With sh.TextFrame2.TextRange.Font
                .Name = fontName
                .Size = fontSize
                If bold Then .Bold = msoTrue Else .Bold = msoFalse
            End With
            If Err.Number = 0 Then cnt = cnt + 1
            Err.Clear
            On Error GoTo 0
        End If
        If sh.Type = msoGroup Then SFPreset_StyleCaption sh.GroupItems, fontName, fontSize, bold, cnt
    Next i
End Sub

Public Function SFPreset_Apply(ByVal nm As String, ByVal scopeAll As Boolean) As Long
    Dim cols As Long, gap As Single, gapY As Single, pad As Single
    Dim seqType As String, labelStyle As String, labelPos As String, capFont As String
    Dim labelSize As Single, labelOff As Single, capSize As Single, capBold As Boolean
    Dim p As Presentation, s As Slide
    Dim pics As Collection, pic As Shape, i As Long
    Dim sheets As Long, npics As Long, cntCap As Long
    Dim activeIdx As Long

    If Not SFPreset_Load(nm, cols, gap, gapY, pad, seqType, labelStyle, labelSize, labelPos, labelOff, capFont, capSize, capBold) Then
        SFMsg "未找到样式方案：" & nm
        Exit Function
    End If
    Set p = Application.ActivePresentation
    On Error Resume Next
    activeIdx = SFActiveSlide().SlideIndex
    On Error GoTo 0
    On Error Resume Next
    On Error GoTo 0
    For Each s In p.Slides
        If scopeAll Or s.SlideIndex = activeIdx Then
            Set pics = New Collection
            For i = 1 To s.Shapes.Count
                If SFIsPicture(s.Shapes(i)) Then pics.Add s.Shapes(i)
            Next i
            If pics.Count > 0 Then
                If pics.Count >= 2 Then
                    SFGrid_ApplyPics pics, cols, gap, gapY, pad, True, 0, False, seqType, False
                End If
                ' 清除本页顶层旧面板标签后重加
                For i = s.Shapes.Count To 1 Step -1
                    If SFGetTag(s.Shapes(i), SF_KIND) = "PanelLabel" Then s.Shapes(i).Delete
                Next i
                SFLabel_AddToPictures pics, seqType, 1, "", labelPos, labelStyle, "Arial", labelSize, labelOff, s
                SFPreset_StyleCaption s.Shapes, capFont, capSize, capBold, cntCap
                npics = npics + pics.Count
                sheets = sheets + 1
            End If
        End If
    Next s
    On Error Resume Next
    On Error GoTo 0
    SFMsg "已套用样式方案『" & nm & "』：" & vbCrLf & "更新 " & CStr(sheets) & " 页、" & CStr(npics) & " 张图片；统一标签样式并更新 " & CStr(cntCap) & " 条图注字体。"
    SFPreset_Apply = sheets
End Function
