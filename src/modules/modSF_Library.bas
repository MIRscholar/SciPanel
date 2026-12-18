Option Explicit

' ============================================================
'  SciPanel - 本地素材库（收藏选中对象为 300DPI PNG）
'  索引文件：%APPDATA%\Microsoft\AddIns\SciFig_Library\index.txt
'  每行：名称|分类|文件名|像素宽|像素高|收藏时间
' ============================================================

Public Function SFLib_Dir() As String
    SFLib_Dir = Environ$("APPDATA") & "\Microsoft\AddIns\SciFig_Library"
End Function

Private Function SFLib_IndexPath() As String
    SFLib_IndexPath = SFLib_Dir() & "\index.txt"
End Function

Private Function SFLib_ReadText(ByVal path As String) As String
    Dim st As Object, txt As String
    On Error GoTo Eh
    If Len(Dir$(path)) = 0 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    txt = st.ReadText
    st.Close
    SFLib_ReadText = txt
    Exit Function
Eh:
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open path For Input As #f
    txt = Input$(LOF(f), f)
    Close #f
    SFLib_ReadText = txt
End Function

Private Sub SFLib_WriteText(ByVal path As String, ByVal txt As String)
    Dim st As Object
    On Error GoTo Eh
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText txt
    st.SaveToFile path, 2
    st.Close
    Exit Sub
Eh:
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open path For Output As #f
    Print #f, txt;
    Close #f
End Sub

Private Function SFLib_GetLine(ByVal idx As Long) As String
    Dim txt As String, lines() As String, i As Long, cnt As Long, ln As String
    txt = Replace(SFLib_ReadText(SFLib_IndexPath()), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) = 0 Then Exit Function
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Replace(lines(i), vbCr, "")
        ln = Trim$(ln)
        If Len(ln) > 0 Then
            cnt = cnt + 1
            If cnt = idx Then
                SFLib_GetLine = ln
                Exit Function
            End If
        End If
    Next i
End Function

Public Function SFLib_Count() As Long
    Dim txt As String, lines() As String, i As Long, cnt As Long
    txt = Replace(SFLib_ReadText(SFLib_IndexPath()), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) = 0 Then Exit Function
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then cnt = cnt + 1
    Next i
    SFLib_Count = cnt
End Function

Public Function SFLib_GetInfo(ByVal idx As Long, ByRef nm As String, ByRef cat As String, ByRef fileName As String, ByRef w As Long, ByRef h As Long, ByRef dt As String) As Boolean
    Dim ln As String, arr() As String
    ln = SFLib_GetLine(idx)
    If Len(ln) = 0 Then Exit Function
    arr = Split(ln, "|")
    If UBound(arr) < 5 Then Exit Function
    nm = arr(0)
    cat = arr(1)
    fileName = arr(2)
    w = CLng(SFToDbl(arr(3), 0))
    h = CLng(SFToDbl(arr(4), 0))
    dt = arr(5)
    SFLib_GetInfo = True
End Function

Private Function SFLib_Sanitize(ByVal s As String, ByVal def As String) As String
    Dim t As String
    t = Trim$(s)
    t = Replace(t, "|", "/")
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    t = Replace(t, vbTab, " ")
    If Len(t) = 0 Then t = def
    If Len(t) > 80 Then t = Left$(t, 80)
    SFLib_Sanitize = t
End Function

Public Function SFLib_AddSelection(ByVal nm As String, ByVal cat As String) As Long
    Dim sr As ShapeRange, sh As Shape, pr As ShapeRange
    Dim p As Presentation, tmpSld As Slide
    Dim sld As Slide
    Dim dirPath As String, fileName As String, outPath As String
    Dim ok As Boolean, w As Long, h As Long
    Dim idxTxt As String, newLine As String

    Set sr = SFSelectionShapes()
    If sr Is Nothing Or sr.Count = 0 Then Exit Function
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    Set p = Application.ActivePresentation

    dirPath = SFLib_Dir()
    If Not SFEnsureFolder(dirPath) Then Exit Function
    nm = SFLib_Sanitize(nm, "素材_" & Format$(Now, "yyyymmdd_hhnnss"))
    cat = SFLib_Sanitize(cat, "其他")
    Randomize
    fileName = "item_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Rnd() * 10000)) & ".png"
    outPath = dirPath & "\" & fileName

    On Error GoTo Eh
    If sr.Count = 1 Then
        Set sh = sr(1)
        ok = SFExport_ShapeHighRes(sh, outPath, "PNG", 300)
    Else
        sr.Copy
        Set tmpSld = p.Slides.Add(p.Slides.Count + 1, 12)
        Set pr = tmpSld.Shapes.Paste
        If pr.Count > 1 Then
            Set sh = pr.Group
        Else
            Set sh = pr(1)
        End If
        ok = SFExport_ShapeHighRes(sh, outPath, "PNG", 300)
        tmpSld.Delete
    End If
    If Not ok Then GoTo CleanFail
    If Len(Dir$(outPath)) = 0 Then GoTo CleanFail
    If Not SFPngSize(outPath, w, h) Then
        w = 0: h = 0
    End If

    newLine = nm & "|" & cat & "|" & fileName & "|" & CStr(w) & "|" & CStr(h) & "|" & Format$(Now, "yyyy-mm-dd hhnn")
    idxTxt = Replace(SFLib_ReadText(SFLib_IndexPath()), vbCrLf, vbLf)
    idxTxt = Replace(idxTxt, vbCr, vbLf)
    If Len(Trim$(idxTxt)) > 0 Then
        idxTxt = Trim$(idxTxt) & vbCrLf & newLine
    Else
        idxTxt = newLine
    End If
    SFLib_WriteText SFLib_IndexPath(), idxTxt

    ' 选中新素材对象并提示
    On Error Resume Next
    sld.Select
    sh.Select
    On Error GoTo 0
    SFLib_AddSelection = 1
    SFMsg "已收藏素材：" & nm & vbCrLf & "分类：" & cat & "    像素：" & CStr(w) & "×" & CStr(h) & "（300 DPI PNG）"
    Exit Function
CleanFail:
    On Error Resume Next
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    SFLib_AddSelection = 0
    Exit Function
Eh:
    On Error Resume Next
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    If Not tmpSld Is Nothing Then tmpSld.Delete
    SFLib_AddSelection = 0
End Function

Public Function SFLib_Insert(ByVal idx As Long) As Boolean
    Dim nm As String, cat As String, fileName As String, dt As String
    Dim w As Long, h As Long
    Dim path As String, sld As Slide, p As Presentation, sh As Shape
    Dim dispW As Single, dispH As Single, f As Double
    Dim slideW As Single, slideH As Single

    If Not SFLib_GetInfo(idx, nm, cat, fileName, w, h, dt) Then Exit Function
    path = SFLib_Dir() & "\" & fileName
    If Len(Dir$(path)) = 0 Then Exit Function
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    Set p = Application.ActivePresentation
    slideW = p.PageSetup.SlideWidth
    slideH = p.PageSetup.SlideHeight

    On Error GoTo Eh
    Set sh = sld.Shapes.AddPicture(path, msoFalse, msoTrue, 0, 0)
    sh.LockAspectRatio = msoFalse
    If w <= 0 Or h <= 0 Then
        SFPngSize path, w, h
    End If
    If w > 0 And h > 0 Then
        dispW = w * 72# / 300#
        dispH = h * 72# / 300#
    Else
        dispW = sh.Width
        dispH = sh.Height
    End If
    f = 1
    If dispW > slideW * 0.65 Then f = slideW * 0.65 / dispW
    If dispH * f > slideH * 0.65 Then f = slideH * 0.65 / dispH
    dispW = dispW * f
    dispH = dispH * f
    If dispW < 6 Then dispW = 6
    If dispH < 6 Then dispH = 6
    sh.Width = dispW
    sh.Height = dispH
    sh.Left = (slideW - dispW) / 2
    sh.Top = (slideH - dispH) / 2
    sh.Name = "SciFig_Asset_" & CStr(idx)
    SFSetTag sh, SF_KIND, "Asset"
    SFSetTag sh, "SciFig_Asset", nm
    SFSetTag sh, "SciFig_AssetCat", cat
    sh.Select
    SFLib_Insert = True
    Exit Function
Eh:
    SFLib_Insert = False
End Function

Public Function SFLib_Delete(ByVal idx As Long) As Boolean
    Dim txt As String, lines() As String, i As Long, cnt As Long, ln As String
    Dim kept As String, nm As String, cat As String, fileName As String, dt As String
    Dim w As Long, h As Long, path As String

    txt = Replace(SFLib_ReadText(SFLib_IndexPath()), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) = 0 Then Exit Function
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Replace(lines(i), vbCr, "")
        ln = Trim$(ln)
        If Len(ln) > 0 Then
            cnt = cnt + 1
            If cnt = idx Then
                If SFLib_GetInfo(idx, nm, cat, fileName, w, h, dt) Then
                    path = SFLib_Dir() & "\" & fileName
                    On Error Resume Next
                    If Len(Dir$(path)) > 0 Then Kill path
                    On Error GoTo 0
                End If
            Else
                If Len(kept) > 0 Then kept = kept & vbCrLf
                kept = kept & ln
            End If
        End If
    Next i
    SFLib_WriteText SFLib_IndexPath(), kept
    SFLib_Delete = True
End Function
