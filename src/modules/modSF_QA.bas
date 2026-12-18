Option Explicit

' ============================================================
'  SciPanel - 图版质检（图注/图号/标签/标尺检查与清单导出）
' ============================================================

Private mQAReport As String
Private mQACsv As String

Private Sub SFQA_Collect(ByVal shapes As Object, ByVal cnt As Collection, ByVal sld As Slide)
    ' cnt 结构：1=图片 2=面板标签 3=图注 4=比例尺 5=放大图
    Dim i As Long, sh As Shape, k As String
    For i = 1 To shapes.Count
        Set sh = shapes(i)
        k = SFGetTag(sh, SF_KIND)
        If SFIsPicture(sh) Then
            cnt(1).Add sh
        ElseIf k = "PanelLabel" Then
            cnt(2).Add sh
        ElseIf k = "Caption" Then
            cnt(3).Add sh
        ElseIf k = "ScaleBar" Or k = "InsetGroup" Then
            If k = "ScaleBar" Then cnt(4).Add sh Else cnt(5).Add sh
        ElseIf sh.Type = msoGroup Then
            SFQA_Collect sh.GroupItems, cnt, sld
        End If
    Next i
End Sub

Private Function SFQA_ExtractNum(ByVal txt As String) As Long
    Dim t As String, low As String, pos As Long, i As Long, p As Long
    Dim s As String
    t = Trim$(txt)
    low = LCase$(t)
    pos = InStr(1, low, "figure")
    If pos = 0 Then pos = InStr(1, low, "fig.")
    If pos = 0 Then pos = InStr(1, t, "图")
    If pos = 0 Then
        ' 纯数字
        pos = 0
        i = 1
    Else
        i = pos + IIf(InStr(1, low, "figure") > 0, 6, 1)
        If InStr(1, low, "fig.") > 0 And InStr(1, low, "figure") = 0 Then i = InStr(1, low, "fig.") + 4
        Do While i <= Len(t) And (Mid$(t, i, 1) = " " Or Mid$(t, i, 1) = "." Or Mid$(t, i, 1) = "：")
            i = i + 1
        Loop
    End If
    s = ""
    Do While i <= Len(t)
        If Mid$(t, i, 1) >= "0" And Mid$(t, i, 1) <= "9" Then
            s = s & Mid$(t, i, 1)
            i = i + 1
        Else
            Exit Do
        End If
    Loop
    If Len(s) > 0 Then SFQA_ExtractNum = CLng(SFToDbl(s, 0))
End Function

Public Function SFQA_Report() As String
    Dim p As Presentation, s As Slide
    Dim cnt As Collection
    Dim npic As Long, nlab As Long, ncap As Long, nscale As Long, ninset As Long
    Dim rpt As String, csv As String
    Dim figurNums As Collection, issues As Collection
    Dim i As Long, j As Long, k As Long
    Dim sh As Shape, txt As String, num As Long
    Dim seen As Object, key As String
    Dim line As String, slideIssue As String
    Dim slideSum As String
    Dim allIssues As Long
    Dim numsArr() As Long, nn As Long, maxNum As Long
    Dim missing As String

    Set p = Application.ActivePresentation
    Set figurNums = New Collection
    Set issues = New Collection

    rpt = "SciPanel · 图版质检报告" & vbCrLf
    rpt = rpt & "生成时间：" & Format$(Now, "yyyy-mm-dd hh:nn") & vbCrLf
    rpt = rpt & "扫描幻灯片：" & CStr(p.Slides.Count) & " 页" & vbCrLf
    rpt = rpt & String(52, "-") & vbCrLf
    csv = "类别,幻灯片,说明" & vbCrLf

    For Each s In p.Slides
        Set cnt = New Collection
        For i = 1 To 5
            cnt.Add New Collection
        Next i
        SFQA_Collect s.Shapes, cnt, s
        npic = cnt(1).Count: nlab = cnt(2).Count: ncap = cnt(3).Count
        nscale = cnt(4).Count: ninset = cnt(5).Count
        line = "第 " & CStr(s.SlideIndex) & " 页：图片 " & CStr(npic) & " 张，面板标签 " & CStr(nlab) & " 个，图注 " & CStr(ncap) & " 条，比例尺 " & CStr(nscale) & " 个，放大图 " & CStr(ninset) & " 个"
        rpt = rpt & line & vbCrLf
        csv = csv & "幻灯片概况,第" & CStr(s.SlideIndex) & "页,""图片 " & CStr(npic) & " 张；标签 " & CStr(nlab) & " 个；图注 " & CStr(ncap) & " 条；比例尺 " & CStr(nscale) & " 个；放大图 " & CStr(ninset) & " 个""" & vbCrLf
        slideIssue = ""

        If npic > 0 And ncap = 0 Then
            slideIssue = slideIssue & "  [!] 有图片但未检测到图注/标题" & vbCrLf
            csv = csv & "问题,第" & CStr(s.SlideIndex) & "页,有图片但未检测到图注/标题" & vbCrLf
            allIssues = allIssues + 1
        End If
        If npic >= 2 And nlab = 0 Then
            slideIssue = slideIssue & "  [提示] 多张图片未检测到面板标签" & vbCrLf
        End If
        If npic > 0 And nscale = 0 And ncap > 0 Then
            slideIssue = slideIssue & "  [提示] 未检测到比例尺（示意图/无标尺需求可忽略）" & vbCrLf
        End If

        ' 图注图号检查
        Set seen = CreateObject("Scripting.Dictionary")
        For i = 1 To cnt(3).Count
            Set sh = cnt(3)(i)
            num = CLng(SFToDbl(SFGetTag(sh, SF_NUM), 0))
            If num <= 0 Then
                On Error Resume Next
                txt = sh.TextFrame.TextRange.Text
                On Error GoTo 0
                num = SFQA_ExtractNum(txt)
            End If
            If num > 0 Then
                figurNums.Add num
                key = CStr(num)
                If seen.Exists(key) Then
                    slideIssue = slideIssue & "  [!] 图号重复：Figure " & key & vbCrLf
                    csv = csv & "问题,第" & CStr(s.SlideIndex) & "页,图号重复 Figure " & key & vbCrLf
                    allIssues = allIssues + 1
                Else
                    seen.Add key, 1
                End If
            End If
        Next i

        ' 面板标签重复检查
        Set seen = CreateObject("Scripting.Dictionary")
        For i = 1 To cnt(2).Count
            Set sh = cnt(2)(i)
            On Error Resume Next
            txt = Trim$(sh.TextFrame.TextRange.Text)
            On Error GoTo 0
            If Len(txt) > 0 Then
                If seen.Exists(txt) Then
                    slideIssue = slideIssue & "  [!] 面板标签重复：" & txt & vbCrLf
                    csv = csv & "问题,第" & CStr(s.SlideIndex) & "页,面板标签重复 " & txt & vbCrLf
                    allIssues = allIssues + 1
                Else
                    seen.Add txt, 1
                End If
            End If
        Next i
        If Len(slideIssue) > 0 Then rpt = rpt & slideIssue
    Next s

    ' 全文图号连续性检查
    nn = figurNums.Count
    missing = ""
    If nn > 0 Then
        ReDim numsArr(1 To nn)
        For i = 1 To nn
            numsArr(i) = CLng(figurNums(i))
        Next i
        For i = 2 To nn
            k = numsArr(i): j = i - 1
            Do While j >= 1
                If numsArr(j) > k Then
                    numsArr(j + 1) = numsArr(j)
                    j = j - 1
                Else
                    Exit Do
                End If
            Loop
            numsArr(j + 1) = k
        Next i
        maxNum = numsArr(nn)
        For i = 1 To maxNum
            If Not seenNum(numsArr, nn, i) Then
                If Len(missing) > 0 Then missing = missing & "、"
                missing = missing & CStr(i)
            End If
        Next i
        rpt = rpt & String(52, "-") & vbCrLf
        rpt = rpt & "检测到图注编号：" & CStr(nn) & " 条（最大 Figure " & CStr(maxNum) & "）" & vbCrLf
        If Len(missing) > 0 Then
            rpt = rpt & "[!] 图号不连续，缺少：" & missing & vbCrLf
            csv = csv & "问题,全文,图号不连续，缺少 " & missing & vbCrLf
            allIssues = allIssues + 1
        Else
            rpt = rpt & "图号连续性：正常" & vbCrLf
        End If
    Else
        rpt = rpt & String(52, "-") & vbCrLf
        rpt = rpt & "未检测到带编号的图注。" & vbCrLf
    End If

    rpt = rpt & String(52, "-") & vbCrLf
    If allIssues = 0 Then
        rpt = rpt & "结论：未发现需要处理的问题。" & vbCrLf
    Else
        rpt = rpt & "结论：发现 " & CStr(allIssues) & " 项需要关注的问题（见上方 [!]）。" & vbCrLf
    End If
    rpt = rpt & "提示：图号不连续可用『更新图号』修复；缺少图注可用『图注/标题』添加；缺失的标签可用『更新标签』重编。"

    mQAReport = rpt
    mQACsv = csv
    SFQA_Report = rpt
End Function

Private Function seenNum(ByRef arr() As Long, ByVal n As Long, ByVal v As Long) As Boolean
    Dim i As Long
    For i = 1 To n
        If arr(i) = v Then
            seenNum = True
            Exit Function
        End If
    Next i
End Function

Public Function SFQA_ExportCSV() As String
    Dim folder As String, path As String, txt As String
    Dim st As Object
    Dim f As Integer
    If Len(mQACsv) = 0 Then SFQA_Report
    folder = SFExport_DefaultFolder()
    If Not SFEnsureFolder(folder) Then
        SFErr "无法创建输出文件夹：" & folder
        Exit Function
    End If
    path = folder & "\SciPanel_质检清单_" & Format$(Now, "yyyymmdd_hhnnss") & ".csv"
    txt = mQACsv
    On Error Resume Next
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText txt
    st.SaveToFile path, 2
    st.Close
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        f = FreeFile
        Open path For Output As #f
        Print #f, txt;
        Close #f
    End If
    On Error GoTo 0
    If Len(Dir$(path, vbNormal)) > 0 Then
        SFMsg "质检清单已导出：" & vbCrLf & path
        SFQA_ExportCSV = path
    Else
        SFErr "导出质检清单失败。"
        SFQA_ExportCSV = ""
    End If
End Function
