Option Explicit

' ============================================================
'  SciPanel - 导出预设（期刊宽度 mm + DPI，可编辑）
'  自定义预设保存在 %APPDATA%\Microsoft\AddIns\SciFig_export_presets.txt
'  每行格式：名称|宽度mm|DPI
' ============================================================

Public Function SFExpPreset_File() As String
    Dim d As String
    d = Environ$("APPDATA") & "\Microsoft\AddIns"
    If Not SFEnsureFolder(d) Then d = Environ$("TEMP")
    SFExpPreset_File = d & "\SciFig_export_presets.txt"
End Function

Private Function SFEP_ReadText(ByVal path As String) As String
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
    SFEP_ReadText = txt
    Exit Function
Eh:
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open path For Input As #f
    txt = Input$(LOF(f), f)
    Close #f
    SFEP_ReadText = txt
End Function

Private Sub SFEP_WriteText(ByVal path As String, ByVal txt As String)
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

Private Function SFEP_BuiltinCount() As Long
    SFEP_BuiltinCount = 8
End Function

Private Function SFEP_BuiltinInfo(ByVal idx As Long, ByRef nm As String, ByRef widthMm As Double, ByRef dpi As Long) As Boolean
    Select Case idx
        Case 0
            nm = "自定义（不限定宽度）": widthMm = 0: dpi = 0
        Case 1
            nm = "单栏 90 mm @ 300 DPI": widthMm = 90: dpi = 300
        Case 2
            nm = "单栏 85 mm @ 300 DPI": widthMm = 85: dpi = 300
        Case 3
            nm = "1.5 栏 140 mm @ 300 DPI": widthMm = 140: dpi = 300
        Case 4
            nm = "双栏 180 mm @ 300 DPI": widthMm = 180: dpi = 300
        Case 5
            nm = "全宽 190 mm @ 300 DPI": widthMm = 190: dpi = 300
        Case 6
            nm = "单栏 90 mm @ 600 DPI": widthMm = 90: dpi = 600
        Case 7
            nm = "双栏 180 mm @ 600 DPI": widthMm = 180: dpi = 600
        Case Else
            Exit Function
    End Select
    SFEP_BuiltinInfo = True
End Function

Public Function SFExpPreset_IsBuiltin(ByVal nm As String) As Boolean
    Dim i As Long, bn As String, w As Double, d As Long
    nm = Trim$(nm)
    For i = 0 To SFEP_BuiltinCount() - 1
        If SFEP_BuiltinInfo(i, bn, w, d) Then
            If StrComp(bn, nm, vbTextCompare) = 0 Then
                SFExpPreset_IsBuiltin = True
                Exit Function
            End If
        End If
    Next i
End Function

Public Function SFExpPreset_Get(ByVal nm As String, ByRef widthMm As Double, ByRef dpi As Long) As Boolean
    Dim i As Long, bn As String, w As Double, d As Long
    Dim txt As String, lines() As String, ln As String, arr() As String
    nm = Trim$(nm)
    If Len(nm) = 0 Then Exit Function
    For i = 0 To SFEP_BuiltinCount() - 1
        If SFEP_BuiltinInfo(i, bn, w, d) Then
            If StrComp(bn, nm, vbTextCompare) = 0 Then
                widthMm = w: dpi = d
                SFExpPreset_Get = True
                Exit Function
            End If
        End If
    Next i
    txt = Replace(SFEP_ReadText(SFExpPreset_File()), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) = 0 Then Exit Function
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) > 0 And InStr(ln, "|") > 0 Then
            arr = Split(ln, "|")
            If UBound(arr) >= 2 Then
                If StrComp(Trim$(arr(0)), nm, vbTextCompare) = 0 Then
                    widthMm = SFToDbl(arr(1), 0)
                    dpi = CLng(SFToDbl(arr(2), 300))
                    If widthMm < 0 Then widthMm = 0
                    If dpi < 36 Then dpi = 300
                    SFExpPreset_Get = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Public Function SFExpPreset_Names() As String
    Dim res As String, i As Long, bn As String, w As Double, d As Long
    Dim txt As String, lines() As String, ln As String, arr() As String
    For i = 0 To SFEP_BuiltinCount() - 1
        If SFEP_BuiltinInfo(i, bn, w, d) Then
            If Len(res) > 0 Then res = res & vbLf
            res = res & bn
        End If
    Next i
    txt = Replace(SFEP_ReadText(SFExpPreset_File()), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) > 0 Then
        lines = Split(txt, vbLf)
        For i = LBound(lines) To UBound(lines)
            ln = Trim$(lines(i))
            If Len(ln) > 0 And InStr(ln, "|") > 0 Then
                arr = Split(ln, "|")
                If Len(Trim$(arr(0))) > 0 Then
                    If Not SFExpPreset_IsBuiltin(Trim$(arr(0))) Then
                        If Len(res) > 0 Then res = res & vbLf
                        res = res & Trim$(arr(0))
                    End If
                End If
            End If
        Next i
    End If
    SFExpPreset_Names = res
End Function

Private Function SFEP_Clean(ByVal s As String) As String
    s = Trim$(s)
    s = Replace(s, "|", "_")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    SFEP_Clean = Left$(s, 60)
End Function

Public Function SFExpPreset_Save(ByVal nm As String, ByVal widthMm As Double, ByVal dpi As Long) As Boolean
    Dim path As String, txt As String, lines() As String, ln As String, arr() As String
    Dim res As String, found As Boolean, i As Long
    nm = SFEP_Clean(nm)
    If Len(nm) = 0 Then Exit Function
    If SFExpPreset_IsBuiltin(nm) Then Exit Function
    If widthMm < 0 Then widthMm = 0
    If widthMm > 2000 Then widthMm = 2000
    If dpi < 36 Then dpi = 300
    If dpi > 2400 Then dpi = 2400
    path = SFExpPreset_File()
    txt = Replace(SFEP_ReadText(path), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) > 0 Then
        lines = Split(txt, vbLf)
        For i = LBound(lines) To UBound(lines)
            ln = Trim$(lines(i))
            If Len(ln) > 0 And InStr(ln, "|") > 0 Then
                arr = Split(ln, "|")
                If UBound(arr) >= 2 Then
                    If StrComp(Trim$(arr(0)), nm, vbTextCompare) = 0 Then
                        ln = nm & "|" & SFNumStr(widthMm) & "|" & CStr(dpi)
                        found = True
                    End If
                    If Len(res) > 0 Then res = res & vbCrLf
                    res = res & ln
                End If
            End If
        Next i
    End If
    If Not found Then
        If Len(res) > 0 Then res = res & vbCrLf
        res = res & nm & "|" & SFNumStr(widthMm) & "|" & CStr(dpi)
    End If
    On Error GoTo Eh
    SFEP_WriteText path, res
    SFExpPreset_Save = True
    Exit Function
Eh:
    SFExpPreset_Save = False
End Function

Public Function SFExpPreset_Delete(ByVal nm As String) As Boolean
    Dim path As String, txt As String, lines() As String, ln As String, arr() As String
    Dim res As String, removed As Boolean, i As Long
    nm = Trim$(nm)
    If Len(nm) = 0 Or SFExpPreset_IsBuiltin(nm) Then Exit Function
    path = SFExpPreset_File()
    txt = Replace(SFEP_ReadText(path), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    If Len(txt) = 0 Then
        SFExpPreset_Delete = True
        Exit Function
    End If
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) > 0 And InStr(ln, "|") > 0 Then
            arr = Split(ln, "|")
            If UBound(arr) >= 2 And StrComp(Trim$(arr(0)), nm, vbTextCompare) = 0 Then
                removed = True
            Else
                If Len(res) > 0 Then res = res & vbCrLf
                res = res & ln
            End If
        End If
    Next i
    On Error GoTo Eh
    SFEP_WriteText path, res
    SFExpPreset_Delete = removed
    Exit Function
Eh:
    SFExpPreset_Delete = False
End Function
