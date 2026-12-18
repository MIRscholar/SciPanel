Option Explicit

' ============================================================
'  SciPanel - 共享进度提示与取消（Esc / 取消按钮）
' ============================================================

#If VBA7 Then
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#Else
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#End If

Private mProgActive As Boolean
Private mProgCancel As Boolean
Private mProgLastCancel As Boolean
Private mProgTotal As Long

Public Function SFProg_Active() As Boolean
    SFProg_Active = mProgActive
End Function

Public Function SFProg_WasCancelled() As Boolean
    SFProg_WasCancelled = mProgLastCancel
End Function

Public Sub SFProg_ResetLast()
    mProgLastCancel = False
End Sub

Public Function SFProg_CancelRequested() As Boolean
    Dim k As Integer
    If mProgCancel Then
        SFProg_CancelRequested = True
        Exit Function
    End If
    If mProgActive Then
        k = GetAsyncKeyState(&H1B)
        If k < 0 Or (k And 1) <> 0 Then mProgCancel = True
    End If
    SFProg_CancelRequested = mProgCancel
End Function

Public Function SFProg_Check() As Boolean
    SFProg_Check = SFProg_CancelRequested()
End Function

Public Sub SFProg_CancelBtn()
    mProgCancel = True
End Sub

Public Sub SFProg_Start(ByVal title As String, ByVal total As Long)
    mProgActive = True
    mProgCancel = False
    mProgLastCancel = False
    mProgTotal = total
    On Error Resume Next
    frmProgress.lblTitle.Caption = title
    frmProgress.lblPct.Caption = ""
    frmProgress.lblStatus.Caption = "正在准备…"
    frmProgress.Show vbModeless
    DoEvents
    On Error GoTo 0
End Sub

' 更新进度并返回是否已请求取消
Public Function SFProg_Update(ByVal cur As Long, ByVal detail As String) As Boolean
    If mProgActive Then
        On Error Resume Next
        frmProgress.lblStatus.Caption = detail
        If mProgTotal > 0 Then
            If cur < 0 Then cur = 0
            If cur > mProgTotal Then cur = mProgTotal
            frmProgress.lblPct.Caption = CStr(cur) & " / " & CStr(mProgTotal)
        Else
            frmProgress.lblPct.Caption = ""
        End If
        DoEvents
        On Error GoTo 0
    End If
    SFProg_Update = SFProg_CancelRequested()
End Function

Public Sub SFProg_End()
    mProgLastCancel = mProgCancel
    mProgActive = False
    On Error Resume Next
    Unload frmProgress
    DoEvents
    On Error GoTo 0
End Sub
