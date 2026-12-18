Option Explicit

Private Sub UserForm_Initialize()
    SFInitForm Me
    On Error Resume Next
    Me.txtReport.Text = SFQA_Report()
    On Error GoTo 0
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnExport_Click()
    On Error GoTo Eh
    SFQA_ExportCSV
    Exit Sub
Eh:
    SFErr "导出失败：" & Err.Description
End Sub
