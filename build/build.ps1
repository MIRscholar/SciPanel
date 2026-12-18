$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = Split-Path -Parent $PSScriptRoot
$srcDir = Join-Path $root 'src'
$distDir = Join-Path $root 'dist'
$tmpDir = Join-Path $root 'build\tmp'
$rawPpam = Join-Path $tmpDir 'raw.ppam'
$pkgDir = Join-Path $tmpDir 'pkg'
$finalPpam = Join-Path $distDir 'SciPanel.ppam'

$versionFile = Join-Path $root 'VERSION'
if (Test-Path -LiteralPath $versionFile) {
    $verText = ([System.IO.File]::ReadAllText($versionFile, [System.Text.Encoding]::UTF8)).Trim()
    $utilText = [System.IO.File]::ReadAllText((Join-Path $srcDir 'modules\modSF_Util.bas'), [System.Text.Encoding]::UTF8)
    if ($utilText -notmatch ('SF_VERSION As String = "' + [regex]::Escape($verText) + '"')) {
        throw "版本号不一致：VERSION=$verText，但 modSF_Util.bas 中 SF_VERSION 不匹配。"
    }
}

if (-not (Test-Path $distDir)) { New-Item -ItemType Directory -Path $distDir -Force | Out-Null }
if (Test-Path $tmpDir) { Remove-Item $tmpDir -Recurse -Force }
New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null

# ---- icon generator ----
function New-Icon([string]$kind, [string]$path) {
    $bmp = New-Object System.Drawing.Bitmap 64, 64
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)
    $bg = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(31, 111, 181))
    $white = [System.Drawing.Brushes]::White
    $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 4
    $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    # rounded background
    $p = New-Object System.Drawing.Drawing2D.GraphicsPath
    $r = 13
    $p.AddArc(4, 4, $r * 2, $r * 2, 180, 90)
    $p.AddArc(60 - $r * 2, 4, $r * 2, $r * 2, 270, 90)
    $p.AddArc(60 - $r * 2, 60 - $r * 2, $r * 2, $r * 2, 0, 90)
    $p.AddArc(4, 60 - $r * 2, $r * 2, $r * 2, 90, 90)
    $p.CloseFigure()
    $g.FillPath($bg, $p)
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = [System.Drawing.StringAlignment]::Center
    $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    switch ($kind) {
        'icGrid' {
            $b = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
            $g.FillRectangle($b, 15, 15, 15, 15)
            $g.FillRectangle($b, 34, 15, 15, 15)
            $g.FillRectangle($b, 15, 34, 15, 15)
            $g.FillRectangle($b, 34, 34, 15, 15)
        }
        'icAlign' {
            $g.DrawLine($pen, 14, 13, 14, 51)
            $b = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
            $g.FillRectangle($b, 21, 15, 29, 8)
            $g.FillRectangle($b, 21, 28, 18, 8)
            $g.FillRectangle($b, 21, 41, 24, 8)
        }
        'icClean' {
            $b = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
            $g.FillRectangle($b, 19, 20, 26, 6)
            $g.FillRectangle($b, 27, 14, 10, 6)
            $g.FillRectangle($b, 23, 28, 18, 22)
        }
        'icLabel' {
            $f = New-Object System.Drawing.Font('Segoe UI', 30, [System.Drawing.FontStyle]::Bold)
            $g.DrawString('A', $f, $white, (New-Object System.Drawing.RectangleF(4, 4, 56, 56)), $sf)
        }
        'icCaption' {
            $f = New-Object System.Drawing.Font('Segoe UI', 24, [System.Drawing.FontStyle]::Bold)
            $g.DrawString('T', $f, $white, (New-Object System.Drawing.RectangleF(4, 2, 56, 50)), $sf)
            $pen2 = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 3.5
            $g.DrawLine($pen2, 16, 49, 48, 49)
            $g.DrawLine($pen2, 22, 56, 42, 56)
        }
        'icAdjust' {
            $penO = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 4
            $g.DrawEllipse($penO, 13, 13, 38, 38)
            $g.FillPie($white, 13, 13, 38, 38, 90, 180)
        }
        'icZoom' {
            $penO = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 5
            $g.DrawEllipse($penO, 11, 11, 29, 29)
            $penH = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 6
            $g.DrawLine($penH, 36, 36, 52, 52)
            $penP = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 3.5
            $g.DrawLine($penP, 25.5, 17, 25.5, 34)
            $g.DrawLine($penP, 17, 25.5, 34, 25.5)
        }
        'icRuler' {
            $b = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
            $g.FillRectangle($b, 10, 32, 44, 8)
            $penT = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 3
            $g.DrawLine($penT, 14, 21, 14, 32)
            $g.DrawLine($penT, 22, 24, 22, 32)
            $g.DrawLine($penT, 30, 21, 30, 32)
            $g.DrawLine($penT, 38, 24, 38, 32)
            $g.DrawLine($penT, 46, 21, 46, 32)
            $g.DrawLine($penT, 54, 24, 54, 32)
        }
        'icCropCopy' {
            $penO = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 4
            $g.DrawRectangle($penO, 13, 13, 24, 24)
            $b = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(31, 111, 181))
            $g.FillRectangle($b, 26, 26, 24, 24)
            $g.DrawRectangle($penO, 26, 26, 24, 24)
        }
        'icCropPaste' {
            $penO = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 4
            $g.DrawLines($penO, @((New-Object System.Drawing.Point(16, 24)), (New-Object System.Drawing.Point(16, 48)), (New-Object System.Drawing.Point(40, 48))))
            $g.DrawLines($penO, @((New-Object System.Drawing.Point(24, 16)), (New-Object System.Drawing.Point(48, 16)), (New-Object System.Drawing.Point(48, 40))))
            $g.DrawLine($penO, 32, 28, 32, 42)
            $g.DrawLines($penO, @((New-Object System.Drawing.Point(26, 36)), (New-Object System.Drawing.Point(32, 42)), (New-Object System.Drawing.Point(38, 36))))
        }
        'icExport' {
            $penO = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), 4
            $g.DrawLines($penO, @((New-Object System.Drawing.Point(14, 34)), (New-Object System.Drawing.Point(14, 50)), (New-Object System.Drawing.Point(50, 50)), (New-Object System.Drawing.Point(50, 34))))
            $g.DrawLine($penO, 32, 38, 32, 12)
            $g.DrawLines($penO, @((New-Object System.Drawing.Point(22, 22)), (New-Object System.Drawing.Point(32, 12)), (New-Object System.Drawing.Point(42, 22))))
        }
        'icHelp' {
            $f = New-Object System.Drawing.Font('Segoe UI', 30, [System.Drawing.FontStyle]::Bold)
            $g.DrawString('?', $f, $white, (New-Object System.Drawing.RectangleF(4, 4, 56, 56)), $sf)
        }
    }
    $g.Dispose()
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}

# ---- enable VBOM access temporarily ----
$secKey = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security'
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$oldVBOM = $null
try { $oldVBOM = (Get-ItemProperty $secKey -Name AccessVBOM -ErrorAction Stop).AccessVBOM } catch { $oldVBOM = $null }
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

$before = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count
$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Add(0)
    $vbp = $pres.VBProject

    # ---- add code modules ----
    Get-ChildItem (Join-Path $srcDir 'modules') -Filter '*.bas' | Sort-Object Name | ForEach-Object {
        $comp = $vbp.VBComponents.Add(1)
        $comp.Name = [System.IO.Path]::GetFileNameWithoutExtension($_.Name)
        $code = [System.IO.File]::ReadAllText($_.FullName, [System.Text.Encoding]::UTF8)
        $comp.CodeModule.AddFromString($code)
        Write-Output ("module: " + $comp.Name)
    }

    # ---- add forms from specs.json ----
    $specsPath = Join-Path $srcDir 'forms\specs.json'
    $specs = [System.IO.File]::ReadAllText($specsPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $formLimit = 999
    if ($env:SCIFIG_FORM_LIMIT) { $formLimit = [int]$env:SCIFIG_FORM_LIMIT }
    $formIdx = 0
    foreach ($f in $specs) {
        $formIdx++
        if ($formIdx -gt $formLimit) { break }
        $comp = $vbp.VBComponents.Add(3)
        $comp.Name = $f.name
        $comp.Properties.Item('Caption').Value = $f.caption
        $comp.Properties.Item('Width').Value = [double]$f.width
        $comp.Properties.Item('Height').Value = [double]$f.height
        try { $comp.Properties.Item('StartUpPosition').Value = 1 } catch { }
        $designer = $comp.Designer
        foreach ($ctl in $f.controls) {
            switch ($ctl.type) {
                'Label' { $progId = 'Forms.Label.1' }
                'TextBox' { $progId = 'Forms.TextBox.1' }
                'ComboBox' { $progId = 'Forms.ComboBox.1' }
                'CheckBox' { $progId = 'Forms.CheckBox.1' }
                'CommandButton' { $progId = 'Forms.CommandButton.1' }
                'Image' { $progId = 'Forms.Image.1' }
                default { throw ("unknown control type: " + $ctl.type) }
            }
            $c = $designer.Controls.Add($progId, $ctl.name, $true)
            $c.Left = [double]$ctl.left
            $c.Top = [double]$ctl.top
            $c.Width = [double]$ctl.width
            $c.Height = [double]$ctl.height
            if ($null -ne $ctl.PSObject.Properties['caption']) { $c.Caption = [string]$ctl.caption }
            switch ($ctl.type) {
                'Label' {
                    if ($null -ne $ctl.PSObject.Properties['wordwrap']) { $c.WordWrap = [bool]$ctl.wordwrap }
                }
                'Image' {
                    if ($null -ne $ctl.PSObject.Properties['borderstyle']) { $c.BorderStyle = [int]$ctl.borderstyle }
                    if ($null -ne $ctl.PSObject.Properties['picturesizemode']) { $c.PictureSizeMode = [int]$ctl.picturesizemode }
                }
                'TextBox' {
                    if ($null -ne $ctl.PSObject.Properties['text']) { $c.Text = [string]$ctl.text }
                    if ($null -ne $ctl.PSObject.Properties['multiline']) { $c.MultiLine = [bool]$ctl.multiline }
                    if ($null -ne $ctl.PSObject.Properties['wordwrap']) { $c.WordWrap = [bool]$ctl.wordwrap }
                    if ($null -ne $ctl.PSObject.Properties['scrollbars']) { $c.ScrollBars = [int]$ctl.scrollbars }
                    if ($null -ne $ctl.PSObject.Properties['locked']) { $c.Locked = [bool]$ctl.locked }
                }
                'ComboBox' {
                    if ($null -ne $ctl.PSObject.Properties['style']) { $c.Style = [int]$ctl.style }
                    if ($null -ne $ctl.PSObject.Properties['items']) {
                        $itemArr = @($ctl.items)
                        foreach ($it in $itemArr) { $c.AddItem([string]$it) }
                        $c.Tag = 'SFITEMS:' + (($itemArr | ForEach-Object { [string]$_ }) -join '|')
                    }
                    if ($null -ne $ctl.PSObject.Properties['listindex']) { $c.ListIndex = [int]$ctl.listindex }
                }
                'CheckBox' {
                    if ($null -ne $ctl.PSObject.Properties['value']) { $c.Value = [bool]$ctl.value }
                }
                'CommandButton' {
                    if ($null -ne $ctl.PSObject.Properties['default']) { try { $c.Default = [bool]$ctl.default } catch { } }
                    if ($null -ne $ctl.PSObject.Properties['cancel']) { try { $c.Cancel = [bool]$ctl.cancel } catch { } }
                }
            }
        }
        $codePath = Join-Path $srcDir ('forms\' + $f.name + '.vba')
        $code = [System.IO.File]::ReadAllText($codePath, [System.Text.Encoding]::UTF8)
        $comp.CodeModule.AddFromString($code)
        Write-Output ("form: " + $comp.Name + " controls=" + $f.controls.Count)
    }

    # ---- stepwise compile diagnostic ----
    if ($env:SCIFIG_DIAG -eq '3') {
        $logPath = Join-Path $env:TEMP 'scifig_build\diag_steps.txt'
        if (Test-Path $logPath) { Remove-Item $logPath -Force }
        $modNames = @('modSF_Util','modSF_Label','modSF_Caption','modSF_Adjust','modSF_Crop','modSF_Grid','modSF_Inset','modSF_ScaleBar','modSF_Arrange','modSF_Export','modSF_Clean','modSF_Ribbon')
        foreach ($mn in $modNames) {
            $mc = $vbp.VBComponents.Item($mn)
            $mc.CodeModule.AddFromString("`r`nPublic Sub SFPing_$mn()`r`nEnd Sub`r`n")
        }
        $diag3 = @"
Option Explicit
Private Sub DL(ByVal s As String)
    Dim f As Integer
    f = FreeFile
    Open "$logPath" For Append As #f
    Print #f, s
    Close #f
End Sub
Public Sub DiagCompile()
    On Error GoTo Eh
    DL "start"
    SFPing_modSF_Util
    DL "modSF_Util"
    SFPing_modSF_Label
    DL "modSF_Label"
    SFPing_modSF_Caption
    DL "modSF_Caption"
    SFPing_modSF_Adjust
    DL "modSF_Adjust"
    SFPing_modSF_Crop
    DL "modSF_Crop"
    SFPing_modSF_Grid
    DL "modSF_Grid"
    SFPing_modSF_Inset
    DL "modSF_Inset"
    SFPing_modSF_ScaleBar
    DL "modSF_ScaleBar"
    SFPing_modSF_Arrange
    DL "modSF_Arrange"
    SFPing_modSF_Export
    DL "modSF_Export"
    SFPing_modSF_Clean
    DL "modSF_Clean"
    SFPing_modSF_Ribbon
    DL "modSF_Ribbon"
    Load frmGrid
    DL "frmGrid"
    Unload frmGrid
    Load frmLabel
    DL "frmLabel"
    Unload frmLabel
    Load frmCaption
    DL "frmCaption"
    Unload frmCaption
    Load frmAdjust
    DL "frmAdjust"
    Unload frmAdjust
    Load frmInset
    DL "frmInset"
    Unload frmInset
    Load frmScaleBar
    DL "frmScaleBar"
    Unload frmScaleBar
    Load frmCropAspect
    DL "frmCropAspect"
    Unload frmCropAspect
    Load frmExport
    DL "frmExport"
    Unload frmExport
    Load frmHelp
    DL "frmHelp"
    Unload frmHelp
    DL "ALL_OK"
    Exit Sub
Eh:
    DL "ERR " & Err.Number & " " & Err.Description
End Sub
"@
        $dc = $vbp.VBComponents.Add(1)
        $dc.Name = 'modSF_Diag'
        $dc.CodeModule.AddFromString($diag3)
        $null = $ppt.GetType().InvokeMember('Run', [System.Reflection.BindingFlags]::InvokeMethod, $null, $ppt, @('DiagCompile'))
    }

    # ---- optional VBE diagnostic ----
    if ($env:SCIFIG_DIAG -eq '2') {
        $diag2 = @'
Option Explicit
Public Sub DiagCompile()
    Dim cb As Object, c As Object
    Dim f As Integer
    f = FreeFile
    Open Environ$("TEMP") & "\scifig_build\diag_vbe.txt" For Output As #f
    On Error Resume Next
    Application.VBE.MainWindow.Visible = True
    For Each cb In Application.VBE.CommandBars
        Print #f, "BAR: " & cb.Name & " | " & cb.Caption
        For Each c In cb.Controls
            Print #f, "  " & c.Id & " | " & c.Caption & " | " & c.Tag
            If (InStr(c.Caption, ChrW(&H7F16) & ChrW(&H8BD1)) > 0) Or (InStr(LCase$(c.Caption), "compile") > 0) Then
                Print #f, "EXEC: " & c.Id & " | " & c.Caption
                Close #f
                c.Execute
                Exit Sub
            End If
        Next c
    Next cb
    Close #f
End Sub
'@
        $dc = $vbp.VBComponents.Add(1)
        $dc.Name = 'modSF_Diag'
        $dc.CodeModule.AddFromString($diag2)
        $null = $ppt.GetType().InvokeMember('Run', [System.Reflection.BindingFlags]::InvokeMethod, $null, $ppt, @('DiagCompile'))
    }

    # ---- optional compile diagnostic ----
    if ($env:SCIFIG_DIAG -eq '1') {
        $diag = @'
Option Explicit
Public Sub DiagCompile()
    If False Then
        SFGrid_Apply 0, 0, 0, True, False, "upper", False
        SFLabel_Apply "upper", 1, "", "inTL", "badgeWhite", "Arial", 0, 2
        SFLabel_AddToPictures Nothing, "upper", 1, "", "inTL", "badgeWhite", "Arial", 0, 2
        SFLabel_SeqText 1, "upper", ""
        SFCaption_Apply "", "Figure", "below", "Arial", 10, False, 4, False
        SFAdjust_Apply 0, 0, False
        SFAdjust_Quick "b+"
        SFAdjust_Reset
        SFAdjust_ResetPicture
        SFCrop_Copy
        SFCrop_Paste
        SFCrop_CopyFormat
        SFCrop_PasteFormat
        SFCrop_ApplyRatio 1, 1, "center"
        SFInset_Apply 2, "right", 12, "x", 1.25, True, True, False
        SFScale_Apply False, 500, 100, "um", "rb", "x", 3, 0, True, False, False
        SFArrange_Align "left"
        SFArrange_Distribute True
        SFArrange_CenterSlide
        SFArrange_SameSize "width"
        SFArrange_Row True
        SFArrange_Group
        SFArrange_Ungroup
        SFArrange_ZOrder True
        SFExport_Run "current", 300, "PNG", "", "SciPanel", False
        SFClean_RemoveKind "x", "y"
        SFClean_Inset
        SFHelp_Text
        SF_OnGrid Nothing
        SF_OnLabel Nothing
        SF_OnCaption Nothing
        SF_OnAdjust Nothing
        SF_OnBrightUp Nothing
        SF_OnBrightDown Nothing
        SF_OnContrastUp Nothing
        SF_OnContrastDown Nothing
        SF_OnAdjustReset Nothing
        SF_OnResetPicture Nothing
        SF_OnInset Nothing
        SF_OnScale Nothing
        SF_OnCropCopy Nothing
        SF_OnCropPaste Nothing
        SF_OnCopyFormat Nothing
        SF_OnPasteFormat Nothing
        SF_OnCropAspect Nothing
        SF_OnExport Nothing
        SF_OnAlignLeft Nothing
        SF_OnAlignCenterH Nothing
        SF_OnAlignRight Nothing
        SF_OnAlignTop Nothing
        SF_OnAlignCenterV Nothing
        SF_OnAlignBottom Nothing
        SF_OnDistributeH Nothing
        SF_OnDistributeV Nothing
        SF_OnCenterSlide Nothing
        SF_OnSameWidth Nothing
        SF_OnSameHeight Nothing
        SF_OnSameSize Nothing
        SF_OnRow Nothing
        SF_OnCol Nothing
        SF_OnGroup Nothing
        SF_OnUngroup Nothing
        SF_OnBringFront Nothing
        SF_OnSendBack Nothing
        SF_OnCleanLabels Nothing
        SF_OnCleanScale Nothing
        SF_OnCleanInset Nothing
        SF_OnHelp Nothing
        Load frmGrid
        Load frmLabel
        Load frmCaption
        Load frmAdjust
        Load frmInset
        Load frmScaleBar
        Load frmCropAspect
        Load frmExport
        Load frmHelp
    End If
End Sub
'@
        $dc = $vbp.VBComponents.Add(1)
        $dc.Name = 'modSF_Diag'
        $dc.CodeModule.AddFromString($diag)
        $null = $ppt.GetType().InvokeMember('Run', [System.Reflection.BindingFlags]::InvokeMethod, $null, $ppt, @('DiagCompile'))
    }

    # ---- save raw add-in ----
    $pres.SaveAs($rawPpam, 30)
    if (-not (Test-Path $rawPpam)) { throw "SaveAs ppam failed" }
    Write-Output ("raw ppam saved: " + (Get-Item $rawPpam).Length + " bytes")
}
finally {
    if ($pres) { try { $pres.Saved = -1; $pres.Close() } catch { } }
    $after = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count
    if ($after -gt $before -and $ppt) { try { $ppt.Quit() } catch { } }
    if ($null -eq $oldVBOM) {
        try { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue } catch { }
    } else {
        try { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVBOM -Type DWord } catch { }
    }
}

# ---- inject customUI + icons ----
[System.IO.Compression.ZipFile]::ExtractToDirectory($rawPpam, $pkgDir)
$utf8 = New-Object System.Text.UTF8Encoding($false)

$uiDir = Join-Path $pkgDir 'customUI'
$imgDir = Join-Path $uiDir 'images'
$uiRelsDir = Join-Path $uiDir '_rels'
New-Item -ItemType Directory -Path $imgDir -Force | Out-Null
New-Item -ItemType Directory -Path $uiRelsDir -Force | Out-Null

$uiXml = [System.IO.File]::ReadAllText((Join-Path $srcDir 'ribbon\customUI.xml'), [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $uiDir 'customUI.xml'), $uiXml, $utf8)

$iconNames = @('icGrid','icAlign','icLabel','icCaption','icClean','icAdjust','icZoom','icRuler','icCropCopy','icCropPaste','icExport','icHelp')
$relLines = New-Object System.Collections.Generic.List[string]
$idx = 0
foreach ($nm in $iconNames) {
    $idx++
    $iconFile = Join-Path $imgDir ($nm + '.png')
    New-Icon $nm $iconFile
    $relLines.Add('  <Relationship Id="' + $nm + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/' + $nm + '.png"/>')
}
$uiRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "`r`n" +
    ($relLines -join "`r`n") + "`r`n</Relationships>"
[System.IO.File]::WriteAllText((Join-Path $uiRelsDir 'customUI.xml.rels'), $uiRels, $utf8)

$rootRelsPath = Join-Path $pkgDir '_rels\.rels'
$rels = [System.IO.File]::ReadAllText($rootRelsPath)
if ($rels -notmatch 'customUI/customUI\.xml') {
    $rels = $rels -replace '</Relationships>', '<Relationship Id="sfCustomUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/></Relationships>'
    [System.IO.File]::WriteAllText($rootRelsPath, $rels, $utf8)
}
$ctPath = Join-Path $pkgDir '[Content_Types].xml'
$ct = [System.IO.File]::ReadAllText($ctPath)
if ($ct -notmatch 'Extension="png"') {
    $ct = $ct -replace '<Default Extension="xml"', '<Default Extension="png" ContentType="image/png"/><Default Extension="xml"'
    [System.IO.File]::WriteAllText($ctPath, $ct, $utf8)
}

if (Test-Path $finalPpam) { Remove-Item $finalPpam -Force }
[System.IO.Compression.ZipFile]::CreateFromDirectory($pkgDir, $finalPpam, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Write-Output ("FINAL: " + $finalPpam + " (" + (Get-Item $finalPpam).Length + " bytes)")
