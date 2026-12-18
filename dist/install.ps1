$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
try {
    $here = Split-Path -Parent $MyInvocation.MyCommand.Path
    $src = Join-Path $here 'SciPanel.ppam'
    if (-not (Test-Path -LiteralPath $src)) {
        $ppam = Get-ChildItem -LiteralPath $here -Filter '*.ppam' -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $ppam) { throw '未找到 .ppam 插件文件，请确认安装包完整。' }
        $src = $ppam.FullName
    }

    $running = Get-Process POWERPNT -ErrorAction SilentlyContinue
    if ($running) {
        throw '检测到 PowerPoint 正在运行。请先保存并关闭 PowerPoint，然后重新双击安装包。'
    }

    $versions = @()
    foreach ($ver in @('16.0', '15.0', '14.0')) {
        $found = (Test-Path "HKCU:\Software\Microsoft\Office\$ver\PowerPoint") -or
                 (Test-Path "HKLM:\SOFTWARE\Microsoft\Office\$ver\PowerPoint") -or
                 (Test-Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\$ver\PowerPoint")
        if ($found) { $versions += $ver }
    }
    if ($versions.Count -eq 0) {
        foreach ($ctr in @('HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration')) {
            if (Test-Path $ctr) {
                $v = (Get-ItemProperty -Path $ctr -ErrorAction SilentlyContinue).VersionToReport
                if ($v) {
                    $maj = 0
                    [void][int]::TryParse(($v -split '\.')[0], [ref]$maj)
                    if ($maj -ge 16) { $versions += '16.0' }
                    elseif ($maj -eq 15) { $versions += '15.0' }
                    elseif ($maj -eq 14) { $versions += '14.0' }
                }
            }
        }
    }
    if ($versions.Count -eq 0) {
        throw '未检测到已安装的 PowerPoint（Office 2010 及以上版本）。'
    }
    $versions = $versions | Sort-Object -Unique

    $addinDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
    if (-not (Test-Path -LiteralPath $addinDir)) {
        New-Item -ItemType Directory -Path $addinDir -Force | Out-Null
    }

    # 清理旧版 SciFig 中文名安装（仅清理旧文件名/旧注册表项）
    foreach ($oldName in @('SciFig科研组图.ppam', 'SciFig.ppam')) {
        $oldFile = Join-Path $addinDir $oldName
        if (Test-Path -LiteralPath $oldFile) { Remove-Item -LiteralPath $oldFile -Force -ErrorAction SilentlyContinue }
    }
    foreach ($ver in $versions) {
        $oldKey = "HKCU:\Software\Microsoft\Office\$ver\PowerPoint\AddIns\SciFig"
        if (Test-Path $oldKey) {
            $oldPath = (Get-ItemProperty -Path $oldKey -ErrorAction SilentlyContinue).Path
            if ($oldPath -and ($oldPath -like '*SciFig*.ppam')) {
                Remove-Item -Path $oldKey -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    $destName = 'SciPanel.ppam'
    $dest = Join-Path $addinDir $destName
    Copy-Item -LiteralPath $src -Destination $dest -Force

    foreach ($ver in $versions) {
        $key = "HKCU:\Software\Microsoft\Office\$ver\PowerPoint\AddIns\SciPanel"
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -Path $key -Name 'Path' -Value $dest -Type String
        Set-ItemProperty -Path $key -Name 'AutoLoad' -Value ([int]-1) -Type DWord
        Set-ItemProperty -Path $key -Name 'Description' -Value 'SciPanel' -Type String
    }

    $msg = "SciPanel 插件安装成功！`r`n`r`n已安装到：`r`n" + $dest + "`r`n`r`n请启动（或重新打开）PowerPoint，在功能区顶部点击『SciPanel』选项卡即可使用。"
    [System.Windows.Forms.MessageBox]::Show($msg, 'SciPanel', 'OK', 'Information') | Out-Null
} catch {
    [System.Windows.Forms.MessageBox]::Show("安装失败：`r`n" + $_.Exception.Message, 'SciPanel', 'OK', 'Error') | Out-Null
    exit 1
}
