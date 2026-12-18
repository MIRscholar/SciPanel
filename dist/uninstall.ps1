$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
try {
    foreach ($ver in @('16.0', '15.0', '14.0')) {
        foreach ($keyName in @('SciPanel', 'SciFig')) {
            $key = "HKCU:\Software\Microsoft\Office\$ver\PowerPoint\AddIns\$keyName"
            if (Test-Path $key) { Remove-Item -Path $key -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }
    $addinDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
    if (Test-Path $addinDir) {
        Get-ChildItem -Path $addinDir -Filter 'SciPanel*.ppam' -ErrorAction SilentlyContinue | ForEach-Object { Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue }
        Get-ChildItem -Path $addinDir -Filter 'SciFig*.ppam' -ErrorAction SilentlyContinue | ForEach-Object { Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue }
    }
    [System.Windows.Forms.MessageBox]::Show("SciPanel 插件已卸载。`r`n`r`n请重新启动 PowerPoint 使更改生效。", 'SciPanel', 'OK', 'Information') | Out-Null
} catch {
    [System.Windows.Forms.MessageBox]::Show("卸载失败：`r`n" + $_.Exception.Message, 'SciPanel', 'OK', 'Error') | Out-Null
}
