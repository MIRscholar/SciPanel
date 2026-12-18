param(
    [string]$OutFile = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist'
$verFile = Join-Path $root 'VERSION'
if (-not (Test-Path -LiteralPath $verFile)) { throw "找不到版本号文件：$verFile" }
$ver = ([System.IO.File]::ReadAllText($verFile, [Text.Encoding]::UTF8)).Trim()
if (-not $ver) { throw 'VERSION 文件为空。' }
$utilText = [System.IO.File]::ReadAllText((Join-Path $root 'src\modules\modSF_Util.bas'), [Text.Encoding]::UTF8)
if ($utilText -notmatch ('SF_VERSION As String = "' + [regex]::Escape($ver) + '"')) {
    throw "版本号不一致：VERSION=$ver，但 modSF_Util.bas 中 SF_VERSION 不匹配。"
}
$ppam = Join-Path $dist 'SciPanel.ppam'
$installPs1 = Join-Path $dist 'install.ps1'
if (-not (Test-Path -LiteralPath $ppam)) { throw "找不到插件文件：$ppam" }
if (-not (Test-Path -LiteralPath $installPs1)) { throw "找不到安装脚本：$installPs1" }
if (-not $OutFile) { $OutFile = Join-Path $dist ('SciPanel_v' + $ver + '_Setup.exe') }

$work = Join-Path $env:TEMP ('scipanel_iexpress_' + [Guid]::NewGuid().ToString('N'))
$stage = Join-Path $work 'stage'
$outExe = Join-Path $work 'SciPanel_Setup.exe'
New-Item -ItemType Directory -Force -Path $stage | Out-Null
try {
    Copy-Item -LiteralPath $ppam -Destination (Join-Path $stage 'SciPanel.ppam') -Force
    $psContent = [IO.File]::ReadAllText($installPs1, [Text.Encoding]::UTF8)
    [IO.File]::WriteAllText((Join-Path $stage 'install.ps1'), $psContent, (New-Object Text.UTF8Encoding($true)))

    $cmd = "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"%~dp0install.ps1`"`r`nexit /b %errorlevel%`r`n"
    [IO.File]::WriteAllText((Join-Path $stage 'install.cmd'), $cmd, [Text.Encoding]::ASCII)

    $stageForSed = $stage.TrimEnd('\') + '\'
    $sed = @"
[Version]
Class=IEXPRESS
SEDVersion=3
[Options]
PackagePurpose=InstallApp
ShowInstallProgramWindow=0
HideExtractAnimation=1
UseLongFileName=1
InsideCompressed=0
CAB_FixedSize=0
CAB_ResvCodeSigning=0
RebootMode=N
InstallPrompt=
DisplayLicense=
FinishMessage=
TargetName=$outExe
FriendlyName=SciPanel $ver Setup
AppLaunched=cmd.exe /c install.cmd
PostInstallCmd=<None>
AdminQuietInstCmd=
UserQuietInstCmd=
SourceFiles=SourceFiles
[Strings]
FILE0="install.ps1"
FILE1="install.cmd"
FILE2="SciPanel.ppam"
[SourceFiles]
SourceFiles0=$stageForSed
[SourceFiles0]
%FILE0%=
%FILE1%=
%FILE2%=
"@
    $sedPath = Join-Path $work 'scipanel.sed'
    $sed = ($sed -replace "`r`n", "`n") -replace "`n", "`r`n"
    [IO.File]::WriteAllText($sedPath, $sed, [Text.Encoding]::ASCII)

    $iexpress = Join-Path $env:WINDIR 'System32\iexpress.exe'
    $proc = Start-Process -FilePath $iexpress -ArgumentList @('/N', '/Q', $sedPath) -Wait -PassThru -WindowStyle Hidden
    if ($proc.ExitCode -ne 0) { throw ("IExpress 打包失败，退出码 " + $proc.ExitCode) }
    if (-not (Test-Path -LiteralPath $outExe)) { throw ("IExpress 未生成安装程序：$outExe") }

    if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force }
    Copy-Item -LiteralPath $outExe -Destination $OutFile -Force
    Write-Output ("安装包已生成：" + $OutFile)
    Write-Output ("大小：" + (Get-Item -LiteralPath $OutFile).Length + " 字节")

    $zipOut = [System.IO.Path]::ChangeExtension($OutFile, '.zip')
    if (Test-Path -LiteralPath $zipOut) { Remove-Item -LiteralPath $zipOut -Force }
    Compress-Archive -LiteralPath $OutFile -DestinationPath $zipOut -CompressionLevel Optimal
    Write-Output ("压缩包已生成：" + $zipOut)
    Write-Output ("大小：" + (Get-Item -LiteralPath $zipOut).Length + " 字节")
} finally {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
}
