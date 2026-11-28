# 运行一次即可：在桌面创建「深浅色切换」快捷方式，并绑定热键 Ctrl+Alt+T。
# 用法：右键本文件 → 使用 PowerShell 运行；或在 PowerShell 里执行 .\创建桌面快捷方式.ps1
# 快捷方式指向本目录下的 切换深浅色.vbs，所以仓库挪了位置，重跑一次本脚本就行。

$ErrorActionPreference = 'Stop'

$here   = Split-Path -Parent $MyInvocation.MyCommand.Path
$target = Join-Path $here '切换深浅色.vbs'
if (-not (Test-Path -LiteralPath $target)) {
    throw "找不到启动器：$target"
}

$desktop = [Environment]::GetFolderPath('Desktop')
$lnkPath = Join-Path $desktop '深浅色切换.lnk'

$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($lnkPath)
$shortcut.TargetPath       = Join-Path $env:SystemRoot 'System32\wscript.exe'
$shortcut.Arguments        = '"' + $target + '"'
$shortcut.WorkingDirectory = $here
$shortcut.Description      = '一键切换 Windows 浅色 / 深色模式'
$shortcut.Hotkey           = 'CTRL+ALT+T'
$shortcut.WindowStyle      = 7
$shortcut.Save()

# 旧版启动器放在桌面、且写死了 C 盘路径，已被本目录的版本取代
$legacy = Join-Path $desktop '深浅色切换.vbs'
if (Test-Path -LiteralPath $legacy) {
    Remove-Item -LiteralPath $legacy -Force
    Write-Host "已删除旧启动器：$legacy"
}

Write-Host "快捷方式已创建：$lnkPath"
Write-Host "热键：Ctrl+Alt+T"
