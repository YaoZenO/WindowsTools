<#
.SYNOPSIS
    Windows 10/11 浅色 / 深色模式即时切换。

.DESCRIPTION
    直接改写「设置 → 个性化 → 颜色」背后的注册表项
    HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize
    下的 AppsUseLightTheme（应用模式）与 SystemUsesLightTheme（系统与任务栏模式），
    随后广播 WM_SETTINGCHANGE("ImmersiveColorSet")，让任务栏、开始菜单与已适配的应用立即重绘，
    不必打开设置面板。

.PARAMETER Mode
    toggle  在浅色与深色之间切换（默认）
    light   强制切到浅色
    dark    强制切到深色
    status  只显示当前状态，不做修改

.PARAMETER RestartExplorer
    重启资源管理器。个别机器上任务栏不跟随变化时使用，屏幕会短暂闪烁。

.PARAMETER NoBroadcast
    只改注册表、不广播系统消息，下次登录才完全生效。仅用于排查问题。

.EXAMPLE
    .\ThemeSwitch.ps1

.EXAMPLE
    .\ThemeSwitch.ps1 -Mode dark

.EXAMPLE
    .\ThemeSwitch.ps1 -Mode status
#>
[CmdletBinding()]
param(
    [ValidateSet('toggle', 'light', 'dark', 'status')]
    [string]$Mode = 'toggle',

    [switch]$RestartExplorer,

    [switch]$NoBroadcast
)

$ErrorActionPreference = 'Stop'
$KeyPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'

function Get-ThemeSnapshot {
    $item = Get-ItemProperty -Path $KeyPath -ErrorAction SilentlyContinue
    $apps = 1
    $system = 1
    if ($null -ne $item) {
        if ($null -ne $item.AppsUseLightTheme) { $apps = [int]$item.AppsUseLightTheme }
        if ($null -ne $item.SystemUsesLightTheme) { $system = [int]$item.SystemUsesLightTheme }
    }
    [pscustomobject]@{
        AppsValue   = $apps
        SystemValue = $system
    }
}

function Set-ThemeValue {
    param([int]$Value)

    if (-not (Test-Path -LiteralPath $KeyPath)) {
        New-Item -Path $KeyPath -Force | Out-Null
    }
    foreach ($name in @('AppsUseLightTheme', 'SystemUsesLightTheme')) {
        New-ItemProperty -Path $KeyPath -Name $name -Value $Value -PropertyType DWord -Force | Out-Null
    }
    # 顺带同步「透明效果」所依赖的强调色状态无需改动，仅记录当前写入值供调用方判断
}

function Send-SettingChange {
    param([string]$Setting = 'ImmersiveColorSet')

    if (-not ('ThemeBroadcast' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

public static class ThemeBroadcast
{
    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr SendMessageTimeout(
        IntPtr hWnd, uint Msg, IntPtr wParam, string lParam,
        uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

    public static void Send(string setting)
    {
        IntPtr result;
        // HWND_BROADCAST = 0xFFFF, WM_SETTINGCHANGE = 0x001A, SMTO_ABORTIFHUNG = 0x0002
        SendMessageTimeout(new IntPtr(0xFFFF), 0x001A, IntPtr.Zero, setting, 0x0002, 2000, out result);
    }
}
'@
    }
    [ThemeBroadcast]::Send($Setting)
}

function Get-ModeName {
    param([int]$Value)
    if ($Value -eq 1) { return '浅色' }
    return '深色'
}

$snapshot = Get-ThemeSnapshot

if ($Mode -eq 'status') {
    Write-Host ("应用模式：{0}" -f (Get-ModeName $snapshot.AppsValue))
    Write-Host ("系统与任务栏：{0}" -f (Get-ModeName $snapshot.SystemValue))
    if ($snapshot.AppsValue -ne $snapshot.SystemValue) {
        Write-Host '注意：两个值不一致，属于「应用浅色 + 任务栏深色」的混搭状态，执行一次切换即可统一。'
    }
    return
}

switch ($Mode) {
    'light' { $target = 1 }
    'dark' { $target = 0 }
    default {
        # toggle：以应用模式为基准取反，同时统一两个值
        if ($snapshot.AppsValue -eq 1) { $target = 0 } else { $target = 1 }
    }
}

Set-ThemeValue -Value $target

if (-not $NoBroadcast) {
    Send-SettingChange -Setting 'ImmersiveColorSet'
}

if ($RestartExplorer) {
    # 资源管理器被结束后会由系统自动重启，仅用于任务栏未刷新时的补救
    Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue
}

$name = Get-ModeName $target
Write-Host ("已切换到{0}模式。" -f $name)
