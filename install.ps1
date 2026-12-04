<#
.SYNOPSIS
    Installs BoxLink.js into Directory Opus Script AddIns and configures its helper path.
#>
[CmdletBinding()]
param(
    [string]$DOpusAddInsDir = (Join-Path $env:APPDATA "GPSoftware\Directory Opus\Script AddIns")
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$srcJs = Join-Path $scriptDir "BoxLink.js"
$helperPs1 = Join-Path $scriptDir "box-link.ps1"

if (-not (Test-Path -LiteralPath $srcJs)) {
    throw "BoxLink.js not found in $scriptDir"
}
if (-not (Test-Path -LiteralPath $helperPs1)) {
    throw "box-link.ps1 not found in $scriptDir"
}
if (-not (Test-Path -LiteralPath $DOpusAddInsDir)) {
    throw "Directory Opus Script AddIns folder not found at '$DOpusAddInsDir'. Pass -DOpusAddInsDir if using a portable install."
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$jsContent = [System.IO.File]::ReadAllText($srcJs, [System.Text.Encoding]::UTF8)

# Point helper_script default to this exact folder's box-link.ps1
$escapedHelper = $helperPs1.Replace("\", "\\").Replace('"', '\"')
$updatedJs = [regex]::Replace(
    $jsContent,
    'initData\.config\.helper_script\s*=\s*"[^"]*";',
    "initData.config.helper_script = `"$escapedHelper`";"
)

$destJs = Join-Path $DOpusAddInsDir "BoxLink.js"
[System.IO.File]::WriteAllText($destJs, $updatedJs, $utf8NoBom)

# Detect Box root for the context menu snippet
$boxRoot = Join-Path $env:USERPROFILE "Box"
try {
    $regPath = "HKCU:\Software\Box\Box\preferences"
    if (Test-Path $regPath) {
        $props = Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue
        if ($props -and $props.PSObject.Properties["sync_directory_path"] -and -not [string]::IsNullOrWhiteSpace($props.sync_directory_path)) {
            $boxRoot = $props.sync_directory_path.TrimEnd('\')
        }
    }
} catch {}

Write-Host ""
Write-Host "Installed BoxLink.js to:" -ForegroundColor Green
Write-Host "  $destJs"
Write-Host "Configured helper_script:" -ForegroundColor Green
Write-Host "  $helperPs1"
Write-Host ""
Write-Host "Next steps:" -ForegroundColor Cyan
Write-Host "  1. Log in to Box (one-time):"
Write-Host "     powershell -ExecutionPolicy Bypass -File `"$helperPs1`" -Login"
Write-Host ""
Write-Host "  2. Add the right-click context menu in Directory Opus 13:"
Write-Host "     - Settings -> File Types -> All Files and Folders -> Edit -> Context Menu -> New"
Write-Host "     - Action: Copy Box Shared Link"
Write-Host "     - Type:   Run an Opus function (not supported in Explorer)"
Write-Host "     - Function:"
Write-Host "         @showifpath:$boxRoot(|(\*))"
Write-Host "         BoxCopySharedLink"
Write-Host ""
