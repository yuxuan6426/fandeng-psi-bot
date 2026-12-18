<#
.SYNOPSIS
  樊登书店月结助手 Windows 独立桌面安装包构建与敏感信息扫描脚本
#>
param([switch]$SkipAudit)
$ErrorActionPreference = "Stop"
$WorkspaceRoot = Split-Path -Parent $PSScriptRoot
$AppDir = if (Test-Path (Join-Path $WorkspaceRoot "app\package.json")) { Join-Path $WorkspaceRoot "app" } else { $WorkspaceRoot }

Push-Location $AppDir
try {
    pnpm run typecheck
    pnpm run package:win
} finally {
    Pop-Location
}

if (-not $SkipAudit) {
    Write-Output "Running asc-bot-forge post-build bundle & installer zero-leak scan..."
    node (Join-Path $WorkspaceRoot "scripts\verify-installer-zero-leak.mjs")
}
