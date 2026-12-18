<#
.SYNOPSIS
  樊登书店月结助手 (fandeng-psi-bot) Web 启动脚本（支持本机免配对 / 局域网 / 公网多会话隔离）
#>
param(
    [switch]$Lan,
    [string]$PublicUrl = "",
    [switch]$OnlineSandbox,
    [int]$Port = 8801,
    [switch]$NoOpen,
    [switch]$Status,
    [switch]$Stop
)

$ErrorActionPreference = "Stop"
$WorkspaceRoot = Split-Path -Parent $PSScriptRoot
$AppDir = if (Test-Path (Join-Path $WorkspaceRoot "app\server\index.ts")) { Join-Path $WorkspaceRoot "app" } else { $WorkspaceRoot }
$DataDir = Join-Path $WorkspaceRoot ".runtime\fandeng-psi-bot-data"
$PidFile = Join-Path $WorkspaceRoot ".runtime\fandeng-psi-bot-web.pid"
$EnvFile = Join-Path $WorkspaceRoot ".env"
$BaseUrl = "http://127.0.0.1:$Port"

New-Item -ItemType Directory -Force -Path (Join-Path $WorkspaceRoot ".runtime") | Out-Null

if (Test-Path $EnvFile) {
    Get-Content $EnvFile -Encoding UTF8 | ForEach-Object {
        $line = $_.Trim()
        if ($line -and -not $line.StartsWith("#") -and $line.Contains("=")) {
            $idx = $line.IndexOf("=")
            $k = $line.Substring(0, $idx).Trim()
            $v = $line.Substring($idx + 1).Trim().Trim('"').Trim("'")
            if ($k -and $v -and -not [System.Environment]::GetEnvironmentVariable($k, "Process")) {
                [System.Environment]::SetEnvironmentVariable($k, $v, "Process")
            }
        }
    }
}

$env:FANDENG_PSI_BOT_WORKSPACE_ROOT = $WorkspaceRoot
$env:BOT_WORKSPACE_ROOT = $WorkspaceRoot
$env:OMB_DATA_DIR = $DataDir
$env:OMB_PORT = "$Port"
$env:OMB_STATIC_DIR = (Join-Path $AppDir "dist")
$env:BOT_ONLINE_SANDBOX = $(if ($OnlineSandbox -or $PublicUrl -or "0" -eq "1") { "1" } else { "0" })

if (-not $Lan -and -not $PublicUrl -and $env:BOT_ONLINE_SANDBOX -ne "1") {
    $env:OMB_DEV_TRUST_LOCAL_BROWSER = "1"
}

if ($Stop) {
    if (Test-Path $PidFile) {
        $procId = (Get-Content $PidFile -Raw).Trim()
        Stop-Process -Id ([int]$procId) -Force -ErrorAction SilentlyContinue
        Remove-Item $PidFile -Force -ErrorAction SilentlyContinue
        Write-Output "Stopped 樊登书店月结助手 Web server (PID=$procId)."
    }
    exit 0
}

if ($Status) {
    try {
        $r = Invoke-WebRequest -Uri "$BaseUrl/api/health" -UseBasicParsing -TimeoutSec 2
        Write-Output "RUNNING ($($r.StatusCode)) at $BaseUrl | onlineSandbox=$($env:BOT_ONLINE_SANDBOX)"
    } catch {
        Write-Output "STOPPED"
    }
    exit 0
}

$bundledServer = Join-Path $AppDir "dist-server\index.js"
$tsServer = Join-Path $AppDir "server\index.ts"
# OpenMausBot v0.1.209 honors OMB_DEV_TRUST_LOCAL_BROWSER=1 only when started from server/index.ts;
# LAN / Public / Online production runs use the self-contained dist-server/index.js bundle.
$preferSource = ($env:OMB_DEV_TRUST_LOCAL_BROWSER -eq "1") -and (Test-Path $tsServer)
$nodeArgs = if ($preferSource -or -not (Test-Path $bundledServer)) { @("--experimental-strip-types", $tsServer) } else { @($bundledServer) }
$proc = Start-Process -FilePath "node" -ArgumentList $nodeArgs -WorkingDirectory $AppDir -PassThru -WindowStyle Hidden
Set-Content -Path $PidFile -Value "$($proc.Id)" -Encoding UTF8
Write-Output "Started 樊登书店月结助手 Web server (PID=$($proc.Id)) at $BaseUrl"
if (-not $NoOpen -and -not $PublicUrl) { Start-Process $BaseUrl }
