param(
  [string]$WorkspaceRoot = "",
  [string]$InputDir = "",
  [string[]]$PendingDirNames = @("待分析", "01待分析", "01_待AI分析", "03_待AI分析", "04_待AI分析"),
  [int]$ScanIntervalSeconds = 30,
  [switch]$RunOnceFirst,
  [switch]$Force
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function U {
  param([string]$Value)
  return [regex]::Unescape($Value)
}

function Get-WorkspaceRoot {
  if (-not [string]::IsNullOrWhiteSpace($WorkspaceRoot)) {
    return (Resolve-Path -LiteralPath $WorkspaceRoot).Path
  }
  if ($PSScriptRoot) {
    return (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..\..")).Path
  }
  return (Get-Location).Path
}

$WorkspaceRoot = Get-WorkspaceRoot
if ([string]::IsNullOrWhiteSpace($InputDir)) {
  $InputDir = Join-Path $WorkspaceRoot (U "02_AI\u5206\u6790\u8f93\u5165\u5e93")
}

$workerScript = Join-Path $PSScriptRoot "Clean-And-Analyze-TranscriptDropBox.ps1"
$logDir = Join-Path $PSScriptRoot "logs"
New-Item -ItemType Directory -Path $InputDir -Force | Out-Null
New-Item -ItemType Directory -Path $logDir -Force | Out-Null

function Write-WatchLog {
  param([string]$Message)
  $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Message
  Write-Host $line
  Add-Content -LiteralPath (Join-Path $logDir "clean_analyze_watcher.log") -Value $line -Encoding UTF8
}

function Invoke-Worker {
  param([string]$Reason)
  $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
  $stdout = Join-Path $logDir "clean_analyze_$stamp.log"
  $stderr = Join-Path $logDir "clean_analyze_$stamp.err.log"
  $forceArg = if ($Force) { " -Force" } else { "" }
  $pendingArg = ($PendingDirNames | ForEach-Object { "`"$_`"" }) -join ","
  $command = "& `"$workerScript`" -WorkspaceRoot `"$WorkspaceRoot`" -InputDir `"$InputDir`" -PendingDirNames @($pendingArg)$forceArg"
  Write-WatchLog "Run clean+analysis: $Reason"
  $process = Start-Process -FilePath "powershell.exe" `
    -ArgumentList "-NoProfile -ExecutionPolicy Bypass -Command $command" `
    -WindowStyle Hidden `
    -RedirectStandardOutput $stdout `
    -RedirectStandardError $stderr `
    -PassThru
  $process.WaitForExit()
  Write-WatchLog "Worker exit code: $($process.ExitCode)"
}

Write-WatchLog "Watching: $InputDir"
Write-WatchLog "Worker: $workerScript"

if ($RunOnceFirst) {
  Invoke-Worker "initial scan"
}

$lastRun = Get-Date "2000-01-01"
while ($true) {
  $latest = Get-ChildItem -LiteralPath $InputDir -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object {
      if (@(".doc", ".docx", ".txt", ".md") -notcontains $_.Extension.ToLowerInvariant()) { return $false }
      $pathParts = $_.FullName -split '[\\/]'
      return [bool]($pathParts | Where-Object { $PendingDirNames -contains $_ })
    } |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1

  if ($null -ne $latest -and $latest.LastWriteTime -gt $lastRun) {
    Invoke-Worker "detected change: $($latest.FullName)"
    $lastRun = Get-Date
  }

  Start-Sleep -Seconds ([Math]::Max(5, $ScanIntervalSeconds))
}

