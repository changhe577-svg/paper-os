<#
.SYNOPSIS
    一键安装 paper-os Skill 到本机 Claude Code / Antigravity / Codex / Cursor 技能目录。
    默认运行在安全只读预览模式（Dry-Run）；传入 -Apply 才会真正执行复制，覆盖前自动备份旧版本，
    自动清理超过 -KeepBackups（默认 5 份）的历史备份，且排除 __pycache__ / *.pyc。
.EXAMPLE
    .\scripts\install.ps1
    .\scripts\install.ps1 -Target claude -Apply
    .\scripts\install.ps1 -Target antigravity -Apply
    .\scripts\install.ps1 -Target all -Apply -KeepBackups 5
#>
[CmdletBinding()]
param(
    [switch]$Apply,
    [ValidateSet("antigravity", "claude", "codex", "cursor", "all")]
    [string]$Target = "claude",
    [ValidateRange(1, 100)]
    [int]$KeepBackups = 5
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$SkillsRoot = Join-Path $RepoRoot "skills"
$BackupRoot = Join-Path $env:USERPROFILE ".paper-os-backups"
$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$SkillNames = @(
    "paper-os"
)

$TargetMap = @{
    "antigravity" = Join-Path $env:USERPROFILE ".gemini\config\skills"
    "claude"      = Join-Path $env:USERPROFILE ".claude\skills"
    "codex"       = Join-Path $env:USERPROFILE ".codex\skills"
    "cursor"      = Join-Path $env:USERPROFILE ".cursor\skills"
}

$Targets = if ($Target -eq "all") { @("antigravity", "claude", "codex", "cursor") } else { @($Target) }

Write-Host "=== Paper OS Skill Installer ===" -ForegroundColor Cyan
Write-Host ("Mode: {0}" -f ($(if ($Apply) { "APPLY (backing up existing installs before copying; keeping latest $KeepBackups backups)" } else { "DRY-RUN (read-only preview; pass -Apply to install)" })))

foreach ($t in $Targets) {
    $destRoot = $TargetMap[$t]
    Write-Host "`n[Target: $t] -> $destRoot" -ForegroundColor Yellow
    foreach ($sk in $SkillNames) {
        $src = Join-Path $SkillsRoot $sk
        $dst = Join-Path $destRoot $sk
        if (-not (Test-Path (Join-Path $src "SKILL.md"))) {
            Write-Warning "Skip missing skill: $src"
            continue
        }
        $backupParent = Join-Path $BackupRoot $t
        $backupTarget = Join-Path $backupParent ("{0}_{1}" -f $sk, $Timestamp)
        if ($Apply) {
            if (-not (Test-Path -LiteralPath $destRoot)) {
                New-Item -ItemType Directory -Path $destRoot -Force | Out-Null
            }
            if (Test-Path -LiteralPath $dst) {
                if (-not (Test-Path -LiteralPath $backupParent)) {
                    New-Item -ItemType Directory -Path $backupParent -Force | Out-Null
                }
                if (Test-Path -LiteralPath $backupTarget) {
                    $backupTarget = "{0}_{1}" -f $backupTarget, $PID
                }
                Move-Item -LiteralPath $dst -Destination $backupTarget -Force
                Write-Host "  [BACKUP] Existing $dst -> $backupTarget" -ForegroundColor DarkYellow
                # 清理超出保留上限的历史备份
                $existingBackups = Get-ChildItem -LiteralPath $backupParent -Directory -Filter ("{0}_*" -f $sk) |
                    Sort-Object LastWriteTime -Descending
                if ($existingBackups.Count -gt $KeepBackups) {
                    foreach ($old in ($existingBackups | Select-Object -Skip $KeepBackups)) {
                        Remove-Item -LiteralPath $old.FullName -Recurse -Force
                        Write-Host "  [PRUNE] Removed old backup $($old.FullName) (keeping latest $KeepBackups)" -ForegroundColor DarkGray
                    }
                }
            }
            Copy-Item -Path $src -Destination $dst -Recurse -Force
            # 清理不应随包安装的 Python 字节码缓存（严禁 -LiteralPath 与 -Include 联用，PS 5.1 会忽略 -Include 误删全部文件）
            Get-ChildItem -LiteralPath $dst -Recurse -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -eq "__pycache__" } |
                Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
            Get-ChildItem -LiteralPath $dst -Recurse -File -ErrorAction SilentlyContinue |
                Where-Object { $_.Extension -in @(".pyc", ".pyo") } |
                Remove-Item -Force -ErrorAction SilentlyContinue
            if (-not (Test-Path -LiteralPath (Join-Path $dst "SKILL.md"))) {
                throw "安装自检失败：目标目录缺少 SKILL.md ($dst)"
            }
            Write-Host "  [OK] Installed $sk -> $dst" -ForegroundColor Green
        } else {
            if (Test-Path -LiteralPath $dst) {
                Write-Host "  [DRY-RUN] Would back up existing $dst -> $backupTarget, then copy $sk (excluding __pycache__)"
            } else {
                Write-Host "  [DRY-RUN] Would copy $sk -> $dst (excluding __pycache__)"
            }
        }
    }
}

if (-not $Apply) {
    Write-Host "`nNext: run .\scripts\install.ps1 -Target $Target -Apply to install." -ForegroundColor DarkGray
}
