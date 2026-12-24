<#
.SYNOPSIS
    一键安装 Personal Agent Skills 到本机 Antigravity / Claude Code / Codex / Cursor 技能目录。
    默认运行在安全只读预览模式（Dry-Run）；传入 -Apply 才会真正执行复制。
.EXAMPLE
    .\scripts\install.ps1
    .\scripts\install.ps1 -Target antigravity -Apply
    .\scripts\install.ps1 -Target all -Apply
#>
param(
    [switch]$Apply,
    [ValidateSet("antigravity", "claude", "codex", "cursor", "all")]
    [string]$Target = "antigravity"
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$SkillsRoot = Join-Path $RepoRoot "skills"
$SkillNames = @(
    "my-collab-protocol",
    "zero-format-loss-docx",
    "multi-model-triage",
    "course-cram-distiller"
)

$TargetMap = @{
    "antigravity" = Join-Path $env:USERPROFILE ".gemini\config\skills"
    "claude"      = Join-Path $env:USERPROFILE ".claude\skills"
    "codex"       = Join-Path $env:USERPROFILE ".codex\skills"
    "cursor"      = Join-Path $env:USERPROFILE ".cursor\skills"
}

$Targets = if ($Target -eq "all") { @("antigravity", "claude", "codex", "cursor") } else { @($Target) }

Write-Host "=== Personal Agent Skills Installer ===" -ForegroundColor Cyan
Write-Host ("Mode: {0}" -f ($(if ($Apply) { "APPLY (copying files)" } else { "DRY-RUN (read-only preview; pass -Apply to install)" })))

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
        if ($Apply) {
            if (-not (Test-Path -LiteralPath $destRoot)) {
                New-Item -ItemType Directory -Path $destRoot -Force | Out-Null
            }
            if (Test-Path -LiteralPath $dst) {
                Remove-Item -LiteralPath $dst -Recurse -Force
            }
            Copy-Item -Path $src -Destination $dst -Recurse -Force
            Write-Host "  [OK] Installed $sk -> $dst" -ForegroundColor Green
        } else {
            Write-Host "  [DRY-RUN] Would copy $sk -> $dst"
        }
    }
}

if (-not $Apply) {
    Write-Host "`nNext: run .\scripts\install.ps1 -Target $Target -Apply to install." -ForegroundColor DarkGray
}
