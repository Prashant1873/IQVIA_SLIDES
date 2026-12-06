<#
.SYNOPSIS
    Install the iqvia-pitch-deck skill for Antigravity, Claude Code, and/or Codex CLI on Windows.
.PARAMETER Target
    One of: antigravity, claude, codex, all (default: all)
.PARAMETER Scope
    user (default, installs to $HOME\.agents / .claude / .codex) or project (installs to current directory)
#>
param(
    [ValidateSet("antigravity", "claude", "codex", "all")]
    [string]$Target = "all",

    [ValidateSet("user", "project")]
    [string]$Scope = "user"
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$SourceSkill = Join-Path $ScriptDir "skills\iqvia-pitch-deck"

if (-not (Test-Path $SourceSkill)) {
    throw "Skill folder not found at $SourceSkill"
}

$BaseDir = if ($Scope -eq "user") { $env:USERPROFILE } else { (Get-Location).Path }

$TargetsMap = @{
    antigravity = Join-Path $BaseDir ".agents\skills\iqvia-pitch-deck"
    claude      = Join-Path $BaseDir ".claude\skills\iqvia-pitch-deck"
    codex       = Join-Path $BaseDir ".codex\skills\iqvia-pitch-deck"
}

$Selected = if ($Target -eq "all") { @("antigravity", "claude", "codex") } else { @($Target) }

foreach ($t in $Selected) {
    $Dest = $TargetsMap[$t]
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Dest) | Out-Null
    if (Test-Path $Dest) { Remove-Item -Recurse -Force $Dest }
    Copy-Item -Recurse -Force $SourceSkill $Dest
    Write-Host "[OK] Installed iqvia-pitch-deck for $t -> $Dest"
}

Write-Host "`nDone! Make sure python-pptx and lxml are installed: pip install python-pptx lxml"
