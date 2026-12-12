<#
.SYNOPSIS
Uninstall Consultant Agent (ca) from Antigravity (AGY) and/or Claude Code (CC).
#>
[CmdletBinding()]
param(
    [ValidateSet("all", "agy", "cc")]
    [string]$Target = "all"
)

$ErrorActionPreference = "Stop"

if ($Target -in @("all", "agy")) {
    $AgyPluginDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\consultant-agent"
    if (Test-Path $AgyPluginDir) {
        Remove-Item -Recurse -Force $AgyPluginDir
        Write-Host "Removed AGY plugin: $AgyPluginDir" -ForegroundColor Yellow
    }
}

if ($Target -in @("all", "cc")) {
    $CcRoot = Join-Path $env:USERPROFILE ".claude"
    $CcSkills = Join-Path $CcRoot "skills"
    $CcCommands = Join-Path $CcRoot "commands\ca"
    $CcAgents = Join-Path $CcRoot "agents"

    foreach ($skill in @(
        "ca-deck-orchestrator",
        "ca-storyline",
        "ca-md-to-slides",
        "ca-visual-design",
        "ca-speaker-notes",
        "ca-deck-polisher"
    )) {
        $p = Join-Path $CcSkills $skill
        if (Test-Path $p) {
            $item = Get-Item $p -Force
            if ($item.LinkType) {
                cmd /c rmdir "`"$p`"" | Out-Null
            } else {
                Remove-Item -Recurse -Force $p
            }
            Write-Host "Removed CC skill: $skill"
        }
    }

    if (Test-Path $CcCommands) {
        Remove-Item -Recurse -Force $CcCommands
        Write-Host "Removed CC commands: $CcCommands"
    }

    foreach ($agent in @("vlm-layout-critic.md", "exec-qa-critic.md")) {
        $ap = Join-Path $CcAgents $agent
        if (Test-Path $ap) {
            Remove-Item -Force $ap
            Write-Host "Removed CC agent: $agent"
        }
    }

    $ClaudeCmd = Get-Command claude -ErrorAction SilentlyContinue
    if ($ClaudeCmd) {
        $prevPref = $ErrorActionPreference
        $ErrorActionPreference = "Continue"
        & claude mcp remove -s user consultant_agent *> $null
        $ErrorActionPreference = $prevPref
        Write-Host "Unregistered CC MCP server: consultant_agent"
    }
}

Write-Host "Uninstall complete." -ForegroundColor Cyan
