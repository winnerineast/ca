<#
.SYNOPSIS
Install Consultant Agent (ca) into Antigravity (AGY) and/or Claude Code (CC).
#>
[CmdletBinding()]
param(
    [ValidateSet("all", "agy", "cc")]
    [string]$Target = "all"
)

$ErrorActionPreference = "Stop"
$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path

Write-Host "=== Consultant Agent Installer ===" -ForegroundColor Cyan
Write-Host "Repository: $RepoRoot"

Push-Location $RepoRoot
try {
    Write-Host "[1/4] Syncing Python environment with uv..."
    $prevPref = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    & uv sync --extra dev
    $syncExit = $LASTEXITCODE
    if ($syncExit -ne 0 -and (Test-Path ".venv\Scripts\ca.exe")) {
        & uv run --no-sync python -c "import ca, fastmcp, opendockit, kreuzberg, openpyxl, pptx" *> $null
        if ($LASTEXITCODE -eq 0) {
            Write-Warning "ca.exe is locked by an active host MCP process; editable src/ca is live and dependencies are present. Continuing installation (restart host MCP to pick up new tools)."
            $syncExit = 0
        }
    }
    $ErrorActionPreference = $prevPref
    if ($syncExit -ne 0) { throw "uv sync failed with exit code $syncExit" }

    Write-Host "[2/4] Building built-in 16:9 English MBB master template..."
    & uv run --no-sync python -m ca.templates.build_mbb_master
    if ($LASTEXITCODE -ne 0) { throw "build_mbb_master failed with exit code $LASTEXITCODE" }
}
finally {
    Pop-Location
}

$CaExe = Join-Path $RepoRoot ".venv\Scripts\ca.exe"
if (-not (Test-Path $CaExe)) {
    throw "Expected CLI executable not found at: $CaExe"
}

if ($Target -in @("all", "agy")) {
    Write-Host "[3/4] Installing Antigravity (AGY) plugin..."
    $AgyPluginDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\consultant-agent"
    New-Item -ItemType Directory -Force -Path $AgyPluginDir | Out-Null

    Copy-Item -Force (Join-Path $RepoRoot "plugin.json") (Join-Path $AgyPluginDir "plugin.json")

    $McpPayload = @{
        mcpServers = @{
            consultant_agent = @{
                command = $CaExe
                args    = @("mcp")
            }
        }
    } | ConvertTo-Json -Depth 5
    Set-Content -Path (Join-Path $AgyPluginDir "mcp_config.json") -Value $McpPayload -Encoding UTF8

    foreach ($sub in @("rules", "skills", "agents")) {
        $destSub = Join-Path $AgyPluginDir $sub
        if (Test-Path $destSub) {
            Remove-Item -Recurse -Force $destSub
        }
        Copy-Item -Recurse -Force (Join-Path $RepoRoot $sub) $destSub
    }
    Write-Host "  -> Installed AGY plugin at: $AgyPluginDir" -ForegroundColor Green
}

if ($Target -in @("all", "cc")) {
    Write-Host "[4/4] Installing Claude Code (CC) skills, commands, subagents, and MCP..."
    $CcRoot = Join-Path $env:USERPROFILE ".claude"
    $CcSkills = Join-Path $CcRoot "skills"
    $CcCommands = Join-Path $CcRoot "commands\ca"
    $CcAgents = Join-Path $CcRoot "agents"

    New-Item -ItemType Directory -Force -Path $CcSkills, $CcCommands, $CcAgents | Out-Null

    Get-ChildItem (Join-Path $RepoRoot "skills") -Directory | ForEach-Object {
        $skillName = $_.Name
        $destLink = Join-Path $CcSkills $skillName
        if (Test-Path $destLink) {
            $item = Get-Item $destLink -Force
            if ($item.LinkType) {
                cmd /c rmdir "`"$destLink`"" | Out-Null
            } else {
                Remove-Item -Recurse -Force $destLink
            }
        }
        New-Item -ItemType Junction -Path $destLink -Target $_.FullName | Out-Null
        Write-Host "  -> Linked skill: $skillName"
    }

    Copy-Item -Force (Join-Path $RepoRoot "commands\*.md") $CcCommands
    Copy-Item -Force (Join-Path $RepoRoot "agents\*.md") $CcAgents

    $ClaudeCmd = Get-Command claude -ErrorAction SilentlyContinue
    if ($ClaudeCmd) {
        $prevPref = $ErrorActionPreference
        $ErrorActionPreference = "Continue"
        & claude mcp remove -s user consultant_agent *> $null
        & claude mcp add -s user consultant_agent -- $CaExe mcp
        $mcpExit = $LASTEXITCODE
        $ErrorActionPreference = $prevPref
        if ($mcpExit -ne 0) {
            Write-Warning "claude mcp add exited with code $mcpExit"
        } else {
            Write-Host "  -> Registered MCP server 'consultant_agent' in Claude Code (user scope)." -ForegroundColor Green
        }
    } else {
        Write-Warning "claude CLI not found on PATH; skipped claude mcp add."
    }
}

Write-Host "Installation complete." -ForegroundColor Cyan
