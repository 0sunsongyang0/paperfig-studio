# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
#
# One-shot setup on Windows (PowerShell 5.1+): MCP server + CLI + Claude skill + PPT tools + fonts.
# Flow2API is NOT required. Nothing here needs administrator rights.
#
#   powershell -ExecutionPolicy Bypass -File .\install.ps1          install / register
#   powershell -ExecutionPolicy Bypass -File .\install.ps1 -Check   report only; change nothing
#
# Not exercised in this repo's CI (developed on Linux) - please report problems.
param([switch]$Check)
$ErrorActionPreference = 'Stop'

$Repo  = Split-Path -Parent $MyInvocation.MyCommand.Path
$Data  = if ($env:TOPCONF_FIGURE_HOME) { $env:TOPCONF_FIGURE_HOME } else { Join-Path $HOME '.local\share\topconf-figure' }
$Skill = Join-Path $Repo 'skill\topconf-figure'
$Venv  = Join-Path $Data 'venv'
$VPy   = Join-Path $Venv 'Scripts\python.exe'

function Say([string]$m) { Write-Host "`n== $m" }
function Run([string]$exe, [string[]]$argv) {
    if ($Check) { Write-Host "  (would run) $exe $($argv -join ' ')"; return }
    Write-Host "  > $exe $($argv -join ' ')"
    & $exe @argv
    if ($LASTEXITCODE -ne 0) { throw "$exe failed with exit code $LASTEXITCODE" }
}

Say '1/7 Node.js'
if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
    throw 'Node.js >= 18 not found: install it from https://nodejs.org, then re-run this script'
}
Write-Host "  node $(node -v)"

Say '2/7 npm dependencies'
if (Test-Path (Join-Path $Repo 'node_modules\@modelcontextprotocol')) { Write-Host '  already installed' }
else { Run 'npm' @('--prefix', $Repo, 'install') }

Say '3/7 retrieval data (CLIP model + index, ~85 MB, one-time)'
$hasData = (Test-Path $Data) -and ($null -ne (Get-ChildItem $Data -Force -ErrorAction SilentlyContinue | Select-Object -First 1))
if ($hasData) { Write-Host "  present in $Data" }
else { Run 'node' @((Join-Path $Repo 'src\cli.mjs'), 'setup') }

Say "4/7 Python environment for the PPT tools ($Venv)"
$launcher = $null
if (Get-Command py -ErrorAction SilentlyContinue) { $launcher = @('py', '-3') }
elseif (Get-Command python -ErrorAction SilentlyContinue) { $launcher = @('python') }
else { throw 'Python 3.9+ not found: install it from https://www.python.org (tick "Add to PATH"), then re-run' }
if (-not (Test-Path $VPy)) {
    $rest = @()
    if ($launcher.Count -gt 1) { $rest = $launcher[1..($launcher.Count - 1)] }
    Run $launcher[0] ($rest + @('-m', 'venv', $Venv))
}
# pywin32 lets figkit render-check slides in PowerPoint or WPS through COM
Run $VPy @('-m', 'pip', 'install', '-q', 'python-pptx', 'pillow', 'numpy', 'lxml', 'fonttools', 'pypdfium2', 'pypdf', 'pywin32')

Say '5/7 fonts (Liberation Serif / Sans, Roboto; Noto CJK SC subsets only if no Songti/Heiti font) for the current user'
$FontDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
$RegKey  = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts'
$FigKit  = Join-Path $Skill 'scripts\figkit.py'
# figkit decides: every Latin font, and a CJK subset only when no font of its class (SimSun / SimHei ...) is installed
$List = @()
if (Test-Path $VPy) { $List = @(& $VPy $FigKit fonts --install-list 2>$null | Where-Object { $_ }) }
if ($List.Count -eq 0) { $List = @(Get-ChildItem (Join-Path $Repo 'fonts') -Filter '*.ttf' | ForEach-Object { $_.FullName }) }
foreach ($path in $List) {
    $f = Get-Item -LiteralPath $path
    $sys = Join-Path $env:WINDIR ('Fonts\' + $f.Name)
    $dst = Join-Path $FontDir $f.Name
    if ((Test-Path $sys) -or (Test-Path $dst)) { Write-Host "  $($f.Name): already installed"; continue }
    if ($Check) { Write-Host "  (would install) $($f.Name)"; continue }
    New-Item -ItemType Directory -Force -Path $FontDir | Out-Null
    Copy-Item -LiteralPath $f.FullName -Destination $dst
    if (-not (Test-Path $RegKey)) { New-Item -Path $RegKey -Force | Out-Null }
    $kind = if ($f.Extension -eq '.otf') { 'OpenType' } else { 'TrueType' }
    New-ItemProperty -Path $RegKey -Name "$($f.BaseName) ($kind)" -Value $dst -PropertyType String -Force | Out-Null
    Write-Host "  installed $($f.Name)"
}
if (Test-Path $VPy) { & $VPy $FigKit fonts | ForEach-Object { Write-Host "  $_" } }
Write-Host '  (restart PowerPoint / WPS / LibreOffice if they were open, so they see new fonts)'

Say '6/7 skills (topconf-figure, ppt-paper-style), CLI and MCP registration'
foreach ($sk in @('topconf-figure', 'ppt-paper-style')) {
    $SkillSrc = Join-Path $Repo ('skill\' + $sk)
    $SkillDst = Join-Path $HOME ('.claude\skills\' + $sk)
    if (Test-Path $SkillDst) { Write-Host "  skill: $SkillDst" }
    elseif ($Check) { Write-Host "  (would link) $SkillDst -> $SkillSrc" }
    else {
        New-Item -ItemType Directory -Force -Path (Split-Path $SkillDst) | Out-Null
        New-Item -ItemType Junction -Path $SkillDst -Target $SkillSrc | Out-Null      # junctions need no admin rights
        Write-Host "  skill linked: $SkillDst"
    }
}
Write-Host "  CLI: $(Join-Path $Repo 'bin\topconf-figure.cmd')  (add $(Join-Path $Repo 'bin') to PATH to call it anywhere)"
$Server = Join-Path $Repo 'src\server.mjs'
if (Get-Command claude -ErrorAction SilentlyContinue) {
    $listed = (& claude mcp list 2>$null) -join "`n"
    if ($listed -match '(?m)^topconf-figure:') { Write-Host '  MCP: registered' }
    else { Run 'claude' @('mcp', 'add', '-s', 'user', 'topconf-figure', '--', 'node', $Server) }
} else {
    Write-Host '  claude CLI not found - add this to your MCP client config:'
    Write-Host ('    "topconf-figure": {"command": "node", "args": ["' + ($Server -replace '\\', '\\') + '"]}')
}

Say '7/7 checks'
if (Test-Path $VPy) { & $VPy (Join-Path $Skill 'scripts\check_env.py') }
else { Write-Host '  (run again without -Check to create the Python environment)' }

Write-Host "`nDone. In Claude Code: /topconf-figure, /ppt-paper-style  (Flow2API optional; see docs\DEPLOYMENT.md)."
