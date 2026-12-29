# paper-revision skill - Python interpreter resolver and runner.
#
# This environment has no python on PATH (only the WindowsApps Store alias) and
# lxml exists only inside standalone runtimes, so this helper probes a candidate
# list, verifies that `from lxml import etree` works (the ABI-sensitive part),
# then runs the target script.
#
# ASCII-ONLY ON PURPOSE: Windows PowerShell 5.1 reads a BOM-less .ps1 file using
# the system ANSI code page (GBK on a Chinese Windows). Non-ASCII text here can
# then swallow quote characters and break parsing. Keep Chinese documentation in
# SKILL.md instead of in this file.
#
# Usage (no param block, so flags pass through verbatim):
#   .\run.ps1 inspect_docx.py "..\..\student\paper.docx"
#   .\run.ps1 verify_revision.py "paper_fixed.docx" --config task.json
#
# Set DSH_PAPER_PYTHON to force a specific interpreter.

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

if ($args.Count -lt 1) {
    Write-Host 'Usage: run.ps1 <script.py> [args...]'
    Write-Host 'Example: run.ps1 verify_revision.py paper.docx --config task.json'
    exit 2
}

$scriptPath = $args[0]
if (-not (Test-Path -LiteralPath $scriptPath)) {
    $cand = Join-Path $here $scriptPath
    if (Test-Path -LiteralPath $cand) { $scriptPath = $cand }
}
if (-not (Test-Path -LiteralPath $scriptPath)) {
    Write-Host ("Script not found: " + $args[0])
    exit 2
}
$scriptPath = (Resolve-Path -LiteralPath $scriptPath).Path

$rest = @()
if ($args.Count -gt 1) { $rest = $args[1..($args.Count - 1)] }

# Third-party site-packages that ship a matching lxml (cp312 / cp313 build).
# Only ever paired with an interpreter of the SAME minor version: the lxml
# package imports fine under a mismatched ABI but `from lxml import etree`
# fails, which is exactly what the probe below now tests.
$extraSites = @()
$runtimeSite = Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\Lib\site-packages'
$legacyRuntimeSite = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\Lib\site-packages'
$workbuddySite = Join-Path $env:USERPROFILE '.workbuddy\binaries\python\envs\default\Lib\site-packages'
foreach ($s in @($runtimeSite, $legacyRuntimeSite, $workbuddySite)) {
    if (Test-Path -LiteralPath $s) { $extraSites += $s }
}

$candidates = @()

function Add-Candidate([string]$exe, [string]$pyPath) {
    if ($exe -and (Test-Path -LiteralPath $exe)) {
        $script:candidates += [pscustomobject]@{ Exe = $exe; PyPath = $pyPath }
    }
}

# 1. explicit override
if ($env:DSH_PAPER_PYTHON) { Add-Candidate $env:DSH_PAPER_PYTHON '' }

# 2. python on PATH, if it actually works
$onPath = Get-Command python -ErrorAction SilentlyContinue
if ($onPath) { Add-Candidate $onPath.Source '' }

# 3. standalone runtimes that already ship lxml (preferred: no PYTHONPATH needed)
#    dsh-* replaced the older codex-* runtime directory (renamed around 2026-10).
$runtimePy = Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe'
Add-Candidate $runtimePy ''
$legacyRuntimePy = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe'
Add-Candidate $legacyRuntimePy ''

# 4. interpreter bundled with WorkBuddy (also ships lxml)
$wb = Join-Path $env:USERPROFILE '.workbuddy\binaries\python\envs\default\Scripts\python.exe'
Add-Candidate $wb ''

# 5. uv-installed interpreters, with a neighbouring lxml site-packages
$uvRoot = Join-Path $env:APPDATA 'uv\python'
if (Test-Path -LiteralPath $uvRoot) {
    $uv = Get-ChildItem -LiteralPath $uvRoot -Directory -ErrorAction SilentlyContinue |
        Sort-Object Name -Descending |
        ForEach-Object { Join-Path $_.FullName 'python.exe' }
    foreach ($exe in $uv) {
        Add-Candidate $exe ''
        foreach ($site in $extraSites) { Add-Candidate $exe $site }
    }
}

# 6. interpreters bundled with other tools
Add-Candidate 'C:\Program Files\LibreOffice\program\python.exe' ''

if ($candidates.Count -eq 0) {
    Write-Host 'No candidate interpreter found. Set DSH_PAPER_PYTHON to one.'
    exit 3
}

$chosen = $null
foreach ($c in $candidates) {
    $env:PYTHONPATH = $c.PyPath
    try {
        # Probe the C extension, not just the package: a cp313 lxml on a cp314
        # interpreter passes `import lxml` and then dies on `etree`.
        $probe = 'from lxml import etree; import sys; assert etree.LXML_VERSION; sys.exit(0)'
        & $c.Exe -X utf8 -c $probe 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) { $chosen = $c; break }
    } catch {
        continue
    }
}

if (-not $chosen) {
    Write-Host 'Found interpreters but none can import lxml.etree. Candidates:'
    foreach ($c in $candidates) {
        Write-Host ("  " + $c.Exe + "  PYTHONPATH=" + $c.PyPath)
    }
    exit 3
}

Write-Host ("[run.ps1] python = " + $chosen.Exe)
if ($chosen.PyPath) { Write-Host ("[run.ps1] PYTHONPATH = " + $chosen.PyPath) }

$env:PYTHONPATH = $chosen.PyPath
& $chosen.Exe -X utf8 $scriptPath @rest
exit $LASTEXITCODE
