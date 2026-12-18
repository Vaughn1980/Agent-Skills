#requires -Version 5.1
[CmdletBinding()]
param(
    [string]$InputImage,
    [string]$InputSvg,
    [string]$RecognizedSvg,
    [string]$TextManifest,
    [Parameter(Mandatory = $true)][string]$OutputRoot,
    [ValidateSet('ppt', 'ai')][string]$Application = 'ppt',
    [ValidateSet('powerpoint','wps')][string]$HostApplication,
    [ValidateSet('live', 'file')][string]$Mode = 'live',
    [ValidateRange(0, 10000)][int]$StepDelayMs = 0,
    [ValidateSet('manual', 'final', 'checkpoints')][string]$SaveMode = 'manual',
    [string]$InputPptx,
    [ValidateRange(0, 1000000)][int]$SlideIndex = 0,
    [string]$JobName
)
$ErrorActionPreference = 'Stop'
$skillRoot = Split-Path -Parent $PSScriptRoot
$profileFile = Join-Path $skillRoot 'runtime-profile.json'
$pythonExe = $null
if (Test-Path -LiteralPath $profileFile) {
    $profile = Get-Content -LiteralPath $profileFile -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($profile.pythonExecutable -and (Test-Path -LiteralPath $profile.pythonExecutable)) {
        $pythonExe = [string]$profile.pythonExecutable
    }
}
if (-not $pythonExe) {
    $candidate = Join-Path $skillRoot '.venv/Scripts/python.exe'
    if (Test-Path -LiteralPath $candidate) { $pythonExe = $candidate }
    else { $pythonExe = (Get-Command python -ErrorAction Stop).Source }
}
$arguments = @('-X', 'utf8', (Join-Path $PSScriptRoot 'run_image_ppt.py'), '--output-root', $OutputRoot, '--application', $Application, '--slide-index', [string]$SlideIndex)
$arguments += @('--mode', $Mode, '--step-delay-ms', [string]$StepDelayMs)
$arguments += @('--save-mode', $SaveMode)
if ($HostApplication) { $arguments += @('--host-application', $HostApplication) }
if ($InputImage) { $arguments += @('--input-image', $InputImage) }
if ($InputSvg) { $arguments += @('--input-svg', $InputSvg) }
if ($RecognizedSvg) { $arguments += @('--recognized-svg', $RecognizedSvg) }
if ($TextManifest) { $arguments += @('--text-manifest', $TextManifest) }
if ($InputPptx) { $arguments += @('--input-pptx', $InputPptx) }
if ($JobName) { $arguments += @('--job-name', $JobName) }
& $pythonExe @arguments
exit $LASTEXITCODE
