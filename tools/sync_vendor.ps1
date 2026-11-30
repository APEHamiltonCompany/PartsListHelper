param(
    [string]$WireDiagramRepo = 'C:\repos\Wiring_Diagram_Generation_App-PartsList',
    [string]$ProjectHubRepo = 'C:\repos\Projects\ProjectHub'
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$sourceCheck = Join-Path $WireDiagramRepo 'app\so_cpr_check'
$targetCheck = Join-Path $root 'app\check\so_cpr_check'

if (-not (Test-Path -LiteralPath $sourceCheck)) {
    throw "Vendored source not found: $sourceCheck"
}

New-Item -ItemType Directory -Force -Path $targetCheck | Out-Null
Copy-Item -Path (Join-Path $sourceCheck '*.py') -Destination $targetCheck -Force
Copy-Item -Path (Join-Path $WireDiagramRepo 'app\cpr_check.py') -Destination (Join-Path $root 'app\check\cpr_check.py') -Force
Write-Host "Vendored so_cpr_check and cpr_check from $WireDiagramRepo"

$contextSource = Join-Path $root 'app\project_context.py'
Copy-Item -Path $contextSource -Destination (Join-Path $WireDiagramRepo 'app\project_context.py') -Force
Write-Host "Copied project_context.py to $(Join-Path $WireDiagramRepo 'app\project_context.py')"

$hubTarget = Join-Path $ProjectHubRepo 'tracker\project_context.py'
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $hubTarget) | Out-Null
Copy-Item -Path $contextSource -Destination $hubTarget -Force
Write-Host "Copied project_context.py to $hubTarget"
