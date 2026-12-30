#requires -Version 5.1
# Run with: powershell.exe -NoProfile -File .\tests\CygateScriptWPF.Tests.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$source = Join-Path $root 'CygateScript.ps1'
$target = Join-Path $root 'CygateScriptWPF.ps1'

function Assert-True {
    param ([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

Assert-True (Test-Path -LiteralPath $source -PathType Leaf) 'CygateScript.ps1 must exist.'
Assert-True (Test-Path -LiteralPath $target -PathType Leaf) 'CygateScriptWPF.ps1 must exist.'

$sourceBytes = [System.IO.File]::ReadAllBytes($source)
$targetBytes = [System.IO.File]::ReadAllBytes($target)
Assert-True ([System.Linq.Enumerable]::SequenceEqual($sourceBytes, $targetBytes)) 'CygateScriptWPF.ps1 must contain every CygateScript.ps1 feature.'

$tokens = $null
$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($target, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
$functionNames = @($ast.FindAll({
    param ($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst]
}, $true) | ForEach-Object { $_.Name })

foreach ($functionName in @(
    'Main',
    'Show-MainForm_psf',
    'Show-filebackup_psf',
    'Show-BigramBackupFolder_psf',
    'Show-Inventory_psf',
    'Show-TLScheck_psf',
    'Show-SQLTools_psf',
    'Show-CleanUp_psf',
    'Show-Tools_psf',
    'Show-StopAndStart_psf',
    'Show-About_psf'
)) {
    Assert-True ($functionName -in $functionNames) "Missing complete-script function: $functionName"
}

Write-Output 'PASS: CygateScriptWPF.ps1 matches CygateScript.ps1 and retains all feature functions.'
