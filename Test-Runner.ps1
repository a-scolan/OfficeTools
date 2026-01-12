# Script d'exécution des tests Pester
# Usage: .\Run-Tests.ps1

[CmdletBinding()]
param(
    [string]$TestPath,
    [switch]$ShowPassedTests,
    [string]$OutputFormat = "Normal" # Normal, Detailed, Diagnostic
)

# Déterminer le chemin du script
$scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $TestPath) {
    $TestPath = Join-Path $scriptRoot "test"
}

# Vérifier que Pester 5+ est installé
$pester = Get-Module -ListAvailable -Name Pester | Where-Object { $_.Version -ge [version]"5.0.0" } | Select-Object -First 1

if (-not $pester) {
    Write-Host "Installation de Pester 5+..." -ForegroundColor Yellow
    # Désinstaller les anciennes versions d'abord
    $oldPester = Get-Module -ListAvailable -Name Pester | Where-Object { $_.Version -lt [version]"5.0.0" }
    if ($oldPester) {
        Write-Host "  Suppression des anciennes versions de Pester..." -ForegroundColor Gray
        $oldPester | ForEach-Object { Uninstall-Module -Name Pester -RequiredVersion $_.Version -Force -ErrorAction SilentlyContinue }
    }
    Install-Module -Name Pester -Scope CurrentUser -MinimumVersion 5.0.0 -Force -SkipPublisherCheck -AllowClobber
}

Import-Module Pester -MinimumVersion 5.0.0 -Force

# Récupérer explicitement les fichiers de test pour éviter le scan global
$testFiles = Get-ChildItem -Path $TestPath -Filter "*.Tests.ps1" -File

if ($testFiles.Count -eq 0) {
    Write-Host "Aucun fichier de test trouvé dans $TestPath" -ForegroundColor Red
    exit 1
}

$config = New-PesterConfiguration
$config.Run.Path = $testFiles.FullName
$config.Run.PassThru = $true
$config.Output.Verbosity = $OutputFormat
$config.Should.ErrorAction = 'Continue'

if ($ShowPassedTests) {
    $config.Output.Verbosity = 'Detailed'
}

$config.TestResult.Enabled = $true
$config.TestResult.OutputFormat = 'NUnitXml'
$config.TestResult.OutputPath = Join-Path $scriptRoot "test-results\results.xml"

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "  Tests MailTemplater CLI PowerShell" -ForegroundColor Cyan
Write-Host "========================================`n" -ForegroundColor Cyan

# Supprimer les erreurs d'accès système pendant l'exécution
$ErrorActionPreference = 'SilentlyContinue'
$result = Invoke-Pester -Configuration $config
$ErrorActionPreference = 'Continue'

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "  Résumé" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Total:   $($result.TotalCount)" -ForegroundColor White
Write-Host "Passés:  $($result.PassedCount)" -ForegroundColor Green
Write-Host "Échoués: $($result.FailedCount)" -ForegroundColor $(if ($result.FailedCount -eq 0) { "Green" } else { "Red" })
Write-Host "Ignorés: $($result.SkippedCount)" -ForegroundColor Yellow
Write-Host "Durée:   $($result.Duration)`n" -ForegroundColor White

exit $result.FailedCount
