#!/usr/bin/env pwsh
# MailTemplaterCLI - Complete Test Suite Runner
# Runs all Pester tests and displays comprehensive summary

param(
    [string]$TestPath = "$PSScriptRoot/test",
    [ValidateSet("Minimal", "Normal", "Detailed")][string]$OutputFormat = "Normal"
)

# Ensure Pester is loaded
Import-Module Pester -Force

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "  MailTemplaterCLI Test Suite" -ForegroundColor Cyan
Write-Host "========================================`n" -ForegroundColor Cyan

# Run all tests
$result = Invoke-Pester -Path $TestPath -Output $OutputFormat -PassThru

# Display summary
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "  Test Summary" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Total Tests:       $($result.Tests.Count)"
Write-Host "Passed:            $($result.Passed.Count)" -ForegroundColor Green
Write-Host "Failed:            $($result.Failed.Count)" -ForegroundColor $(if ($result.Failed.Count -eq 0) { "Green" } else { "Red" })
Write-Host "Skipped:           $($result.Skipped.Count)"
Write-Host ""

exit $(if ($result.Failed.Count -eq 0) { 0 } else { 1 })
