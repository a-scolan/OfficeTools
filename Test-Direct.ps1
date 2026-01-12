# Script de test direct (à exécuter dans un terminal PowerShell interactif)
# Usage: .\test-direct.ps1

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

Write-Host "`nImport du module MailTemplaterCLI..." -ForegroundColor Cyan
Import-Module "$PSScriptRoot/src/MailTemplaterCLI.psm1" -Force

Write-Host "Test de connexion Graph..." -ForegroundColor Cyan
Connect-MailTemplaterGraph -AuthMode Interactive -Verbose

Write-Host "`nRécupération des membres de la team 'Engineering'..." -ForegroundColor Cyan
Get-MailTemplaterTeamMembers -TeamName 'Engineering' -OutFile './outputs/members/test.csv' -Format csv -Verbose

Write-Host "`nTerminé! Vérifiez ./outputs/members/test.csv" -ForegroundColor Green

