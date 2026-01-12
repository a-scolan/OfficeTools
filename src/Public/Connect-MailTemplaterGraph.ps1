function Connect-MailTemplaterGraph {
    [CmdletBinding()]
    param(
        [ValidateSet("DeviceCode", "Interactive")]
        [string]$AuthMode = "DeviceCode",
        [string[]]$Scopes = @(
            "Mail.Send",
            "User.ReadBasic.All",
            "Team.ReadBasic.All",
            "TeamMember.Read.All",
            "offline_access"
        ),
        [int]$RetryCount = 1,
        [int]$RetryDelaySec = 5
    )

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        throw "Module Microsoft.Graph.Authentication manquant. Installez-le en scope CurrentUser (ou Microsoft.Graph méta)."
    }

    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

    $attempt = 0
    $connected = $false
    while (-not $connected -and $attempt -le $RetryCount) {
        try {
            if ($AuthMode -eq "DeviceCode") {
                Write-Host "`n[Auth] Device Code flow - suivez les instructions ci-dessous :" -ForegroundColor Cyan
                Connect-MgGraph -Scopes $Scopes -UseDeviceCode -ErrorAction Stop -NoWelcome
            } else {
                Write-Host "`n[Auth] Interactive flow - navigateur en cours d'ouverture..." -ForegroundColor Cyan
                Connect-MgGraph -Scopes $Scopes -ErrorAction Stop -NoWelcome
            }
            $connected = $true
            Write-Host "[Auth] Connexion réussie.`n" -ForegroundColor Green
            break
        } catch {
            if ($AuthMode -eq "DeviceCode" -and $attempt -lt $RetryCount) {
                Write-Warning "Device Code retry $($attempt + 1)/$RetryCount"
                Start-Sleep -Seconds $RetryDelaySec
                $attempt++
                continue
            }

            if ($AuthMode -eq "DeviceCode") {
                Write-Warning "Device Code échoué après $RetryCount tentative(s), basculement en Interactive."
                try {
                    Write-Host "`n[Auth] Interactive flow - navigateur en cours d'ouverture..." -ForegroundColor Cyan
                    Connect-MgGraph -Scopes $Scopes -ErrorAction Stop -NoWelcome
                    $connected = $true
                    Write-Host "[Auth] Connexion réussie.`n" -ForegroundColor Green
                    break
                } catch {
                    throw $_
                }
            }

            throw $_
        }
    }

    if (-not $connected) {
        throw "Connexion Graph échouée."
    }

    Get-MgContext
}
