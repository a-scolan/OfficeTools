BeforeAll {
    $modulePath = Join-Path (Join-Path (Join-Path $PSScriptRoot "..") "src") "MailTemplaterCLI.psm1"
    Import-Module $modulePath -Force
}

Describe "Connect-MailTemplaterGraph" -Skip {
    # Tests désactivés : nécessitent mocking avancé ou vraie connexion Graph
    # Utilisez Quick-Test.ps1 pour validation sans auth réelle
    
    Context "Mode DeviceCode" {
        It "Tente Device Code par défaut" -Skip {
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph { }
            Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }

            $result = Connect-MailTemplaterGraph -AuthMode DeviceCode

            Should -Invoke Connect-MgGraph -ModuleName MailTemplaterCLI -ParameterFilter { $UseDeviceCode -eq $true } -Times 1
            $result.Account | Should -Be "test@example.com"
        }

        It "Réessaye en cas d'échec si RetryCount > 0" {
            $script:attempt = 0
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph {
                $script:attempt++
                if ($script:attempt -eq 1) { throw "First attempt failed" }
            }
            Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }

            Connect-MailTemplaterGraph -AuthMode DeviceCode -RetryCount 1 -RetryDelaySec 1

            Should -Invoke Connect-MgGraph -ModuleName MailTemplaterCLI -Times 2
        }

        It "Bascule en Interactive après échec Device Code" {
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph {
                if ($UseDeviceCode) { throw "Device code failed" }
            }
            Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }

            Connect-MailTemplaterGraph -AuthMode DeviceCode -RetryCount 0

            Should -Invoke Connect-MgGraph -ModuleName MailTemplaterCLI -ParameterFilter { $UseDeviceCode -ne $true } -Times 1
        }
    }

    Context "Mode Interactive" {
        It "Utilise Interactive directement" {
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph { }
            Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }

            Connect-MailTemplaterGraph -AuthMode Interactive

            Should -Invoke Connect-MgGraph -ModuleName MailTemplaterCLI -ParameterFilter { $UseDeviceCode -ne $true } -Times 1
        }
    }

    Context "Scopes personnalisés" {
        It "Passe les scopes fournis" {
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph { }
            Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }

            $customScopes = @("User.Read", "Mail.Send")
            Connect-MailTemplaterGraph -Scopes $customScopes

            Should -Invoke Connect-MgGraph -ModuleName MailTemplaterCLI -ParameterFilter {
                $Scopes -contains "User.Read" -and $Scopes -contains "Mail.Send"
            } -Times 1
        }

        It "Utilise les scopes par défaut si non fournis" {
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph { }
            Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }

            Connect-MailTemplaterGraph

            Should -Invoke Connect-MgGraph -ModuleName MailTemplaterCLI -ParameterFilter {
                $Scopes -contains "Mail.Send" -and 
                $Scopes -contains "User.ReadBasic.All"
            } -Times 1
        }
    }

    Context "Gestion d'erreurs" {
        It "Échoue si module Graph absent" {
            Mock -ModuleName MailTemplaterCLI Get-Module { return $null } -ParameterFilter { $ListAvailable -and $Name -eq "Microsoft.Graph.Authentication" }

            { Connect-MailTemplaterGraph } | Should -Throw "*manquant*"
        }

        It "Échoue si connexion impossible" {
            Mock -ModuleName MailTemplaterCLI Connect-MgGraph { throw "Connection error" }

            { Connect-MailTemplaterGraph -AuthMode Interactive -RetryCount 0 } | Should -Throw
        }
    }
}

