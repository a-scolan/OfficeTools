BeforeAll {
    $modulePath = Join-Path (Join-Path (Join-Path $PSScriptRoot "..") "src") "MailTemplaterCLI.psm1"
    Import-Module $modulePath -Force

    # Mock données team - UTILISER PSCustomObject pour que .Id fonctionne
    $script:mockTeam = [PSCustomObject]@{
        Id = "team-123-456"
        DisplayName = "Engineering"
        GroupTypes = @("Unified")
    }

    # Mock données membres - PSCustomObject
    $script:mockMembers = @(
        [PSCustomObject]@{
            Id = "user-001"
            DisplayName = "Alice Dupont"
            Roles = @("owner")
            AdditionalProperties = @{
                userPrincipalName = "alice.smith@example.com"
            }
            EmailAddress = "alice.smith@example.com"
        },
        [PSCustomObject]@{
            Id = "user-002"
            DisplayName = "Bob Martin"
            Roles = @()
            AdditionalProperties = @{
                userPrincipalName = "bob.jones@example.com"
            }
            EmailAddress = "bob.jones@example.com"
        },
        [PSCustomObject]@{
            Id = "user-003"
            DisplayName = "Charlie Guest"
            Roles = @("guest")
            AdditionalProperties = @{
                userPrincipalName = "charlie@external.com"
            }
            EmailAddress = "charlie@external.com"
        }
    )

    # Mock données channels - PSCustomObject
    $script:mockChannels = @(
        [PSCustomObject]@{
            Id = "channel-001"
            DisplayName = "General"
        },
        [PSCustomObject]@{
            Id = "channel-002"
            DisplayName = "Dev Team"
        }
    )
}

Describe "Get-MailTemplaterTeamMembers" {
    BeforeEach {
        # Mock Graph context dès le début pour éviter tentative de connexion
        Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }
        Mock -ModuleName MailTemplaterCLI Connect-MailTemplaterGraph { }
        
        # Mock team resolution - RETOURNER UN TABLEAU pour que $team[0] fonctionne
        Mock -ModuleName MailTemplaterCLI Get-MgGroup { return @($script:mockTeam) }
        
        # Mock team members
        Mock -ModuleName MailTemplaterCLI Get-MgTeamMember { return $script:mockMembers }
        
        # Mock channels - RETOURNER EN TABLEAU
        Mock -ModuleName MailTemplaterCLI Get-MgTeamChannel { return @($script:mockChannels) }
        
        # Mock channel members
        Mock -ModuleName MailTemplaterCLI Get-MgTeamChannelMember { return $script:mockMembers[0..1] }
    }

    Context "Récupération par TeamName" {
        It "Trouve une team par nom exact" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -OutFile $null
            
            $result | Should -Not -BeNullOrEmpty
            $result.Count | Should -Be 3
            Should -Invoke Get-MgGroup -ModuleName MailTemplaterCLI -Times 1
        }

        It "Exporte les bonnes colonnes en mémoire" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -OutFile $null
            
            $result[0].display_name | Should -Be "Alice Dupont"
            $result[0].email | Should -Be "alice.smith@example.com"
            $result[0].role | Should -Be "owner"
            $result[0].object_id | Should -Be "user-001"
            $result[0].team_id | Should -Be "team-123-456"
        }

        It "Gère les membres sans rôle (member par défaut)" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -OutFile $null
            
            $result[1].role | Should -Be "member"
        }
    }

    Context "Récupération par TeamId" {
        It "Utilise directement l'ID sans résolution" {
            $result = Get-MailTemplaterTeamMembers -TeamId "team-123-456" -OutFile $null
            
            $result | Should -Not -BeNullOrEmpty
            Should -Invoke Get-MgGroup -ModuleName MailTemplaterCLI -Times 0
            Should -Invoke Get-MgTeamMember -ModuleName MailTemplaterCLI -Times 1
        }
    }

    Context "Filtrage par rôle" {
        It "Filtre les owners" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -Role "owner" -OutFile $null
            
            $result | Should -Not -BeNullOrEmpty
            @($result).Count | Should -Be 1
            @($result)[0].display_name | Should -Be "Alice Dupont"
        }

        It "Filtre les guests" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -Role "guest" -OutFile $null
            
            $result | Should -Not -BeNullOrEmpty
            @($result).Count | Should -Be 1
            @($result)[0].display_name | Should -Be "Charlie Guest"
        }

        It "Retourne tous les membres avec 'all'" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -Role "all" -OutFile $null
            
            $result.Count | Should -Be 3
        }
    }

    Context "Récupération par Channel" {
        It "Résout le channel par nom" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -ChannelName "General" -OutFile $null
            
            Should -Invoke Get-MgTeamChannel -ModuleName MailTemplaterCLI -Times 1
            Should -Invoke Get-MgTeamChannelMember -ModuleName MailTemplaterCLI -Times 1
            $result.Count | Should -Be 2
        }

        It "Utilise ChannelId directement" {
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -ChannelId "channel-001" -OutFile $null
            
            Should -Invoke Get-MgTeamChannelMember -ModuleName MailTemplaterCLI -Times 1
        }

        It "Gère la recherche fuzzy de channel" {
            Mock -ModuleName MailTemplaterCLI Get-MgTeamChannel { return $script:mockChannels }
            
            $result = Get-MailTemplaterTeamMembers -TeamName "Engineering" -ChannelName "Dev" -OutFile $null
            
            $result | Should -Not -BeNullOrEmpty
        }
    }

    Context "Export vers fichier" {
        It "Exporte en CSV" {
            $tempFile = Join-Path $TestDrive "members.csv"
            
            Get-MailTemplaterTeamMembers -TeamName "Engineering" -OutFile $tempFile -Format csv
            
            $tempFile | Should -Exist
            $csv = Import-Csv $tempFile
            $csv.Count | Should -Be 3
            $csv[0].display_name | Should -Be "Alice Dupont"
        }

        It "Exporte en JSON" {
            $tempFile = Join-Path $TestDrive "members.json"
            
            Get-MailTemplaterTeamMembers -TeamName "Engineering" -OutFile $tempFile -Format json
            
            $tempFile | Should -Exist
            $json = Get-Content $tempFile -Raw | ConvertFrom-Json
            $json.Count | Should -Be 3
        }
    }

    Context "Gestion d'erreurs" {
        It "Échoue si team introuvable" {
            Mock -ModuleName MailTemplaterCLI Get-MgGroup { return $null }
            
            { Get-MailTemplaterTeamMembers -TeamName "InexistantTeam" -OutFile $null } | Should -Throw "*introuvable*"
        }

        It "Échoue si TeamId et TeamName manquants" {
            { Get-MailTemplaterTeamMembers -OutFile $null } | Should -Throw "*TeamId ou TeamName*"
        }

        It "Échoue si channel introuvable" {
            Mock -ModuleName MailTemplaterCLI Get-MgTeamChannel { return @() }
            
            { Get-MailTemplaterTeamMembers -TeamName "Engineering" -ChannelName "Inexistant" -OutFile $null } | Should -Throw "*introuvable*"
        }

        It "Fallback sur Get-MgGroupMember si Get-MgTeamMember échoue" {
            Mock -ModuleName MailTemplaterCLI Get-MgTeamMember { throw "Not a team" }
            Mock -ModuleName MailTemplaterCLI Get-MgGroupMember { return $script:mockMembers }
            
            $result = Get-MailTemplaterTeamMembers -TeamId "team-123-456" -OutFile $null
            
            $result | Should -Not -BeNullOrEmpty
            Should -Invoke Get-MgGroupMember -ModuleName MailTemplaterCLI -Times 1
        }
    }
}

