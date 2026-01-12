BeforeAll {
    $modulePath = Join-Path (Join-Path (Join-Path $PSScriptRoot "..") "src") "MailTemplaterCLI.psm1"
    Import-Module $modulePath -Force

    # Mock template with tokens
    $script:templateContent = @"
Bonjour {{UserName}},

Vous faites partie de l'équipe {{TeamName}}.
Lien: {{Link}}
Lieu: {{Location}}

Cordialement
"@

    # Mock membres CSV
    $script:mockMembersData = @(
        [PSCustomObject]@{
            display_name = "Alice Smith"
            email = "alice.smith@example.com"
            upn = "alice.smith@example.com"
            role = "owner"
            object_id = "user-001"
            team_id = "team-123"
            channel_id = $null
            fetched_at = "2026-01-09"
        },
        [PSCustomObject]@{
            display_name = "Bob Jones"
            email = "bob.jones@example.com"
            upn = "bob.jones@example.com"
            role = "member"
            object_id = "user-002"
            team_id = "team-123"
            channel_id = $null
            fetched_at = "2026-01-09"
        }
    )
}

Describe "New-MailTemplaterPayload" {
    BeforeEach {
        # Créer fichier template temporaire
        $script:tempTemplate = Join-Path $TestDrive "template.txt"
        $script:templateContent | Out-File -FilePath $script:tempTemplate -Encoding UTF8

        # Créer fichier membres CSV temporaire
        $script:tempMembers = Join-Path $TestDrive "members.csv"
        $script:mockMembersData | Export-Csv -Path $script:tempMembers -NoTypeInformation

        # Dossier de sortie
        $script:tempOutputFolder = Join-Path $TestDrive "output"
    }

    Context "Staging basique" {
        It "Génère des payloads pour tous les membres" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test Subject" `
                                          -OutFolder $script:tempOutputFolder

            $result.Count | Should -Be 2
            $result[0].subject | Should -Be "Test Subject"
            $result[0].to[0] | Should -Be "alice.smith@example.com"
        }

        It "Crée des fichiers JSON individuels par email" {
            # Créer un dossier d'output unique pour ce test
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output"
            
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -Subject "Test" `
                               -OutFolder $uniqueOutputFolder

            # Vérifier qu'il existe un dossier horodaté
            $timestampFolders = @(Get-ChildItem $uniqueOutputFolder -Directory)
            $timestampFolders.Count | Should -Be 1
            $timestampFolder = $timestampFolders[0]
            $files = Get-ChildItem $timestampFolder.FullName -Filter "*.json"
            $files.Count | Should -Be 2
            $files.Name | Should -Contain "alice.smith@example.com.json"
            $files.Name | Should -Contain "bob.jones@example.com.json"
        }

        It "Substitue les tokens correctement" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -TemplateVars @{ Link = "https://example.com" } `
                                          -OutFolder $script:tempOutputFolder

            $result[0].body_text | Should -Match "Bonjour Alice Smith"
            $result[0].body_text | Should -Match "https://example.com"
        }

        It "Génère un ID unique par payload" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -OutFolder $script:tempOutputFolder

            $result[0].metadata.id | Should -Not -BeNullOrEmpty
            $result[1].metadata.id | Should -Not -BeNullOrEmpty
            $result[0].metadata.id | Should -Not -Be $result[1].metadata.id
        }

        It "Inclut les métadonnées source" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -OutFolder $script:tempOutputFolder

            $result[0].metadata.source_member_file | Should -Be $script:tempMembers
            $result[0].metadata.member.display_name | Should -Be "Alice Smith"
        }
    }

    Context "Validation emails" {
        It "Ignore les membres sans email" {
            $badData = @(
                [PSCustomObject]@{
                    display_name = "No Email"
                    email = ""
                    upn = ""
                }
            )
            $badFile = Join-Path $TestDrive "bad.csv"
            $badData | Export-Csv -Path $badFile -NoTypeInformation

            $result = New-MailTemplaterPayload -MemberFile $badFile `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -OutFolder $script:tempOutputFolder `
                                          -WarningAction SilentlyContinue

            $result.Count | Should -Be 0
        }

        It "Ignore les emails invalides" {
            $badData = @(
                [PSCustomObject]@{
                    display_name = "Bad Email"
                    email = "not-an-email"
                    upn = "not-an-email"
                }
            )
            $badFile = Join-Path $TestDrive "bad.csv"
            $badData | Export-Csv -Path $badFile -NoTypeInformation

            $result = New-MailTemplaterPayload -MemberFile $badFile `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -OutFolder $script:tempOutputFolder `
                                          -WarningAction SilentlyContinue

            $result.Count | Should -Be 0
        }

        It "Utilise UPN si email manquant" {
            $data = @(
                [PSCustomObject]@{
                    display_name = "User UPN"
                    email = ""
                    upn = "user@example.com"
                }
            )
            $file = Join-Path $TestDrive "upn.csv"
            $data | Export-Csv -Path $file -NoTypeInformation

            $result = New-MailTemplaterPayload -MemberFile $file `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -OutFolder $script:tempOutputFolder

            $result | Should -Not -BeNullOrEmpty
            @($result).Count | Should -Be 1
            @($result)[0].to[0] | Should -Be "user@example.com"
        }
    }

    Context "Options avancées" {
        It "Override To avec ToOverride" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -ToOverride @("override@example.com") `
                                          -OutFolder $script:tempOutputFolder

            $result[0].to[0] | Should -Be "override@example.com"
            $result[1].to[0] | Should -Be "override@example.com"
        }

        It "Ajoute From si fourni" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -From "sender@example.com" `
                                          -OutFolder $script:tempOutputFolder

            $result[0].from | Should -Be "sender@example.com"
        }

        It "Valide les pièces jointes existent" {
            $fakeAttachment = Join-Path $TestDrive "nonexistent.pdf"

            { New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                 -TemplatePath $script:tempTemplate `
                                 -Subject "Test" `
                                 -Attachments @($fakeAttachment) `
                                 -OutFolder $script:tempOutputFolder } | Should -Throw "*introuvable*"
        }

        It "Ajoute les pièces jointes si elles existent" {
            $attachment = Join-Path $TestDrive "test.txt"
            "content" | Out-File $attachment

            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -Attachments @($attachment) `
                                          -OutFolder $script:tempOutputFolder

            $result[0].attachments | Should -Contain $attachment
        }
    }

    Context "Export fichier" {
        It "Écrit les fichiers JSON individuels dans un dossier horodaté" {
            # Créer un dossier d'output unique pour ce test
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output-1"
            
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -Subject "Test" `
                               -OutFolder $uniqueOutputFolder

            # Vérifier qu'il existe un dossier horodaté
            $timestampFolders = @(Get-ChildItem $uniqueOutputFolder -Directory)
            $timestampFolders.Count | Should -Be 1
            
            # Vérifier que les fichiers JSON existent dans le dossier
            $files = Get-ChildItem $timestampFolders[0].FullName -Filter "*.json"
            $files.Count | Should -Be 2
            $files.Name | Should -Contain "alice.smith@example.com.json"
            $files.Name | Should -Contain "bob.jones@example.com.json"
        }

        It "Crée le dossier de sortie si nécessaire" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                         -TemplatePath $script:tempTemplate `
                                         -Subject "Test" `
                                         -OutFolder $script:tempOutputFolder

            $script:tempOutputFolder | Should -Exist
            $result.Count | Should -Be 2
        }
    }

    Context "Format JSON" {
        It "Lit JSON en entrée" {
            $jsonFile = Join-Path $TestDrive "members.json"
            $script:mockMembersData | ConvertTo-Json | Out-File $jsonFile

            $result = New-MailTemplaterPayload -MemberFile $jsonFile `
                                          -TemplatePath $script:tempTemplate `
                                          -Subject "Test" `
                                          -OutFolder $script:tempOutputFolder

            $result.Count | Should -Be 2
        }
    }

    Context "Gestion d'erreurs" {
        It "Échoue si MemberFile manquant" {
            { New-MailTemplaterPayload -MemberFile "c:\nonexistent.csv" `
                                 -TemplatePath $script:tempTemplate `
                                 -Subject "Test" `
                                 -OutFolder $script:tempOutputFolder } | Should -Throw "*introuvable*"
        }

        It "Échoue si TemplatePath manquant" {
            { New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                 -TemplatePath "c:\nonexistent.txt" `
                                 -Subject "Test" `
                                 -OutFolder $script:tempOutputFolder } | Should -Throw "*introuvable*"
        }
    }

    Context "Variables template avec TemplateVars" {
        It "Accepte des variables arbitraires dans -TemplateVars hashtable" {
            $customVars = @{
                "CompanyName" = "Example Company"
                "Department" = "DevOps"
                "Year" = "2026"
            }

            $customTemplate = Join-Path $TestDrive "custom-template.txt"
            $customTemplateContent = @"
Bonjour {{UserName}},

Vous faites partie de {{CompanyName}}, département {{Department}}.
Année fiscale: {{Year}}

Cordialement
"@
            $customTemplateContent | Out-File -FilePath $customTemplate -Encoding UTF8

            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $customTemplate `
                                          -TemplateVars $customVars `
                                          -OutFolder $script:tempOutputFolder

            $result[0].body_text | Should -Match "Example Company"
            $result[0].body_text | Should -Match "DevOps"
            $result[0].body_text | Should -Match "2026"
            $result[0].metadata.template_variables.CompanyName | Should -Be "Example Company"
        }

        It "Alerte pour les variables inutilisées dans le template" {
            $unusedVars = @{
                "UnusedVariable" = "Should warn"
                "AnotherUnused" = "Also warn"
            }

            $warning = $null
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -TemplateVars $unusedVars `
                               -OutFolder $script:tempOutputFolder `
                               -WarningVariable warning | Out-Null

            # Vérifier qu'au moins une alerte a été générée pour les variables inutilisées
            $warning | Should -Not -BeNullOrEmpty
            [string]$warning | Should -Match "UnusedVariable"
        }
    }

    Context "Priorité des variables CLI vs CSV" {
        It "Override les colonnes CSV avec les variables CLI" {
            # Créer des données CSV avec une colonne Location
            $csvDataWithLocation = @(
                [PSCustomObject]@{
                    display_name = "Alice Smith"
                    email = "alice.smith@example.com"
                    upn = "alice.smith@example.com"
                    role = "owner"
                    object_id = "user-001"
                    team_id = "team-123"
                    channel_id = $null
                    fetched_at = "2026-01-09"
                    Location = "Lyon"
                }
            )

            $csvFileWithLocation = Join-Path $TestDrive "members-with-location.csv"
            $csvDataWithLocation | Export-Csv -Path $csvFileWithLocation -NoTypeInformation

            # Override Location via CLI
            $result = New-MailTemplaterPayload -MemberFile $csvFileWithLocation `
                                          -TemplatePath $script:tempTemplate `
                                          -TemplateVars @{ Location = "Paris" } `
                                          -OutFolder $script:tempOutputFolder

            $result[0].body_text | Should -Match "Lieu: Paris"
            $result[0].body_text | Should -Not -Match "Lieu: Lyon"
            $result[0].metadata.resolved_variables.Location | Should -Be "Paris"
        }
    }

    Context "Gestion des tokens manquants" {
        It "Alerte quand un token du template n'a pas de valeur" {
            $warning = $null
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -OutFolder $script:tempOutputFolder `
                                          -WarningAction SilentlyContinue `
                                          -WarningVariable warning

            # Location et Link n'ont pas été fournis
            $result[0].metadata.warnings | Should -Contain "Missing token value: {{Location}}"
            $result[0].metadata.warnings | Should -Contain "Missing token value: {{Link}}"
        }
    }

    Context "Consolidation de fichiers" {
        It "Crée un fichier consolidated avec -ConsolidatePayloads" {
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output-2"
            
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -Subject "Test" `
                               -OutFolder $uniqueOutputFolder `
                               -ConsolidatePayloads

            # Vérifier qu'il existe un dossier horodaté
            $timestampFolders = @(Get-ChildItem $uniqueOutputFolder -Directory)
            $timestampFolder = $timestampFolders[0].FullName

            # Vérifier que les fichiers JSON individuels existent
            $files = @(Get-ChildItem $timestampFolder -Filter "*.json")
            $files.Count | Should -Be 3  # 2 emails + 1 consolidated file

            $consolidatedFile = Get-ChildItem $timestampFolder -Filter "payloads.json"
            $consolidatedFile | Should -Not -BeNullOrEmpty
        }
    }

    Context "Génération de fichiers JSON individuels" {
        It "Génère des fichiers JSON sanitisés par adresse email" {
            # Créer un dossier d'output unique pour ce test
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output-2"
            
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -TemplateVars @{ Location = "Toulouse" } `
                               -OutFolder $uniqueOutputFolder

            # Récupérer le dossier horodaté
            $timestampFolders = @(Get-ChildItem $uniqueOutputFolder -Directory)
            $timestampFolders.Count | Should -Be 1
            $timestampFolder = $timestampFolders[0].FullName

            # Vérifier les fichiers JSON individuels
            $jsonFiles = Get-ChildItem $timestampFolder -Filter "*.json"
            $jsonFiles.Count | Should -Be 2

            # Vérifier le contenu du premier fichier
            $jsonContent = Get-Content $jsonFiles[0].FullName -Raw | ConvertFrom-Json
            $jsonContent.to[0] | Should -Match "@"
            $jsonContent.body_text | Should -Not -BeNullOrEmpty
        }

        It "Nettoie les caractères spéciaux dans les noms de fichiers des emails" {
            # Créer un dossier d'output unique pour ce test
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output-3"
            
            # Email avec caractères spéciaux (bien que rare)
            $specialData = @(
                [PSCustomObject]@{
                    display_name = "Special User"
                    email = "user+tag@example.com"
                    upn = "user+tag@example.com"
                }
            )

            $specialFile = Join-Path $TestDrive "special.csv"
            $specialData | Export-Csv -Path $specialFile -NoTypeInformation

            $result = New-MailTemplaterPayload -MemberFile $specialFile `
                                          -TemplatePath $script:tempTemplate `
                                          -OutFolder $uniqueOutputFolder

            $timestampFolder = Get-ChildItem $uniqueOutputFolder -Directory | Select-Object -First 1
            $jsonFiles = Get-ChildItem $timestampFolder.FullName -Filter "*.json"

            # Le fichier devrait exister (+ est un caractère valide, seuls / \ ? * : | " sont remplacés)
            $jsonFiles.Count | Should -Be 1
            $jsonFiles.Name | Should -Be "user+tag@example.com.json"
        }
    }

    Context "Switch -ConsolidatePayloads" {
        It "Génère un fichier payloads.json consolidé avec -ConsolidatePayloads" {
            # Créer un dossier d'output unique pour ce test
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output-4"
            
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -Subject "Test" `
                               -ConsolidatePayloads `
                               -OutFolder $uniqueOutputFolder

            # Récupérer le dossier horodaté
            $timestampFolder = Get-ChildItem $uniqueOutputFolder -Directory | Select-Object -First 1

            # Vérifier que le fichier consolidé existe
            $consolidatedFile = Join-Path $timestampFolder.FullName "payloads.json"
            $consolidatedFile | Should -Exist

            # Vérifier le contenu
            $consolidatedContent = Get-Content $consolidatedFile -Raw | ConvertFrom-Json
            @($consolidatedContent).Count | Should -Be 2
        }

        It "Ne génère pas de fichier consolidé sans -ConsolidatePayloads" {
            # Créer un dossier d'output unique pour ce test
            $uniqueOutputFolder = Join-Path $TestDrive "unique-output-5"
            
            New-MailTemplaterPayload -MemberFile $script:tempMembers `
                               -TemplatePath $script:tempTemplate `
                               -Subject "Test" `
                               -OutFolder $uniqueOutputFolder

            # Récupérer le dossier horodaté
            $timestampFolder = Get-ChildItem $uniqueOutputFolder -Directory | Select-Object -First 1

            # Vérifier que le fichier consolidé n'existe pas
            $consolidatedFile = Join-Path $timestampFolder.FullName "payloads.json"
            $consolidatedFile | Should -Not -Exist

            # Mais les fichiers individuels devraient exister
            $jsonFiles = Get-ChildItem $timestampFolder.FullName -Filter "*.json"
            $jsonFiles.Count | Should -Be 2
        }
    }

    Context "Token Location dans les assertions" {
        It "Remplace correctement le token {{Location}} dans le template" {
            $locationTemplate = Join-Path $TestDrive "location-template.txt"
            $locationTemplateContent = @"
Bonjour {{UserName}},

Vous êtes basé à {{Location}}.

Cordialement
"@
            $locationTemplateContent | Out-File -FilePath $locationTemplate -Encoding UTF8

            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $locationTemplate `
                                          -TemplateVars @{ Location = "Paris" } `
                                          -OutFolder $script:tempOutputFolder

            $result[0].body_text | Should -Match "Paris"
            $result[1].body_text | Should -Match "Paris"
        }

        It "Inclut Location dans les métadonnées resolved_variables" {
            $result = New-MailTemplaterPayload -MemberFile $script:tempMembers `
                                          -TemplatePath $script:tempTemplate `
                                          -TemplateVars @{ Location = "Toulouse" } `
                                          -OutFolder $script:tempOutputFolder

            $result[0].metadata.resolved_variables.Location | Should -Be "Toulouse"
        }
    }
}

