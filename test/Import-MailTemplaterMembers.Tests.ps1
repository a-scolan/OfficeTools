BeforeAll {
    $modulePath = Join-Path (Join-Path (Join-Path $PSScriptRoot "..") "src") "MailTemplaterCLI.psm1"
    Import-Module $modulePath -Force

    # Mock data: full format (from Get-MailTemplaterTeamMembers export)
    $script:fullFormatData = @(
        [PSCustomObject]@{
            display_name = "Alice Smith"
            email = "alice.dupont@example.com"
            upn = "alice.dupont@example.com"
            role = "owner"
            object_id = "user-001"
            team_id = "team-123"
            channel_id = $null
            fetched_at = "2026-01-10T10:00:00"
        },
        [PSCustomObject]@{
            display_name = "Bob Jones"
            email = "bob.martin@example.com"
            upn = "bob.martin@example.com"
            role = "member"
            object_id = "user-002"
            team_id = "team-123"
            channel_id = $null
            fetched_at = "2026-01-10T10:00:00"
        }
    )

    # Mock data: minimal format (custom list)
    $script:minimalFormatData = @(
        [PSCustomObject]@{
            display_name = "Charlie Guest"
            email = "charlie@external.com"
        },
        [PSCustomObject]@{
            display_name = "Diana Smith"
            email = "diana.smith@example.com"
        }
    )
}

Describe "Import-MailTemplaterMembers" {
    BeforeEach {
        # Temp CSV files
        $script:fullCsv = Join-Path $TestDrive "full.csv"
        $script:minimalCsv = Join-Path $TestDrive "minimal.csv"
        $script:outputCsv = Join-Path $TestDrive "output.csv"
    }

    Context "Import basique" {
        It "Importe un CSV au format complet (Get-MailTemplaterTeamMembers)" {
            $script:fullFormatData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv

            $result | Should -Not -BeNullOrEmpty
            @($result).Count | Should -Be 2
            $result[0].display_name | Should -Be "Alice Smith"
            $result[0].email | Should -Be "alice.dupont@example.com"
            $result[0].role | Should -Be "owner"
        }

        It "Importe un CSV au format minimal (display_name, email)" {
            $script:minimalFormatData | Export-Csv -Path $script:minimalCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:minimalCsv

            $result | Should -Not -BeNullOrEmpty
            @($result).Count | Should -Be 2
            $result[0].display_name | Should -Be "Charlie Guest"
            $result[0].email | Should -Be "charlie@external.com"
        }

        It "Remplit les champs manquants avec des valeurs par défaut" {
            $script:minimalFormatData | Export-Csv -Path $script:minimalCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:minimalCsv

            $result[0].role | Should -Be "member"
            $result[0].upn | Should -Be "charlie@external.com"
            $result[0].object_id | Should -BeNullOrEmpty
            $result[0].team_id | Should -BeNullOrEmpty
            $result[0].fetched_at | Should -Not -BeNullOrEmpty
        }
    }

    Context "Déduplication" {
        It "Supprime les emails dupliqués (case-insensitive)" {
            $duplicateData = @(
                [PSCustomObject]@{ display_name = "User A"; email = "test@example.com" },
                [PSCustomObject]@{ display_name = "User B"; email = "TEST@example.com" },
                [PSCustomObject]@{ display_name = "User C"; email = "other@example.com" }
            )
            $duplicateData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningAction SilentlyContinue

            @($result).Count | Should -Be 2
            $result[0].display_name | Should -Be "User A"
            $result[1].display_name | Should -Be "User C"
        }

        It "Garde la première occurrence lors de la déduplication" {
            $duplicateData = @(
                [PSCustomObject]@{ display_name = "First"; email = "dup@example.com" },
                [PSCustomObject]@{ display_name = "Second"; email = "dup@example.com" }
            )
            $duplicateData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningAction SilentlyContinue

            @($result).Count | Should -Be 1
            $result[0].display_name | Should -Be "First"
        }

        It "Affiche un warning pour les doublons détectés" {
            $duplicateData = @(
                [PSCustomObject]@{ display_name = "User A"; email = "test@example.com" },
                [PSCustomObject]@{ display_name = "User B"; email = "test@example.com" }
            )
            $duplicateData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $warnings = @()
            Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningVariable warnings | Out-Null

            $warnings.Count | Should -BeGreaterThan 0
            $warnings[0] | Should -Match "dupliqué"
        }

        It "Respecte le switch -NoDeduplicate" {
            $duplicateData = @(
                [PSCustomObject]@{ display_name = "User A"; email = "test@example.com" },
                [PSCustomObject]@{ display_name = "User B"; email = "test@example.com" }
            )
            $duplicateData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -NoDeduplicate

            @($result).Count | Should -Be 2
        }
    }

    Context "Validation" {
        It "Échoue si le fichier CSV n'existe pas" {
            { Import-MailTemplaterMembers -CsvPath "c:\nonexistent.csv" } | Should -Throw "*introuvable*"
        }

        It "Échoue si la colonne display_name est manquante" {
            $badData = @([PSCustomObject]@{ email = "test@example.com" })
            $badData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            { Import-MailTemplaterMembers -CsvPath $script:fullCsv } | Should -Throw "*display_name*"
        }

        It "Échoue si la colonne email est manquante" {
            $badData = @([PSCustomObject]@{ display_name = "Test User" })
            $badData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            { Import-MailTemplaterMembers -CsvPath $script:fullCsv } | Should -Throw "*email*"
        }

        It "Ignore les lignes sans display_name" {
            $badData = @(
                [PSCustomObject]@{ display_name = "Valid User"; email = "valid@example.com" },
                [PSCustomObject]@{ display_name = ""; email = "invalid@example.com" }
            )
            $badData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningAction SilentlyContinue

            @($result).Count | Should -Be 1
            $result[0].display_name | Should -Be "Valid User"
        }

        It "Ignore les lignes sans email" {
            $badData = @(
                [PSCustomObject]@{ display_name = "Valid User"; email = "valid@example.com" },
                [PSCustomObject]@{ display_name = "No Email"; email = "" }
            )
            $badData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningAction SilentlyContinue

            @($result).Count | Should -Be 1
        }

        It "Ignore les emails invalides" {
            $badData = @(
                [PSCustomObject]@{ display_name = "Valid"; email = "valid@example.com" },
                [PSCustomObject]@{ display_name = "Invalid"; email = "not-an-email" }
            )
            $badData | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningAction SilentlyContinue

            @($result).Count | Should -Be 1
            $result[0].email | Should -Be "valid@example.com"
        }

        It "Retourne un tableau vide pour un CSV vide" {
            @() | Export-Csv -Path $script:fullCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:fullCsv -WarningAction SilentlyContinue

            @($result).Count | Should -Be 0
        }
    }

    Context "Export vers fichier" {
        It "Exporte en CSV" {
            $script:minimalFormatData | Export-Csv -Path $script:minimalCsv -NoTypeInformation

            Import-MailTemplaterMembers -CsvPath $script:minimalCsv -OutFile $script:outputCsv -Format csv

            $script:outputCsv | Should -Exist
            $exported = Import-Csv $script:outputCsv
            $exported.Count | Should -Be 2
        }

        It "Exporte en JSON" {
            $script:minimalFormatData | Export-Csv -Path $script:minimalCsv -NoTypeInformation
            $jsonOutput = Join-Path $TestDrive "output.json"

            Import-MailTemplaterMembers -CsvPath $script:minimalCsv -OutFile $jsonOutput -Format json

            $jsonOutput | Should -Exist
            $exported = Get-Content $jsonOutput -Raw | ConvertFrom-Json
            @($exported).Count | Should -Be 2
        }

        It "Crée le dossier de sortie si nécessaire" {
            $script:minimalFormatData | Export-Csv -Path $script:minimalCsv -NoTypeInformation
            $deepPath = Join-Path (Join-Path (Join-Path $TestDrive "a") "b") "output.csv"

            Import-MailTemplaterMembers -CsvPath $script:minimalCsv -OutFile $deepPath

            $deepPath | Should -Exist
        }
    }

    Context "Intégration avec Stage-MailTemplaterMail" {
        It "Produit un format compatible avec Stage-MailTemplaterMail" {
            $script:minimalFormatData | Export-Csv -Path $script:minimalCsv -NoTypeInformation

            $result = Import-MailTemplaterMembers -CsvPath $script:minimalCsv

            # Vérifier que tous les champs requis sont présents
            $result[0].display_name | Should -Not -BeNullOrEmpty
            $result[0].email | Should -Not -BeNullOrEmpty
            $result[0].role | Should -Not -BeNullOrEmpty
            $result[0].upn | Should -Not -BeNullOrEmpty
        }
    }
}

