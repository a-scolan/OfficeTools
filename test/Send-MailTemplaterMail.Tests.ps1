BeforeAll {
    $modulePath = Join-Path (Join-Path (Join-Path $PSScriptRoot "..") "src") "MailTemplaterCLI.psm1"
    Import-Module $modulePath -Force

    # Mock payloads data structure
    $script:mockPayloads = @(
        @{
            subject = "Test Email 1"
            body_text = "Hello Alice"
            from = "sender@example.com"
            to = @("alice@example.com")
            cc = @()
            bcc = @()
            attachments = @()
            metadata = @{
                id = "payload-001"
                created_at = "2026-01-09"
                source_member_file = "members.csv"
                member = @{ display_name = "Alice" }
            }
        },
        @{
            subject = "Test Email 2"
            body_text = "Hello Bob"
            from = "sender@example.com"
            to = @("bob@example.com")
            cc = @()
            bcc = @()
            attachments = @()
            metadata = @{
                id = "payload-002"
                created_at = "2026-01-09"
                source_member_file = "members.csv"
                member = @{ display_name = "Bob" }
            }
        }
    )
    
    # Create temp directories once
    $script:tempBase = Join-Path $TestDrive "mailtest"
    New-Item -ItemType Directory -Path $script:tempBase -Force | Out-Null
    $script:tempSent = Join-Path $script:tempBase "sent"
    $script:tempLogs = Join-Path $script:tempBase "logs"
    New-Item -ItemType Directory -Path $script:tempSent -Force | Out-Null
    New-Item -ItemType Directory -Path $script:tempLogs -Force | Out-Null
    
    # Create reusable payload files once instead of each test
    $script:tempPayload = Join-Path $script:tempBase "payload.json"
    $script:mockPayloads | ConvertTo-Json -Depth 10 | Out-File $script:tempPayload -Force
}

Describe "Send-MailTemplaterMail" {
    BeforeEach {
        # Mock Graph context
        Mock -ModuleName MailTemplaterCLI Get-MgContext { return @{ Account = "test@example.com" } }
        Mock -ModuleName MailTemplaterCLI Connect-MailTemplaterGraph { }
        Mock -ModuleName MailTemplaterCLI Send-MgUserMail { }
        Mock -ModuleName MailTemplaterCLI Start-Sleep { }

        # Clean sent/logs but keep base files
        Remove-Item "$script:tempSent\*" -Force -ErrorAction SilentlyContinue
        Remove-Item "$script:tempLogs\*" -Force -ErrorAction SilentlyContinue
        
        $script:logFile = Join-Path $script:tempLogs "send.log"
    }

    Context "Envoi basique" {
        It "Envoie tous les payloads" {
            $count = Send-MailTemplaterMail -Payload $script:tempPayload `
                                       -MoveSentTo $script:tempSent `
                                       -LogPath $script:logFile

            $count | Should -Be 2
            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -Times 2
        }

        It "Envoie avec les bons paramètres" {
            Send-MailTemplaterMail -Payload $script:tempPayload `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -ParameterFilter {
                $Message.subject -eq "Test Email 1"
            } -Times 1
        }

        It "Archive les payloads envoyés" {
            Send-MailTemplaterMail -Payload $script:tempPayload `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            $archived = Get-ChildItem $script:tempSent -Filter "*-sent-*.json"
            $archived | Should -Not -BeNullOrEmpty
        }

        It "Écrit dans le fichier de log" {
            Send-MailTemplaterMail -Payload $script:tempPayload `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            $script:logFile | Should -Exist
            $logContent = Get-Content $script:logFile
            $logContent | Should -Match "sent=2"
        }
    }

    Context "Mode DryRun" {
        It "N'envoie pas d'emails en DryRun" {
            Send-MailTemplaterMail -Payload $script:tempPayload `
                              -DryRun `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -Times 0
        }

        It "Affiche un résumé en DryRun" {
            $output = Send-MailTemplaterMail -Payload $script:tempPayload `
                                        -DryRun `
                                        -MoveSentTo $script:tempSent `
                                        -LogPath $script:logFile `
                                        -WarningAction SilentlyContinue

            # Devrait retourner 0 en dry-run
            $output | Should -Be 0
        }

        It "Logue DryRun correctement" {
            Send-MailTemplaterMail -Payload $script:tempPayload `
                              -DryRun `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            $logContent = Get-Content $script:logFile
            $logContent | Should -Match "dryrun=True"
        }
    }

    Context "Validation avant envoi" {
        It "Ignore les payloads sans destinataires" {
            $badPayload = @{
                subject = "No recipients"
                body_text = "Test"
                to = @()
                cc = @()
                bcc = @()
                attachments = @()
                metadata = @{ id = "bad-001" }
            }
            $badFile = Join-Path $TestDrive "bad.json"
            $badPayload | ConvertTo-Json -Depth 5 | Out-File $badFile

            $count = Send-MailTemplaterMail -Payload $badFile `
                                       -MoveSentTo $script:tempSent `
                                       -LogPath $script:logFile `
                                       -WarningAction SilentlyContinue

            $count | Should -Be 0
            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -Times 0
        }

        It "Ignore les payloads sans sujet" {
            $badPayload = @{
                subject = ""
                body_text = "Test"
                to = @("test@example.com")
                metadata = @{ id = "bad-002" }
            }
            $badFile = Join-Path $TestDrive "bad2.json"
            $badPayload | ConvertTo-Json -Depth 5 | Out-File $badFile

            Send-MailTemplaterMail -Payload $badFile `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile `
                              -WarningAction SilentlyContinue

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -Times 0
        }

        It "Ignore les payloads sans corps" {
            $badPayload = @{
                subject = "Test"
                body_text = ""
                to = @("test@example.com")
                metadata = @{ id = "bad-003" }
            }
            $badFile = Join-Path $TestDrive "bad3.json"
            $badPayload | ConvertTo-Json -Depth 5 | Out-File $badFile

            Send-MailTemplaterMail -Payload $badFile `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile `
                              -WarningAction SilentlyContinue

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -Times 0
        }

        It "Filtre les emails invalides" {
            $mixedPayload = @{
                subject = "Mixed"
                body_text = "Test"
                to = @("valid@example.com", "invalid-email", "another@example.com")
                metadata = @{ id = "mixed-001" }
            }
            $mixedFile = Join-Path $TestDrive "mixed.json"
            $mixedPayload | ConvertTo-Json -Depth 5 | Out-File $mixedFile

            Send-MailTemplaterMail -Payload $mixedFile `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -ParameterFilter {
                $Message.toRecipients.Count -eq 2
            } -Times 1
        }
    }

    Context "Pièces jointes" {
        It "Encode les pièces jointes en base64" {
            $attachment = Join-Path $TestDrive "test.txt"
            "Test content" | Out-File $attachment

            $payloadWithAttachment = @{
                subject = "With Attachment"
                body_text = "Test"
                to = @("test@example.com")
                attachments = @($attachment)
                metadata = @{ id = "att-001" }
            }
            $attFile = Join-Path $TestDrive "att.json"
            $payloadWithAttachment | ConvertTo-Json -Depth 5 | Out-File $attFile

            Send-MailTemplaterMail -Payload $attFile `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -ParameterFilter {
                $null -ne $Message.attachments
            } -Times 1
        }

        It "Ignore les pièces jointes manquantes" {
            $payloadBadAttachment = @{
                subject = "Bad Attachment"
                body_text = "Test"
                to = @("test@example.com")
                attachments = @("c:\nonexistent.pdf")
                metadata = @{ id = "badatt-001" }
            }
            $badAttFile = Join-Path $TestDrive "badatt.json"
            $payloadBadAttachment | ConvertTo-Json -Depth 5 | Out-File $badAttFile

            Send-MailTemplaterMail -Payload $badAttFile `
                              -MoveSentTo $script:tempSent `
                              -LogPath $script:logFile `
                              -WarningAction SilentlyContinue

            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -ParameterFilter {
                $Message.attachments.Count -eq 0
            } -Times 1
        }
    }

    Context "Traitement par dossier" {
        It "Traite tous les JSON d'un dossier" {
            $folder = Join-Path $TestDrive "staged"
            New-Item -ItemType Directory -Path $folder -Force | Out-Null

            @($script:mockPayloads[0]) | ConvertTo-Json -Depth 5 | Out-File (Join-Path $folder "p1.json")
            @($script:mockPayloads[1]) | ConvertTo-Json -Depth 5 | Out-File (Join-Path $folder "p2.json")

            $count = Send-MailTemplaterMail -Payload $folder `
                                       -MoveSentTo $script:tempSent `
                                       -LogPath $script:logFile

            $count | Should -Be 2
            Should -Invoke Send-MgUserMail -ModuleName MailTemplaterCLI -Times 2
        }
    }

    Context "BatchSize" {
        It "Respecte le BatchSize avec pause" {
            # Batch size of 1 with 2 payloads should trigger sleep (which is mocked to speed up tests)
            $count = Send-MailTemplaterMail -Payload $script:tempPayload `
                                       -BatchSize 1 `
                                       -MoveSentTo $script:tempSent `
                                       -LogPath $script:logFile

            $count | Should -Be 2
            # Sleep should have been called once when batch filled
            Should -Invoke Start-Sleep -ModuleName MailTemplaterCLI -Times 1
        }
    }

    Context "Gestion d'erreurs" {
        It "Échoue si payload introuvable" {
            { Send-MailTemplaterMail -Payload "c:\nonexistent.json" `
                                -MoveSentTo $script:tempSent `
                                -LogPath $script:logFile } | Should -Throw "*introuvable*"
        }
    }
}

