function Send-MailTemplaterMail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Payload,
        [int]$BatchSize = 20,
        [switch]$DryRun,
        [string]$MoveSentTo = "./outputs/mail/sent",
        [string]$LogPath = "./outputs/mail/logs/send.log"
    )

    if (-not (Get-MgContext)) {
        Write-Warning "Pas de contexte Graph actif. Connectez-vous d'abord avec Connect-MailTemplaterGraph."
        throw "Contexte Graph manquant."
    }

    $emailPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

    # Support multiple file formats (json, eml, msg)
    $payloadFiles = @()
    if (Test-Path $Payload -PathType Container) {
        $payloadFiles = @(Get-ChildItem -Path $Payload -Filter "*.json" | Where-Object { $_.Extension -in '.json', '.eml', '.msg' })
        # If no specific filters worked, get all email files
        if ($payloadFiles.Count -eq 0) {
            $payloadFiles = @(Get-ChildItem -Path $Payload | Where-Object { $_.Extension -in '.json', '.eml', '.msg' })
        }
    } elseif (Test-Path $Payload -PathType Leaf) {
        $payloadFiles = @(Get-Item $Payload)
    } else {
        throw "Payload introuvable."
    }

    $sentCount = 0
    foreach ($file in $payloadFiles) {
        $format = Get-EmailMessageFormat -Path $file.FullName
        
        # Parse payload based on format
        $items = @()
        switch ($format) {
            "json" {
                # Read JSON content
                $jsonContent = Get-Content -Path $file.FullName -Raw
                # Parse using ConvertFrom-Json
                $parsed = ConvertFrom-Json $jsonContent
                # Ensure we always work with an array
                if ($parsed -is [System.Object[]]) {
                    # Already an array
                    $items = $parsed
                } elseif ($null -ne $parsed) {
                    # Single object or might be array with 1 item, wrap it
                    $items = @($parsed)
                }
            }
            "eml" {
                # Parse EML file and convert to payload structure
                $emlContent = Get-Content -Path $file.FullName -Raw
                $items = @(ConvertFrom-EmlMessage -EmlContent $emlContent)
            }
            "msg" {
                # Parse MSG file (requires Outlook or binary parsing)
                if (Test-OutlookAvailable) {
                    $items = @(ConvertFrom-MsgMessage -MsgPath $file.FullName)
                } else {
                    Write-Warning "MSG file format requires Outlook for parsing. Skipping $($file.Name)"
                    continue
                }
            }
            default {
                Write-Warning "Unknown email format for file: $($file.Name). Skipping."
                continue
            }
        }
        
        foreach ($p in $items) {
            # Validate required fields - handle null values safely
            $to = $p.to
            if ($to -is [string]) {
                $toArray = @($to)
            } elseif ($to -is [System.Object[]]) {
                $toArray = $to
            } elseif ($null -eq $to) {
                $toArray = @()
            } else {
                $toArray = @($to)
            }
            
            if ($toArray.Count -eq 0) { Write-Warning "Pas de destinataire pour payload $($p.metadata.id)"; continue }
            if (-not $p.subject) { Write-Warning "Sujet manquant pour $($p.metadata.id)"; continue }
            if (-not $p.body_text) { Write-Warning "Corps manquant pour $($p.metadata.id)"; continue }

            $toRecipients = $toArray | Where-Object { $_ -match $emailPattern } | ForEach-Object { @{ emailAddress = @{ address = $_ } } }
            $ccRecipients = @($p.cc) | Where-Object { $_ -and ($_ -match $emailPattern) } | ForEach-Object { @{ emailAddress = @{ address = $_ } } }
            $bccRecipients = @($p.bcc) | Where-Object { $_ -and ($_ -match $emailPattern) } | ForEach-Object { @{ emailAddress = @{ address = $_ } } }
            if ($toRecipients.Count -eq 0) { Write-Warning "Aucun destinataire valide pour payload $($p.metadata.id)"; continue }

            $attachments = @()
            if ($p.attachments) {
                foreach ($att in $p.attachments) {
                    if (-not (Test-Path $att)) { Write-Warning "Pièce jointe introuvable: $att"; continue }
                    $bytes = [System.IO.File]::ReadAllBytes((Resolve-Path $att))
                    $base64 = [System.Convert]::ToBase64String($bytes)
                    $attachments += @{
                        "@odata.type" = "#microsoft.graph.fileAttachment"
                        name           = [System.IO.Path]::GetFileName($att)
                        contentBytes   = $base64
                    }
                }
            }

            $message = @{
                subject = $p.subject
                body    = @{ contentType = "Text"; content = $p.body_text }
                toRecipients  = $toRecipients
                ccRecipients  = $ccRecipients
                bccRecipients = $bccRecipients
            }
            if ($attachments.Count -gt 0) { $message.attachments = $attachments }

            if ($DryRun) {
                Write-Host "[DRY-RUN] $($p.metadata.id) -> $($toRecipients.Count) destinataire(s)" -ForegroundColor Yellow
            } else {
                Send-MgUserMail -UserId 'me' -Message $message -SaveToSentItems -ErrorAction Stop
                $sentCount++
            }

            if ($sentCount -ge $BatchSize -and -not $DryRun) {
                Start-Sleep -Seconds 1
            }
        }

        if (-not $DryRun -and $MoveSentTo) {
            if (-not (Test-Path $MoveSentTo)) { New-Item -ItemType Directory -Path $MoveSentTo -Force | Out-Null }
            $dest = Join-Path $MoveSentTo ($file.BaseName + "-sent-" + (Get-Date -Format "yyyyMMddHHmmss") + $file.Extension)
            Copy-Item -Path $file.FullName -Destination $dest -Force
        }
    }

    $logFolder = Split-Path -Parent $LogPath
    if ($logFolder -and -not (Test-Path $logFolder)) { New-Item -ItemType Directory -Path $logFolder -Force | Out-Null }
    $logLine = "$(Get-Date -Format o) | sent=$sentCount | dryrun=$DryRun | payload=$Payload"
    Add-Content -Path $LogPath -Value $logLine

    return $sentCount
}
