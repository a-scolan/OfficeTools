function New-MailTemplaterPayload {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$MemberFile,
        [Parameter(Mandatory)]
        [string]$TemplatePath,
        [string]$Subject,
        [hashtable]$TemplateVars,
        [string]$From,
        [string[]]$ToOverride,
        [string[]]$Attachments,
        [string]$OutFolder = "./outputs/mail/staged",
        [switch]$ConsolidatePayloads,
        [ValidateSet("json", "eml", "msg")]
        [string]$OutputFormat = "msg",
        [switch]$Important,
        [ValidateSet(",", ";", "`t", "|", "auto")]
        [string]$CsvDelimiter = "auto",
        [switch]$UseGivenNameOnly
    )

    if (-not (Test-Path $MemberFile)) { throw "MemberFile introuvable." }
    if (-not (Test-Path $TemplatePath)) { throw "TemplatePath introuvable." }

    $emailPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

    # Initialize TemplateVars
    if (-not $TemplateVars) { $TemplateVars = @{} }
    
    # Merge legacy -Subject into TemplateVars for backward compatibility
    if ($Subject) { $TemplateVars['Subject'] = $Subject }

    $attachmentsValidated = @()
    if ($Attachments) {
        foreach ($att in $Attachments) {
            if (-not (Test-Path $att)) { throw "Pièce jointe introuvable: $att" }
            $attachmentsValidated += (Resolve-Path $att).Path
        }
    }

    $template = Get-Content -Path $TemplatePath -Raw -Encoding UTF8

    # Discover template tokens using regex
    $templateTokens = @()
    [regex]::Matches($template, '{{(\w+)}}') | ForEach-Object { 
        $templateTokens += $_.Groups[1].Value 
    }
    $templateTokens = $templateTokens | Select-Object -Unique

    # Warn about unused TemplateVars (keys not found in template)
    $unusedVars = @()
    foreach ($key in $TemplateVars.Keys) {
        if ($key -notin $templateTokens) {
            $unusedVars += $key
        }
    }
    if ($unusedVars.Count -gt 0) {
        Write-Warning "Template variables not found in template: $($unusedVars -join ', ')"
    }

    $members = @()
    if ($MemberFile.ToLower().EndsWith(".csv")) {
        $effectiveDelimiter = if ($CsvDelimiter -eq "auto") {
            Get-CsvDelimiter -Path $MemberFile
        } else {
            $CsvDelimiter
        }
        $members = Import-Csv -Path $MemberFile -Delimiter $effectiveDelimiter
    } else {
        $json = Get-Content -Path $MemberFile -Raw | ConvertFrom-Json
        $members = @($json)
    }

    # Create timestamped output folder
    $timestamp = Get-Date -Format "yyyyMMddHHmmss"
    $outputPath = Join-Path $OutFolder $timestamp
    if (-not (Test-Path $outputPath)) {
        New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
    }

    $payloads = @()
    $now = Get-Date
    
    foreach ($m in $members) {
        $warnings = @()
        
        $userName = if ($UseGivenNameOnly -and $m.display_name) {
            Get-GivenNameFromDisplayName -DisplayName $m.display_name
        } else {
            $m.display_name
        }
        $email = $m.email
        if (-not $email -and $m.upn) { $email = $m.upn }
        if (-not $email) { Write-Warning "Aucune adresse pour $($m.display_name). Ignoré."; continue }
        if ($email -notmatch $emailPattern) { Write-Warning "Email invalide pour $($m.display_name): $email. Ignoré."; continue }

        # Build per-member variable resolution with priority: CLI > CSV > built-in
        $resolvedVars = @{}
        
        # Priority 1: Built-in fields
        $resolvedVars['UserName'] = $userName
        $resolvedVars['Email'] = $email
        if ($m.TeamName) { $resolvedVars['TeamName'] = $m.TeamName }
        elseif ($m.team_id) { $resolvedVars['TeamName'] = $m.team_id }
        
        # Priority 2: CSV columns (exclude already handled built-ins)
        $m.PSObject.Properties | ForEach-Object {
            if ($_.Name -notin @('display_name', 'email', 'upn', 'team_id', 'TeamName')) {
                $resolvedVars[$_.Name] = $_.Value
            }
        }
        
        # Priority 3: CLI TemplateVars (highest priority - overrides everything)
        foreach ($key in $TemplateVars.Keys) {
            $resolvedVars[$key] = $TemplateVars[$key]
        }

        # Replace tokens in body
        $body = $template
        foreach ($token in $templateTokens) {
            if ($resolvedVars.ContainsKey($token)) {
                $value = $resolvedVars[$token]
                $body = $body.Replace("{{$token}}", $value)
            } else {
                $warnings += "Missing token value: {{$token}}"
            }
        }

        # Handle subject - replace tokens while preserving formatting
        $subjectLine = ""
        if ($resolvedVars.ContainsKey('Subject')) {
            $subjectLine = $resolvedVars['Subject']
            foreach ($token in $templateTokens) {
                if ($resolvedVars.ContainsKey($token)) {
                    $value = $resolvedVars[$token]
                    $subjectLine = $subjectLine.Replace("{{$token}}", $value)
                }
            }
        }

        $toList = @()
        if ($ToOverride) { $toList = $ToOverride } else { $toList = @($email) }

        $payload = [pscustomobject]@{
            subject      = $subjectLine
            body_text    = $body
            from         = $From
            to           = $toList
            cc           = @()
            bcc          = @()
            attachments  = $attachmentsValidated
            metadata     = [pscustomobject]@{
                created_at          = $now
                source_member_file  = $MemberFile
                template_variables  = $TemplateVars
                resolved_variables  = $resolvedVars
                warnings            = if ($warnings.Count -gt 0) { $warnings } else { @() }
                member              = $m
                id                  = [guid]::NewGuid().ToString()
            }
        }

        $payloads += $payload

        # Write individual JSON file per email (sanitize filename: only remove path-breaking chars)
        $sanitizedEmail = $email -replace '[/\\?*:|"]', '_'
        $jsonFileName = "$sanitizedEmail.json"
        $jsonFilePath = Join-Path $outputPath $jsonFileName
        
        $payload | ConvertTo-Json -Depth 8 | Out-File -FilePath $jsonFilePath -Encoding UTF8
        
        # Write plain text body file for easy copy-paste into mail clients
        $bodyFileName = "$sanitizedEmail.txt"
        $bodyFilePath = Join-Path $outputPath $bodyFileName
        
        # Format: Subject + body, ready for copy-paste
        $emailContent = "Subject: $subjectLine`r`n`r`n$body"
        $emailContent | Out-File -FilePath $bodyFilePath -Encoding UTF8
        
        # Always generate JSON + TXT
        $generatedFormats = @("json", "txt")
        
        # Always try to generate MSG (default format, if Outlook available)
        try {
            $msgFileName = "$sanitizedEmail.msg"
            $msgFilePath = Join-Path $outputPath $msgFileName
            
            if (Test-OutlookAvailable) {
                $shouldUseExternalSta = ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA')

                if (-not $shouldUseExternalSta) {
                    try {
                        $outlookApp = New-Object -ComObject Outlook.Application
                        $mailItem = $outlookApp.CreateItem(0)
                        
                        $mailItem.Subject = $subjectLine
                        $mailItem.Body = $body
                        $mailItem.To = ($toList -join '; ')
                        if ($From) {
                            $account = Get-OutlookAccount -AccountHint $From -OutlookApp $outlookApp
                            if ($account) {
                                $mailItem.SendUsingAccount = $account
                                Write-Verbose "Using account: $($account.DisplayName) ($($account.SmtpAddress))"
                            } else {
                                Write-Warning "Account '$From' not found. Using default account."
                            }
                        }
                        if ($ccList.Count -gt 0) { $mailItem.CC = ($ccList -join '; ') }
                        if ($bccList.Count -gt 0) { $mailItem.BCC = ($bccList -join '; ') }
                        if ($Important) { $mailItem.Importance = 2 }
                        
                        # Save with absolute path
                        $msgFilePathAbsolute = [System.IO.Path]::GetFullPath($msgFilePath)
                        $mailItem.SaveAs($msgFilePathAbsolute, 3)
                        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mailItem) | Out-Null
                        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlookApp) | Out-Null
                        
                        $generatedFormats += "msg"
                    }
                    catch {
                        Write-Warning "Failed to generate MSG in current session: $_"
                        # Force STA helper if direct method failed
                        $shouldUseExternalSta = $true
                    }
                }

                if ($shouldUseExternalSta -and ($generatedFormats -notcontains "msg")) {
                    try {
                        # Ensure output directory exists before STA helper runs
                        if (-not (Test-Path $outputPath)) { New-Item -ItemType Directory -Path $outputPath -Force | Out-Null }
                        
                        # Convert to absolute path for STA helper process
                        $msgFilePathAbsolute = [System.IO.Path]::GetFullPath($msgFilePath)
                        
                        $staScript = @'
param([string]$jsonPath, [string]$msgPath)
$data = Get-Content $jsonPath -Raw | ConvertFrom-Json
$outlook = New-Object -ComObject Outlook.Application
$mail = $outlook.CreateItem(0)
$mail.Subject = $data.subject
$mail.Body = $data.body
if ($data.to) { $mail.To = $data.to }
if ($data.from) {
    $accounts = $outlook.Session.Accounts
    $account = $null
    foreach ($acc in $accounts) {
        if ($acc.SmtpAddress -ilike "*$($data.from)*" -or $acc.DisplayName -ilike "*$($data.from)*") {
            $account = $acc
            break
        }
    }
    if ($account) { $mail.SendUsingAccount = $account }
}
if ($data.cc) { $mail.CC = $data.cc }
if ($data.bcc) { $mail.BCC = $data.bcc }
if ($data.importance) { $mail.Importance = $data.importance }
$mail.SaveAs($msgPath, 3)
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
'@
                        $tempScript = Join-Path $env:TEMP ([System.IO.Path]::GetRandomFileName() + '.ps1')
                        $tempJson = Join-Path $env:TEMP ([System.IO.Path]::GetRandomFileName() + '.json')
                        
                        $emailData = @{
                            subject = $subjectLine
                            body = $body
                            to = ($toList -join '; ')
                            cc = ($ccList -join '; ')
                            bcc = ($bccList -join '; ')
                            from = $From
                            importance = if ($Important) { 2 } else { $null }
                        }
                        $emailData | ConvertTo-Json | Out-File -FilePath $tempJson -Encoding UTF8
                        Set-Content -Path $tempScript -Value $staScript -Encoding UTF8

                        & powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File $tempScript -jsonPath $tempJson -msgPath $msgFilePathAbsolute

                        if (Test-Path $msgFilePath) {
                            $generatedFormats += "msg"
                        }

                        if (Test-Path $tempJson) { Remove-Item $tempJson -Force }
                        if (Test-Path $tempScript) { Remove-Item $tempScript -Force }
                    }
                    catch {
                        Write-Warning "Failed to generate MSG via STA helper: $_"
                    }
                }
            }
            
            # If MSG generation failed or Outlook unavailable, generate EML as fallback
            if ($generatedFormats -notcontains "msg") {
                try {
                    $emlFileName = "$sanitizedEmail.eml"
                    $emlFilePath = Join-Path $outputPath $emlFileName
                    
                    $emlPayload = @{
                        to        = ($toList -join ', ')
                        from      = if ($From) { $From } else { "noreply@example.com" }
                        subject   = $subjectLine
                        body_text = $body
                    }
                    
                    New-EmlMessage -Payload $emlPayload -OutputPath $emlFilePath
                    $generatedFormats += "eml"
                }
                catch {
                    Write-Warning "Failed to generate EML fallback for $email : $_"
                }
            }
        }
        catch {
            Write-Warning "Failed to generate MSG for $email : $_"
        }
        
        # Generate additional requested format (if not MSG/EML which are already default)
        if ($OutputFormat -notin @("msg", "json", "eml")) {
            switch ($OutputFormat) {
                "eml" {
                    try {
                        $emlFileName = "$sanitizedEmail.eml"
                        $emlFilePath = Join-Path $outputPath $emlFileName
                        
                        $emlPayload = @{
                            to        = ($toList -join ', ')
                            from      = if ($From) { $From } else { "noreply@example.com" }
                            subject   = $subjectLine
                            body_text = $body
                        }
                        
                        New-EmlMessage -Payload $emlPayload -OutputPath $emlFilePath
                        $generatedFormats += "eml"
                    }
                    catch {
                        Write-Warning "Failed to generate EML for $email : $_"
                    }
                }
            }
        }
        
        # Add generated formats to metadata
        $payload.metadata | Add-Member -MemberType NoteProperty -Name "generated_formats" -Value $generatedFormats -Force
    }

    # Optionally write consolidated file
    if ($ConsolidatePayloads) {
        $consolidatedPath = Join-Path $outputPath "payloads.json"
        $payloads | ConvertTo-Json -Depth 8 | Out-File -FilePath $consolidatedPath -Encoding UTF8
    }

    return $payloads
}
