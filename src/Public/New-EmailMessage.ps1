function New-EmlMessage {
    <#
    .SYNOPSIS
    Converts an email payload to EML format (MIME RFC 2822).
    
    .DESCRIPTION
    Generates an EML file from a structured email payload. EML is a plain text
    MIME format that's compatible with most email clients including Outlook.
    No external dependencies required.
    
    .PARAMETER Payload
    Hashtable containing email payload with keys: to, from, subject, body_text
    
    .PARAMETER OutputPath
    File path where EML file will be created (with .eml extension)
    
    .OUTPUTS
    System.String - Path to the created EML file
    
    .EXAMPLE
    $payload = @{
        to = "user@example.com"
        from = "sender@example.com"
        subject = "Test Email"
        body_text = "This is a test"
    }
    New-EmlMessage -Payload $payload -OutputPath "C:\email.eml"
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Payload,
        
        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )
    
    try {
        # Validate required payload fields
        $requiredFields = @("to", "from", "subject", "body_text")
        foreach ($field in $requiredFields) {
            if (-not $Payload.ContainsKey($field)) {
                throw "Payload missing required field: $field"
            }
        }
        
        # Generate timestamp in RFC 2822 format
        $timestamp = [System.DateTime]::UtcNow.ToString("ddd, dd MMM yyyy HH:mm:ss +0000")
        
        # Generate Message-ID
        $hostname = [System.Net.Dns]::GetHostName()
        $messageId = "$([guid]::NewGuid().ToString('N'))@$hostname"
        
        # Build EML headers (RFC 2822 format)
        $emlHeaders = @(
            "From: $($Payload.from)"
            "To: $($Payload.to)"
            "Subject: $($Payload.subject)"
            "Date: $timestamp"
            "Message-ID: <$messageId>"
            "MIME-Version: 1.0"
            "Content-Type: text/plain; charset=UTF-8"
            "Content-Transfer-Encoding: 8bit"
            ""  # blank line separates headers from body
        )
        
        # Combine headers and body
        $emlContent = ($emlHeaders -join "`r`n") + $Payload.body_text
        
        # Write EML file using UTF8
        $utf8Encoding = [System.Text.Encoding]::UTF8
        [System.IO.File]::WriteAllText($OutputPath, $emlContent, $utf8Encoding)
        
        return $OutputPath
    }
    catch {
        throw "Failed to create EML message: $_"
    }
}

function Test-OutlookAvailable {
    <#
    .SYNOPSIS
    Tests if Microsoft Outlook is available on the system.
    
    .DESCRIPTION
    Attempts to create a COM object for Outlook.Application to verify
    that Outlook is installed and accessible. Returns $true if successful,
    $false otherwise.
    
    .OUTPUTS
    System.Boolean - $true if Outlook is available, $false otherwise
    
    .EXAMPLE
    if (Test-OutlookAvailable) {
        Write-Host "Outlook is available"
    } else {
        Write-Host "Outlook is not available"
    }
    #>
    
    [CmdletBinding()]
    param()
    
    try {
        $outlookObj = New-Object -ComObject Outlook.Application
        $null = $outlookObj
        return $true
    }
    catch {
        return $false
    }
}

function Convert-EmlToMsg {
    <#
    .SYNOPSIS
    Converts an EML file to MSG format using Outlook COM.
    
    .DESCRIPTION
    Uses Outlook's COM interface to convert an EML file to MSG format.
    Requires Outlook to be installed. If Outlook is not available,
    returns $null and writes a warning.
    
    .PARAMETER EmlPath
    Path to the EML file to convert
    
    .PARAMETER OutputPath
    Path where the MSG file will be created (with .msg extension)
    
    .OUTPUTS
    System.String - Path to created MSG file if successful, $null if Outlook unavailable
    
    .NOTES
    This function requires Outlook to be installed. If Outlook is not available,
    it will write a warning and return $null.
    
    .EXAMPLE
    $msgPath = Convert-EmlToMsg -EmlPath "C:\email.eml" -OutputPath "C:\email.msg"
    if ($null -eq $msgPath) {
        Write-Host "Outlook not available, using EML instead"
    }
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$EmlPath,
        
        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )
    
    if (-not (Test-Path $EmlPath)) {
        throw "EML file not found: $EmlPath"
    }
    
    # Check if Outlook is available
    if (-not (Test-OutlookAvailable)) {
        Write-Warning "Outlook is not available. Cannot convert EML to MSG format. The email will be saved as EML only."
        return $null
    }
    
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNameSpace("MAPI")
        
        # Read EML content
        $emlContent = [System.IO.File]::ReadAllText($EmlPath)
        
        # Parse EML headers to extract To, From, Subject, Body
        $lines = $emlContent -split "`r`n"
        $headers = @{}
        $bodyStartIndex = 0
        
        for ($i = 0; $i -lt $lines.Count; $i++) {
            $line = $lines[$i]
            
            # Empty line marks start of body
            if ([string]::IsNullOrWhiteSpace($line)) {
                $bodyStartIndex = $i + 1
                break
            }
            
            # Parse header line (e.g., "From: user@example.com")
            if ($line -match '^([^:]+):\s*(.+)$') {
                $headerName = $matches[1].ToLower()
                $headerValue = $matches[2]
                $headers[$headerName] = $headerValue
            }
        }
        
        # Extract body (everything after headers)
        $body = $lines[$bodyStartIndex..($lines.Count - 1)] -join "`r`n"
        
        # Create a mail item
        $mailItem = $outlook.CreateItem(0)  # 0 = olMailItem
        $mailItem.Subject = $headers['subject']
        $mailItem.To = $headers['to']
        $mailItem.From = $headers['from']
        $mailItem.Body = $body
        
        # Save as MSG
        $mailItem.SaveAs($OutputPath, 3)  # 3 = olMSG format
        
        # Cleanup
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($mailItem) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
        
        return $OutputPath
    }
    catch {
        Write-Warning "Failed to convert EML to MSG: $_. The email will be saved as EML only."
        return $null
    }
}

function Get-EmailMessageFormat {
    <#
    .SYNOPSIS
    Determines the format of an email file by extension and content.
    
    .DESCRIPTION
    Identifies whether a file is JSON, EML, or MSG format by examining
    the file extension and/or content structure.
    
    .PARAMETER Path
    Path to the email file
    
    .OUTPUTS
    System.String - Format type: "json", "eml", "msg", or "unknown"
    
    .EXAMPLE
    $format = Get-EmailMessageFormat -Path "C:\email.json"
    # Returns: "json"
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    
    if (-not (Test-Path $Path)) {
        return "unknown"
    }
    
    $extension = [System.IO.Path]::GetExtension($Path).ToLower()
    
    # Check by extension first
    switch ($extension) {
        ".json" { return "json" }
        ".eml" { return "eml" }
        ".msg" { return "msg" }
        default {
            # Try to determine by content
            try {
                $content = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
                
                # JSON format
                if ($content.TrimStart().StartsWith('{') -or $content.TrimStart().StartsWith('[')) {
                    return "json"
                }
                
                # EML format (has MIME headers)
                if ($content -match '^[A-Za-z\-]+:\s+.+') {
                    return "eml"
                }
            }
            catch {
                # If file can't be read as text, try binary MSG detection
                $bytes = [System.IO.File]::ReadAllBytes($Path)
                if ($bytes.Count -gt 4) {
                    # MSG files start with D0CF11E0 (OLE container)
                    if ($bytes[0] -eq 0xD0 -and $bytes[1] -eq 0xCF -and $bytes[2] -eq 0x11 -and $bytes[3] -eq 0xE0) {
                        return "msg"
                    }
                }
            }
            
            return "unknown"
        }
    }
}
function ConvertFrom-EmlMessage {
    <#
    .SYNOPSIS
    Converts an EML message to a standardized payload object.
    
    .DESCRIPTION
    Parses EML format content and extracts headers and body into a payload
    structure compatible with the email sending pipeline.
    
    .PARAMETER EmlContent
    Raw EML file content as a string
    
    .OUTPUTS
    System.Management.Automation.PSCustomObject - Payload object with to, from, subject, body_text, etc.
    
    .EXAMPLE
    $emlContent = Get-Content -Path "email.eml" -Raw
    $payload = ConvertFrom-EmlMessage -EmlContent $emlContent
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$EmlContent
    )
    
    $lines = $emlContent -split "`r`n"
    $headers = @{}
    $bodyStartIndex = 0
    
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        
        # Empty line marks start of body
        if ([string]::IsNullOrWhiteSpace($line)) {
            $bodyStartIndex = $i + 1
            break
        }
        
        # Parse header line (e.g., "From: user@example.com")
        if ($line -match '^([^:]+):\s*(.+)$') {
            $headerName = $matches[1].ToLower()
            $headerValue = $matches[2]
            
            # Handle multi-line headers (continuation lines start with whitespace)
            if ($i + 1 -lt $lines.Count -and $lines[$i + 1] -match '^\s') {
                $headerValue += ' ' + $lines[$i + 1].Trim()
            }
            
            $headers[$headerName] = $headerValue
        }
    }
    
    # Extract body
    $body = $lines[$bodyStartIndex..($lines.Count - 1)] -join "`r`n"
    
    # Build payload object
    $payload = [pscustomobject]@{
        subject     = $headers['subject']
        body_text   = $body
        from        = $headers['from']
        to          = @($headers['to'] -split ',\s*')
        cc          = if ($headers['cc']) { @($headers['cc'] -split ',\s*') } else { @() }
        bcc         = if ($headers['bcc']) { @($headers['bcc'] -split ',\s*') } else { @() }
        attachments = @()
        metadata    = [pscustomobject]@{
            source_format = "eml"
            created_at    = Get-Date
            warnings      = @()
        }
    }
    
    return $payload
}

function ConvertFrom-MsgMessage {
    <#
    .SYNOPSIS
    Converts an MSG message to a standardized payload object.
    
    .DESCRIPTION
    Parses MSG format file and extracts message properties into a payload
    structure compatible with the email sending pipeline. Requires Outlook.
    
    .PARAMETER MsgPath
    Path to the MSG file
    
    .OUTPUTS
    System.Management.Automation.PSCustomObject - Payload object with to, from, subject, body_text, etc.
    
    .EXAMPLE
    $payload = ConvertFrom-MsgMessage -MsgPath "C:\email.msg"
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$MsgPath
    )
    
    if (-not (Test-Path $MsgPath)) {
        throw "MSG file not found: $MsgPath"
    }
    
    if (-not (Test-OutlookAvailable)) {
        throw "Outlook is required to parse MSG files"
    }
    
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNameSpace("MAPI")
        
        # Open MSG file
        $mailItem = $namespace.OpenSharedItem($MsgPath)
        
        # Build payload object
        $payload = [pscustomobject]@{
            subject     = $mailItem.Subject
            body_text   = $mailItem.Body
            from        = $mailItem.SenderEmailAddress
            to          = @($mailItem.To -split ',\s*')
            cc          = if ($mailItem.CC) { @($mailItem.CC -split ',\s*') } else { @() }
            bcc         = if ($mailItem.BCC) { @($mailItem.BCC -split ',\s*') } else { @() }
            attachments = @()
            metadata    = [pscustomobject]@{
                source_format = "msg"
                created_at    = Get-Date
                warnings      = @()
            }
        }
        
        # Extract attachments
        if ($mailItem.Attachments.Count -gt 0) {
            foreach ($att in $mailItem.Attachments) {
                $payload.attachments += $att.FileName
            }
        }
        
        # Cleanup
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($mailItem) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
        
        return $payload
    }
    catch {
        throw "Failed to parse MSG file: $_"
    }
}

function Get-OutlookAccounts {
    <#
    .SYNOPSIS
    List all Outlook accounts configured in the system.
    
    .DESCRIPTION
    Returns a list of all email accounts configured in Outlook,
    including their display names and SMTP addresses.
    
    .OUTPUTS
    System.Management.Automation.PSCustomObject[] - Array of account objects
    
    .EXAMPLE
    $accounts = Get-OutlookAccounts
    foreach ($acc in $accounts) {
        Write-Host "$($acc.DisplayName) <$($acc.SmtpAddress)>"
    }
    #>
    
    if (-not (Test-OutlookAvailable)) {
        Write-Warning "Outlook is not available on this system."
        return @()
    }
    
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $accounts = @()
        
        foreach ($account in $outlook.Session.Accounts) {
            $accounts += [PSCustomObject]@{
                DisplayName = $account.DisplayName
                SmtpAddress = $account.SmtpAddress
                AccountType = $account.AccountType
                RootFolder  = $account.RootFolder.Name
            }
        }
        
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
        
        return $accounts
    }
    catch {
        Write-Warning "Failed to retrieve Outlook accounts: $_"
        return @()
    }
}

function Find-OutlookAccount {
    <#
    .SYNOPSIS
    Find a specific Outlook account by name or email.
    
    .DESCRIPTION
    Searches for an Outlook account matching the provided criteria.
    Can match by DisplayName or SmtpAddress with case-insensitive comparison.
    
    .PARAMETER AccountName
    Display name or email address to search for.
    Supports partial matches and wildcards.
    
    .PARAMETER Exact
    If specified, requires exact match. Otherwise, uses pattern matching.
    
    .OUTPUTS
    System.Management.Automation.PSCustomObject - Account object if found, $null otherwise
    
    .EXAMPLE
    $account = Find-OutlookAccount -AccountName "user@example.com"
    
    .EXAMPLE
    $account = Find-OutlookAccount -AccountName "Sales" -Exact
    #>
    
    param(
        [Parameter(Mandatory)]
        [string]$AccountName,
        
        [switch]$Exact
    )
    
    if (-not (Test-OutlookAvailable)) {
        Write-Warning "Outlook is not available on this system."
        return $null
    }
    
    try {
        $outlook = New-Object -ComObject Outlook.Application
        
        foreach ($account in $outlook.Session.Accounts) {
            $displayNameMatch = if ($Exact) {
                $account.DisplayName -ieq $AccountName
            } else {
                $account.DisplayName -ilike "*$AccountName*"
            }
            
            $smtpMatch = if ($Exact) {
                $account.SmtpAddress -ieq $AccountName
            } else {
                $account.SmtpAddress -ilike "*$AccountName*"
            }
            
            if ($displayNameMatch -or $smtpMatch) {
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
                
                return [PSCustomObject]@{
                    DisplayName = $account.DisplayName
                    SmtpAddress = $account.SmtpAddress
                    AccountType = $account.AccountType
                    RootFolder  = $account.RootFolder.Name
                }
            }
        }
        
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
        return $null
        
    }
    catch {
        Write-Warning "Failed to search Outlook accounts: $_"
        return $null
    }
}

function Test-MsgFileValidity {
    <#
    .SYNOPSIS
    Validates that a .msg file is readable and contains required fields.
    
    .DESCRIPTION
    Opens a .msg file via Outlook COM and checks that it has
    a recipient (To field), subject, and body text.
    
    .PARAMETER MsgPath
    Path to the .msg file to validate.
    
    .OUTPUTS
    System.Boolean - $true if valid, $false otherwise
    
    .EXAMPLE
    if (Test-MsgFileValidity -MsgPath "C:\email.msg") {
        Write-Host "Ready to send"
    }
    #>
    
    param(
        [Parameter(Mandatory)]
        [string]$MsgPath
    )
    
    if (-not (Test-Path $MsgPath)) {
        Write-Warning "File not found: $MsgPath"
        return $false
    }
    
    if (-not (Test-OutlookAvailable)) {
        Write-Warning "Outlook is not available"
        return $false
    }
    
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNameSpace("MAPI")
        
        $mailItem = $namespace.OpenSharedItem($MsgPath)
        
        if (-not $mailItem) {
            return $false
        }
        
        $hasTo = -not [string]::IsNullOrWhiteSpace($mailItem.To)
        $hasSubject = -not [string]::IsNullOrWhiteSpace($mailItem.Subject)
        $hasBody = -not [string]::IsNullOrWhiteSpace($mailItem.Body)
        
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mailItem) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
        
        return ($hasTo -and $hasSubject -and $hasBody)
        
    }
    catch {
        Write-Warning "Failed to validate $MsgPath : $_"
        return $false
    }
}