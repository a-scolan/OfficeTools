function Send-MailTemplaterOutlookDirect {
    <#
    .SYNOPSIS
    Sends .msg files directly via Outlook COM interface instead of Graph API.
    
    .DESCRIPTION
    This function provides an alternative to Send-MailTemplaterMail by using
    Outlook's COM interface to send pre-created .msg files directly. This approach:
    
    - Uses the user's Outlook account configuration
    - Sends from the configured sender account directly
    - Respects Outlook's mail rules and signatures
    - Provides a more authentic "sent from Outlook" experience
    - Does not require Microsoft Graph API authentication
    
    Requires:
    - Outlook to be installed and accessible
    - .msg files created by New-MailTemplaterPayload
    
    .PARAMETER MsgPath
    Path to a single .msg file or directory containing .msg files to send.
    
    .PARAMETER BatchSize
    Number of emails to send before pausing (default: 20).
    
    .PARAMETER DelayBetweenMessages
    Delay in seconds between sending messages (default: 0.5).
    
    .PARAMETER DryRun
    Preview what would be sent without actually sending.
    
    .PARAMETER MoveSentTo
    Directory to move sent .msg files to after successful sending.
    
    .PARAMETER LogPath
    Path to log file for recording send operations.
    
    .PARAMETER Account
    Optional Outlook account name to send from. If not specified,
    uses the default Outlook account.
    
    .OUTPUTS
    System.Int32 - Number of messages sent successfully
    
    .EXAMPLE
    # Send all .msg files in a directory
    Send-MailTemplaterOutlookDirect -MsgPath "./outputs/mail" -DryRun
    
    .EXAMPLE
    # Send from a specific account and move sent files
    Send-MailTemplaterOutlookDirect `
        -MsgPath "./outputs/mail" `
        -Account "user@example.com" `
        -MoveSentTo "./outputs/mail/sent"
    
    .NOTES
    This function uses Outlook's COM interface and is Windows-specific.
    Requires Outlook to be running or will launch it if needed.
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$MsgPath,
        
        [int]$BatchSize = 20,
        
        [double]$DelayBetweenMessages = 0.5,
        
        [switch]$DryRun,
        
        [string]$MoveSentTo,
        
        [string]$LogPath = "./outputs/mail/logs/send-outlook.log",
        
        [string]$Account
    )
    
    # Validate Outlook is available
    if (-not (Test-OutlookAvailable)) {
        throw "Outlook is not available on this system. Cannot send via Outlook COM interface."
    }
    
    # Get msg files
    $msgFiles = @()
    if (Test-Path $MsgPath -PathType Container) {
        $msgFiles = @(Get-ChildItem -Path $MsgPath -Filter "*.msg" -Recurse)
    } elseif (Test-Path $MsgPath -PathType Leaf) {
        if ([System.IO.Path]::GetExtension($MsgPath) -eq '.msg') {
            $msgFiles = @(Get-Item $MsgPath)
        } else {
            throw "Specified file is not a .msg file."
        }
    } else {
        throw "Path not found: $MsgPath"
    }
    
    if ($msgFiles.Count -eq 0) {
        Write-Warning "No .msg files found in $MsgPath"
        return 0
    }
    
    Write-Host "[Outlook] Found $($msgFiles.Count) .msg files to process" -ForegroundColor Cyan
    
    $sentCount = 0
    $failedCount = 0
    
    try {
        # Create Outlook COM object
        $outlook = New-Object -ComObject Outlook.Application
        
        # Get the MAPI namespace
        $namespace = $outlook.GetNameSpace("MAPI")
        
        # Resolve account if specified
        $selectedAccount = $null
        if ($Account) {
            foreach ($acc in $outlook.Session.Accounts) {
                if ($acc.DisplayName -ilike $Account -or $acc.SmtpAddress -ilike $Account) {
                    $selectedAccount = $acc
                    Write-Host "[Outlook] Using account: $($acc.DisplayName) <$($acc.SmtpAddress)>" -ForegroundColor Green
                    break
                }
            }
            
            if (-not $selectedAccount) {
                Write-Warning "Account '$Account' not found. Available accounts:"
                foreach ($acc in $outlook.Session.Accounts) {
                    Write-Warning "  - $($acc.DisplayName) <$($acc.SmtpAddress)>"
                }
                throw "Specified account not found."
            }
        } else {
            # Use default account (first available)
            if ($outlook.Session.Accounts.Count -gt 0) {
                $selectedAccount = $outlook.Session.Accounts.Item(1)
                Write-Host "[Outlook] Using default account: $($selectedAccount.DisplayName) <$($selectedAccount.SmtpAddress)>" -ForegroundColor Green
            }
        }
        
        $batchCounter = 0
        
        foreach ($msgFile in $msgFiles) {
            try {
                if ($DryRun) {
                    Write-Host "[DRY-RUN] Would send: $($msgFile.Name)" -ForegroundColor Yellow
                    $sentCount++
                } else {
                    # Open the .msg file
                    $mailItem = $namespace.GetItemFromID($msgFile.FullName)
                    
                    # If we couldn't open it that way, try the alternative method
                    if (-not $mailItem) {
                        # Create a temporary copy to work with
                        $tempPath = Join-Path $env:TEMP "$([System.IO.Path]::GetRandomFileName()).msg"
                        Copy-Item -Path $msgFile.FullName -Destination $tempPath -Force
                        
                        # Open from Documents folder or temp
                        $outlook.CreateItemFromTemplate($tempPath, $null)
                        $mailItem = $namespace.GetItemFromID($tempPath)
                    }
                    
                    if ($mailItem) {
                        # Set the account to send from
                        if ($selectedAccount) {
                            $mailItem.SendUsingAccount = $selectedAccount
                        }
                        
                        # Send the message
                        $mailItem.Send()
                        
                        Write-Host "[OK] Sent: $($msgFile.Name)" -ForegroundColor Green
                        $sentCount++
                        
                        # Cleanup COM object
                        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mailItem) | Out-Null
                        
                        # Move to sent folder if requested
                        if ($MoveSentTo) {
                            if (-not (Test-Path $MoveSentTo)) {
                                New-Item -ItemType Directory -Path $MoveSentTo -Force | Out-Null
                            }
                            $dest = Join-Path $MoveSentTo "$($msgFile.BaseName)-sent-$(Get-Date -Format 'yyyyMMddHHmmss').msg"
                            Move-Item -Path $msgFile.FullName -Destination $dest -Force
                        }
                    } else {
                        Write-Warning "Could not open message: $($msgFile.Name)"
                        $failedCount++
                    }
                }
                
                # Batch delay
                $batchCounter++
                if ($batchCounter -ge $BatchSize -and -not $DryRun) {
                    Write-Host "[Outlook] Batch of $BatchSize sent, pausing..." -ForegroundColor Cyan
                    Start-Sleep -Seconds 2
                    $batchCounter = 0
                } elseif (-not $DryRun) {
                    Start-Sleep -Milliseconds ($DelayBetweenMessages * 1000)
                }
                
            } catch {
                Write-Warning "Error processing $($msgFile.Name): $_"
                $failedCount++
            }
        }
        
    } finally {
        # Cleanup Outlook COM objects
        if ($outlook) {
            if ($namespace) {
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null
            }
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
        }
    }
    
    # Log the operation
    $logFolder = Split-Path -Parent $LogPath
    if ($logFolder -and -not (Test-Path $logFolder)) {
        New-Item -ItemType Directory -Path $logFolder -Force | Out-Null
    }
    
    $logLine = "$(Get-Date -Format o) | sent=$sentCount | failed=$failedCount | dryrun=$DryRun | path=$MsgPath"
    Add-Content -Path $LogPath -Value $logLine
    
    Write-Host "`n[Summary] Sent: $sentCount | Failed: $failedCount | Total: $($msgFiles.Count)" -ForegroundColor Cyan
    
    return $sentCount
}
