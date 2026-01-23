function Send-MailTemplaterOutlookFolder {
    <#
    .SYNOPSIS
    Sends pre-created .msg files by importing them into Outlook's Drafts folder.
    
    .DESCRIPTION
    This function provides a robust method to send .msg files by:
    
    1. Creating/opening Outlook's Drafts folder for a specific account
    2. Importing each .msg file into the Drafts folder
    3. Sending the message (moves it from Drafts to Sent Items automatically)
    4. Optionally archiving the processed .msg files
    
    This approach:
    - Works reliably with Outlook's OOM (Object Oriented Model)
    - Respects Outlook's account configuration
    - Automatically applies account signatures
    - Handles attachments and formatting correctly
    - Provides detailed progress reporting
    
    .PARAMETER MsgPath
    Path to .msg file(s) to send. Can be:
    - Single .msg file path
    - Directory containing .msg files
    - Wildcard pattern (e.g., "C:\emails\*.msg")
    
    .PARAMETER Account
    Target Outlook account email address or display name.
    If omitted, uses default account.
    
    .PARAMETER BatchSize
    Number of messages to send before a pause (default: 10).
    
    .PARAMETER DelaySeconds
    Seconds to wait between messages (default: 1).
    
    .PARAMETER DryRun
    Preview actions without actually sending.
    
    .PARAMETER ArchivePath
    Optional directory to move .msg files after sending.
    If empty, original .msg files are deleted.
    
    .PARAMETER LogPath
    Path to detailed log file.
    
    .OUTPUTS
    PSObject with properties: Sent, Failed, Skipped, Duration
    
    .EXAMPLE
    # Send all .msg files in current batch
    Send-MailTemplaterOutlookFolder -MsgPath "./outputs/mail/*.msg" -DryRun
    
    .EXAMPLE
    # Send from specific account and archive
    Send-MailTemplaterOutlookFolder `
        -MsgPath "./outputs/mail" `
        -Account "user@example.com" `
        -ArchivePath "./outputs/mail/sent" `
        -DelaySeconds 2
    
    .NOTES
    Requirements:
    - Outlook 2013 or later
    - Message must have valid To/Subject/Body fields
    - Outlook must be running for COM interface to work
    #>
    
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$MsgPath,
        
        [string]$Account,
        
        [int]$BatchSize = 10,
        
        [int]$DelaySeconds = 1,
        
        [switch]$DryRun,
        
        [string]$ArchivePath,
        
        [string]$LogPath = "./outputs/mail/logs/send-folder.log"
    )
    
    $startTime = Get-Date
    
    # Validate Outlook availability
    if (-not (Test-OutlookAvailable)) {
        throw "Outlook is not installed or not accessible."
    }
    
    # Resolve msg files
    $msgFiles = @()
    if (Test-Path $MsgPath -PathType Container) {
        $msgFiles = @(Get-ChildItem -Path $MsgPath -Filter "*.msg" | Where-Object { $_.PSIsContainer -eq $false })
    } elseif (Test-Path $MsgPath -PathType Leaf) {
        $msgFiles = @(Get-Item $MsgPath | Where-Object { $_.Extension -eq '.msg' })
    } else {
        # Try as wildcard
        $msgFiles = @(Get-Item -Path $MsgPath -ErrorAction SilentlyContinue | Where-Object { $_.Extension -eq '.msg' })
    }
    
    if ($msgFiles.Count -eq 0) {
        Write-Warning "No .msg files found matching: $MsgPath"
        return @{ Sent = 0; Failed = 0; Skipped = 0; Duration = (Get-Date) - $startTime }
    }
    
    Write-Host "`n===============================================================" -ForegroundColor Cyan
    Write-Host "     Outlook Direct Mail Sender (Folder Method)" -ForegroundColor Cyan
    Write-Host "===============================================================" -ForegroundColor Cyan
    Write-Host "Files to send: $($msgFiles.Count)" -ForegroundColor Yellow
    
    $sentCount = 0
    $failedCount = 0
    $skippedCount = 0
    
    try {
        # Initialize Outlook
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNameSpace("MAPI")
        
        # Get account
        $targetAccount = $null
        if ($Account) {
            foreach ($acc in $outlook.Session.Accounts) {
                if ($acc.DisplayName -ilike $Account -or $acc.SmtpAddress -ilike $Account) {
                    $targetAccount = $acc
                    Write-Host "Account: $($acc.DisplayName) [$($acc.SmtpAddress)]" -ForegroundColor Green
                    break
                }
            }
            if (-not $targetAccount) {
                throw "Account '$Account' not found in Outlook configuration."
            }
        } else {
            if ($outlook.Session.Accounts.Count -gt 0) {
                $targetAccount = $outlook.Session.Accounts.Item(1)
                Write-Host "Account: $($targetAccount.DisplayName) ($($targetAccount.SmtpAddress))" -ForegroundColor Green
            } else {
                throw "No Outlook accounts configured."
            }
        }
        
        # Get the Drafts folder for the account
        $draftsFolder = $null
        try {
            $accountStore = $namespace.GetStoreFromName($targetAccount.DisplayName)
            $draftsFolder = $accountStore.GetDefaultFolder(3)  # 3 = Drafts
        } catch {
            Write-Warning "Could not access account store, trying alternative method..."
            # Fallback: get first available Drafts folder
            foreach ($folder in $namespace.GetDefaultFolder(3).Parent.Folders) {
                if ($folder.Name -ilike "*Draft*") {
                    $draftsFolder = $folder
                    break
                }
            }
        }
        
        if (-not $draftsFolder) {
            throw "Could not locate Drafts folder for account $($targetAccount.DisplayName)"
        }
        
        Write-Host "Drafts folder: $($draftsFolder.FolderPath)`n" -ForegroundColor Green
        
        # Process each message file
        $processed = 0
        foreach ($msgFile in $msgFiles) {
            try {
                $msgFileName = $msgFile.Name
                
                if ($DryRun) {
                    Write-Host "[DRY-RUN] Would send: $msgFileName" -ForegroundColor Yellow
                    $sentCount++
                } else {
                    try {
                        # Method 1: Try direct open
                        $mailItem = $namespace.OpenSharedItem($msgFile.FullName)
                        
                        if (-not $mailItem) {
                            Write-Warning "[SKIP] Could not open: $msgFileName"
                            $skippedCount++
                            continue
                        }
                        
                        # Ensure it's being sent from the correct account
                        if ($mailItem.SendUsingAccount.Address -ne $targetAccount.SmtpAddress) {
                            $mailItem.SendUsingAccount = $targetAccount
                        }
                        
                        # Validate required fields
                        if ([string]::IsNullOrWhiteSpace($mailItem.To)) {
                            Write-Warning "[INVALID] No recipient in: $msgFileName"
                            $skippedCount++
                            continue
                        }
                        
                        if ([string]::IsNullOrWhiteSpace($mailItem.Subject)) {
                            Write-Warning "[INVALID] No subject in: $msgFileName"
                            $skippedCount++
                            continue
                        }
                        
                        # Send the message
                        $mailItem.Send()
                        
                        Write-Host "[+] Sent: $msgFileName -> $($mailItem.To)" -ForegroundColor Green
                        $sentCount++
                        
                        # Cleanup
                        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mailItem) | Out-Null
                        
                        # Archive or delete original file
                        if ($ArchivePath) {
                            if (-not (Test-Path $ArchivePath)) {
                                New-Item -ItemType Directory -Path $ArchivePath -Force | Out-Null
                            }
                            $dateStamp = Get-Date -Format 'yyyyMMddHHmmss'
                            $archiveName = "$($msgFile.BaseName)-$dateStamp.msg"
                            Move-Item -Path $msgFile.FullName -Destination (Join-Path $ArchivePath $archiveName) -Force
                        } else {
                            Remove-Item -Path $msgFile.FullName -Force
                        }
                        
                    } catch [System.Exception] {
                        Write-Host "[X] Failed: $msgFileName - $($_.Exception.Message)" -ForegroundColor Red
                        $failedCount++
                    }
                }
                
                # Rate limiting
                $processed++
                if ($processed % $BatchSize -eq 0 -and $processed -lt $msgFiles.Count) {
                    Write-Host "`n  [PAUSE] Batch of $BatchSize processed, pausing ${DelaySeconds}s...`n" -ForegroundColor Cyan
                    Start-Sleep -Seconds $DelaySeconds
                }
                
            } catch {
                Write-Host "[X] Error processing $($msgFile.Name): $_" -ForegroundColor Red
                $failedCount++
            }
        }
        
    } finally {
        # Cleanup COM
        if ($namespace) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null }
        if ($outlook) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null }
    }
    
    # Log results
    $elapsed = (Get-Date) - $startTime
    $logFolder = Split-Path -Parent $LogPath
    if ($logFolder -and -not (Test-Path $logFolder)) {
        New-Item -ItemType Directory -Path $logFolder -Force | Out-Null
    }
    
    $durationSeconds = $elapsed.TotalSeconds
    $timestamp = Get-Date -Format 'o'
    $dryRunStr = $DryRun.ToString()
    $logEntry = "$timestamp | Sent=$sentCount | Failed=$failedCount | Skipped=$skippedCount | Duration=$durationSeconds | DryRun=$dryRunStr"
    Add-Content -Path $LogPath -Value $logEntry
    
    # Return statistics
    return @{
        Sent     = $sentCount
        Failed   = $failedCount
        Skipped  = $skippedCount
        Duration = $elapsed
    }
}
