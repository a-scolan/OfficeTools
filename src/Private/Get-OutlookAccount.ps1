function Get-OutlookAccount {
    <#
    .SYNOPSIS
    Finds an Outlook account by partial name match.
    
    .DESCRIPTION
    Searches through configured Outlook accounts and returns the best match
    based on a partial name or email address. Case-insensitive search.
    
    .PARAMETER AccountHint
    Partial name or email to search for (e.g., "work", "jsmith", "john").
    
    .PARAMETER OutlookApp
    Optional existing Outlook.Application COM object. If not provided, creates a new one.
    
    .EXAMPLE
    $account = Get-OutlookAccount -AccountHint "work"
    # Finds account with "work" in the address
    
    .EXAMPLE
    $outlook = New-Object -ComObject Outlook.Application
    $account = Get-OutlookAccount -AccountHint "john" -OutlookApp $outlook
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$AccountHint,
        [System.__ComObject]$OutlookApp
    )
    
    $createdOutlook = $false
    if (-not $OutlookApp) {
        $OutlookApp = New-Object -ComObject Outlook.Application
        $createdOutlook = $true
    }
    
    try {
        $accounts = $OutlookApp.Session.Accounts
        
        if ($accounts.Count -eq 0) {
            Write-Warning "No Outlook accounts found."
            return $null
        }
        
        Write-Verbose "Searching through $($accounts.Count) Outlook accounts for hint: '$AccountHint'"
        
        # Try exact match first (case-insensitive)
        foreach ($account in $accounts) {
            $smtpAddress = $account.SmtpAddress
            $displayName = $account.DisplayName
            
            if ($smtpAddress -ieq $AccountHint -or $displayName -ieq $AccountHint) {
                Write-Verbose "Found exact match: $displayName ($smtpAddress)"
                return $account
            }
        }
        
        # Try partial match (contains)
        $matches = @()
        foreach ($account in $accounts) {
            $smtpAddress = $account.SmtpAddress
            $displayName = $account.DisplayName
            
            if ($smtpAddress -ilike "*$AccountHint*" -or $displayName -ilike "*$AccountHint*") {
                Write-Verbose "Found partial match: $displayName ($smtpAddress)"
                $matches += $account
            }
        }
        
        if ($matches.Count -eq 1) {
            Write-Verbose "Using account: $($matches[0].DisplayName) ($($matches[0].SmtpAddress))"
            return $matches[0]
        } elseif ($matches.Count -gt 1) {
            Write-Warning "Multiple accounts match '$AccountHint'. Using first: $($matches[0].DisplayName)"
            return $matches[0]
        } else {
            Write-Warning "No account found matching '$AccountHint'. Available accounts:"
            foreach ($account in $accounts) {
                Write-Warning "  - $($account.DisplayName) ($($account.SmtpAddress))"
            }
            return $null
        }
    }
    finally {
        if ($createdOutlook) {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($OutlookApp) | Out-Null
        }
    }
}
