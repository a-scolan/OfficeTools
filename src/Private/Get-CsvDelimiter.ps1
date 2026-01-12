function Get-CsvDelimiter {
    <#
    .SYNOPSIS
    Auto-detects the delimiter used in a CSV file.
    
    .DESCRIPTION
    Analyzes the first line of a CSV file to detect the most likely delimiter.
    Checks for comma, semicolon, tab, and pipe in order of commonality.
    
    .PARAMETER Path
    Path to the CSV file.
    
    .PARAMETER CandidateDelimiters
    Array of delimiters to check. Defaults to @(',', ';', "`t", '|').
    
    .EXAMPLE
    $delimiter = Get-CsvDelimiter -Path "members.csv"
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [string[]]$CandidateDelimiters = @(',', ';', "`t", '|')
    )
    
    if (-not (Test-Path $Path)) {
        throw "File not found: $Path"
    }
    
    # Read first line (header)
    $firstLine = Get-Content -Path $Path -First 1
    
    if (-not $firstLine) {
        Write-Warning "CSV file is empty, using default delimiter: ,"
        return ','
    }
    
    # Count occurrences of each delimiter
    $delimiterCounts = @{}
    foreach ($delim in $CandidateDelimiters) {
        $count = ([regex]::Matches($firstLine, [regex]::Escape($delim))).Count
        $delimiterCounts[$delim] = $count
    }
    
    # Find delimiter with highest count (>0)
    $bestDelimiter = $delimiterCounts.GetEnumerator() | 
        Where-Object { $_.Value -gt 0 } | 
        Sort-Object -Property Value -Descending | 
        Select-Object -First 1
    
    if ($bestDelimiter) {
        $detectedDelim = $bestDelimiter.Key
        Write-Verbose "Auto-detected CSV delimiter: '$detectedDelim' (count: $($bestDelimiter.Value))"
        return $detectedDelim
    } else {
        Write-Warning "Could not detect delimiter, using default: ,"
        return ','
    }
}
