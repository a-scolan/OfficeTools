function Get-GivenNameFromDisplayName {
    <#
    .SYNOPSIS
    Extracts the given name (first name) from a display name.
    
    .DESCRIPTION
    Splits a display name by spaces and returns the part that is NOT fully in uppercase.
    Assumes family names are in all caps (e.g., "Alice DUPONT" -> "Alice").
    
    .PARAMETER DisplayName
    The full display name to parse.
    
    .EXAMPLE
    Get-GivenNameFromDisplayName "Alice DUPONT"
    # Returns: Alice
    
    .EXAMPLE
    Get-GivenNameFromDisplayName "Bob MARTIN"
    # Returns: Bob
    
    .EXAMPLE
    Get-GivenNameFromDisplayName "Jean-Pierre LEFEBVRE"
    # Returns: Jean-Pierre
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$DisplayName
    )
    
    if ([string]::IsNullOrWhiteSpace($DisplayName)) {
        return $DisplayName
    }
    
    # Split by spaces
    $parts = $DisplayName -split '\s+'
    
    # Find first part that is not fully uppercase
    foreach ($part in $parts) {
        # Skip empty parts
        if ([string]::IsNullOrWhiteSpace($part)) { continue }
        
        # Check if part is NOT fully uppercase (i.e., has at least one lowercase letter)
        if ($part -cne $part.ToUpper()) {
            return $part
        }
    }
    
    # Fallback: if all parts are uppercase or no match, return first part
    if ($parts.Count -gt 0) {
        return $parts[0]
    }
    
    return $DisplayName
}
