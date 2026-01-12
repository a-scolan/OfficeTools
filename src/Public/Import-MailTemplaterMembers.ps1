function Import-MailTemplaterMembers {
    <#
    .SYNOPSIS
    Importe des membres depuis un fichier CSV.

    .DESCRIPTION
    Import-MailTemplaterMembers lit un fichier CSV contenant une liste de membres
    et retourne un tableau d'objets compatible avec Stage-MailTemplaterMail.
    
    Cette fonction est utile pour:
    - Réutiliser des exports de Get-MailTemplaterTeamMembers sans refaire d'appels API
    - Importer des listes de membres personnalisées
    - Éditer manuellement des données avant le staging
    
    Colonnes CSV requises:
    - display_name: Nom d'affichage du membre
    - email: Adresse email (utilisée pour la déduplication)
    
    Colonnes optionnelles (compatibles avec Get-MailTemplaterTeamMembers):
    - upn: User Principal Name
    - role: Rôle (owner/member/guest)
    - object_id: ID d'objet Azure AD
    - team_id: ID de l'équipe
    - channel_id: ID du canal
    - fetched_at: Date de récupération
    
    Par défaut, les doublons sont détectés par email (case-insensitive) et seule
    la première occurrence est conservée.

    .PARAMETER CsvPath
    Chemin vers le fichier CSV à importer.

    .PARAMETER OutFile
    Chemin vers le fichier de sortie pour exporter les membres dédupliqués.

    .PARAMETER Format
    Format du fichier de sortie: 'csv' ou 'json'. Par défaut 'csv'.

    .PARAMETER NoDeduplicate
    Désactive la déduplication automatique par email.

    .EXAMPLE
    Import-MailTemplaterMembers -CsvPath "team_export.csv"
    Importe les membres depuis un export CSV, avec déduplication automatique.

    .EXAMPLE
    Get-MailTemplaterTeamMembers -TeamName "MyTeam" -OutFile "team.csv"
    Import-MailTemplaterMembers -CsvPath "team.csv" | New-MailTemplaterPayload -TemplatePath "template.txt" -Subject "Hello" -OutFile "payloads.json"
    Workflow de staging en deux étapes: export Teams → import → staging

    .EXAMPLE
    Import-MailTemplaterMembers -CsvPath "custom_list.csv" -NoDeduplicate -OutFile "all_members.csv"
    Importe sans déduplication et exporte vers un nouveau CSV.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$CsvPath,
        [string]$OutFile,
        [ValidateSet("csv", "json")]
        [string]$Format = "csv",
        [switch]$NoDeduplicate,
        [ValidateSet(",", ";", "`t", "|", "auto")]
        [string]$CsvDelimiter = "auto"
    )

    if (-not (Test-Path $CsvPath)) {
        throw "Fichier CSV introuvable: $CsvPath"
    }

    $emailPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'
    $now = Get-Date

    # Import CSV with auto-detection
    $effectiveDelimiter = if ($CsvDelimiter -eq "auto") {
        Get-CsvDelimiter -Path $CsvPath
    } else {
        $CsvDelimiter
    }
    $rawData = Import-Csv -Path $CsvPath -Delimiter $effectiveDelimiter

    if ($rawData.Count -eq 0) {
        Write-Warning "Le fichier CSV est vide."
        return @()
    }

    # Validate required columns
    $firstRow = $rawData[0]
    if (-not ($firstRow.PSObject.Properties.Name -contains "display_name")) {
        throw "Colonne 'display_name' manquante dans le CSV."
    }
    if (-not ($firstRow.PSObject.Properties.Name -contains "email")) {
        throw "Colonne 'email' manquante dans le CSV."
    }

    # Process members
    $members = @()
    $seenEmails = @{}
    $lineNumber = 2  # CSV line 1 is header, data starts at line 2

    foreach ($row in $rawData) {
        $email = $row.email
        $displayName = $row.display_name

        # Skip rows without display_name
        if (-not $displayName) {
            Write-Warning "Ligne ${lineNumber}: display_name manquant, ignoré."
            $lineNumber++
            continue
        }

        # Skip rows without email or with invalid email
        if (-not $email) {
            Write-Warning "Ligne ${lineNumber}: email manquant pour '$displayName', ignoré."
            $lineNumber++
            continue
        }

        if ($email -notmatch $emailPattern) {
            Write-Warning "Ligne ${lineNumber}: email invalide pour '$displayName': $email, ignoré."
            $lineNumber++
            continue
        }

        # Deduplicate by email (case-insensitive)
        $emailLower = $email.ToLower()
        if (-not $NoDeduplicate -and $seenEmails.ContainsKey($emailLower)) {
            Write-Warning "Ligne ${lineNumber}: email dupliqué '$email' pour '$displayName', ignoré (première occurrence à la ligne $($seenEmails[$emailLower]))."
            $lineNumber++
            continue
        }

        if (-not $NoDeduplicate) {
            $seenEmails[$emailLower] = $lineNumber
        }

        # Build member object with defaults
        $member = [pscustomobject]@{
            display_name = $displayName
            email        = $email
            upn          = if ($row.PSObject.Properties.Name -contains "upn") { $row.upn } else { $email }
            role         = if ($row.PSObject.Properties.Name -contains "role" -and $row.role) { $row.role } else { "member" }
            object_id    = if ($row.PSObject.Properties.Name -contains "object_id") { $row.object_id } else { $null }
            team_id      = if ($row.PSObject.Properties.Name -contains "team_id") { $row.team_id } else { $null }
            channel_id   = if ($row.PSObject.Properties.Name -contains "channel_id") { $row.channel_id } else { $null }
            fetched_at   = if ($row.PSObject.Properties.Name -contains "fetched_at") { $row.fetched_at } else { $now }
        }

        $members += $member
        $lineNumber++
    }

    # Export if requested
    if ($OutFile) {
        $folder = Split-Path -Parent $OutFile
        if ($folder -and -not (Test-Path $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        if ($Format -eq "csv") {
            $outputDelimiter = if ($CsvDelimiter -eq "auto") { $effectiveDelimiter } else { $CsvDelimiter }
            $members | Export-Csv -Path $OutFile -NoTypeInformation -Encoding UTF8 -Delimiter $outputDelimiter
        } else {
            $members | ConvertTo-Json -Depth 5 | Out-File -FilePath $OutFile -Encoding UTF8
        }
    }

    return @($members)
}
