function Get-MailTemplaterTeamMembers {
    [CmdletBinding()]
    param(
        [string]$TeamId,
        [string]$TeamName,
        [string]$ChannelId,
        [string]$ChannelName,
        [ValidateSet("owner", "member", "guest", "all")]
        [string]$Role = "all",
        [string]$OutFile,
        [ValidateSet("csv", "json")]
        [string]$Format = "csv",
        [ValidateSet(",", ";", "`t", "|", "auto")]
        [string]$CsvDelimiter = "auto"
    )

    if (-not (Get-MgContext)) {
        Write-Warning "Pas de contexte Graph actif. Connectez-vous d'abord avec Connect-MailTemplaterGraph."
        throw "Contexte Graph manquant."
    }

    if (-not $TeamId -and -not $TeamName) {
        throw "Fournissez TeamId ou TeamName."
    }

    if (-not $TeamId -and $TeamName) {
        # Tentative stricte par displayName, puis recherche fuzzy si plusieurs ou aucune
        $team = Get-MgGroup -Filter "displayName eq '$TeamName'" -ConsistencyLevel eventual -CountVariable count -All
        if (-not $team) {
            $searchTerm = ('"displayName:{0}"' -f $TeamName)
            $team = Get-MgGroup -Search $searchTerm -ConsistencyLevel eventual -CountVariable count -All | Where-Object { $_.GroupTypes -notcontains "Unified" -or $_.GroupTypes -contains "Unified" }
        }
        if (-not $team) { throw "Team '$TeamName' introuvable." }
        if ($team.Count -gt 1) { Write-Warning "Plusieurs teams trouvées, première utilisée." }
        $TeamId = $team[0].Id
        $resolvedName = $team[0].DisplayName
        if ($resolvedName -ne $TeamName) { Write-Verbose "Team résolue: '$resolvedName' (fuzzy)" }
    }

    if ($ChannelName -and -not $ChannelId) {
        $channels = Get-MgTeamChannel -TeamId $TeamId -All
        $channel = $channels | Where-Object { $_.DisplayName -eq $ChannelName }
        if (-not $channel) {
            $channel = $channels | Where-Object { $_.DisplayName -like "*$ChannelName*" }
            if ($channel.Count -gt 1) { Write-Warning "Plusieurs channels correspondent, premier pris." }
        }
        if (-not $channel) { throw "Channel '$ChannelName' introuvable." }
        $ChannelId = ($channel | Select-Object -First 1).Id
    }

    $membersRaw = @()
    if ($ChannelId) {
        $membersRaw = Get-MgTeamChannelMember -TeamId $TeamId -ChannelId $ChannelId -All
    } else {
        try {
            $membersRaw = Get-MgTeamMember -TeamId $TeamId -All
        } catch {
            $membersRaw = Get-MgGroupMember -GroupId $TeamId -All
        }
    }

    $now = Get-Date
    $members = @($membersRaw | ForEach-Object {
        $memberRole = ($_.Roles -join ",")
        if (-not $memberRole) { $memberRole = "member" }
        [pscustomobject]@{
            display_name = $_.DisplayName
            email        = $_.EmailAddress
            upn          = $_.AdditionalProperties.userPrincipalName
            role         = $memberRole
            object_id    = $_.Id
            team_id      = $TeamId
            channel_id   = $ChannelId
            fetched_at   = $now
        }
    })

    if ($Role -ne "all") {
        $members = @($members | Where-Object { $_.role -like "$Role*" })
    }

    if ($OutFile) {
        $folder = Split-Path -Parent $OutFile
        if ($folder -and -not (Test-Path $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        if ($Format -eq "csv") {
            $effectiveDelimiter = if ($CsvDelimiter -eq "auto") { "," } else { $CsvDelimiter }
            $members | Export-Csv -Path $OutFile -NoTypeInformation -Encoding UTF8 -Delimiter $effectiveDelimiter
        } else {
            $members | ConvertTo-Json -Depth 5 | Out-File -FilePath $OutFile -Encoding UTF8
        }
    }

    Write-Output -NoEnumerate $members
}
