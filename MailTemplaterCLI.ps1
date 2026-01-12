[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateSet("members", "mail")]
    [string]$Area,

    [Parameter(Mandatory)]
    [ValidateSet("fetch", "stage", "send")]
    [string]$Action,

    [string]$TeamId,
    [string]$TeamName,
    [string]$ChannelId,
    [string]$ChannelName,
    [ValidateSet("csv", "json")]
    [string]$Format = "csv",
    [string]$OutFile,

    [string]$MemberFile,
    [string]$Template,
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
    [switch]$UseGivenNameOnly,

    [string]$Payload,
    [int]$BatchSize = 20,
    [switch]$DryRun,

    [ValidateSet("DeviceCode", "Interactive")]
    [string]$AuthMode = "DeviceCode",
    [int]$RetryCount = 1,
    [int]$RetryDelaySec = 5
)

# Sécurité TLS
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Ensure-Module {
    param(
        [string]$Name,
        [string]$MinimumVersion,
        [string]$MaximumVersion
    )

    $installed = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1
    $needsInstall = $true
    if ($installed) {
        $ver = [version]$installed.Version
        if ($MinimumVersion -and $ver -lt [version]$MinimumVersion) { $needsInstall = $true }
        elseif ($MaximumVersion -and $ver -gt [version]$MaximumVersion) { $needsInstall = $true }
        else { $needsInstall = $false }
    }

    if ($needsInstall) {
        Install-Module -Name $Name -Scope CurrentUser -AllowClobber -Force -MinimumVersion $MinimumVersion -MaximumVersion $MaximumVersion
    }
}

Ensure-Module -Name "Microsoft.Graph.Authentication" -MinimumVersion "2.15.0" -MaximumVersion "3.0.0"
Ensure-Module -Name "Microsoft.Graph.Users" -MinimumVersion "2.15.0" -MaximumVersion "3.0.0"
Ensure-Module -Name "Microsoft.Graph.Groups" -MinimumVersion "2.15.0" -MaximumVersion "3.0.0"
Ensure-Module -Name "Microsoft.Graph.Teams" -MinimumVersion "2.15.0" -MaximumVersion "3.0.0"
Ensure-Module -Name "Microsoft.Graph.Mail" -MinimumVersion "2.15.0" -MaximumVersion "3.0.0"
Ensure-Module -Name "MicrosoftTeams" -MinimumVersion "5.6.0" -MaximumVersion "6.0.0"

Import-Module "$PSScriptRoot/src/MailTemplaterCLI.psm1" -Force

# Validation and error handling
if ($Area -eq "members" -and $Action -ne "fetch") {
    Write-Error -Category InvalidOperation -Message "Action '-Action $Action' is not valid for '-Area members'. Only 'fetch' is supported.`nUsage: .\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName 'Team Name' [-OutFile ./path]" -ErrorAction Stop
}

if ($Area -eq "mail" -and $Action -notin @("stage", "send")) {
    Write-Error -Category InvalidOperation -Message "Action '-Action $Action' is not valid for '-Area mail'. Valid actions: 'stage' (generate payloads), 'send' (send emails)" -ErrorAction Stop
}

if ($Area -eq "mail" -and $Action -eq "stage") {
    if (-not $MemberFile) {
        Write-Error -Category InvalidArgument -Message "Parameter -MemberFile is required for 'mail stage' action.`nUsage: .\MailTemplaterCLI.ps1 -Area mail -Action stage -MemberFile ./path/members.csv -Template ./path/template.txt -Subject 'Subject line'" -ErrorAction Stop
    }
    if (-not (Test-Path $MemberFile -PathType Leaf)) {
        Write-Error -Category ObjectNotFound -Message "Member file not found: '$MemberFile'" -ErrorAction Stop
    }
    if (-not $Template) {
        Write-Error -Category InvalidArgument -Message "Parameter -Template is required for 'mail stage' action.`nUsage: .\MailTemplaterCLI.ps1 -Area mail -Action stage -MemberFile ./path/members.csv -Template ./path/template.txt -Subject 'Subject line'" -ErrorAction Stop
    }
    if (-not (Test-Path $Template -PathType Leaf)) {
        Write-Error -Category ObjectNotFound -Message "Template file not found: '$Template'" -ErrorAction Stop
    }
    if (-not $Subject) {
        Write-Error -Category InvalidArgument -Message "Parameter -Subject is required for 'mail stage' action.`nUsage: .\MailTemplaterCLI.ps1 -Area mail -Action stage -Subject 'Email Subject'" -ErrorAction Stop
    }
}

if ($Area -eq "mail" -and $Action -eq "send") {
    if (-not $Payload) {
        Write-Error -Category InvalidArgument -Message "Parameter -Payload is required for 'mail send' action. Use -Payload with the path to a JSON payload file from the stage action.`nUsage: .\MailTemplaterCLI.ps1 -Area mail -Action send -Payload ./outputs/mail/staged/payloads.json [-DryRun]" -ErrorAction Stop
    }
    if (-not (Test-Path $Payload -PathType Leaf)) {
        Write-Error -Category ObjectNotFound -Message "Payload file not found: '$Payload'" -ErrorAction Stop
    }
    if ($BatchSize -lt 1) {
        Write-Error -Category InvalidArgument -Message "Parameter -BatchSize must be greater than 0 (provided: $BatchSize)" -ErrorAction Stop
    }
}

if (-not $Area) {
    Write-Error -Category InvalidArgument -Message "Parameter -Area is mandatory.`nValid values: 'members' (manage Team members), 'mail' (send emails)`nUsage: .\MailTemplaterCLI.ps1 -Area members|mail -Action fetch|stage|send [options]" -ErrorAction Stop
}

# Execute operations
switch ($Area) {
    "members" {
        Connect-MailTemplaterGraph -AuthMode $AuthMode -RetryCount $RetryCount -RetryDelaySec $RetryDelaySec | Out-Null
        if (-not $OutFile) { $OutFile = "./outputs/members/members-$(Get-Date -Format yyyyMMddHHmmss).$Format" }
        Get-MailTemplaterTeamMembers -TeamId $TeamId -TeamName $TeamName -ChannelId $ChannelId -ChannelName $ChannelName -Role "all" -OutFile $OutFile -Format $Format -CsvDelimiter $CsvDelimiter
    }
    "mail" {
        switch ($Action) {
            "stage" {
                New-MailTemplaterPayload -MemberFile $MemberFile -TemplatePath $Template -Subject $Subject -TemplateVars $TemplateVars -From $From -ToOverride $ToOverride -Attachments $Attachments -OutFolder $OutFolder -ConsolidatePayloads:$ConsolidatePayloads -OutputFormat $OutputFormat -Important:$Important -CsvDelimiter $CsvDelimiter -UseGivenNameOnly:$UseGivenNameOnly
            }
            "send" {
                Connect-MailTemplaterGraph -AuthMode $AuthMode -RetryCount $RetryCount -RetryDelaySec $RetryDelaySec | Out-Null
                Send-MailTemplaterMail -Payload $Payload -BatchSize $BatchSize -DryRun:$DryRun
            }
        }
    }
}
