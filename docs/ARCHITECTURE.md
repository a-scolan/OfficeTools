# Architecture

## Vue d'ensemble

```mermaid
graph TB
    CLI[MailTemplaterCLI.ps1]
    MOD[MailTemplaterCLI.psm1]
    
    subgraph "Public Cmdlets"
        CONN[Connect-MailTemplaterGraph]
        MEMB[Get-MailTemplaterTeamMembers]
        NEW[New-MailTemplaterPayload]
        SEND[Send-MailTemplaterMail]
        IMPORT[Import-MailTemplaterMembers]
    end
    
    subgraph "Private Helpers"
        TEMP[Template Reader]
        VALID[Email Validator]
        LOG[Logger]
        FILE[File Writer]
        STA["STA Helper<br/>(MSG Generation)"]
    end
    
    subgraph "Microsoft APIs"
        GRAPH[Microsoft Graph API]
        TEAMS[MicrosoftTeams Module]
    end
    
    subgraph "Storage"
        CONFIG[config/appsettings.json]
        CACHE[temp/]
        OUT[outputs/]
    end
    
    CLI --> MOD
    MOD --> CONN
    MOD --> MEMB
    MOD --> NEW
    MOD --> SEND
    MOD --> IMPORT
    
    CONN --> GRAPH
    MEMB --> GRAPH
    MEMB --> TEAMS
    NEW --> TEMP
    NEW --> VALID
    NEW --> FILE
    NEW --> STA
    SEND --> GRAPH
    SEND --> VALID
    SEND --> LOG
    SEND --> FILE
    
    MEMB --> OUT
    NEW --> OUT
    SEND --> OUT
    IMPORT --> OUT
    CONN --> CONFIG
    MEMB --> CACHE
```

## Modules et couches
- src/MailTemplaterCLI.psm1 : point d'entrée module, découverte AST des cmdlets publiques.
- src/Public/: cmdlets publiques (approuvées avec Verbes PowerShell)
  - Connect-MailTemplaterGraph : authentification Graph (Device Code par défaut, fallback Interactive, retry simple).
  - Get-MailTemplaterTeamMembers : récupère membres d'une Team/Channel et exporte CSV/JSON.
  - Import-MailTemplaterMembers : importe des membres depuis CSV/JSON.
  - New-MailTemplaterPayload : construit des payloads mail en formats JSON/TXT/MSG/EML à partir de membres et d'un template texte.
  - Send-MailTemplaterMail : envoie des payloads staged (dry-run ou réel) via Graph Mail.Send.
- src/Private/: helpers (lecture templates, validation emails, écriture fichiers, logs, STA subprocess pour MSG).

## Flux

```mermaid
sequenceDiagram
    actor User
    participant CLI as MailTemplaterCLI
    participant Auth as Connect-MailTemplaterGraph
    participant Members as Get-MailTemplaterTeamMembers
    participant Payload as New-MailTemplaterPayload
    participant STA as STA Helper
    participant Send as Send-MailTemplaterMail
    participant Graph as Microsoft Graph
    participant FS as File System

    User->>CLI: members fetch
    CLI->>Auth: Authenticate
    Auth->>Graph: Device Code / Interactive
    Graph-->>Auth: Token
    CLI->>Members: Get members
    Members->>Graph: Query Team/Channel
    Graph-->>Members: Members list
    Members->>FS: Write CSV/JSON
    FS-->>User: outputs/members/*.csv

    User->>CLI: mail stage
    CLI->>Payload: Create payloads
    Payload->>FS: Read members file (UTF-8)
    Payload->>FS: Read template (UTF-8)
    Payload->>Payload: Token substitution
    Payload->>FS: Write JSON/TXT
    alt Needs STA (PowerShell 7+)
        Payload->>STA: Spawn STA subprocess
        STA->>FS: Write MSG via Outlook COM
    else Already STA (PowerShell 5.1)
        Payload->>FS: Write MSG directly
    end
    FS-->>User: outputs/mail/staged/*.{json,txt,msg,eml}

    User->>CLI: mail send
    CLI->>Send: Send emails
    Send->>FS: Read staged payloads
    Send->>Send: Validation
    alt Dry Run
        Send-->>User: Preview only
    else Real Send
        Send->>Graph: Send-MgUserMail
        Graph-->>Send: Success/Failure
        Send->>FS: Archive to sent/
        Send->>FS: Write logs
        FS-->>User: Confirmation + logs
    end
```

1) Auth : Connect-MailTemplaterGraph choisit Device Code, retente, puis bascule en Interactive si besoin. Tokens stockés en user-scope.
2) members fetch : résout Team/Channel, récupère les membres via Graph/MicrosoftTeams, produit CSV/JSON dans outputs/members.
3) mail stage : lit un template texte, substitue tokens (ex: {{UserName}}, {{TeamName}}, {{Link}}), construit un payload JSON par destinataire et stocke dans outputs/mail/staged.
4) mail send : lit un ou plusieurs payloads JSON, valide (emails, pièces jointes, champ subject/body), propose dry-run, puis envoie via Send-MgUserMail /me avec Mail.Send. Archive la copie dans outputs/mail/sent et logue dans outputs/mail/logs.

## Config et state
- config/appsettings.json : tenantId, défauts (team, sender, chemins), plages de versions modules, paramètres retry.
- temp/: caches pour résolutions IDs (team/channel) et contexte Graph.
- outputs/: artefacts de génération et d'envoi.

## Journalisation
- Logs textuels en user-scope dans outputs/mail/logs (et éventuellement outputs/members).
- Redaction de PII sensible (tokens, subject complet si besoin), niveaux Verbose/Debug optionnels.

## Permissions (delegated)
- Graph scopes : Mail.Send, User.ReadBasic.All, Team.ReadBasic.All, TeamMember.Read.All, offline_access.
- Consent admin probable pour TeamMember.Read.All et Mail.Send selon politique.
