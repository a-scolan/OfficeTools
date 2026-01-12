# Spécifications Cmdlets et CLI

## Connect-MailTemplaterGraph
- Paramètres: `-AuthMode DeviceCode|Interactive` (def: DeviceCode), `-Scopes <string[]>` (def: Mail.Send, User.ReadBasic.All, Team.ReadBasic.All, TeamMember.Read.All, offline_access), `-RetryCount` (def: 1), `-RetryDelaySec` (def: 5).
- Comportement: tente Device Code avec retries; si échec et AuthMode=DeviceCode, bascule en Interactive.
- Erreurs: contexte Graph absent, consent manquant, module non installé.

## Get-MailTemplaterTeamMembers
- Paramètres: `-TeamId` ou `-TeamName`, `-ChannelId` ou `-ChannelName` (optionnel), `-Role owner|member|guest|all` (def: all), `-OutFile <path>`, `-Format csv|json` (def: csv).
- Comportement: résout Team/Channel, récupère membres, filtre par rôle, exporte vers OutFile (UTF-8).
- Sortie CSV: colonnes display_name, email, upn, role, object_id, team_id, channel_id, fetched_at.
- Erreurs: Team/Channel introuvable, permissions insuffisantes.

## Import-MailTemplaterMembers
- Paramètres: `-FilePath <csv|json>`, `-OutFile <csv|json>` (optionnel).
- Comportement: lit fichier membres CSV/JSON, valide format, réexporte si nécessaire.
- Erreurs: fichier introuvable, format invalide.

## New-MailTemplaterPayload
- Paramètres: `-MemberFile <csv|json>`, `-Template <txt>`, `-Subject <string>` (optionnel), `-TemplateVars <hashtable>` (optionnel), `-From <email>` (optionnel), `-ToOverride <email[]>` (optionnel), `-Attachments <string[]>` (optionnel), `-OutFolder <path>`, `-OutputFormat <json|txt|msg|eml>` (défaut: msg), `-ConsolidatePayloads` (switch).
- Comportement: lit membres CSV/JSON (UTF-8), applique template texte par membre, substitue tokens ({{UserName}}, {{Email}}, {{TeamName}}, {{Link}}, etc.), génère payloads en formats JSON/TXT/MSG/EML.
- **Formats**:
  - **JSON** : toujours généré (métadonnées, structure); archivage et traitement programmatique.
  - **TXT** : corps d'email en texte brut; validation et review manual.
  - **MSG** : format Outlook natif; généré via STA helper si MTA détecté (PowerShell 7+).
  - **EML** : format RFC 2822; compatible tous clients email; fallback si MSG échoue.
- **Génération MSG (STA Helper)**:
  - Détecte `[System.Threading.Thread]::CurrentThread.ApartmentState`.
  - Si STA natif (PowerShell 5.1): crée MSG directement.
  - Si MTA (PowerShell 7+): spawn subprocess `powershell.exe -STA`, passe JSON, reçoit MSG.
  - Pre-crée répertoire output, utilise chemins absolus, nettoie fichiers temp.
- **Encoding**: UTF-8 pour tous fichiers (support diacritiques, emojis).

```mermaid
flowchart LR
    MEMBERS[Member File<br/>CSV/JSON]
    TEMPLATE["Template File<br/>Variables<br/>UserName, Email<br/>TeamName, Link"]
    PAYLOAD[New-MailTemplaterPayload]
    
    subgraph "Processing"
        READ[Read members UTF-8]
        LOOP[For each member]
        SUB[Token substitution]
        BUILD[Build payloads]
        CHECK{STA?}
        DIRECT["Direct MSG<br/>(PowerShell 5.1)"]
        SPAWN["Spawn STA<br/>Subprocess<br/>(PowerShell 7+)"]
    end
    
    OUTPUT[outputs/mail/staged/<br/>json, txt, msg, eml]
    
    MEMBERS --> PAYLOAD
    TEMPLATE --> PAYLOAD
    PAYLOAD --> READ
    READ --> LOOP
    LOOP --> SUB
    SUB --> BUILD
    BUILD --> CHECK
    CHECK -->|Yes| DIRECT
    CHECK -->|No| SPAWN
    DIRECT --> OUTPUT
    SPAWN --> OUTPUT
```

## Send-MailTemplaterMail
- Paramètres: `-Payload <json|folder>`, `-BatchSize <int>` (def: 20), `-DryRun` (switch), `-MoveSentTo <folder>` (def: outputs/mail/sent), `-LogPath <file>`.
- Comportement: charge un fichier JSON ou tous les payloads d'un dossier, valide (emails, pièces jointes, sujet, corps), dry-run si demandé, envoi via Send-MgUserMail /me, archive payloads envoyés.
- Erreurs: payload invalide, Mail.Send manquant, fichiers pièces jointes introuvables.

```mermaid
flowchart TD
    INPUT[Staged Payload<br/>JSON file or folder]
    SEND[Send-MailTemplaterMail]
    LOAD[Load payloads]
    VALIDATE[Validate:<br/>- Email format<br/>- Subject/body<br/>- Attachments exist]
    DRY{DryRun?}
    PREVIEW[Display preview<br/>No sending]
    BATCH[Process in batches]
    API[Send-MgUserMail<br/>/me/sendMail]
    ARCHIVE[Archive to<br/>outputs/mail/sent]
    LOG[Write logs<br/>outputs/mail/logs]
    END[Complete]
    
    INPUT --> SEND
    SEND --> LOAD
    LOAD --> VALIDATE
    VALIDATE --> DRY
    DRY -->|Yes| PREVIEW
    DRY -->|No| BATCH
    PREVIEW --> END
    BATCH --> API
    API --> ARCHIVE
    ARCHIVE --> LOG
    LOG --> END
```

## CLI wrapper (MailTemplaterCLI.ps1)
- Sous-commandes:
  - `members fetch ...` -> appelle Get-MailTemplaterTeamMembers.
  - `members import ...` -> appelle Import-MailTemplaterMembers.
  - `mail stage ...` -> appelle New-MailTemplaterPayload.
  - `mail send ...` -> appelle Send-MailTemplaterMail.
- Paramètres globaux: `-Area` (members|mail), `-Action` (fetch|import|stage|send), `-AuthMode` (DeviceCode|Interactive), `-RetryCount`, `-RetryDelaySec`, `-Verbose`, `-WhatIf` (proxy vers cmdlets internes si exposé).
- Support UTF-8 natif et encodage automatique pour tous fichiers output.
