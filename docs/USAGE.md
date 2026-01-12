# Usage

## Prérequis
- PowerShell 7+ recommandé (fonctionne en 5.1 avec TLS 1.2).
- **Windows PowerShell 5.1 (PRÉFÉRÉ)** : MSG generation directe via Outlook COM (STA natif).
- **PowerShell 7+** : MSG generation via STA subprocess helper (automatique).
- Outlook installé et configuré (pour MSG generation).
- Accès internet à PSGallery, sortie HTTP/HTTPS pour Graph.

## Bootstrap (CurrentUser uniquement)
1. Forcer TLS 1.2: `[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12`
2. Installer NuGet provider si besoin: `Install-PackageProvider -Name NuGet -Force`
3. Installer modules avec plage de versions (exemple):
   - `Install-Module Microsoft.Graph -Scope CurrentUser -MinimumVersion 2.15.0 -MaximumVersion 3.0.0 -AllowClobber -Force`
   - `Install-Module MicrosoftTeams -Scope CurrentUser -MinimumVersion 5.6.0 -MaximumVersion 6.0.0 -AllowClobber -Force`
4. Importer le module local: `Import-Module ./src/MailTemplaterCLI.psm1`
5. Lancer le CLI: `./MailTemplaterCLI.ps1 -Area members -Action fetch ...`

## Flux d'utilisation complet

```mermaid
flowchart TD
    BOOT[Bootstrap:<br/>Install modules]
    AUTH[Connect-MailTemplaterGraph]
    
    subgraph Phase1 ["Phase 1: Génération"]
        FETCH[members fetch<br/>-TeamName TeamName<br/>-OutFile team.csv]
        STAGE[mail stage<br/>-MemberFile team.csv<br/>-Template basic.txt<br/>-Subject 'Title'<br/>-OutFolder ./outputs/mail]
    end
    
    subgraph Phase2 ["Phase 2: Envoi"]
        DRY[mail send<br/>-Payload ./outputs/mail/staged<br/>-DryRun]
        CHECK{Validation OK?}
        REAL[mail send<br/>-Payload ./outputs/mail/staged<br/>-BatchSize 20]
    end
    
    BOOT --> AUTH
    AUTH --> FETCH
    FETCH -->|outputs/members/team.csv| STAGE
    STAGE -->|outputs/mail/staged/*.{json,txt,msg}| DRY
    DRY --> CHECK
    CHECK -->|Yes| REAL
    CHECK -->|No| STAGE
    REAL -->|Archive| SENT[outputs/mail/sent/]
    REAL -->|Logs| LOGS[outputs/mail/logs/]
```

## Commandes (phase 1)

### Members Fetch
Récupérer et exporter les membres d'une équipe:
```powershell
# Par nom de team
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Sales Team" -Format csv -OutFile "./outputs/members/team.csv"

# Par ID de team
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamId "abc123..." -Format json

# Filtrer par channel
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Engineering" -ChannelName "General"

# Export avec délimiteur point-virgule (format Excel français)
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Engineering" -CsvDelimiter ";" -OutFile "./team-fr.csv"

# Options: `-ChannelId`, `-ChannelName`, `-Format csv|json` (def: csv), `-OutFile` (def: ./outputs/members/members-{timestamp}.csv), `-CsvDelimiter` (def: ",")
```

### Members Import
Importer des membres depuis un fichier CSV/JSON:
```powershell
.\MailTemplaterCLI.ps1 -Area members -Action import -FilePath "./members.csv"
```

### Mail Stage
Générer des payloads d'emails personnalisés:
```powershell
# Basique avec sujet simple
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./outputs/members/team.csv" `
  -Template "./input/templates/welcome.txt" `
  -Subject "Welcome to our team!" `
  -OutFolder "./outputs/mail"

# Avec variables personnalisées (remplacent {{tokens}} dans template)
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./outputs/members/team.csv" `
  -Template "./input/templates/seminar.txt" `
  -Subject "Seminar: {{EventName}} - {{Date}}" `
  -TemplateVars @{
    EventName = "Data Science 101"
    Date = "2026-01-20"
    Location = "Room 101"
  } `
  -OutFolder "./outputs/mail"

# Avec pièces jointes et encodage UTF-8
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./outputs/members/team.csv" `
  -Template "./input/templates/seminar.txt" `
  -Subject "Séminaire Engineering" `
  -Attachments "./docs/agenda.pdf", "./docs/bio.docx" `
  -OutFolder "./outputs/mail"

# Consolidé (crée également payloads.json avec tous les emails)
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./outputs/members/team.csv" `
  -Template "./input/templates/basic.txt" `
  -Subject "Test" `
  -OutFolder "./outputs/mail" `
  -ConsolidatePayloads

# Lecture CSV avec délimiteur point-virgule (Excel français)
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./members-fr.csv" `
  -CsvDelimiter ";" `
  -Template "./templates/welcome.txt" `
  -Subject "Bienvenue"

# Options:
#   -OutputFormat json|txt|msg|eml (def: msg, MSG via Outlook)
#   -From "sender@example.com" (def: logged-in user)
#   -ToOverride "archive@example.com" (override recipients for testing)
#   -Attachments @("file1.pdf", "file2.docx")
#   -Important (mark emails as high priority)
#   -CsvDelimiter ","|";"|"\t"|"|" (def: "auto", auto-detects delimiter)
#   -UseGivenNameOnly (extract given name: "Alice DUPONT" → "Alice")
```

**Template Variables** (priority: CLI > CSV > built-in):
- `{{UserName}}` : member display_name (CSV)
- `{{Email}}` : member email (CSV)
- `{{TeamName}}` : team_id or TeamName column (CSV)
- `{{CustomVar}}` : from `-TemplateVars` parameter
- Any CSV column name as `{{ColumnName}}`

**Encodage**: Tous fichiers générés en UTF-8 (support accents français, emojis, caractères spéciaux).

### Mail Send
Envoyer les emails générés via Microsoft Graph:
```powershell
# Dry-run (validation sans envoi)
.\MailTemplaterCLI.ps1 -Area mail -Action send `
  -Payload "./outputs/mail/staged" `
  -DryRun

# Envoi réel par batch
.\MailTemplaterCLI.ps1 -Area mail -Action send `
  -Payload "./outputs/mail/staged" `
  -BatchSize 20

# Options:
#   -Payload <path> : fichier JSON unique ou dossier contenant plusieurs JSON
#   -BatchSize <int> (def: 20) : emails envoyés par batch
#   -DryRun (switch) : validation uniquement, pas d'envoi
#   -MoveSentTo <path> (def: ./outputs/mail/sent) : archive payloads après envoi
#   -LogPath <path> (def: ./outputs/mail/logs) : fichier journaux
```

## Dossiers de sortie
- **outputs/members/**: CSV/JSON exportés (timestamps).
- **outputs/mail/staged/**: payloads prêts à envoyer (JSON/TXT/MSG/EML par destinataire).
- **outputs/mail/sent/**: payloads envoyés archivés (copies horodatées).
- **outputs/mail/logs/**: logs par run d'envoi.

## Formats de génération

| Format | Généré Toujours | Contenu | Client Email | Usage |
|--------|-----------------|---------|--------------|-------|
| **JSON** | ✅ Oui | Métadonnées + contenu structuré | N/A | Archivage, traitement programmatique |
| **TXT** | ✅ Oui (si MSG échoue) | Corps texte brut | N/A | Review manuel, validation |
| **MSG** | ✅ Oui (si Outlook) | Format Outlook natif | Outlook | Distribution directe, meilleure compatibilité |
| **EML** | ❌ Non (fallback MSG échoue) | Format RFC 2822 texte | Tous (Thunderbird, Apple Mail, etc.) | Fallback universel, pas de dépendance Outlook |

**Encodage**: UTF-8 partout (accents, emojis, caractères spéciaux préservés).

## Tests et validation
Si vous n'avez pas encore les permissions Graph:
```powershell
.\Test-Direct.ps1     # Test rapide avec données bouchonnées
.\Test-Runner.ps1     # Tests Pester complets (mocks API)
```

## MSG Generation - Détails techniques
- **Windows PowerShell 5.1** (STA natif): génère MSG directement via Outlook COM.
- **PowerShell 7+** (MTA par défaut): détecte MTA et spawn sous-processus STA pour MSG.
  - Passe données via fichiers JSON temporaires (évite escaping complexe).
  - Crée répertoires output avant subprocess.
  - Nettoie fichiers temp après génération.
  - **Résultat**: MSG files valides (format 3 Outlook, ~12KB par email).

## Erreurs fréquentes
- **Consent manquant**: vérifier que l'app a Mail.Send et TeamMember.Read.All.
- **PSGallery bloqué**: vérifier proxy/TLS, utiliser `-Proxy` si nécessaire.
- **Permissions insuffisantes**: vérifier que l'utilisateur peut lire les membres de la team.
- **Device Code bloqué**: utiliser `-AuthMode Interactive` ou lancer dans un terminal natif.
- **Pas de MSG générés**: vérifier Outlook installé; vérifier logs pour détails STA helper.
- **Accents perdus**: tous fichiers devraient être UTF-8; vérifier `-Encoding UTF8` sur templates.

