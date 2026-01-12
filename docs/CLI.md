# MailTemplaterCLI Documentation

## Overview

MailTemplaterCLI provides a command-line interface for fetching team members from Microsoft Teams and sending personalized emails using customizable templates with multiple output formats (JSON, TXT, MSG, EML).

## Syntax

```powershell
.\MailTemplaterCLI.ps1 -Area <area> -Action <action> [parameters...]
```

## Area/Action Matrix

| Area | Action | Description |
|------|--------|-------------|
| `members` | `fetch` | Retrieve team members from Microsoft Teams and export to CSV/JSON |
| `members` | `import` | Import members from CSV/JSON file |
| `mail` | `stage` | Generate email payloads from member data and template (JSON/TXT/MSG/EML) |
| `mail` | `send` | Send staged email payloads via Microsoft Graph |

---

## Common Parameters

| Parameter | Type | Description |
|-----------|------|-------------|
| `-Area` | string | **Required**. Operation area: `members` or `mail` |
| `-Action` | string | **Required**. Action to perform: `fetch`, `import`, `stage`, or `send` |
| `-AuthMode` | string | Authentication mode: `DeviceCode` (default) or `Interactive` |
| `-RetryCount` | int | Number of auth retries (default: 1) |
| `-RetryDelaySec` | int | Delay between retries in seconds (default: 5) |

---

## Members / Fetch

Retrieve team members from Microsoft Teams.

### Parameters

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `-TeamId` | string | * | Team GUID (exclusive with `-TeamName`) |
| `-TeamName` | string | * | Team display name (exclusive with `-TeamId`) |
| `-ChannelId` | string | No | Channel GUID (optional filtering) |
| `-ChannelName` | string | No | Channel name (optional filtering) |
| `-Format` | string | No | Output format: `csv` (default) or `json` |
| `-OutFile` | string | No | Output file path (default: `./outputs/members/members-{timestamp}.{format}`) |
| `-CsvDelimiter` | string | No | CSV delimiter: `,` (default), `;`, `\t` (tab), `\|` (pipe), or `auto` (auto-detect). Used for CSV export. |

\* Either `-TeamId` or `-TeamName` is required

### Examples

```powershell
# Fetch members by team name
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Engineering Team"

# Fetch members by team ID and export to JSON
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamId "abc123..." -Format json

# Fetch members from specific channel
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Engineering" -ChannelName "General"

# Custom output file
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Engineering" -OutFile "C:\data\team.csv"

# Export with semicolon delimiter (French Excel format)
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Engineering" -CsvDelimiter ";" -OutFile "team-fr.csv"
```

### Output Format

**CSV Columns:**
- `display_name`: Member display name
- `email`: Member email address
- `upn`: User Principal Name
- `role`: Member role (`owner`, `member`, `guest`)
- `object_id`: User object ID
- `team_id`: Team ID
- `channel_id`: Channel ID (if filtered)
- `fetched_at`: Timestamp

---

## Mail / Stage

Generate personalized email payloads from member data and template in multiple formats.

### Parameters

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `-MemberFile` | string | Yes | Path to member CSV or JSON file |
| `-Template` | string | Yes | Path to email template file |
| `-Subject` | string | No | Email subject (legacy, use `-TemplateVars` instead) |
| `-TemplateVars` | hashtable | No | Template variables for substitution |
| `-From` | string | No | Sender account hint (partial name/email, e.g., "work", "john"). Outlook will match against configured accounts. |
| `-ToOverride` | string[] | No | Override recipient addresses (testing) |
| `-Attachments` | string[] | No | Paths to attachment files |
| `-OutFolder` | string | No | Output folder (default: `./outputs/mail/staged`) |
| `-ConsolidatePayloads` | switch | No | Generate consolidated JSON file in addition to individual files |
| `-OutputFormat` | string | No | Format: `json`, `eml`, `msg` (default: `msg`). **See format table below.** |
| `-Important` | switch | No | Mark emails as high priority/important |
| `-CsvDelimiter` | string | No | CSV delimiter: `,` (default), `;`, `\t` (tab), `\|` (pipe), or `auto` (auto-detect). Used when reading member CSV files. |
| `-UseGivenNameOnly` | switch | No | Extract given name only from display_name (assumes family names are in CAPS, e.g., "Alice DUPONT" → "Alice") |

### Template Variable System

Template variables are defined using the `-TemplateVars` hashtable and referenced in templates with `{{VariableName}}` syntax.

**Variable Resolution Priority (highest to lowest):**
1. **CLI `-TemplateVars`** (overrides everything)
2. **CSV columns** (from member file)
3. **Built-in fields** (`UserName`, `Email`, `TeamName`)

**Built-in Variables:**
- `{{UserName}}`: Member display name
- `{{Email}}`: Member email address  
- `{{TeamName}}`: Team name (from CSV `TeamName` or `team_id`)

### Output Format Options

The `-OutputFormat` parameter controls how email payloads are generated. JSON is always generated along with the requested format.

| Format | Default | Use Case | Requirements | Output Files |
|--------|---------|----------|--------------|--------------|
| `json` | No | Structured data for programmatic processing | None | `.json`, `.txt` |
| `eml` | No | Email clients (Outlook, Thunderbird, Apple Mail) - no dependencies | None | `.json`, `.txt`, `.eml` |
| `msg` | **Yes** | Microsoft Outlook (native format) - preferred for manual distribution | Outlook installed | `.json`, `.txt`, `.msg` |

**Format Details:**

- **JSON**: Structured payload with metadata, token resolution tracking, warnings. Always generated alongside other formats.
- **EML**: MIME RFC 2822 plain text format. Universal email format readable by all modern email clients. Generated with JSON when requested.
- **MSG**: Microsoft Outlook native format. Can be opened and sent directly from Outlook. Requires Outlook installation; skips MSG generation with warning if unavailable.

**Format Behavior:**

- JSON is **always generated** with every format request for archival and auditing purposes
- Only the requested format is generated (no fallback chain)
- If MSG is requested but Outlook unavailable, only JSON + TXT are generated (with warning)
- Each format can be sent independently via Send-MailTemplaterMail

### Examples

**Basic staging with template variables:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\outputs\members\members.csv" `
    -Template ".\templates\welcome.txt" `
    -TemplateVars @{
        Subject = "Bienvenue dans l'équipe {{TeamName}}"
        CompanyName = "Example Company"
        TrainingLink = "https://training.example.com"
        SupportEmail = "support@example.com"
    }
```

**Generate MSG files for Outlook (default):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Welcome" } `
    -OutputFormat msg
# Creates: .json, .txt, .msg files (if Outlook available)
# Creates: .json, .txt files only (if Outlook unavailable, with warning)
```

**Generate EML files for email clients (no dependencies):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Welcome" } `
    -OutputFormat eml
# Creates: .json, .txt, .eml files
# Can be imported into Outlook or other email clients
```

**Generate JSON payloads for Graph API automation:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Welcome" } `
    -OutputFormat json
# Creates: .json, .txt files only
```

**Generate high-priority/important emails:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\urgent.txt" `
    -TemplateVars @{ Subject = "URGENT - Action Required" } `
    -Important
# MSG files will be marked with high importance flag
```

**Read French Excel CSV with semicolon delimiter:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members-fr.csv" `
    -CsvDelimiter ";" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Bienvenue" }
# Reads CSV files exported from French Excel (semicolon-delimited)
```

**Auto-detect delimiter (default behavior):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Welcome" }
# Automatically detects comma, semicolon, tab, or pipe delimiter
```

**Use given names only (extract first name from "Alice DUPONT"):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Hello {{UserName}}" } `
    -UseGivenNameOnly
# UserName becomes "Alice" instead of "Alice DUPONT"
# Assumes family names are fully uppercase
```

**Specify sending account (partial name match):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\announcement.txt" `
    -TemplateVars @{ Subject = "Important Update" } `
    -From "work"
# Outlook searches configured accounts for "work" and uses matching account
# Examples: "work", "john", "jsmith@company.com"
```
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Welcome" } `
    -OutputFormat json
# Creates: .json, .txt files
# Optimized for Send-MailTemplaterMail automation
```

**With attachments:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\welcome.txt" `
    -TemplateVars @{ Subject = "Welcome"; GuideLink = "https://..." } `
    -Attachments ".\docs\guide.pdf", ".\docs\policies.pdf"
```

**Custom output folder and consolidated file:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\template.txt" `
    -TemplateVars @{ Subject = "Important Update" } `
    -OutFolder "C:\mail-output" `
    -ConsolidatePayloads
```

**Testing with override recipients:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\template.txt" `
    -TemplateVars @{ Subject = "Test Email" } `
    -ToOverride "test@example.com"
```

### Template File Format

Templates use `{{TokenName}}` syntax for variable substitution.

**Example template (`welcome.txt`):**
```
Bonjour {{UserName}},

Bienvenue dans l'équipe {{TeamName}} chez {{CompanyName}} !

Nous sommes ravis de vous accueillir. Voici quelques ressources pour démarrer :

- Guide de démarrage : {{TrainingLink}}
- Support technique : {{SupportEmail}}

À très bientôt !

L'équipe {{CompanyName}}
```

### Output Structure

The `stage` action creates a **timestamped folder** containing individual email files and metadata. File types depend on `-OutputFormat` parameter.

**Folder structure (default MSG format):**
```
./outputs/mail/staged/20260112103045/
├── alice.smith@example.com.json    (always generated)
├── alice.smith@example.com.txt     (always generated - copy-paste ready)
├── alice.smith@example.com.eml     (generated for MSG/EML formats)
├── alice.smith@example.com.msg     (generated if Outlook available)
├── bob.jones@example.com.json
├── bob.jones@example.com.txt
├── bob.jones@example.com.eml
├── bob.jones@example.com.msg
├── charlie@external.com.json
├── charlie@external.com.txt
├── charlie@external.com.eml
├── charlie@external.com.msg
└── payloads.json                     (consolidated file, if -ConsolidatePayloads specified)
```

**Folder structure (EML format):**
```
./outputs/mail/staged/20260112103045/
├── alice.smith@example.com.json
├── alice.smith@example.com.txt
├── alice.smith@example.com.eml
└── ... (no .msg files)
```

**Folder structure (JSON format):**
```
./outputs/mail/staged/20260112103045/
├── alice.smith@example.com.json
├── alice.smith@example.com.txt
└── ... (no .eml or .msg files)
```

**Individual Email File Format:**
```json
{
  "subject": "Bienvenue dans l'équipe Engineering",
  "body_text": "Bonjour Alice Smith,\n\n...",
  "from": null,
  "to": ["alice.smith@example.com"],
  "cc": [],
  "bcc": [],
  "attachments": [],
  "metadata": {
    "created_at": "2026-01-12T10:30:45.123+01:00",
    "source_member_file": "./members.csv",
    "template_variables": { "Subject": "...", "CompanyName": "..." },
    "resolved_variables": { "UserName": "Alice Dupont", ... },
    "warnings": [],
    "member": { ... },
    "id": "guid"
  }
}
```

### Validation & Warnings

The staging process validates:
- **Unused template variables**: CLI `-TemplateVars` not referenced in template
- **Missing token values**: `{{Tokens}}` in template without available values

Warnings are written to console and stored in payload `metadata.warnings`.

---

## Mail / Send

Send staged email payloads via Microsoft Graph. Automatically detects and handles multiple email formats.

### Parameters

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `-Payload` | string | Yes | Path to payload file (.json, .eml, .msg) or folder containing files |
| `-BatchSize` | int | No | Number of emails per batch (default: 20) |
| `-DryRun` | switch | No | Preview emails without sending |

### Supported Input Formats

The send operation automatically detects and processes:

| Format | Detection | Requirements | Notes |
|--------|-----------|--------------|-------|
| JSON | File extension `.json` or JSON content detection | None | Includes full metadata and resolved variables |
| EML | File extension `.eml` or MIME header detection | None | Parses RFC 2822 format, extracts headers and body |
| MSG | File extension `.msg` or OLE container detection | Outlook installed | Opens and extracts message properties |

**Format Auto-Detection Logic:**
1. Checks file extension first (.json, .eml, .msg)
2. If no recognized extension, inspects file content
3. JSON: Starts with `{` or `[`
4. EML: Contains `^Header:` pattern
5. MSG: Binary file with OLE container signature (D0CF11E0)

### Examples

**Send from JSON payload (any format in folder - auto-detected):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045"
# Sends all emails from .json, .eml, and .msg files
# Format is transparent - all are processed the same way
```

**Send from single MSG file:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045\alice@example.com.msg"
```

**Send from single EML file:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045\alice@example.com.eml"
```

**Send from consolidated JSON:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045\payloads.json"
```

**Dry-run (preview without sending):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045" `
    -DryRun
```

**Custom batch size:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045" `
    -BatchSize 10
```

---

## Complete Workflows

### Workflow 1: Teams Members → Email Campaign

```powershell
# Step 1: Fetch team members
.\MailTemplaterCLI.ps1 -Area members -Action fetch `
    -TeamName "Engineering Team" `
    -OutFile ".\team-members.csv"

# Step 2: Stage personalized emails
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\team-members.csv" `
    -Template ".\templates\quarterly-update.txt" `
    -TemplateVars @{
        Subject = "Q1 2026 Update - {{TeamName}}"
        Quarter = "Q1 2026"
        MeetingLink = "https://teams.microsoft.com/..."
        DeadlineDate = "January 31, 2026"
    }

# Step 3: Preview emails (DRY-RUN)
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045" `
    -DryRun

# Step 4: Send emails
.\MailTemplaterCLI.ps1 -Area mail -Action send `
    -Payload ".\outputs\mail\staged\20260112103045"
```

### Workflow 2: Manual CSV → Personalized Emails

```powershell
# Create custom CSV with columns: display_name, email, Department, Manager
# Then stage with custom variables

.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\custom-recipients.csv" `
    -Template ".\templates\announcement.txt" `
    -TemplateVars @{
        Subject = "Important Announcement for {{Department}}"
        CompanyName = "Example Company"
        AnnouncementDate = "January 15, 2026"
    }
```

**Template uses CSV columns + CLI variables:**
```
Bonjour {{UserName}},

Département : {{Department}}
Manager : {{Manager}}

{{CompanyName}} vous informe que le {{AnnouncementDate}}...
```

### Workflow 3: Import-MailTemplaterMembers → Deduplicate → Stage

```powershell
# Import and deduplicate from CSV
Import-Module .\src\MailTemplaterCLI.psm1
$members = Import-MailTemplaterMembers -CsvPath ".\raw-list.csv" `
    -OutFile ".\cleaned-members.csv"

# Stage with cleaned data
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\cleaned-members.csv" `
    -Template ".\template.txt" `
    -TemplateVars @{ Subject = "Update"; Version = "2.0" }
```

---

## Migration Guide

### Legacy `-Subject` and `-Link` Parameters

**Old syntax:**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\template.txt" `
    -Subject "Welcome Email" `
    -Link "https://example.com"
```

**New syntax (recommended):**
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
    -MemberFile ".\members.csv" `
    -Template ".\template.txt" `
    -TemplateVars @{
        Subject = "Welcome Email"
        Link = "https://example.com"
    }
```

The legacy `-Subject` parameter is still supported and will be merged into `-TemplateVars` automatically.

---

## Troubleshooting

### Authentication Issues

If DeviceCode fails, try Interactive mode:
```powershell
.\MailTemplaterCLI.ps1 -Area members -Action fetch `
    -TeamName "MyTeam" `
    -AuthMode Interactive
```

### MSG Format Issues

**Warning:** `Outlook is not available. Cannot convert EML to MSG format.`

This occurs when `-OutputFormat msg` is requested but Outlook is not installed. The tool gracefully handles this by:
1. Generating EML files successfully (which all email clients can open)
2. Generating JSON files for programmatic processing
3. Documenting which formats were generated in metadata

**Solution options:**
1. Use `-OutputFormat eml` (no dependencies, works everywhere)
2. Install Outlook (MSG will be generated on next run)
3. Open the `.eml` file in Outlook and manually save as `.msg`
4. Use the JSON format with Send-MailTemplaterMail (Outlook not required for sending)

### MSG File Not Opening

Ensure file has `.msg` extension:
```powershell
# Verify file exists and has correct extension
Get-ChildItem -Path ".\outputs\mail\staged\20260112103045" -Filter "*.msg" | Format-Table Name
```

### Template Token Not Found

**Warning:** `Missing token value: {{VariableName}}`

**Solution:** Add the variable to `-TemplateVars` or ensure it exists in your CSV:
```powershell
-TemplateVars @{ VariableName = "value" }
```

### Unused Template Variables

**Warning:** `Template variables not found in template: Link, ExtraVar`

**Solution:** Either use the variable in your template or remove it from `-TemplateVars`.

### Output Files Not Created

Check:
1. Permissions on output folder
2. Valid email addresses in member file
3. Template file exists and is readable
4. Outlook installed (if using `-OutputFormat msg`)

---

## Best Practices

1. **Choose output format based on use case:**
   - **MSG** (default): Best for manual distribution in Outlook, requires Outlook
   - **EML**: Best for email client flexibility (Outlook, Thunderbird, Apple Mail), no dependencies
   - **JSON**: Best for automation and auditing, includes full metadata

2. **Always DRY-RUN first**: Test with `-DryRun` before sending emails

3. **Handle Outlook dependency:**
   - If Outlook is not always available, use `-OutputFormat eml` for reliability
   - Or check `Test-OutlookAvailable` in scripts before expecting MSG files

4. **Use version control**: Keep templates and member lists in git

5. **Validate CSVs**: Use `Import-MailTemplaterMembers` to deduplicate and validate

6. **Token naming**: Use PascalCase for clarity: `{{ManagerName}}`, `{{ProjectCode}}`

7. **Test with small batches**: Use `-ToOverride` to send test emails first

8. **Preserve formatting**: Keep template text formatting clean for copy-paste into mail clients

9. **Separate staging and sending**: Stage once, send multiple times if needed - outputs are immutable

---

## See Also

- [README.md](../README.md) - Project overview and setup
- [SPEC.md](./SPEC.md) - Technical specifications
- [Import-MailTemplaterMembers Documentation](../README.md#Import-MailTemplaterMembers) - CSV import and deduplication

