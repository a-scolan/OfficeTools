# Quick Reference - MailTemplaterCLI

## Command Syntax
```powershell
.\MailTemplaterCLI.ps1 -Area <members|mail> -Action <fetch|import|stage|send> [options...]
```

## Common Workflows

### 1. Fetch Team Members
```powershell
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Sales Team" -Format csv

# French Excel format (semicolon delimiter)
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Sales Team" -CsvDelimiter ";"
```

### 2. Generate Email Payloads
```powershell
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./outputs/members/team.csv" `
  -Template "./input/templates/welcome.txt" `
  -Subject "Welcome!" `
  -OutFolder "./outputs/mail"

# Auto-detect CSV delimiter (default)
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./members.csv" `
  -Template "./templates/welcome.txt" `
  -Subject "Bienvenue!"

# Use given names only (Alice DUPONT → Alice)
.\MailTemplaterCLI.ps1 -Area mail -Action stage `
  -MemberFile "./members.csv" `
  -Template "./templates/personal.txt" `
  -Subject "Hello {{UserName}}" `
  -UseGivenNameOnly
```

### 3. Send Emails (Dry-Run First)
```powershell
# Preview
.\MailTemplaterCLI.ps1 -Area mail -Action send -Payload "./outputs/mail/staged" -DryRun

# Real send
.\MailTemplaterCLI.ps1 -Area mail -Action send -Payload "./outputs/mail/staged" -BatchSize 20
```

## Functions & Verbs

| Function | Verb | Purpose |
|----------|------|---------|
| `New-MailTemplaterPayload` | **New-** | Generate email payloads |
| `Get-MailTemplaterTeamMembers` | **Get-** | Retrieve team members |
| `Import-MailTemplaterMembers` | **Import-** | Import members from file |
| `Send-MailTemplaterMail` | **Send-** | Send staged emails |
| `Connect-MailTemplaterGraph` | **Connect-** | Authenticate to Graph |

## Output Formats

| Format | Generated | Use Case |
|--------|-----------|----------|
| **JSON** | ✅ Always | Archival, programmatic processing |
| **TXT** | ✅ Always | Text body review |
| **MSG** | ✅ Default | Outlook native format |
| **EML** | ❌ Fallback | Universal email client format |

## Template Variables
```
{{UserName}}      - Member display name
{{Email}}         - Member email address
{{TeamName}}      - Team name or ID
{{CustomVar}}     - From -TemplateVars parameter
```

## Key Features
- ✅ **Approved verbs** (No PowerShell warnings)
- ✅ **MSG generation** (Via STA helper for PowerShell 7+)
- ✅ **UTF-8 encoding** (French accents, emojis supported)
- ✅ **Multiple formats** (JSON, TXT, MSG, EML)
- ✅ **Batch processing** (Configurable batch size)
- ✅ **Dry-run support** (Preview before sending)

## Folder Structure
```
MailTemplaterCLI/
├── MailTemplaterCLI.ps1           (CLI entry point)
├── src/
│   ├── MailTemplaterCLI.psm1      (Module)
│   ├── Public/                     (Cmdlets)
│   └── Private/                    (Helpers + STA subprocess)
├── input/templates/                (User email templates)
├── outputs/
│   ├── members/                    (Exported members)
│   └── mail/
│       ├── staged/                 (Generated payloads)
│       ├── sent/                   (Sent archives)
│       └── logs/                   (Execution logs)
└── test/
    ├── test-data/                  (Mock data)
    └── test-results/               (Test outputs)
```

## Troubleshooting

### CSV Import/Export Issues

**French Excel CSV (semicolon-delimited)**
```powershell
# Export with semicolon
.\MailTemplaterCLI.ps1 -Area members -Action fetch -TeamName "Team" -CsvDelimiter ";" -OutFile "team-fr.csv"

# Import with semicolon
.\MailTemplaterCLI.ps1 -Area mail -Action stage -MemberFile "team-fr.csv" -CsvDelimiter ";" -Template "template.txt" -Subject "Test"
```

**Supported Delimiters:**
- `auto` (default) - Auto-detects comma, semicolon, tab, or pipe
- `,` (comma) - US/UK Excel
- `;` (semicolon) - French/European Excel
- `\t` (tab) - TSV format
- `|` (pipe) - Alternative delimiter

**Automatic Detection:**
The CLI automatically analyzes the first line of your CSV file to detect the delimiter. You can override this with `-CsvDelimiter` if needed.

### No MSG files generated
→ Check Outlook installed and MAPI configured
→ Review logs for STA helper errors
→ Try with smaller batch

### Accents lost in output
→ Verify template file is UTF-8 encoded
→ Check output file encoding (`Get-Content ... -Encoding UTF8`)

### Authentication fails
→ Try `-AuthMode Interactive` instead of DeviceCode
→ Check network connectivity and proxy settings

### PowerShell 7+ MSG issues
→ STA helper should auto-spawn
→ Check temp folder permissions
→ Verify absolute paths are working

## Files to Update for Production
1. `input/templates/*.txt` - Add your email templates
2. `config/appsettings.json` - Customize settings
3. Run `Test-Runner.ps1` - Validate installation

## Files to Use for Documentation
- **README.md** - Project overview and capabilities
- **QUICK_REFERENCE.md** - This file, quick lookup
- **ARCHITECTURE.md** - System design and flow diagrams
- **USAGE.md** - Detailed command examples
- **SPEC.md** - Complete API specifications
- **TESTING.md** - Test coverage and runners
- **CLI.md** - Full CLI reference

## Version Info
- **Project**: MailTemplaterCLI v1.0.0
- **Status**: Production-Ready ✅
- **PowerShell**: 5.1+ (7+ with STA helper)
