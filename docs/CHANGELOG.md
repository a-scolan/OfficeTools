# Changelog

## v1.0.0 - January 12, 2026

### Features
- ✅ Member retrieval from Microsoft Teams (by name or ID)
- ✅ Member export to CSV/JSON format
- ✅ Member import from CSV/JSON files
- ✅ Email payload generation with multi-format support (JSON, TXT, MSG, EML)
- ✅ Template-based email personalization with variable substitution
- ✅ UTF-8 encoding support for international characters (French accents, emojis)
- ✅ MSG generation via Outlook COM with STA helper for PowerShell 7+ compatibility
- ✅ Email sending via Microsoft Graph API with batch processing
- ✅ Dry-run support for email sending validation
- ✅ Automatic module bootstrap with version ranges
- ✅ Comprehensive error handling with user-friendly messages

### Cmdlets (5 total)
- `New-MailTemplaterPayload` - Generate email payloads (JSON/TXT/MSG/EML)
- `Get-MailTemplaterTeamMembers` - Retrieve team members from Microsoft Teams
- `Import-MailTemplaterMembers` - Import members from CSV/JSON
- `Send-MailTemplaterMail` - Send emails via Microsoft Graph
- `Connect-MailTemplaterGraph` - Authenticate to Microsoft Graph

### Technology
- PowerShell 5.1+ (Windows PowerShell and PowerShell 7+)
- Microsoft Graph API for Teams and Mail
- Outlook COM for MSG generation (via STA subprocess on PowerShell 7+)
- All approved PowerShell verbs (no warnings)
- Complete test suite (28+ tests, all passing)

### Documentation
- Architecture documentation with system diagrams
- Complete usage guide with examples
- API specifications for all cmdlets
- Test coverage documentation
- Quick reference guide
- Security and authentication details
