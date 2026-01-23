# Changelog

## v1.1.0 - January 23, 2026

### Features
- ✨ **NEW:** Outlook COM integration for direct .msg file sending
  - Two optimized sending methods: Direct (fast) and Folder (robust)
  - Account selection and multi-account support
  - Automatic message validation and integrity checking
  - Detailed progress reporting and logging
- ✨ **NEW:** Helper functions for Outlook account management
  - List all configured Outlook accounts
  - Search for specific accounts by name or email
  - Validate .msg files before sending

### Cmdlets (7 total - 2 new)
- `Send-MailTemplaterOutlookDirect` - Direct sending via Outlook COM (NEW)
- `Send-MailTemplaterOutlookFolder` - Robust sending via Draft folder (NEW)
- `New-MailTemplaterPayload` - Generate email payloads (JSON/TXT/MSG/EML)
- `Get-MailTemplaterTeamMembers` - Retrieve team members from Microsoft Teams
- `Import-MailTemplaterMembers` - Import members from CSV/JSON
- `Send-MailTemplaterMail` - Send emails via Microsoft Graph
- `Connect-MailTemplaterGraph` - Authenticate to Microsoft Graph

### Helper Functions (4 total - 3 new)
- `Get-OutlookAccounts` - List all configured Outlook accounts (NEW)
- `Find-OutlookAccount` - Search for specific Outlook account (NEW)
- `Test-MsgFileValidity` - Validate .msg file integrity (NEW)
- `Test-OutlookAvailable` - Check if Outlook is installed and available (UPDATED)

### Architecture Changes
- Added Outlook COM interface as alternative to Microsoft Graph
- Maintained full backwards compatibility
- Graph API method still available and unchanged

### Benefits
- Send emails using local Outlook account configuration
- Automatic application of account signatures
- Support for Outlook mail rules
- Works offline (syncs when connected)
- No external API dependency when using Outlook COM
- Multiple account support

---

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
