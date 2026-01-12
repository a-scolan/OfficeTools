# Tests

## Tests unitaires (Pester)
Tests complets avec mocks des API Graph/Teams pour valider le fonctionnement sans permissions réelles.

### Exécution rapide
```powershell
.\Test-Direct.ps1
```
Test rapide avec données bouchonnées (sans Pester), crée des fichiers mock et teste staging + envoi DryRun.

### Exécution complète (Pester)
```powershell
.\Test-Runner.ps1
```
Exécute tous les tests Pester (installe Pester 5+ si nécessaire).

Options:
- `-ShowPassedTests`: affiche les tests réussis en détail
- `-CodeCoverage`: génère un rapport de couverture de code
- `-OutputFormat Detailed`: verbosité maximale

### Couverture des tests
- **Connect-MailTemplaterGraph.Tests.ps1**: authentification Device Code/Interactive, retry, fallback, scopes
- **Get-MailTemplaterTeamMembers.Tests.ps1**: résolution teams/channels, filtrage rôles, export CSV/JSON, fuzzy search
- **Import-MailTemplaterMembers.Tests.ps1**: import CSV/JSON, validation format
- **New-MailTemplaterPayload.Tests.ps1**: substitution tokens, validation emails/attachments, formats JSON/TXT/MSG/EML, encodage UTF-8, STA helper detection
- **Send-MailTemplaterMail.Tests.ps1**: envoi mails, DryRun, validation payloads, pièces jointes base64, batch

## Tests d'intégration (optionnel)
Si vous avez les permissions Graph nécessaires:
- Variables d'env: `TENANT_ID`, `TEAM_ID_TEST`, `SENDER_UPN`
- Exécution contrôlée sur un tenant de test avec Mail.Send autorisé
- Utiliser `test-direct.ps1` avec vraies credentials

## Structure
```
test/
├── Connect-MailTemplaterGraph.Tests.ps1
├── Get-MailTemplaterTeamMembers.Tests.ps1
├── Import-MailTemplaterMembers.Tests.ps1
├── New-MailTemplaterPayload.Tests.ps1
├── Send-MailTemplaterMail.Tests.ps1
├── Test-Direct.ps1
├── Test-Runner.ps1
└── test-data/           # Généré par tests (mock members, templates)
```

## Tests valides
- **28 tests payload generation** (token substitution, CSV import, variable resolution, format generation, UTF-8 encoding)
- **Tests STA helper** (detection, subprocess spawning, directory creation, path resolution)
- **Tests MSG generation** (format validity, file creation, Outlook COM compatibility)
