# MailTemplater CLI (PowerShell)

CLI PowerShell autonome pour interagir avec Microsoft 365 (Teams et Outlook) : récupérer des membres, générer des payloads d'emails personnalisés, et les envoyer en deux phases. Authentification par défaut en Device Code avec fallback Interactive. Installation des dépendances toujours en scope CurrentUser.

## Capacités implémentées
- **Récupération des membres** : d'une team/channel (nom ou ID), rôles owner/member/guest, export CSV/JSON dans outputs/members avec support de délimiteurs personnalisés et auto-détection (virgule, point-virgule, tabulation, pipe).
- **Génération de payloads** : emails individuels à partir de listes de membres, templates texte brut tokenisés ({{UserName}}, {{Email}}, {{TeamName}}, etc.), production en formats JSON/TXT/MSG/EML avec encodage UTF-8. Support de CSV avec délimiteurs personnalisés et auto-détection pour compatibilité Excel français (point-virgule). Extraction du prénom uniquement depuis display_name.
- **Génération MSG** : via sous-processus STA (Single-Threaded Apartment) pour compatibilité Outlook COM, même en PowerShell 7+ MTA, avec support du flag d'importance (haute priorité).
- **Envoi d'emails** : à partir des payloads staged, avec dry-run, batch et archivage dans outputs/mail/sent et logs.
- **Bootstrap auto-install** : modules Microsoft Graph et MicrosoftTeams (plage de versions, scope CurrentUser).
- **Approuvé** : tous les verbes PowerShell conformes (New-, Get-, Import-, Connect-, Send-).

## Dossiers
- **config/**: configuration non secrète (tenantId, team par défaut, versions modules) et exemples.
- **docs/**: documentation (architecture, usage, sécurité, specs, tests, changelog).
- **outputs/**
  - **members/**: exports membres datés (CSV/JSON).
  - **mail/**
    - **staged/**: payloads prêts à envoyer (JSON/TXT/MSG/EML).
    - **sent/**: payloads envoyés (copie horodatée).
    - **logs/**: journaux d'exécution.
- **input/templates/**: templates texte brut avec tokens (p. ex. {{UserName}}, {{Email}}, {{TeamName}}).
- **src/Public** & **src/Private**: cmdlets publiques et helpers (STA subprocess pour MSG, validation, logs).
- **test/test-data/**: données de test et fichiers mock.
- **temp/**: caches et fichiers transitoires (résolutions d'ID, scripts temp STA).

## Flux en deux phases
1) **Génération** : `members fetch` -> fichier CSV/JSON; `mail stage` -> payloads JSON/TXT/MSG/EML (avec encodage UTF-8).
2) **Envoi** : `mail send` lit les payloads staged, valide et envoie via Graph.

```mermaid
flowchart LR
    A[Teams/Channel] -->|members fetch| B[CSV/JSON<br/>outputs/members]
    B -->|mail stage| C[Payloads<br/>JSON/TXT/MSG/EML<br/>outputs/mail/staged]
    D[Template<br/>UTF-8] -->|mail stage| C
    C -->|mail send| E[Emails envoyés]
    C -->|archive| F[outputs/mail/sent]
    E -->|logs| G[outputs/mail/logs]
```

### Génération MSG (via STA Helper)
- Détecte le modèle de threading (STA vs MTA) du processus actuel.
- Si MTA (PowerShell 7+), crée un sous-processus PowerShell en mode STA pour générer les fichiers MSG via Outlook COM.
- Passe les données email via fichiers JSON temporaires (évite escaping complexe).
- Nettoie automatiquement les fichiers temporaires après génération.

## Authentification
- Par défaut Device Code (MFA ok) avec retry simple puis fallback Interactive si échec ou timeout.
- Scopes délégués minimum: Mail.Send, User.ReadBasic.All, Team.ReadBasic.All, TeamMember.Read.All, offline_access.

## Ce qui suit
- Voir docs/USAGE.md pour les commandes et bootstrap.
- Voir docs/SPEC.md pour les signatures et schémas de payload.
- Voir docs/SECURITY.md pour les détails d'auth et des permissions.

