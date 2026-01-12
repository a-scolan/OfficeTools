# Sécurité et Auth

## Flux d'auth

```mermaid
flowchart TD
    START[Connect-workGraph]
    MODE{AuthMode?}
    DEVICE[Device Code Flow]
    RETRY{Retry count<br/>exceeded?}
    WAIT[Wait RetryDelaySec]
    SUCCESS[Connected]
    INTERACTIVE[Interactive Flow]
    ERROR[Auth Failed]
    
    START --> MODE
    MODE -->|DeviceCode| DEVICE
    MODE -->|Interactive| INTERACTIVE
    
    DEVICE -->|Success| SUCCESS
    DEVICE -->|Failed| RETRY
    
    RETRY -->|No| WAIT
    RETRY -->|Yes| INTERACTIVE
    WAIT --> DEVICE
    
    INTERACTIVE -->|Success| SUCCESS
    INTERACTIVE -->|Failed| ERROR
    
    SUCCESS --> END1[Tokens stored<br/>user-scope]
    ERROR --> END2[Exception thrown]
```

- Device Code (défaut) : `Connect-MgGraph -UseDeviceCode -Scopes <scopes>` ; supporte MFA ; adapté aux shells sans navigateur.
- Retry simple : N tentatives (configurable) avec pause ; en cas d'échec, fallback Interactive.
- Interactive fallback : `Connect-MgGraph -Scopes <scopes>` via navigateur.

## Permissions Graph (déléguées)

```mermaid
graph LR
    subgraph "Required Scopes"
        MS[Mail.Send]
        UR[User.ReadBasic.All]
        TR[Team.ReadBasic.All]
        TMR[TeamMember.Read.All]
        OA[offline_access]
    end
    
    subgraph "Cmdlets"
        SEND[Send-workMail]
        MEMB[Get-workTeamMembers]
    end
    
    MS --> SEND
    UR --> MEMB
    TR --> MEMB
    TMR --> MEMB
    OA --> SEND
    OA --> MEMB
```

- Mail.Send
- User.ReadBasic.All
- Team.ReadBasic.All
- TeamMember.Read.All
- offline_access

## App Registration
- Rediriger vers `https://login.microsoftonline.com/common/oauth2/nativeclient` ou localhost si besoin.
- Consent admin recommandé pour Mail.Send et TeamMember.Read.All selon politiques tenant.

## Stockage des tokens
- Contexte Graph stocké côté utilisateur (pas d'élévation). Ne jamais commiter ces données.

## Secrets et config
- Pas de secrets en clair dans le repo. Utiliser Credential Manager/SecretManagement ou variables d'environnement si un jour un flux app-only est ajouté.

## Journalisation
- Redacter tokens, éviter de loguer des adresses complètes si non nécessaire. Logs en user-scope.
