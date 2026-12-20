# Tenant Access Report Architecture

```mermaid
flowchart LR
    User[Authorized administrator] -->|Microsoft Entra sign-in| UI[React + TypeScript UI]
    UI -->|UPN, email, or display name| API[Secured Report API]
    API -->|Validate operator role| Entra[Microsoft Entra ID]
    API -->|Resolve profile and memberships| Graph[Microsoft Graph]
    Graph --> Users[Users and transitive groups]
    Graph --> Teams[Teams membership and ownership]
    Graph --> Apps[Enterprise applications and SSO]
    API -->|Sites and unique permissions| SharePoint[SharePoint Online]
    API --> Azure[Azure RBAC APIs]
    API -->|Normalized access records| UI
    API --> Audit[Audit log and request metadata]

    classDef client fill:#e4f4f5,stroke:#087f8c,color:#172a3a
    classDef service fill:#fff5df,stroke:#d97706,color:#172a3a
    classDef source fill:#172a3a,stroke:#294150,color:#ffffff
    class User,UI client
    class API,Audit service
    class Entra,Graph,SharePoint,Azure,Users,Teams,Apps source
```

## Security Boundary

- The browser authenticates the operator but never receives Microsoft Graph or SharePoint administrative tokens.
- The report API validates the operator's `AccessReport.Reader` role and restricts requests to the authenticated tenant.
- The backend uses a managed identity or confidential app registration with tenant-scoped, least-privilege permissions.
- SharePoint, Microsoft Graph, and Azure APIs return partial warnings when a collector lacks permission.
- Secrets and certificates belong in Key Vault; they are never included in the report response.
