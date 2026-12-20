# Azure Tenant User Access and Application Report

## Purpose

Use this guide to collect details for a user identified by **User Principal Name (UPN)**, including:

- SharePoint tenant and site access
- Microsoft Entra ID (Azure AD) groups
- Microsoft Teams memberships and ownership
- Applications connected to Microsoft Entra ID
- Single sign-on (SSO) configuration associated with enterprise applications

Example UPN:

```text
user@contoso.com
```

> Run these queries using an authorized administrator account. Use read-only permissions wherever possible, and review organizational privacy and data-retention requirements before exporting results.

## Prerequisites

Install the Microsoft Graph PowerShell SDK:

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
```

Connect with the permissions required for the reports you intend to collect:

```powershell
Connect-MgGraph -Scopes @(
    "User.Read.All",
    "Group.Read.All",
    "Application.Read.All",
    "Directory.Read.All",
    "Sites.Read.All",
    "Team.ReadBasic.All",
    "TeamMember.Read.All"
)
```

Microsoft Graph commands may require tenant admin consent. For SharePoint permission exports, the administrator may also need to grant `Sites.FullControl.All` or use SharePoint-specific administration tools.

### Admin Permissions Matrix

Use delegated permissions for an interactive administrator session. Use application permissions with a managed identity or confidential client only for the unattended report API. Prefer a read-only custom role and time-limited administrator activation where the directory role is required.

| Report area | Microsoft Graph delegated scopes | Entra/Microsoft 365 admin capability |
|---|---|---|
| Tenant and user profile | `User.Read.All`, `Directory.Read.All` | Directory Readers or another role permitted to read users and organization details |
| Direct and transitive groups | `Group.Read.All` | Directory Readers or Groups Administrator when group administration is also required |
| Teams and membership | `Team.ReadBasic.All`, `TeamMember.Read.All` | Teams Administrator for tenant-wide Teams administration; read permissions still control Graph access |
| Enterprise applications and assignments | `Application.Read.All` | Cloud Application Administrator or Application Administrator for application management |
| SSO configuration | `Application.Read.All`, `Directory.Read.All` | Application Administrator, Cloud Application Administrator, or Global Reader for read-only review |
| Entra directory roles | `RoleManagement.Read.Directory` | Global Reader or a role-management reader for privileged-role visibility |
| SharePoint site inventory | `Sites.Read.All` | SharePoint Administrator and a matching Graph/SharePoint permission grant |
| SharePoint unique and item-level permissions | `Sites.FullControl.All` where the tool requires it | SharePoint Administrator; use site collection control only for sites included in the audit |
| Azure RBAC assignments | Azure Resource Manager read access, separate from Graph | Reader plus `Microsoft.Authorization/roleAssignments/read` at the management-group, subscription, or resource scope being audited |

`Global Administrator` is not required for every collection operation. Avoid assigning it to the routine report account.

### Recommended Delegated Operator Consent

For interactive read-only reporting, request only the scopes relevant to the selected report areas:

```powershell
Connect-MgGraph -Scopes @(
    "User.Read.All",
    "Group.Read.All",
    "Application.Read.All",
    "Directory.Read.All",
    "Sites.Read.All",
    "Sites.FullControl.All",
    "Team.ReadBasic.All",
    "TeamMember.Read.All",
    "RoleManagement.Read.Directory"
)
```

Do not request `Sites.FullControl.All` when site inventory is sufficient. Add it only when the SharePoint report must inspect unique site, library, folder, file, list, or item permissions.

### Recommended Application Permissions for the Report API

For the unattended backend endpoint, register one Entra application and grant application permissions with admin consent. The exact set depends on the collectors enabled in the API:

```text
User.Read.All
Group.Read.All
Application.Read.All
Directory.Read.All
Sites.Read.All or Sites.FullControl.All
Team.ReadBasic.All
TeamMember.Read.All
RoleManagement.Read.Directory
```

Also assign the application or its managed identity read access at the required SharePoint and Azure scopes. Enforce application permissions at the API boundary; an authorized administrator using the React UI must not automatically make the backend service a tenant-wide administrator.

Security requirements:

- Keep the client ID, tenant ID, and redirect URI in application configuration, not as secrets.
- Store client secrets or certificates in Key Vault; prefer workload identity federation or managed identity.
- Require administrator consent for tenant-wide application permissions.
- Use least-privilege custom roles for SharePoint and Microsoft Teams where possible.
- Activate privileged roles through Privileged Identity Management (PIM) for the shortest practical period.
- Log the operator, selected UPN, collected areas, tenant, result count, and request time.
- Do not grant `Directory.ReadWrite.All`, `RoleManagement.ReadWrite.Directory`, `AppRoleAssignment.ReadWrite.All`, or site write permissions to a read-only report.
- Revalidate permission grants after application ownership, certificate, secret, or backend deployment changes.

### React API Authorization

The report endpoint should protect both the operator and the backend identity:

1. The React client authenticates the operator with Entra ID.
2. The API verifies the access token audience, issuer, tenant, expiration, and required report role or group membership.
3. The operator's application role such as `AccessReport.Reader` permits the request; ordinary tenant users cannot search arbitrary profiles.
4. The backend collector uses its own least-privilege managed identity or app registration for Graph and SharePoint calls.
5. The backend restricts the request to the authenticated tenant and prevents cross-tenant identifiers or arbitrary Microsoft Graph URLs.
6. Return a `403` with a partial-permission message when the collector lacks a specific area permission, without exposing token or consent details.

## 1. Validate the User and Obtain the UPN

```powershell
$userUpn = "user@contoso.com"

$user = Get-MgUser -Filter "userPrincipalName eq '$userUpn'" -Property `
    "id,displayName,userPrincipalName,mail,accountEnabled,jobTitle,department,officeLocation"

$user | Select-Object `
    DisplayName,
    UserPrincipalName,
    Mail,
    Id,
    AccountEnabled,
    JobTitle,
    Department,
    OfficeLocation | Format-List
```

If the requested UPN does not exist, the result is empty. Verify that the domain suffix, spelling, and tenant are correct.

To locate users by a display name or email address:

```powershell
Get-MgUser -Filter "startswith(displayName,'Jane') or mail eq 'jane@example.com'" `
    -Property "id,displayName,userPrincipalName,mail,accountEnabled"
```

## 2. Get Tenant Details

```powershell
$organization = Get-MgOrganization

$tenantDetails = [PSCustomObject]@{
    TenantId            = $organization.Id
    DisplayName         = $organization.DisplayName
    VerifiedDomains     = ($organization.VerifiedDomains.Name -join "; ")
    InitialDomain       = ($organization.VerifiedDomains | Where-Object IsInitial | Select-Object -ExpandProperty Name)
    DefaultDomain       = ($organization.VerifiedDomains | Where-Object IsDefault | Select-Object -ExpandProperty Name)
    Country             = $organization.CountryLetterCode
    PreferredLanguage   = $organization.PreferredLanguage
    TechnicalContacts   = ($organization.TechnicalNotificationMails -join "; ")
}

$tenantDetails | Format-List
```

The tenant ID identifies the Microsoft 365/Entra tenant. The SharePoint tenant root commonly follows this pattern:

```text
https://<tenant-name>.sharepoint.com
```

Confirm the actual SharePoint administration URL in the Microsoft 365 admin center. The tenant name may not exactly match the organization display name.

## 3. Get Microsoft Entra ID Group Memberships

Collect transitive and direct group memberships:

```powershell
$groupIds = Get-MgUserMemberOf -UserId $user.Id -All | Select-Object -ExpandProperty Id

$groups = foreach ($groupId in $groupIds) {
    Get-MgGroup -GroupId $groupId -Property `
        "id,displayName,description,mail,mailEnabled,securityEnabled,groupTypes,visibility,createdDateTime"
}

$groups | Select-Object `
    DisplayName,
    Id,
    Description,
    Mail,
    MailEnabled,
    SecurityEnabled,
    @{Name="GroupTypes"; Expression={$_.GroupTypes -join "; "}},
    Visibility,
    CreatedDateTime | Sort-Object DisplayName
```

To collect only directly assigned groups:

```powershell
Get-MgUserMemberOf -UserId $user.Id -All |
    Where-Object { $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.group' } |
    Select-Object Id, DisplayName
```

Membership from nested groups, dynamic membership, or group-based licensing is best recorded as effective access. Direct-membership exports alone may not explain all effective permissions.

## 4. Get Microsoft Teams Membership and Ownership

```powershell
$teams = Get-MgUserJoinedTeam -UserId $user.Id -All

$teamReport = foreach ($team in $teams) {
    $members = Get-MgTeamMember -TeamId $team.Id -All
    $userMember = $members | Where-Object { $_.AdditionalProperties.userId -eq $user.Id -or $_.Id -eq $user.Id }

    [PSCustomObject]@{
        TeamId          = $team.Id
        TeamName        = $team.DisplayName
        Description     = $team.Description
        Visibility      = $team.Visibility
        UserRole        = ($userMember.Roles -join "; ")
    }
}

$teamReport | Sort-Object TeamName | Format-Table -AutoSize
```

An empty `UserRole` can indicate that the user is a regular member because Teams may not return an explicit `member` role in that collection. Empty teams or deleted teams may require separate review with the Microsoft Teams admin center.

## 5. Inventory SharePoint Sites and User Access

Microsoft Graph can list sites, but full SharePoint permission resolution may require SharePoint Online Management Shell or PnP PowerShell because a user can receive access directly, through groups, sharing links, owners, or site-level roles.

List selected site properties visible to the administrator:

```powershell
$sites = Get-MgSite -Search "*" -All -Property "id,displayName,webUrl,description,createdDateTime"

$sites | Select-Object DisplayName, WebUrl, Id, Description, CreatedDateTime |
    Sort-Object DisplayName
```

To connect to a SharePoint site with PnP PowerShell:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser

$siteUrl = "https://contoso.sharepoint.com/sites/ProjectSite"
Connect-PnPOnline -Url $siteUrl -Interactive
Get-PnPSite
```

For each site, inspect and document:

- Site collection administrators
- Direct site members and visitors
- Microsoft 365 group owners and members
- SharePoint groups and their membership
- Unique permissions on libraries, folders, files, lists, or items
- Sharing links and guest links
- Conditional Access or sharing-policy restrictions
- Sensitivity labels and retention policies

A useful PnP check for effective permissions is:

```powershell
Get-PnPUserEffectivePermissions -UserName $userUpn
```

Export separate records per site because one tenant-wide list does not reliably represent all item-level or sharing-link access.

## 6. Inventory Enterprise Applications and SSO

Applications can be linked to a user through direct assignment, group assignment, tenant-wide assignment, application roles, service principals, or delegated OAuth consent.

### Enterprise Applications Available in the Tenant

```powershell
$servicePrincipals = Get-MgServicePrincipal -All -Property `
    "id,displayName,appId,accountEnabled,servicePrincipalType,preferredSingleSignOnMode,homepage,appOwnerOrganizationId"

$servicePrincipals | Select-Object `
    DisplayName,
    AppId,
    Id,
    ServicePrincipalType,
    AccountEnabled,
    PreferredSingleSignOnMode,
    AppOwnerOrganizationId,
    Homepage | Sort-Object DisplayName
```

`PreferredSingleSignOnMode` may report values such as `password`, `saml`, `oidc`, `notSupported`, or `none`.

### Applications Assigned to the User

```powershell
$assignedApps = Get-MgUserAppRoleAssignment -UserId $user.Id -All

$assignedAppsReport = foreach ($assignment in $assignedApps) {
    $servicePrincipal = Get-MgServicePrincipal -ServicePrincipalId $assignment.ResourceId

    [PSCustomObject]@{
        UserUpn          = $user.UserPrincipalName
        Application      = $servicePrincipal.DisplayName
        ApplicationId    = $servicePrincipal.AppId
        ServicePrincipalId = $assignment.ResourceId
        AppRoleId        = $assignment.AppRoleId
        AssignmentId     = $assignment.Id
        SsoMode          = $servicePrincipal.PreferredSingleSignOnMode
        AssignmentSource = "Direct or inherited assignment; validate group assignment separately"
    }
}

$assignedAppsReport | Sort-Object Application | Format-Table -AutoSize
```

### Group-Based Application Assignments

For each application and group involved, check the service principal's app-role assignments:

```powershell
$appRoleAssignments = foreach ($servicePrincipal in $servicePrincipals) {
    $assignments = Get-MgServicePrincipalAppRoleAssignedTo `
        -ServicePrincipalId $servicePrincipal.Id -All

    foreach ($assignment in $assignments) {
        [PSCustomObject]@{
            Application      = $servicePrincipal.DisplayName
            ServicePrincipalId = $servicePrincipal.Id
            PrincipalId     = $assignment.PrincipalId
            PrincipalType   = $assignment.PrincipalType
            PrincipalName   = $assignment.PrincipalDisplayName
            AppRoleId       = $assignment.AppRoleId
        }
    }
}

$appRoleAssignments |
    Where-Object { $_.PrincipalType -eq "Group" -and $groups.Id -contains $_.PrincipalId } |
    Sort-Object Application, PrincipalName
```

This reveals application assignments through the user's group memberships. Some applications allow tenant-wide access without a per-user assignment, so include tenant application defaults and authentication policies in the review.

### SSO Metadata and Configuration

For enterprise applications, record at least:

| Field | Meaning |
|---|---|
| Application name | Enterprise application display name |
| Application ID | Client application identifier |
| Object ID | Tenant-local service principal identifier |
| SSO mode | SAML, password-based, linked, OIDC, or none |
| User assignment required | Whether users must be assigned to access the application |
| Assigned users/groups | Direct and group-based application access |
| Identifier/Entity ID | SAML audience identifier |
| Reply URL/ACS | SAML callback URL |
| Sign-on URL | Application login URL, when configured |
| OAuth redirect URIs | Redirect URIs registered for OIDC/OAuth applications |
| Owners | Users or groups responsible for the application |
| Certificate expiry | SAML signing certificate expiration, when applicable |
| Provisioning | Whether SCIM or another provisioning mode is enabled |

Sensitive SAML values, certificates, tokens, secrets, and credentials must not be exported into a general access report.

## 7. Other Microsoft 365 Locations to Review

Depending on the user's role and business requirements, also inspect:

- Exchange Online mailboxes, distribution lists, and shared mailboxes
- OneDrive for Business ownership and sharing links
- Teams and channel membership, including private and shared channels
- Viva Engage communities
- Planner plans and Microsoft Lists
- Power Platform apps, flows, and connections
- Intune-managed devices and compliance status
- Privileged Identity Management roles
- Microsoft Entra directory roles
- Azure RBAC assignments on management groups, subscriptions, resource groups, and resources
- Conditional Access policy coverage
- OAuth delegated and application consent grants

Microsoft Graph is useful for many of these checks, but some services require their own administration module or portal export.

## 8. Recommended Output Structure

Use one record per access path so that direct, group-based, and inherited access remain visible.

```csv
UserUPN,Area,ResourceName,ResourceId,AccessPath,Role,SourceGroup,AccessState,CollectedOn
```

Recommended access-path values include:

- Direct
- Group membership
- Nested group membership
- Dynamic group membership
- Site owner
- Sharing link
- Application assignment
- Privileged role assignment
- Azure RBAC assignment
- Inherited permission

## 9. Export the Core Report

```powershell
$outputPath = ".\\UserAccessReport"
New-Item -ItemType Directory -Force -Path $outputPath | Out-Null

$user | Select-Object DisplayName, UserPrincipalName, Mail, Id, AccountEnabled, JobTitle, Department |
    Export-Csv "$outputPath\\User.csv" -NoTypeInformation

$tenantDetails |
    Export-Csv "$outputPath\\Tenant.csv" -NoTypeInformation

$groups |
    Select-Object DisplayName, Id, Description, Mail, MailEnabled, SecurityEnabled, GroupTypes, Visibility |
    Export-Csv "$outputPath\\Groups.csv" -NoTypeInformation

$teamReport |
    Export-Csv "$outputPath\\Teams.csv" -NoTypeInformation

$sites |
    Select-Object DisplayName, WebUrl, Id, Description, CreatedDateTime |
    Export-Csv "$outputPath\\SharePointSites.csv" -NoTypeInformation

$assignedAppsReport |
    Export-Csv "$outputPath\\Applications.csv" -NoTypeInformation
```

Store exports in an access-controlled location and treat them as sensitive because they reveal organizational structure, memberships, site locations, and application assignments.

## Validation Checklist

- [ ] UPN is confirmed in the intended Microsoft Entra tenant
- [ ] Tenant ID and verified domains are recorded
- [ ] Direct and transitive group memberships are included
- [ ] Teams membership and owner roles are recorded
- [ ] SharePoint site access is reviewed beyond direct membership
- [ ] Unique item and sharing-link permissions are considered
- [ ] Enterprise application ownership and SSO mode are recorded
- [ ] Direct and group-based application assignments are included
- [ ] Azure RBAC and Entra directory roles are checked where applicable
- [ ] Secrets, tokens, private keys, and certificate contents are excluded
- [ ] Output is stored according to tenant security and retention policies

## 10. Responsive React UI

Use one tenant-user search to generate the complete access report. The administrator enters a UPN, display name, or email address and selects **Generate report** once. The backend resolves the exact user profile in the tenant, rejects ambiguous matches, and aggregates SharePoint, Groups, Teams, enterprise applications, and SSO access before returning a single response.

The results screen contains a compact tenant header, summary counts, area tabs, and an access table. Convert desktop table rows into labeled cards below 720 px. A detail view can show the access path, source group, resource ID, and SSO mode without starting a second report search.

### Three-Band Professional Palette

Use three primary color bands consistently:

| Band | Color | Purpose |
|---|---|---|
| Navy | `#172A3A` | Header, navigation, table headings, primary text |
| Teal | `#087F8C` | Primary actions, selected tabs, active status |
| Amber | `#D97706` | Warnings, focus rings, partial-report indicators |

Neutral surfaces should use `#F5F7F8`, `#FFFFFF`, and `#D7DEE2` around the three color bands. Do not use the bands as decorative gradients; reserve them for clear hierarchy and interaction states.

### React Report Data

```ts
export type AccessArea = "sharepoint" | "groups" | "teams" | "applications";

export interface AccessRecord {
  id: string;
  area: AccessArea;
  resourceName: string;
  resourceId: string;
  role: string;
  accessPath: "Direct" | "Group" | "Inherited" | "Owner" | "Sharing link";
  sourceGroup?: string;
  ssoMode?: string;
  collectedOn: string;
}

export interface AccessReport {
  user: {
    displayName: string;
    userPrincipalName: string;
    accountEnabled: boolean;
  };
  tenant: {
    displayName: string;
    id: string;
  };
  records: AccessRecord[];
  warnings: string[];
}
```

### Mobile-Compatible Component

```tsx
import { useMemo, useState, type FormEvent } from "react";
import type { AccessArea, AccessReport } from "./types";
import styles from "./AccessReport.module.css";

type Filter = AccessArea | "all";

async function loadReport(profile: string): Promise<AccessReport> {
  const response = await fetch(
    `/api/tenant/access-report?profile=${encodeURIComponent(profile)}`,
    { credentials: "include" }
  );

  if (!response.ok) {
    const message = response.status === 404
      ? "No unique user profile was found in this tenant."
      : "The user access report could not be generated.";
    throw new Error(message);
  }

  return response.json() as Promise<AccessReport>;
}

export function AccessReportPage() {
  const [profile, setProfile] = useState("");
  const [report, setReport] = useState<AccessReport | null>(null);
  const [filter, setFilter] = useState<Filter>("all");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  const records = useMemo(() => {
    if (!report) return [];
    return filter === "all"
      ? report.records
      : report.records.filter((record) => record.area === filter);
  }, [filter, report]);

  async function generateReport(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const selectedProfile = profile.trim();
    if (!selectedProfile) return;

    setLoading(true);
    setError("");
    setReport(null);

    try {
      setReport(await loadReport(selectedProfile));
    } catch (requestError) {
      setError(requestError instanceof Error ? requestError.message : "Report failed.");
    } finally {
      setLoading(false);
    }
  }

  return (
    <main className={styles.shell}>
      <header className={styles.searchHeader}>
        <div>
          <p className={styles.eyebrow}>Tenant access report</p>
          <h1>Find one user. See every access path.</h1>
        </div>
        <form className={styles.profileSearch} onSubmit={generateReport}>
          <label htmlFor="tenant-profile">Search tenant user</label>
          <div className={styles.searchRow}>
            <input
              id="tenant-profile"
              type="search"
              value={profile}
              onChange={(event) => setProfile(event.target.value)}
              placeholder="UPN, email, or display name"
              autoComplete="off"
              required
            />
            <button type="submit" disabled={loading}>
              {loading ? "Generating..." : "Generate report"}
            </button>
          </div>
        </form>
      </header>

      {error && <p className={styles.error} role="alert">{error}</p>}
      {loading && <p className={styles.loading} aria-live="polite">Resolving the user and collecting access...</p>}

      {report && (
        <>
          <section className={styles.userHeader}>
            <div>
              <p className={styles.eyebrow}>{report.tenant.displayName}</p>
              <h2>{report.user.displayName}</h2>
              <p className={styles.upn}>{report.user.userPrincipalName}</p>
            </div>
            <span className={styles.status}>
              {report.user.accountEnabled ? "Account active" : "Account disabled"}
            </span>
          </section>

          {report.warnings.length > 0 && (
            <section className={styles.warning} aria-label="Report warnings">
              <strong>Partial report</strong>
              <ul>{report.warnings.map((warning) => <li key={warning}>{warning}</li>)}</ul>
            </section>
          )}

          <section className={styles.summary} aria-label="Access summary">
            <strong>{report.records.length}</strong><span>Total access records</span>
            <strong>{new Set(report.records.map((record) => record.area)).size}</strong><span>Access areas</span>
          </section>

          <div className={styles.tabs} role="tablist" aria-label="Access areas">
            {(["all", "sharepoint", "groups", "teams", "applications"] as Filter[])
              .map((area) => (
                <button
                  key={area}
                  type="button"
                  role="tab"
                  aria-selected={filter === area}
                  onClick={() => setFilter(area)}
                >
                  {area === "all" ? "All access" : area}
                </button>
              ))}
          </div>

          <p className={styles.count} aria-live="polite">{records.length} access records</p>

          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>Resource</th>
                  <th>Area</th>
                  <th>Role</th>
                  <th>Access path</th>
                  <th>Source group</th>
                </tr>
              </thead>
              <tbody>
                {records.map((record) => (
                  <tr key={record.id}>
                    <td data-label="Resource">
                      <strong>{record.resourceName}</strong>
                      {record.ssoMode && <small>SSO: {record.ssoMode}</small>}
                    </td>
                    <td data-label="Area">{record.area}</td>
                    <td data-label="Role">{record.role}</td>
                    <td data-label="Access path">{record.accessPath}</td>
                    <td data-label="Source group">{record.sourceGroup || "None"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </main>
  );
}
```

### Three-Color Responsive CSS

```css
:root {
  --navy: #172a3a;
  --teal: #087f8c;
  --amber: #d97706;
  --canvas: #f5f7f8;
  --surface: #ffffff;
  --border: #d7dee2;
  --text: #1b2830;
  --muted: #5b6971;
  font-family: "Aptos", "Segoe UI Variable", sans-serif;
  color: var(--text);
  background: var(--canvas);
}

.shell {
  width: min(100%, 1440px);
  margin-inline: auto;
  padding: clamp(0.85rem, 3vw, 2.5rem);
  box-sizing: border-box;
}

.searchHeader,
.userHeader {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 1rem;
  color: white;
  background: var(--navy);
  border-bottom: 5px solid var(--teal);
  padding: 1.25rem;
}

.searchHeader {
  align-items: flex-start;
}

.profileSearch {
  width: min(100%, 38rem);
}

.profileSearch label {
  display: block;
  margin-bottom: 0.4rem;
  color: white;
  font-weight: 700;
}

.searchRow {
  display: flex;
  gap: 0.5rem;
}

.searchRow input,
.searchRow button {
  min-height: 44px;
  box-sizing: border-box;
  border: 1px solid transparent;
  border-radius: 4px;
  padding: 0.65rem 0.8rem;
  font: inherit;
}

.searchRow input {
  flex: 1;
  min-width: 0;
  color: var(--text);
  background: white;
}

.searchRow button {
  color: white;
  background: var(--teal);
  font-weight: 700;
  cursor: pointer;
}

.searchRow button:disabled {
  cursor: wait;
  opacity: 0.7;
}

.summary {
  display: flex;
  align-items: baseline;
  gap: 0.5rem 1rem;
  margin-block: 1rem;
  padding: 0.8rem 1rem;
  background: white;
  border: 1px solid var(--border);
}

.summary strong {
  color: var(--teal);
  font-size: 1.4rem;
}

.summary span {
  color: var(--muted);
  margin-right: 1rem;
}

.loading,
.error {
  margin-block: 1rem;
  padding: 0.9rem 1rem;
  border-left: 5px solid var(--amber);
  background: #fff8eb;
}

.eyebrow {
  margin: 0;
  color: #b8e3e7;
  font-size: 0.78rem;
  font-weight: 700;
  text-transform: uppercase;
}

.upn,
.count {
  color: var(--muted);
}

.userHeader .upn {
  color: #d8e0e4;
}

h1,
h2,
p,
td {
  overflow-wrap: anywhere;
}

.status {
  flex: none;
  min-height: 44px;
  display: inline-flex;
  align-items: center;
  padding-inline: 0.8rem;
  color: white;
  background: var(--teal);
  border-radius: 4px;
  font-weight: 700;
}

.warning {
  margin-top: 1rem;
  padding: 0.9rem 1rem;
  border-left: 5px solid var(--amber);
  background: #fff8eb;
}

.tabs {
  display: flex;
  overflow-x: auto;
  border-bottom: 1px solid var(--border);
}

.tabs button {
  min-height: 44px;
  border: 0;
  border-bottom: 3px solid transparent;
  padding: 0.6rem 0.9rem;
  white-space: nowrap;
  background: transparent;
  color: var(--navy);
  font: inherit;
  cursor: pointer;
}

.tabs button[aria-selected="true"] {
  border-bottom-color: var(--teal);
  color: var(--teal);
  font-weight: 700;
}

.tableWrap {
  overflow-x: auto;
  border: 1px solid var(--border);
  background: var(--surface);
}

.table {
  width: 100%;
  border-collapse: collapse;
}

.table th {
  background: var(--navy);
  color: white;
  text-align: left;
}

.table th,
.table td {
  padding: 0.8rem;
  border-bottom: 1px solid var(--border);
  vertical-align: top;
}

.table small {
  display: block;
  margin-top: 0.2rem;
  color: var(--muted);
}

:focus-visible {
  outline: 3px solid var(--amber);
  outline-offset: 2px;
}

.srOnly {
  position: absolute;
  width: 1px;
  height: 1px;
  padding: 0;
  overflow: hidden;
  clip: rect(0, 0, 0, 0);
  white-space: nowrap;
  border: 0;
}

@media (max-width: 720px) {
  .searchHeader,
  .userHeader,
  .searchRow,
  .summary {
    align-items: stretch;
    flex-direction: column;
  }

  .searchRow button {
    width: 100%;
  }

  .status {
    align-self: flex-start;
  }

  .search {
    min-width: 100%;
  }

  .tabs {
    margin-inline: -0.85rem;
    padding-inline: 0.85rem;
  }

  .table,
  .table tbody,
  .table tr,
  .table td {
    display: block;
    width: 100%;
    box-sizing: border-box;
  }

  .table thead {
    display: none;
  }

  .table tr {
    padding: 0.65rem 0;
    border-bottom: 4px solid var(--border);
  }

  .table td {
    display: grid;
    grid-template-columns: minmax(7rem, 35%) 1fr;
    gap: 0.75rem;
    border: 0;
    padding: 0.45rem 0.8rem;
  }

  .table td::before {
    content: attr(data-label);
    color: var(--muted);
    font-size: 0.78rem;
    font-weight: 700;
  }
}
```

### Single Endpoint Contract

The React screen calls only:

```http
GET /api/tenant/access-report?profile={UPN-email-or-display-name}
```

The backend should perform these steps in one report job:

1. Resolve the input against the authenticated tenant's Microsoft Entra user directory.
2. Return `404` when no profile exists and `409` when the display-name search is ambiguous; require the UPN for an ambiguous match.
3. Resolve the selected user's direct and transitive group memberships.
4. Collect SharePoint site access and unique permission paths.
5. Collect Teams membership and owner roles.
6. Collect direct and group-based enterprise application assignments and SSO mode.
7. Add non-secret warnings for areas that the authenticated administrator cannot collect.
8. Return the normalized `AccessReport` shape after the entire cross-tenant collection completes.

The endpoint must be tenant-scoped, authenticated, authorized, and rate-limited. Do not let the `profile` parameter accept tenant IDs or arbitrary Microsoft Graph URLs. Authenticate the UI with MSAL or the application's existing identity provider, and never expose tenant secrets or administrative tokens in React. Cancel stale requests when a new search starts, and render loading, empty, unauthorized, partial-report, and error states distinctly.
