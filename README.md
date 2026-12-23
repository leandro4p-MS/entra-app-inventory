# Microsoft Entra ID application inventory

[Inventario-EntraApps.ps1](./Inventario-EntraApps.ps1) generates a read-only inventory of **enterprise applications (service principals)** and **app registrations** in a Microsoft Entra ID tenant. It brings together owners, credentials, permissions, and assignments to answer: **Which apps exist, how do they authenticate, who can manage them, and what access have they been granted?**

The configuration inventory runs **without Microsoft Entra Workload ID Premium**. Sign-in activity is optional and subject to the access requirements of the Microsoft Graph report. The tool does not detect compromise, replace workload identity protections, or modify tenant permissions, credentials, or settings.

## What the inventory covers

| Object | What the report shows |
|---|---|
| **App registration** | The application registration in its home tenant, owners, sign-in audience, redirect URIs, secret and certificate metadata, federated credentials, and permissions declared by the application. When a local enterprise application exists, the script attempts to match requested permissions against observed grants. |
| **Enterprise application / service principal** | The application's instance in this tenant, origin, publisher, status, owners, granted application permissions, delegated scopes, assigned users, groups, and apps, Entra directory roles, and credential metadata on the object. |
| **Managed identity** | Listed as a service principal and included by default. The report shows the information and assignments returned by Graph; it does not enumerate Azure RBAC assignments or federated credentials stored in Azure Resource Manager. |

The same `AppId` can appear in both an app registration row and an enterprise application row. This is expected: the registration and its local instance are distinct objects. Use `AppId` to correlate them and `ObjectId` to identify a specific object. A third-party SaaS application can have a local enterprise application without a local app registration.

### Three important distinctions

- **Requested permissions are not granted permissions.** To assess access granted in this tenant, start with `EnterpriseApp` records. An unverified consent status does not mean consent was denied or is pending.
- **Application permissions are not delegated permissions.** Application permissions let a service principal act without a signed-in user. Delegated permissions are used on behalf of a user, and consent can apply to all users or be limited to a specific user. The user covered by a grant is not necessarily the person who approved it.
- **No secret does not mean no authentication.** An app can authenticate with a certificate or a federated trust configured on its registration. An absence of credentials on the local object also tells you nothing about credential configuration in another tenant.

## Prerequisites

- Windows PowerShell 5.1 or PowerShell 7 or later.
- The `Microsoft.Graph.Authentication` module and access to Microsoft Graph.
- An identity authorized to collect data in the tenant. For delegated sign-in, check both consent to the scopes and the roles required by the APIs. Do not use Global Administrator by default.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

| Microsoft Graph permission | Purpose |
|---|---|
| `Application.Read.All` | Read applications, service principals, and related information, including federated credentials on app registrations. |
| `Directory.Read.All` | Read directory information used to correlate objects, tenant information, and grants. |
| `RoleManagement.Read.Directory` | Read directory role definitions and assignments. |
| `AuditLog.Read.All` | Required only when using `-IncludeSignInActivity`. Microsoft Graph permissions, directory roles, and report availability or licensing must be verified separately. |

Interactive authentication requests the read scopes listed above, with the audit log scope requested only when activity collection is enabled. For app-only authentication, configure **application permissions** and grant admin consent beforehand. Use a dedicated inventory identity and keep the certificate and private key out of the repository.

## Run the inventory

### Report language

When run interactively, the script asks which language to use:

```text
Idioma do relatorio / Report language:
  [1] Portugues
  [2] English
```

Use `-Language pt` or `-Language en` to skip the question. App-only (certificate) and non-interactive runs do not ask and default to Portuguese. The language applies to the HTML report, CSV column names and values, output file names, and review reasons. Console progress messages stay in Portuguese, and names, permissions, and error messages returned by Microsoft are not translated.

### Configuration only

Open PowerShell in the script directory. Save results in a restricted folder **outside the Git clone**. The included [`.gitignore`](./.gitignore) excludes the default output names, certificates, and private keys as a safety net, but it cannot protect renamed, force-added, or already tracked files.

```powershell
.\Inventario-EntraApps.ps1 `
  -TenantId '<tenant-guid>' `
  -OutputFolder 'C:\Inventories\EntraApps\Run01'
```

This run includes first-party Microsoft apps and managed identities by default and does not query sign-in activity. Verify the tenant in the console output and the HTML report. Use a new folder for each run you want to keep, because the output filenames are fixed within the folder.

### Include app-only sign-in activity

```powershell
.\Inventario-EntraApps.ps1 `
  -TenantId '<tenant-guid>' `
  -OutputFolder 'C:\Inventories\EntraApps\RunWithActivity' `
  -IncludeSignInActivity
```

This option uses the **beta** `servicePrincipalSignInActivities` report. The timestamp is the latest activity returned for **app-only authentication where the application acted as the client**. It does not include activity where the application acted as the resource, or delegated activity. `Sem registro de atividade como cliente` (no client activity recorded), `Falhou` (failed), and `Nao solicitado` (not requested) are not evidence of inactivity. Do not disable an application based solely on this field.

### Other authentication options and parameters

| Option | Use |
|---|---|
| `-UseDeviceCode` | Delegated sign-in using a device code, if allowed by tenant policy. The script also detects Azure Cloud Shell. Use only a code displayed by your own session. |
| `-TenantId`, `-ClientId`, `-CertificateThumbprint` | Provide all three for certificate-based app-only authentication. Do not combine with `-UseDeviceCode` or `-SkipConnect`. |
| `-SkipConnect -TenantId <GUID>` | Reuse an existing `Connect-MgGraph` session and validate the specified tenant before collecting the inventory. The session must have the required read permissions. |
| `-ExpiringDays 60` | Change the expiration warning window for secrets and certificates. The default is 30 days. This option does not apply to federated credentials. |
| `-ExcludeManagedIdentities` | Omit managed identities from the output. Leave this option off when building a baseline of all service principals. |
| `-IncludeMicrosoftApps` | Retained for compatibility. Microsoft apps are included without this option. |
| `-CompanyName 'Example'` | Add an organization name to the HTML header. If omitted, the report is unbranded. |

### Regenerate the HTML report only

```powershell
.\Inventario-EntraApps.ps1 -FromCsvFolder 'C:\Inventories\EntraApps\Run01'
```

This mode does not connect to Graph. It regenerates the HTML report from the CSVs in the same folder and cannot recover data missing from the original run. It reads CSVs generated in either language. Headers and fixed values follow the language you choose now; review reasons and other composed text stay in the language of the original run. For older exports without a coverage CSV, the report indicates that coverage information is unavailable.

## Output files and interpretation

The tables below use the Portuguese names. In English, the values and columns are translated and the files are named as follows:

| Portuguese | English |
|---|---|
| `Inventario-Apps.html` / `.csv` | `Inventory-Apps.html` / `.csv` |
| `Inventario-Permissoes.csv` | `Inventory-Permissions.csv` |
| `Inventario-Credenciais.csv` | `Inventory-Credentials.csv` |
| `Inventario-Atribuicoes.csv` | `Inventory-Assignments.csv` |
| `Inventario-Cobertura.csv` | `Inventory-Coverage.csv` |
| `NivelRisco`: `Critico`, `Alto`, `Medio`, `Baixo`, `Indeterminada` | `ReviewPriority`: `Critical`, `High`, `Medium`, `Low`, `Undetermined` |
| `MotivosRisco` | `RiskReasons` |

| File | Use |
|---|---|
| `Inventario-Apps.html` | Interactive overview with filters, per-object details, triage views, and the **Cobertura** (Coverage) tab. |
| `Inventario-Apps.csv` | App registrations and enterprise applications, with owners, credentials, permissions, activity, and inventory status. The `NivelRisco` (review priority) and `UltimoLogin` (last observed app-only client activity) columns retain their original names for compatibility. |
| `Inventario-Permissoes.csv` | Requested and granted permissions, target API, permission type, and consent scope when available. |
| `Inventario-Credenciais.csv` | Metadata for secrets, certificates, and federated credentials on app registrations. Secret values and private keys are not exported, but the output can contain secret hints and trust relationship details. |
| `Inventario-Atribuicoes.csv` | Owners, user, group, and app assignments, user-specific consent grants, and directory role assignments. Group assignments are not expanded into a list of effective members. |
| `Inventario-Cobertura.csv` | Status by source or object: `Coletado` (collected), `Sem resultados` (no results), `Parcial` (partial), `Falhou` (failed), or `Nao solicitado` (not requested), with details where available. Check this file before interpreting a blank field as an absence of access. |

### Review priority

Each row gets the highest level matched by any signal. `MotivosRisco` lists the reasons.

| `NivelRisco` | Main signals |
|---|---|
| `Critico` (critical) | An enabled identity has an unexpired client secret **and** a granted high-privilege application permission or a Microsoft Entra directory role. |
| `Alto` (high) | A granted high-privilege application permission or tenant-wide delegated scope, a directory role, or an unexpired secret on the enterprise application of a Microsoft or third-party app. |
| `Medio` (medium) | Secret on an app with application permissions, expiring credential, secret lifetime over two years, app registration without an owner, high-privilege permission requested but not granted, user-limited sensitive consent, unverified third-party publisher with permissions, redirect URI without HTTPS, or SSO without required assignment. |
| `Indeterminada` (undetermined) | No signal found, but collection was incomplete. |
| `Baixo` (low) | No signal found. This does not mean the app is safe. |

Secrets and granted permissions are correlated by `AppId`: a secret on the app registration counts for the access granted to the local enterprise application, and both rows are flagged. An enterprise application without its own credentials shows `Ver App Registration` (see app registration) when the registration has them. SAML signing certificate passwords are not treated as client secrets. Certificates and federated credentials do not raise a row to `Critico`.

### Recommended triage

1. **Check coverage.** Filter for failed or partial collection and verify that the tenant and data sources match your intended scope.
2. **Prioritize granted access.** Start with `Critico` rows. Review sensitive application permissions and directory roles on `EnterpriseApp` records. Confirm the target API, the exact permission, why it is needed, and who is responsible for it.
3. **Review credentials and trust relationships.** Check credentials approaching expiry, apps that use secrets and have broad permissions, and federated credentials where responsibility for the issuer or subject has changed. Confirm which integration relies on each credential.
4. **Distinguish a missing owner from a failed lookup.** A successful query that returns no owners warrants review; an API error must be investigated before drawing conclusions about ownership.
5. **Verify before making changes.** Cross-check findings with the portal, the team responsible for the application, and any available telemetry. Schedule the change and run the inventory again to verify the result.

**Review priority is not a Microsoft Entra risk level.** It is a heuristic based on known Microsoft API permissions and configuration signals. It does not cover every API or prove exposure or compromise. For managed identities, supplement the report with Azure resource inventory, role assignments, and scopes. For activity investigations, use the logs available in your environment and account for their retention period.

## Protecting inventory data

Publish or share **the code**, not real tenant reports. HTML and CSV files can expose tenants, users, objects, third-party applications, permissions, URLs, federation issuers, trusted subjects, and credential metadata. Follow your organization's access controls and retention policies. Use only synthetic data in public examples and review staged files before committing.

## References

- [Microsoft Entra: application and service principal objects](https://learn.microsoft.com/en-us/entra/identity-platform/app-objects-and-service-principals)
- [Microsoft Graph: list federated identity credentials for an application](https://learn.microsoft.com/en-us/graph/api/federatedidentitycredential-list?view=graph-rest-1.0)
- [Microsoft Graph: service principal sign-in activity report (beta)](https://learn.microsoft.com/en-us/graph/api/reportroot-list-serviceprincipalsigninactivities?view=graph-rest-beta)
- [Microsoft Entra: analyze activity logs with Microsoft Graph](https://learn.microsoft.com/en-us/entra/identity/monitoring-health/howto-analyze-activity-logs-with-microsoft-graph)
- [Microsoft Entra Workload ID: editions and licensing](https://learn.microsoft.com/en-us/entra/workload-id/workload-identities-faqs)
- [Microsoft Entra: securing managed identities](https://learn.microsoft.com/en-us/entra/architecture/service-accounts-managed-identities)
