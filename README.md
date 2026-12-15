# Consentra: app consent and permission review for Microsoft Entra ID

Consentra lists every app in your tenant with what it may do and whether it is still used: delegated permissions (admin and user consent), application permissions, directory roles, owners, credentials and last sign-in. The result is a single HTML report you can filter, export and print.

The same tool runs in the browser on [whennotif.io/tools/consentra](https://whennotif.io/tools/consentra). This script produces the identical report from PowerShell, for example for scheduled reviews or tenants where you prefer not to use a browser sign-in.

![Overview](./demo_02.png)

![App details](./demo_01.png)

*Screenshots from synthetic demo data.*

## What the report shows

- **Type and owner** of every service principal, the way the Entra portal defines them: enterprise application, Microsoft application, managed identity, agent identity, agent blueprint, app registration without service principal. The owner (Microsoft, this tenant, another organization with or without a verified publisher, personal Microsoft account) is decided by the owner tenant ID only, never by names.
- **Risk** per permission from a curated catalog: Tier 0 (path to Global Administrator), Critical, Elevated, Low. Covers delegated and application permissions and directory roles, with the reasons for each rating.
- **Usage** from the last sign-in activity (active, idle, stale, no sign-in) and a **cleanup candidates** list with a safe disable-then-delete procedure.
- **Hygiene**: owners, user and group assignments, secrets and certificates (expired, long-lived, added to a third-party app), agents without owner.
- **Tenant consent settings**: user consent policy, admin consent workflow, permission classifications.
- **Data coverage**: if a data source could not be read (missing role or permission), the report says so instead of showing zero.
- Copy-ready PowerShell commands to remove a single scope, a whole grant, an application permission, or to disable and delete an app. CSV export per app and per permission. Light theme and print / PDF view.

## Requirements

| Requirement | Notes |
| --- | --- |
| PowerShell 7.2 or later | Windows PowerShell 5.1 is not supported. |
| Microsoft Graph PowerShell | `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser` |
| Permissions (delegated, read-only) | `Directory.Read.All`, `Application.Read.All`. With `-Extended` also `AuditLog.Read.All` and `Policy.Read.All`. An administrator may have to consent. |
| Entra role for `-Extended` | Sign-in activity needs Reports Reader, Security Reader or Security Administrator. |

The script only reads. It never changes anything in the tenant; the commands in the report are for you to review and run yourself.

## Usage

```powershell
# Permissions, owners, classification
./consentra.ps1

# Recommended: adds app usage (last sign-in) and the tenant consent settings
./consentra.ps1 -Extended

# Another tenant, output folder, and the raw data as JSON (for SIEM or later re-rendering)
./consentra.ps1 -Extended -TenantId contoso.onmicrosoft.com -OutputPath ./reports -RawJson

# Use an existing Connect-MgGraph session
./consentra.ps1 -Extended -UseExistingConnection
```

Output: `Consentra_<domain>_<yyyy-mm-dd>.html` (and `..._raw.json` with `-RawJson`). Open the HTML file in any current browser. It works offline and loads nothing from the internet.

The report contains user names and tenant configuration. Treat it as confidential.

## How it works

`consentra.ps1` only collects data from Microsoft Graph (paging, `$batch`, retry on throttling) and writes it into `report-template.html`. All classification, risk rating and display happens inside the report, which is built from the same code as the web version. Both always produce the same result.

The report runs under a Content Security Policy that allows only its own script; app names and notes from other tenants are always shown as text.

If `report-template.html` is missing next to the script, it is downloaded from `https://whennotif.io/tools/consentra/report-template.html` (`-TemplatePath` and `-TemplateUrl` change this).

## Tests

```powershell
./tests/Test-Consentra.ps1
```

Runs the script against a fake Microsoft Graph built from `tests/fixture-raw.json` (synthetic data, including names with HTML and script payloads) and checks paging, throttling, missing permissions and the generated report.

## Version 1

Version 1 (heuristic classification, its own HTML report) is available in the Git history, tag `v1`.
