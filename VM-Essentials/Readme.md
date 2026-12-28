# HPE Morpheus VM Essentials As-Built Report

A **read-only PowerShell reporting script** for documenting HPE Morpheus VM Essentials (VME) environments. It connects to the VM Essentials Manager (Morpheus) REST API and generates structured **HTML, Word, and/or text** As-Built reports with the [PScribo](https://github.com/iainbrighton/PScribo) PowerShell module.

- **Script:** `VMEssentialsAsBuiltReport.ps1`
- **Script version:** `1.0.1`
- **Declared PowerShell compatibility:** Windows PowerShell 5.1 and PowerShell 7.x
- **Connection:** HTTPS to VM Essentials Manager, default TCP port `443`

> Compatibility and functionality are based on the script's implementation and header. Validate against your installed VME Manager version and API permissions before relying on production reports.

## What the report includes

| Area | Information collected |
| --- | --- |
| Manager appliance | Version, service health, CPU, memory, database, search, queues, settings |
| Licensing | Product tier, term, limits, usage, expiration |
| Clouds and groups | Status, inventory, sync, grouping |
| Clusters and hosts | Membership, configuration, hardware, resource use, agent status, affinity groups |
| Storage and networking | Datastores, storage servers, networks, IP pools, domains |
| Virtual machines | Inventory, CPU, memory, disks, NICs, snapshots, instance details |
| Backups | Settings, jobs, protected workloads, recent results, VMs without configured backup |
| Security and governance | Users, roles, user groups, policies |
| Library and alarms | Virtual images, service plans, open alarms |

The optional health analysis adds a **Health Check Summary** with critical, warning, and informational findings and recommendations.

## Prerequisites

1. Windows PowerShell **5.1** or PowerShell **7.x**
2. HTTPS connectivity to the **VME Manager** on TCP **443** (or your configured port)
3. A VME account with read access across the clouds and groups to document, or an existing API access token
4. The **PScribo** module. The script attempts to install it for the current user if missing; this requires access to a suitable PowerShell module repository

Use a dedicated least-privileged account where possible. Inaccessible API endpoints may be omitted from the report; run with `-Verbose` to see failures.

## Quick start

Download `VMEssentialsAsBuiltReport.ps1` and open PowerShell in the directory containing it.

### Interactive credentials

```powershell
.\VMEssentialsAsBuiltReport.ps1 -Target vme01.example.local `
    -Credential (Get-Credential) `
    -EnableHealthCheck
```

For a sub-tenant account, the script accepts a username such as `subdomain\username`.

### Existing API token

Create or obtain an API access token in **User Settings > API Access**, then run:

```powershell
$token = Read-Host 'VME API access token'
.\VMEssentialsAsBuiltReport.ps1 -Target vme01.example.local `
    -ApiToken $token `
    -Format Html,Word `
    -EnableHealthCheck `
    -Timestamp
```

Do not put real credentials or tokens into shared scripts, GitHub commits, or screenshots. `-ApiToken` and `-Password` accept plain-text strings; take care with console history and automation logs.

### Select formats and output directory

```powershell
.\VMEssentialsAsBuiltReport.ps1 -Target vme01.example.local `
    -Credential (Get-Credential) `
    -Format Html,Word,Text `
    -OutputFolderPath 'C:\Reports\VME' `
    -CompanyName 'Example Organization' `
    -EnableHealthCheck -ExportJson -Timestamp
```

By default, the script generates **HTML and Word** files in `C:\temp` on Windows, or `~/AsBuiltReport` on Linux/macOS. `-ExportJson` additionally saves collected API data to JSON.

## Key parameters

| Parameter | Purpose |
| --- | --- |
| `-Target` | Manager hostname or IP address, without `https://` |
| `-Port` | HTTPS port, default `443` |
| `-Credential` | `PSCredential` for interactive authentication |
| `-Username`, `-Password` | Alternative username/password authentication |
| `-ApiToken` | Existing API access token instead of username/password |
| `-Format` | `Html`, `Word`, `Text`; defaults to `Html,Word` |
| `-OutputFolderPath` | Destination for generated files |
| `-CompanyName` | Optional organization name on cover page |
| `-EnableHealthCheck` | Run health analysis and include findings |
| `-GenerateConfig` | Write a default JSON report configuration and exit |
| `-ReportConfigFilePath` | Use or generate a JSON configuration file |
| `-ExportJson` | Save raw collected data as JSON |
| `-Timestamp` | Append date and time to report filenames |
| `-StrictCertificateCheck` | Enforce HTTPS certificate validation |
| `-PageSize` | `Letter` (default) or `A4` |
| `-ApiTimeoutSec` | REST request timeout, default `120` seconds |

## Customize the report

Generate the default configuration file:

```powershell
.\VMEssentialsAsBuiltReport.ps1 -GenerateConfig `
    -ReportConfigFilePath 'C:\temp\VME-AsBuilt.json'
```

Edit the JSON file, then run the report with it:

```powershell
.\VMEssentialsAsBuiltReport.ps1 -Target vme01.example.local `
    -Credential (Get-Credential) `
    -ReportConfigFilePath 'C:\temp\VME-AsBuilt.json' `
    -EnableHealthCheck
```

Configuration supports:

- **InfoLevel `0`–`5`** per section: disabled, summary, advanced summary, detailed, advanced detailed, comprehensive
- Cluster name filters (`Options.Clusters`)
- VM snapshot inclusion, license key display, backup result lookback, and alarm count
- Individual health-check categories and thresholds

Default thresholds in version `1.0.1`:

| Check | Default |
| --- | --- |
| Storage warning / critical | `75%` / `90%` |
| Memory warning | `90%` |
| CPU warning | `85%` |
| Snapshot age | `7 days` |
| License expiry warning | `60 days` |
| License usage warning | `90%` |
| Cloud sync age | `24 hours` |
| Backup result lookback | `7 days` |
| Maximum alarms | `100` |

## Security and operational considerations

- The reporting workflow performs **GET requests** for inventory and an OAuth token **POST** when authenticating with username/password; it does not intentionally change VME configuration
- **TLS certificate validation is disabled by default.** For production, use a trusted certificate on the manager and run with `-StrictCertificateCheck`
- A read-only VME role is recommended even though the OAuth password grant requests a `write` scope; effective permissions still depend on the account
- Generated reports and JSON exports may include sensitive infrastructure inventory, internal IPs, account details, and configuration. Review before distributing
- The script excludes certain secret-like properties from some detailed report tables, but **raw JSON exports are not sanitized**
- Missing data may indicate unavailable API endpoints or insufficient privileges, not necessarily that a feature is unconfigured

## Troubleshooting

| Symptom | Suggested action |
| --- | --- |
| Authentication fails | Confirm manager hostname, account, tenant-qualified username, and API token validity |
| Report omits sections | Rerun with `-Verbose` and inspect failed API requests and role scope |
| TLS validation fails | Install/trust the manager's certificate and use `-StrictCertificateCheck` |
| PScribo cannot install | Install manually with `Install-Module PScribo -Scope CurrentUser` using an approved repository |
| Report section errors | Review the PowerShell warnings; the script attempts to continue other sections |

## Disclaimer

Provided as-is for infrastructure documentation and assessment. Test in a nonproduction environment and review health findings before making administrative changes. No warranty or support commitment is implied.
