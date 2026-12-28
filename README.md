# Proxmox VE As-Built Report

PowerShell-based, read-only infrastructure documentation for **Proxmox VE standalone hosts and clusters**. The script queries the Proxmox REST API and generates an As-Built report using [PScribo](https://github.com/iainbrighton/PScribo).

**Script:** `ProxmoxAsBuiltReport.ps1`  
**Script version:** 1.0.3  
**Declared compatibility:** Proxmox VE 7.x, 8.x, and 9.x; Windows PowerShell 5.1 and PowerShell 7.x

> Compatibility is stated in the script header; validate against your environment before production use.

## What it documents

- Cluster membership, quorum, Corosync links, and datacenter settings
- Node hardware, versions, networking, storage, services, certificates, and updates
- Storage definitions, utilization, ZFS, LVM, and Ceph configuration and health
- High availability, replication, scheduled backups, and backup coverage
- Resource pools, SDN, datacenter firewall, and access controls
- QEMU virtual machines and LXC containers, including disks, NICs, snapshots, and available guest data
- Optional health findings with severity and recommendations

## Prerequisites

- Network access to the Proxmox VE API over HTTPS (default **TCP 8006**)
- Windows PowerShell 5.1 or PowerShell 7.x
- **PScribo** PowerShell module (the script attempts to install it for the current user if missing; PowerShell Gallery access may be required)
- A Proxmox account or API token with read permissions. The `PVEAuditor` role at `/` is sufficient for most sections

Some API data requires additional permissions: pending updates may require `Sys.Modify` on `/nodes`; guest agent data requires `VM.Monitor` on PVE 8 or `VM.GuestAgent.Audit` on PVE 9. Inaccessible sections may be omitted; use `-Verbose` to investigate.

## Quick start

Download `ProxmoxAsBuiltReport.ps1`, open PowerShell in the download directory, and run:

```powershell
# Interactive credential prompt
.\ProxmoxAsBuiltReport.ps1 -Target pve01.example.local -Credential (Get-Credential) -EnableHealthCheck
```

For a two-factor-authentication-enabled account, use a Proxmox API token:

```powershell
$tokenSecret = Read-Host 'API token secret'
.\ProxmoxAsBuiltReport.ps1 -Target pve01.example.local `
    -ApiTokenId 'auditor@pve!asbuilt' `
    -ApiTokenSecret $tokenSecret `
    -Format Html,Word `
    -EnableHealthCheck `
    -Timestamp
```

**Security:** The `-ApiTokenSecret` and `-Password` parameters accept plain-text strings. Don't hardcode secrets, include them in shared scripts, or commit them to GitHub. Prefer a minimally privileged, dedicated API token. The script skips TLS certificate validation by default; use `-StrictCertificateCheck` with a trusted certificate to validate the server identity.

## Report formats and output

| Setting | Behavior |
| --- | --- |
| `-Format Html,Word,Text` | Select one or more output formats; default is `Html,Word` |
| `-OutputFolderPath` | Default `C:\temp` on Windows or `~/AsBuiltReport` on Linux/macOS |
| `-CompanyName` | Adds a company name to the report cover |
| `-Timestamp` | Adds a timestamp to output filenames |
| `-ExportJson` | Also writes collected API data to JSON |
| `-EnableHealthCheck` | Adds automated findings and highlighted report cells |
| `-Verbose` | Displays additional detail for failed or inaccessible API requests |

Example with an explicit output location:

```powershell
.\ProxmoxAsBuiltReport.ps1 -Target pve01.example.local `
    -Credential (Get-Credential) `
    -Format Html,Word,Text `
    -OutputFolderPath 'C:\Reports\Proxmox' `
    -CompanyName 'Example Organization' `
    -EnableHealthCheck -ExportJson -Timestamp
```

## Customize the report

Generate the default JSON configuration and edit it before running a report:

```powershell
.\ProxmoxAsBuiltReport.ps1 -GenerateConfig -ReportConfigFilePath 'C:\temp\Proxmox.json'

.\ProxmoxAsBuiltReport.ps1 -Target pve01.example.local `
    -Credential (Get-Credential) `
    -ReportConfigFilePath 'C:\temp\Proxmox.json' `
    -EnableHealthCheck
```

The JSON file controls per-section **InfoLevel** (`0` disabled through `5` comprehensive), node filters, report options, health-check categories, and thresholds. Default health thresholds include storage warnings at **75%**, critical storage at **90%**, memory warnings at **90%**, snapshot age over **7 days**, and certificate expiry within **30 days**.

## Permissions and operational notes

- Data collection uses HTTP GET requests against the Proxmox API; the script does not modify Proxmox configuration
- Report completeness depends on account permissions, API availability, and enabled features
- Health findings are informational and should be reviewed before making changes
- Generated reports and optional JSON exports can contain internal hostnames, IP addresses, user information, network settings, and infrastructure details. Store and share them securely
- The script may install PScribo locally if it is missing

## Troubleshooting

| Symptom | Next step |
| --- | --- |
| Authentication fails | Confirm username realm (`@pam` or `@pve`) and token permissions |
| Two-factor authentication prevents password login | Use `-ApiTokenId` and `-ApiTokenSecret` |
| Some report sections are empty | Rerun with `-Verbose` and review API permissions |
| HTTPS certificate error with strict checking | Install a trusted certificate on the Proxmox endpoint |
| PScribo installation fails | Run `Install-Module PScribo -Scope CurrentUser` with suitable repository access |

## Disclaimer

Provided as-is for infrastructure documentation and assessment. Test in a nonproduction environment and review generated findings before taking administrative action. No warranty or support commitment is implied.
