# Infrastructure As-Built Reports

A collection of PowerShell scripts for generating **read-only As-Built documentation** of virtualization infrastructure. These reports capture configuration, inventory, and optional health findings to support handover, assessment, and ongoing operations.

## Available reports

| Platform | Script | Version | What it covers |
| --- | --- | --- | --- |
| **Proxmox VE** | [`ProxmoxAsBuiltReport.ps1`](Proxmox/ProxmoxAsBuiltReport.ps1) | 1.0.3 | Clusters, nodes, storage, Ceph, HA, backups, networking, access controls, VMs, and LXC containers |
| **HPE Morpheus VM Essentials** | [`VMEssentialsAsBuiltReport.ps1`](VMEssentials/VMEssentialsAsBuiltReport.ps1) | 1.0.1 | Manager health, licensing, clouds, clusters, hosts, datastores, networking, VMs, backups, policies, and alarms |

Both scripts support optional **health checks**, configurable reporting detail, and **HTML, Word, or text** output through the PScribo PowerShell module.

> **Repository layout:** The links above assume the scripts have been moved into `Proxmox/` and `VMEssentials/` folders. If they remain in the repository root, update the links to point to the root-level filenames.

## Requirements

- Windows PowerShell **5.1** or PowerShell **7.x**
- [PScribo](https://github.com/iainbrighton/PScribo), automatically installed for the current user if missing (requires module repository access)
- Network access to the relevant management API
- A read-only account or API token with sufficient access to the environment being documented

| Platform | API endpoint | Default port |
| --- | --- | --- |
| Proxmox VE | Proxmox host or cluster node | HTTPS **8006** |
| HPE VM Essentials | VM Essentials Manager | HTTPS **443** |

## Quick start

Download the relevant `.ps1` script, open PowerShell in its directory, and run one of the following examples.

### Proxmox VE

```powershell
.\ProxmoxAsBuiltReport.ps1 -Target pve01.example.local `
    -Credential (Get-Credential) `
    -EnableHealthCheck
```

### HPE VM Essentials

```powershell
.\VMEssentialsAsBuiltReport.ps1 -Target vme01.example.local `
    -Credential (Get-Credential) `
    -EnableHealthCheck
```

Both scripts default to **HTML and Word** reports. On Windows, output defaults to `C:\temp`. Override it with `-OutputFolderPath`, or select formats with `-Format Html,Word,Text`.

## Common capabilities

- **Read-only inventory collection:** Queries management APIs without intentionally changing infrastructure configuration
- **Adjustable detail:** Section-specific InfoLevel settings from `0` (disabled) to `5` (comprehensive)
- **Health analysis:** Add `-EnableHealthCheck` for findings, severity, and recommendations
- **Configuration files:** Use `-GenerateConfig` to create an editable JSON configuration
- **Optional JSON export:** Add `-ExportJson` to save collected API data for offline analysis
- **Report naming:** Add `-CompanyName` and `-Timestamp` as needed

For platform-specific authentication, API privileges, health thresholds, and troubleshooting, see the README within each platform folder.

## Security and usage notes

- **Review generated reports before sharing.** They can include hostnames, IP addresses, user information, and infrastructure configuration
- Use least-privileged API accounts or tokens; don't commit passwords, tokens, or customer-specific secrets
- Both scripts disable TLS certificate verification by default; use trusted certificates and `-StrictCertificateCheck` when possible
- API permissions and product versions affect which sections can be collected; use `-Verbose` to investigate omissions
- Health findings are decision-support information, not automatic remediation

## Repository structure

```text
As-Built/
├── README.md
├── Proxmox/
│   ├── ProxmoxAsBuiltReport.ps1
│   └── README.md
└── VMEssentials/
    ├── VMEssentialsAsBuiltReport.ps1
    └── README.md
```

## Disclaimer

Scripts are provided as-is for documentation and assessment. Validate them in a test environment and review findings before taking administrative action. No warranty or support commitment is implied.
