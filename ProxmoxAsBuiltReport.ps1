<#
.SYNOPSIS
    Generates an As-Built report for a Proxmox VE cluster or standalone host.

.DESCRIPTION
    Connects to the Proxmox VE REST API (default port 8006) and documents the configuration of:
      - Cluster (summary, corosync membership/links, datacenter options, metric servers, notifications)
      - Nodes (hardware, versions, subscription, time/DNS, network, disks, ZFS/LVM, services,
        certificates, pending updates, APT repositories, PCI devices)
      - Storage (configuration, per-node capacity)
      - Ceph (health, monitors, managers, OSDs, pools)
      - High Availability (status, resources, groups [PVE 8] / rules [PVE 9])
      - Replication, Backup jobs (and guests not covered by any job)
      - Resource Pools, SDN, Datacenter Firewall, Access Control (realms, users, tokens, groups, roles, ACLs)
      - Virtual Machines and LXC Containers (config, disks, NICs, snapshots, guest agent data)

    Modelled on AsBuiltReport.VMware.vSphere:
      - InfoLevel 0-5 per section (0 Disabled, 1 Summary, 2 Advanced Summary, 3 Detailed,
        4 Advanced Detailed, 5 Comprehensive)
      - Optional health checks (-EnableHealthCheck) that highlight table cells and produce a
        Health Check Summary with recommendations
      - HTML / Word / Text output through the PScribo module (the engine AsBuiltReport uses)
      - Optional JSON report configuration file (-GenerateConfig creates a default one)

    The script is read-only. A user/token with the PVEAuditor role on "/" is enough for most of the
    report. Sections the account cannot read are skipped (run with -Verbose to see which).
    Some data needs extra privileges: pending updates (Sys.Modify on /nodes) and guest agent data
    (VM.Monitor on PVE 8, VM.GuestAgent.Audit on PVE 9).

    Works with Windows PowerShell 5.1 and PowerShell 7.x. Proxmox VE 7.x, 8.x and 9.x.

.PARAMETER Target
    Proxmox VE host name or IP (any node of the cluster).

.PARAMETER Port
    API port. Default 8006.

.PARAMETER Username
    Proxmox user incl. realm, e.g. root@pam or auditor@pve. "@pam" is appended if no realm is given.

.PARAMETER Password
    Password for -Username (plain text, for menu/automation use). Prompted for if omitted.

.PARAMETER Credential
    PSCredential alternative to -Username/-Password.

.PARAMETER ApiTokenId
    API token ID in the form user@realm!tokenname (recommended when TFA is enabled).

.PARAMETER ApiTokenSecret
    API token secret (UUID).

.PARAMETER Format
    One or more of Html, Word, Text. Default Html, Word.

.PARAMETER OutputFolderPath
    Folder for the report. Default C:\temp (or ~/AsBuiltReport on Linux/macOS).

.PARAMETER ReportConfigFilePath
    Optional JSON configuration (InfoLevels, health checks, thresholds). Missing keys use defaults.

.PARAMETER GenerateConfig
    Writes the default JSON configuration to -ReportConfigFilePath (or the output folder) and exits.

.PARAMETER EnableHealthCheck
    Runs health checks, highlights findings in tables and adds a Health Check Summary section.

.PARAMETER CompanyName
    Optional company / customer name for the cover page.

.PARAMETER Timestamp
    Appends a timestamp to the report file name.

.PARAMETER ExportJson
    Also saves all raw collected API data as JSON next to the report (useful for offline analysis).

.PARAMETER StrictCertificateCheck
    Validate the Proxmox TLS certificate. By default it is NOT validated (PVE uses self-signed certs).

.EXAMPLE
    .\New-ProxmoxAsBuiltReport.ps1 -Target pve01.lab.local -Username root@pam -Password 'P@ss' -Format Html,Word -EnableHealthCheck

.EXAMPLE
    .\New-ProxmoxAsBuiltReport.ps1 -Target 10.0.0.11 -ApiTokenId 'auditor@pve!asbuilt' -ApiTokenSecret 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx' -EnableHealthCheck -CompanyName 'Contoso'

.EXAMPLE
    .\New-ProxmoxAsBuiltReport.ps1 -GenerateConfig -ReportConfigFilePath C:\temp\Proxmox.json
    .\New-ProxmoxAsBuiltReport.ps1 -Target pve01 -Credential (Get-Credential) -ReportConfigFilePath C:\temp\Proxmox.json

.NOTES
    Version : 1.0.3
    Requires: PScribo module (installed automatically for the current user if missing)
#>
[CmdletBinding(DefaultParameterSetName = 'Password')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Password', Position = 0)]
    [Parameter(Mandatory, ParameterSetName = 'Credential', Position = 0)]
    [Parameter(Mandatory, ParameterSetName = 'Token', Position = 0)]
    [string]$Target,

    [ValidateRange(1, 65535)]
    [int]$Port = 8006,

    [Parameter(ParameterSetName = 'Password')]
    [string]$Username,

    [Parameter(ParameterSetName = 'Password')]
    [string]$Password,

    [Parameter(Mandatory, ParameterSetName = 'Credential')]
    [System.Management.Automation.PSCredential]$Credential,

    [Parameter(Mandatory, ParameterSetName = 'Token')]
    [string]$ApiTokenId,

    [Parameter(Mandatory, ParameterSetName = 'Token')]
    [string]$ApiTokenSecret,

    [ValidateSet('Html', 'Word', 'Text')]
    [string[]]$Format = @('Html', 'Word'),

    [string]$OutputFolderPath,

    [string]$ReportConfigFilePath,

    [Parameter(Mandatory, ParameterSetName = 'GenerateConfig')]
    [switch]$GenerateConfig,

    [switch]$EnableHealthCheck,

    [string]$CompanyName,

    [ValidateSet('Letter', 'A4')]
    [string]$PageSize = 'Letter',

    [switch]$Timestamp,

    [switch]$ExportJson,

    [switch]$StrictCertificateCheck,

    [ValidateRange(5, 600)]
    [int]$ApiTimeoutSec = 60
)

Set-StrictMode -Off
$ErrorActionPreference = 'Stop'
$script:ParamSet = $PSCmdlet.ParameterSetName
$script:ScriptVersion = '1.0.3'

#region ---------------------------------------------------------------- Default configuration
$script:DefaultConfigJson = @'
{
    "Report": {
        "Name": "Proxmox VE As Built Report",
        "Version": "1.0",
        "Status": "Released",
        "ShowTableOfContents": true,
        "ShowHeaderFooter": true,
        "ShowTableCaptions": true
    },
    "Options": {
        "Nodes": ["*"],
        "ShowVMSnapshots": true,
        "CollectGuestAgentInfo": true,
        "ShowSubscriptionKeys": false,
        "ShowBuiltInRoles": false
    },
    "InfoLevel": {
        "Cluster": 3,
        "Node": 3,
        "Network": 3,
        "Storage": 3,
        "Ceph": 3,
        "HA": 3,
        "Replication": 3,
        "Backup": 3,
        "Pool": 2,
        "SDN": 2,
        "Firewall": 2,
        "Access": 2,
        "VM": 2,
        "Container": 2
    },
    "HealthCheck": {
        "Cluster": { "Quorum": true, "NodeStatus": true, "VersionConsistency": true, "CorosyncRedundancy": true },
        "Node": { "Subscription": true, "Repositories": true, "PendingUpdates": true, "Certificate": true, "Uptime": true,
                  "Services": true, "Resources": true, "DiskHealth": true, "ZFS": true, "LvmThin": true, "Replication": true },
        "Storage": { "Capacity": true, "Active": true },
        "Ceph": { "Health": true, "OSD": true, "PoolReplicas": true },
        "HA": { "Resources": true },
        "Backup": { "Jobs": true, "Coverage": true },
        "VM": { "PowerState": true, "GuestAgent": true, "Snapshots": true, "CdRom": true, "Lock": true,
                "UnusedDisks": true, "DiskBus": true, "NicModel": true, "StartOnBoot": true },
        "Container": { "PowerState": true, "Privileged": true, "Snapshots": true, "Lock": true, "StartOnBoot": true },
        "Access": { "TokenPrivilegeSeparation": true, "ExpiredUsers": true },
        "Firewall": { "Enabled": true }
    },
    "Thresholds": {
        "StorageWarningPercent": 75,
        "StorageCriticalPercent": 90,
        "MemoryWarningPercent": 90,
        "SnapshotAgeDays": 7,
        "CertificateExpiryDays": 30,
        "UptimeDays": 180,
        "DiskWearoutWarningPercent": 80,
        "LvmThinMetadataWarningPercent": 75
    }
}
'@
#endregion

#region ---------------------------------------------------------------- Generic helpers
function ConvertTo-PveHashtable {
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [string] -or $InputObject.GetType().IsValueType) { return $InputObject }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $h = @{}
        foreach ($k in $InputObject.Keys) { $h[$k] = ConvertTo-PveHashtable $InputObject[$k] }
        return $h
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $h = @{}
        foreach ($p in $InputObject.PSObject.Properties) { $h[$p.Name] = ConvertTo-PveHashtable $p.Value }
        return $h
    }
    if ($InputObject -is [System.Collections.IEnumerable]) {
        return , @($InputObject | ForEach-Object { ConvertTo-PveHashtable $_ })
    }
    return $InputObject
}

function Merge-PveConfig {
    param([hashtable]$Base, [hashtable]$Override)
    foreach ($k in @($Override.Keys)) {
        if ($Base.ContainsKey($k) -and $Base[$k] -is [hashtable] -and $Override[$k] -is [hashtable]) {
            $null = Merge-PveConfig -Base $Base[$k] -Override $Override[$k]
        }
        else { $Base[$k] = $Override[$k] }
    }
    return $Base
}

function Format-PveBytes {
    param($Bytes)
    if ($null -eq $Bytes -or "$Bytes" -eq '') { return '--' }
    $b = 0.0
    if (-not [double]::TryParse("$Bytes", [ref]$b)) { return "$Bytes" }
    if ($b -ge 1PB) { return '{0:N2} PiB' -f ($b / 1PB) }
    if ($b -ge 1TB) { return '{0:N2} TiB' -f ($b / 1TB) }
    if ($b -ge 1GB) { return '{0:N2} GiB' -f ($b / 1GB) }
    if ($b -ge 1MB) { return '{0:N2} MiB' -f ($b / 1MB) }
    if ($b -ge 1KB) { return '{0:N0} KiB' -f ($b / 1KB) }
    return '{0:N0} B' -f $b
}

function Get-PvePercent {
    param($Used, $Total)
    $u = 0.0; $t = 0.0
    if (-not [double]::TryParse("$Used", [ref]$u) -or -not [double]::TryParse("$Total", [ref]$t) -or $t -le 0) { return $null }
    return [math]::Round(100 * $u / $t, 1)
}

function Format-PvePercent {
    param($Value)
    if ($null -eq $Value) { return '--' }
    return [string]::Format([cultureinfo]::InvariantCulture, '{0:0.0}%', [double]$Value)
}

function Format-PveUptime {
    param($Seconds)
    $s = 0L
    if (-not [long]::TryParse("$Seconds", [ref]$s) -or $s -le 0) { return '--' }
    $ts = [TimeSpan]::FromSeconds($s)
    return ('{0}d {1}h {2}m' -f [math]::Floor($ts.TotalDays), $ts.Hours, $ts.Minutes)
}

function ConvertFrom-PveEpoch {
    param($Epoch, [switch]$AsDate)
    $e = 0L
    if (-not [long]::TryParse("$Epoch", [ref]$e) -or $e -le 0) { if ($AsDate) { return $null } else { return '--' } }
    $dt = [DateTimeOffset]::FromUnixTimeSeconds($e).LocalDateTime
    if ($AsDate) { return $dt }
    return $dt.ToString('yyyy-MM-dd HH:mm')
}

function Format-PveBool {
    param($Value, [bool]$Default = $false)
    if ($null -eq $Value -or "$Value" -eq '') { if ($Default) { return 'Yes' } else { return 'No' } }
    if ("$Value" -in @('1', 'True', 'true', 'yes', 'on')) { return 'Yes' }
    return 'No'
}

function Test-PveTrue {
    param($Value, [bool]$Default = $false)
    return ((Format-PveBool -Value $Value -Default $Default) -eq 'Yes')
}

function Format-PveValue {
    param($Value)
    if ($null -eq $Value) { return '--' }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        $items = @($Value | ForEach-Object { "$_" } | Where-Object { $_ -ne '' })
        if ($items.Count -eq 0) { return '--' }
        return ($items -join ', ')
    }
    if ("$Value" -eq '') { return '--' }
    return "$Value"
}

function ConvertFrom-PvePropertyString {
    # Parses Proxmox property strings like "local-lvm:vm-100-disk-0,cache=writeback,size=32G"
    param([string]$Value, [string]$DefaultKey = 'volume')
    $h = [ordered]@{}
    if ([string]::IsNullOrEmpty($Value)) { return $h }
    $parts = $Value -split ','
    for ($i = 0; $i -lt $parts.Count; $i++) {
        $p = $parts[$i]
        $idx = $p.IndexOf('=')
        if ($idx -lt 0) {
            if ($i -eq 0) { $h[$DefaultKey] = $p } else { $h[$p] = '1' }
        }
        else { $h[$p.Substring(0, $idx)] = $p.Substring($idx + 1) }
    }
    return $h
}

function Get-PveProp {
    # Safe property read (handles hyphenated names and missing properties)
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) { return $Object[$Name] }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function Test-PveNodeFilter {
    param([string]$Name)
    foreach ($f in @($script:Cfg.Options.Nodes)) { if ($Name -like $f) { return $true } }
    return $false
}

function Add-PveFinding {
    param(
        [ValidateSet('Critical', 'Warning', 'Info')][string]$Severity,
        [string]$Category, [string]$Object, [string]$Finding, [string]$Recommendation
    )
    $rank = @{ Critical = 0; Warning = 1; Info = 2 }[$Severity]
    $script:Findings.Add([pscustomobject]@{
            Severity = $Severity; Rank = $rank; Category = $Category; Object = $Object
            Finding = $Finding; Recommendation = $Recommendation
        })
}

function Write-PveLog {
    param([string]$Message)
    Write-Host ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message) -ForegroundColor Cyan
}
#endregion

#region ---------------------------------------------------------------- Proxmox API
function Initialize-PveTls {
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        if (-not $StrictCertificateCheck) {
            if (-not ('PveTrustAllCertsPolicy' -as [type])) {
                Add-Type -TypeDefinition @'
using System.Net;
using System.Security.Cryptography.X509Certificates;
public class PveTrustAllCertsPolicy : ICertificatePolicy {
    public bool CheckValidationResult(ServicePoint sp, X509Certificate cert, WebRequest req, int problem) { return true; }
}
'@
            }
            [Net.ServicePointManager]::CertificatePolicy = New-Object PveTrustAllCertsPolicy
        }
    }
}

function Get-PveRestParams {
    param([int]$TimeoutSec = $script:ApiTimeoutSec)
    $p = @{ TimeoutSec = $TimeoutSec; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        if (-not $StrictCertificateCheck) { $p.SkipCertificateCheck = $true }
    }
    else { $p.UseBasicParsing = $true }
    return $p
}

function Connect-PveApi {
    $script:PveBaseUri = "https://{0}:{1}/api2/json" -f $Target, $Port
    $script:PveHeaders = @{}
    $script:PveSession = $null

    if ($script:ParamSet -eq 'Token') {
        $script:PveHeaders['Authorization'] = "PVEAPIToken=$ApiTokenId=$ApiTokenSecret"
        $script:PveAuthUser = ($ApiTokenId -split '!')[0]
    }
    else {
        if ($script:ParamSet -eq 'Credential') {
            $user = $Credential.UserName
            $pass = $Credential.GetNetworkCredential().Password
        }
        else {
            if (-not $Username) {
                $c = Get-Credential -Message "Proxmox VE credentials for $Target (e.g. root@pam)"
                $user = $c.UserName; $pass = $c.GetNetworkCredential().Password
            }
            else {
                $user = $Username
                if ($Password) { $pass = $Password }
                else {
                    $sec = Read-Host -Prompt "Password for $Username" -AsSecureString
                    $pass = (New-Object System.Management.Automation.PSCredential('x', $sec)).GetNetworkCredential().Password
                }
            }
        }
        if ($user -notmatch '@') { $user = "$user@pam" }
        $script:PveAuthUser = $user

        $rp = Get-PveRestParams
        try {
            $auth = Invoke-RestMethod @rp -Method Post -Uri "$script:PveBaseUri/access/ticket" -Body @{ username = $user; password = $pass }
        }
        catch { throw "Authentication to $Target failed: $($_.Exception.Message)" }
        if (Get-PveProp $auth.data 'NeedTFA') {
            throw "Account $user has two-factor authentication enabled. Use an API token (-ApiTokenId / -ApiTokenSecret) instead."
        }
        $ticket = $auth.data.ticket
        if (-not $ticket) { throw "Authentication to $Target failed: no ticket returned." }

        $script:PveSession = New-Object Microsoft.PowerShell.Commands.WebRequestSession
        $cookie = New-Object System.Net.Cookie('PVEAuthCookie', $ticket, '/', $Target)
        $script:PveSession.Cookies.Add($cookie)
    }

    $ver = Invoke-PveApi -Path '/version'
    if (-not $ver) { throw "Connected to $Target but could not read /version. Check credentials and permissions." }
    return $ver
}

function Invoke-PveApi {
    param([Parameter(Mandatory)][string]$Path, [int]$TimeoutSec = $script:ApiTimeoutSec)
    $p = Get-PveRestParams -TimeoutSec $TimeoutSec
    $p.Method = 'Get'
    $p.Uri = "$script:PveBaseUri$Path"
    if ($script:PveHeaders.Count -gt 0) { $p.Headers = $script:PveHeaders }
    if ($script:PveSession) { $p.WebSession = $script:PveSession }
    try {
        $r = Invoke-RestMethod @p
        if ($null -ne $r -and $null -ne $r.data) { return $r.data }
    }
    catch {
        Write-Verbose "API GET $Path failed: $($_.Exception.Message)"
    }
}
#endregion

#region ---------------------------------------------------------------- Data collection
function ConvertTo-PveGuest {
    param([string]$Type, [string]$Node, $Summary)
    $vmid = $Summary.vmid
    $base = "/nodes/$Node/$Type/$vmid"
    $cfg = Invoke-PveApi -Path "$base/config"

    $snaps = @()
    if ($script:Cfg.Options.ShowVMSnapshots -or $EnableHealthCheck) {
        $snaps = @(Invoke-PveApi -Path "$base/snapshot" | Where-Object { $_.name -ne 'current' } | ForEach-Object {
                [pscustomobject]@{
                    Name = $_.name; Parent = (Get-PveProp $_ 'parent'); Description = (Get-PveProp $_ 'description')
                    Created = (ConvertFrom-PveEpoch (Get-PveProp $_ 'snaptime') -AsDate)
                    VMState = (Format-PveBool (Get-PveProp $_ 'vmstate'))
                }
            })
    }

    $disks = New-Object System.Collections.Generic.List[object]
    $nics = New-Object System.Collections.Generic.List[object]
    $unused = New-Object System.Collections.Generic.List[string]
    $passthrough = New-Object System.Collections.Generic.List[object]
    $cfgKeys = @()
    if ($cfg) { $cfgKeys = @($cfg.PSObject.Properties.Name) }

    foreach ($k in $cfgKeys) {
        $v = "$($cfg.$k)"
        if ($Type -eq 'qemu' -and $k -match '^(ide|sata|scsi|virtio)\d+$|^efidisk0$|^tpmstate0$') {
            $d = ConvertFrom-PvePropertyString $v
            $vol = $d['volume']
            $disks.Add([pscustomobject]@{
                    Slot = $k; Bus = ($k -replace '\d+$', '')
                    IsCdRom = ($d['media'] -eq 'cdrom')
                    Volume = $vol; Storage = $(if ($vol -match ':') { ($vol -split ':')[0] } else { '--' })
                    Size = $d['size']; Cache = $d['cache']; Discard = $d['discard']; IOThread = $d['iothread']
                    SSD = $d['ssd']; Backup = $d['backup']; Replicate = $d['replicate']; Format = $d['format']
                })
        }
        elseif ($Type -eq 'lxc' -and $k -match '^rootfs$|^mp\d+$') {
            $d = ConvertFrom-PvePropertyString $v
            $vol = $d['volume']
            $disks.Add([pscustomobject]@{
                    Slot = $k; Volume = $vol; Storage = $(if ($vol -match ':') { ($vol -split ':')[0] } else { 'bind mount' })
                    MountPoint = $(if ($k -eq 'rootfs') { '/' } else { $d['mp'] })
                    Size = $d['size']; Backup = $d['backup']; ReadOnly = $d['ro']; ACL = $d['acl']; Replicate = $d['replicate']
                })
        }
        elseif ($k -match '^unused\d+$') { $unused.Add("$k = $v") }
        elseif ($k -match '^net\d+$') {
            $n = ConvertFrom-PvePropertyString $v -DefaultKey 'model'
            if ($Type -eq 'qemu') {
                $first = ($v -split ',')[0]
                $model = $n['model']; $mac = $n['macaddr']
                if ($first -match '^([^=]+)=([0-9A-Fa-f:]{17})$') { $model = $Matches[1]; $mac = $Matches[2] }
                $nics.Add([pscustomobject]@{
                        Slot = $k; Model = $model; MAC = $mac; Bridge = $n['bridge']; VLAN = $n['tag']; Trunks = $n['trunks']
                        Firewall = $n['firewall']; Rate = $n['rate']; LinkDown = $n['link_down']; MTU = $n['mtu']; Queues = $n['queues']
                    })
            }
            else {
                $nics.Add([pscustomobject]@{
                        Slot = $k; Name = $n['name']; MAC = $n['hwaddr']; Bridge = $n['bridge']; VLAN = $n['tag']
                        IP = $n['ip']; Gateway = $n['gw']; IP6 = $n['ip6']; Firewall = $n['firewall']; Rate = $n['rate']; MTU = $n['mtu']
                    })
            }
        }
        elseif ($k -match '^(hostpci|usb)\d+$|^dev\d+$') { $passthrough.Add([pscustomobject]@{ Device = $k; Value = $v }) }
    }

    $agentEnabled = $false
    $guestOS = $null
    $guestIPs = @()
    if ($Type -eq 'qemu' -and $cfg) {
        $ag = ConvertFrom-PvePropertyString "$(Get-PveProp $cfg 'agent')" -DefaultKey 'enabled'
        $agentEnabled = Test-PveTrue $ag['enabled']
    }

    if ($script:Cfg.Options.CollectGuestAgentInfo -and $Summary.status -eq 'running' -and $script:Cfg.InfoLevel[$(if ($Type -eq 'qemu') { 'VM' } else { 'Container' })] -ge 3) {
        if ($Type -eq 'qemu' -and $agentEnabled) {
            $os = Invoke-PveApi -Path "$base/agent/get-osinfo" -TimeoutSec 15
            if ($os -and $os.result) { $guestOS = (Get-PveProp $os.result 'pretty-name'); if (-not $guestOS) { $guestOS = Get-PveProp $os.result 'name' } }
            $net = Invoke-PveApi -Path "$base/agent/network-get-interfaces" -TimeoutSec 15
            if ($net -and $net.result) {
                foreach ($if in @($net.result)) {
                    if ($if.name -match '^(lo|Loopback)') { continue }
                    foreach ($ip in @(Get-PveProp $if 'ip-addresses')) {
                        $addr = Get-PveProp $ip 'ip-address'
                        if ($addr -and $addr -notmatch '^(127\.|::1$|fe80:|169\.254\.)') { $guestIPs += "$addr/$(Get-PveProp $ip 'prefix')" }
                    }
                }
            }
        }
        elseif ($Type -eq 'lxc') {
            foreach ($if in @(Invoke-PveApi -Path "$base/interfaces" -TimeoutSec 15)) {
                if ($if.name -eq 'lo') { continue }
                foreach ($a in @((Get-PveProp $if 'inet'), (Get-PveProp $if 'inet6'))) {
                    if ($a -and $a -notmatch '^(127\.|::1|fe80:)') { $guestIPs += $a }
                }
            }
        }
    }

    $sockets = [int]("0$(Get-PveProp $cfg 'sockets')"); if ($sockets -lt 1) { $sockets = 1 }
    $cores = [int]("0$(Get-PveProp $cfg 'cores')"); if ($cores -lt 1) { $cores = 1 }

    $haRes = $script:Pve.HA.Resources | Where-Object { $_.sid -eq $(if ($Type -eq 'qemu') { "vm:$vmid" } else { "ct:$vmid" }) } | Select-Object -First 1

    [pscustomobject]@{
        Type         = $Type
        Node         = $Node
        VMID         = [int]$vmid
        Name         = $(if ($Type -eq 'lxc' -and (Get-PveProp $cfg 'hostname')) { Get-PveProp $cfg 'hostname' } else { $Summary.name })
        Status       = $Summary.status
        Template     = (Test-PveTrue (Get-PveProp $Summary 'template'))
        Tags         = $(if (Get-PveProp $Summary 'tags') { ((Get-PveProp $Summary 'tags') -split '[;, ]' | Where-Object { $_ }) -join ', ' } else { $null })
        Lock         = $(if (Get-PveProp $Summary 'lock') { Get-PveProp $Summary 'lock' } else { Get-PveProp $cfg 'lock' })
        Uptime       = (Get-PveProp $Summary 'uptime')
        CPUs         = (Get-PveProp $Summary 'cpus')
        Sockets      = $sockets
        Cores        = $cores
        MaxMem       = (Get-PveProp $Summary 'maxmem')
        MaxDisk      = (Get-PveProp $Summary 'maxdisk')
        OnBoot       = (Test-PveTrue (Get-PveProp $cfg 'onboot'))
        AgentEnabled = $agentEnabled
        GuestOS      = $guestOS
        GuestIPs     = $guestIPs
        HAState      = $(if ($haRes) { $haRes.state } else { $null })
        Config       = $cfg
        Snapshots    = $snaps
        Disks        = $disks.ToArray()
        Nics         = $nics.ToArray()
        Unused       = $unused.ToArray()
        Passthrough  = $passthrough.ToArray()
    }
}

function Get-PveData {
    $d = [ordered]@{}
    $d.CollectedAt = Get-Date
    $d.Version = Invoke-PveApi '/version'

    Write-PveLog 'Collecting cluster information'
    $d.ClusterStatus = @(Invoke-PveApi '/cluster/status')
    $d.Cluster = $d.ClusterStatus | Where-Object { $_.type -eq 'cluster' } | Select-Object -First 1
    $d.Resources = @(Invoke-PveApi '/cluster/resources')
    $d.ClusterOptions = Invoke-PveApi '/cluster/options'
    $d.CorosyncNodes = @()
    $d.CorosyncTotem = $null
    if ($d.Cluster) {
        $d.CorosyncNodes = @(Invoke-PveApi '/cluster/config/nodes')
        $d.CorosyncTotem = Invoke-PveApi '/cluster/config/totem'
    }
    $d.MetricServers = @(Invoke-PveApi '/cluster/metrics/server')
    $d.NotificationEndpoints = @(Invoke-PveApi '/cluster/notifications/endpoints')
    $d.NotificationMatchers = @(Invoke-PveApi '/cluster/notifications/matchers')

    Write-PveLog 'Collecting storage, HA, backup and replication configuration'
    $d.Storage = @(Invoke-PveApi '/storage' | Sort-Object storage)
    $d.HA = [ordered]@{
        Status    = @(Invoke-PveApi '/cluster/ha/status/current')
        Resources = @(Invoke-PveApi '/cluster/ha/resources')
        Groups    = @(Invoke-PveApi '/cluster/ha/groups')
        Rules     = @(Invoke-PveApi '/cluster/ha/rules')
    }
    $d.BackupJobs = @(Invoke-PveApi '/cluster/backup')
    $d.NotBackedUp = @(Invoke-PveApi '/cluster/backup-info/not-backed-up')
    $d.Replication = @(Invoke-PveApi '/cluster/replication')

    Write-PveLog 'Collecting pools, SDN, firewall and access control'
    $d.Pools = @(Invoke-PveApi '/pools' | Sort-Object poolid | ForEach-Object {
            $pid_ = $_.poolid
            $detail = Invoke-PveApi "/pools/$([uri]::EscapeDataString($pid_))"
            if (-not $detail) { $detail = Invoke-PveApi "/pools?poolid=$([uri]::EscapeDataString($pid_))" | Select-Object -First 1 }
            [pscustomobject]@{ PoolId = $pid_; Comment = (Get-PveProp $_ 'comment'); Members = @(Get-PveProp $detail 'members') }
        })
    $d.SDN = [ordered]@{
        Zones   = @(Invoke-PveApi '/cluster/sdn/zones')
        VNets   = @(Invoke-PveApi '/cluster/sdn/vnets')
        Subnets = @()
    }
    foreach ($vn in $d.SDN.VNets) {
        $d.SDN.Subnets += @(Invoke-PveApi "/cluster/sdn/vnets/$($vn.vnet)/subnets" | ForEach-Object { $_ | Add-Member -NotePropertyName vnet -NotePropertyValue $vn.vnet -Force -PassThru })
    }
    $d.Firewall = [ordered]@{
        Options = Invoke-PveApi '/cluster/firewall/options'
        Rules   = @(Invoke-PveApi '/cluster/firewall/rules')
        Groups  = @(Invoke-PveApi '/cluster/firewall/groups')
        Aliases = @(Invoke-PveApi '/cluster/firewall/aliases')
        IPSets  = @(Invoke-PveApi '/cluster/firewall/ipset')
        GroupRules = @{}
    }
    foreach ($g in $d.Firewall.Groups) { $d.Firewall.GroupRules[$g.group] = @(Invoke-PveApi "/cluster/firewall/groups/$($g.group)") }
    $d.Access = [ordered]@{
        Domains = @(Invoke-PveApi '/access/domains')
        Users   = @(Invoke-PveApi '/access/users?full=1' | Sort-Object userid)
        Groups  = @(Invoke-PveApi '/access/groups' | Sort-Object groupid)
        Roles   = @(Invoke-PveApi '/access/roles' | Sort-Object roleid)
        ACL     = @(Invoke-PveApi '/access/acl' | Sort-Object path, ugid)
    }

    # Ceph (only if present)
    $d.Ceph = $null
    $cephStatus = Invoke-PveApi '/cluster/ceph/status'
    if ($cephStatus -and (Get-PveProp $cephStatus 'health')) { $d.Ceph = [ordered]@{ Status = $cephStatus } }

    # Nodes
    $allNodes = @(Invoke-PveApi '/nodes' | Sort-Object node)
    $nodes = New-Object System.Collections.Generic.List[object]
    $vms = New-Object System.Collections.Generic.List[object]
    $cts = New-Object System.Collections.Generic.List[object]
    $script:Pve = $d   # HA resources needed while normalising guests

    foreach ($n in $allNodes) {
        if (-not (Test-PveNodeFilter $n.node)) { Write-Verbose "Node $($n.node) excluded by filter"; continue }
        $name = $n.node
        $online = ($n.status -eq 'online')
        Write-PveLog "Collecting node $name ($($n.status))"
        $node = [ordered]@{ Name = $name; Online = $online; Summary = $n }
        if ($online) {
            $b = "/nodes/$name"
            $node.Status = Invoke-PveApi "$b/status"
            $node.Version = Invoke-PveApi "$b/version"
            $node.Subscription = Invoke-PveApi "$b/subscription"
            $node.Network = @(Invoke-PveApi "$b/network")
            $node.DNS = Invoke-PveApi "$b/dns"
            $node.Time = Invoke-PveApi "$b/time"
            $node.Services = @(Invoke-PveApi "$b/services")
            $node.Certificates = @(Invoke-PveApi "$b/certificates/info")
            $node.Disks = @(Invoke-PveApi "$b/disks/list")
            $node.ZFS = @(Invoke-PveApi "$b/disks/zfs")
            $node.LVM = Invoke-PveApi "$b/disks/lvm"
            $node.LVMThin = @(Invoke-PveApi "$b/disks/lvmthin")
            $node.StorageStatus = @(Invoke-PveApi "$b/storage")
            $node.Updates = $null
            $u = Invoke-PveApi "$b/apt/update"
            if ($null -ne $u) { $node.Updates = @($u) }
            $node.Repositories = Invoke-PveApi "$b/apt/repositories"
            $node.ReplicationStatus = @(Invoke-PveApi "$b/replication")
            $node.PCI = @()
            if ($script:Cfg.InfoLevel.Node -ge 5) { $node.PCI = @(Invoke-PveApi "$b/hardware/pci") }

            if ($d.Ceph -and -not $d.Ceph.Contains('OSD')) {
                $d.Ceph.OSD = Invoke-PveApi "$b/ceph/osd"
                $pools = Invoke-PveApi "$b/ceph/pool"
                if (-not $pools) { $pools = Invoke-PveApi "$b/ceph/pools" }
                $d.Ceph.Pools = @($pools)
                $d.Ceph.Monitors = @(Invoke-PveApi "$b/ceph/mon")
                $d.Ceph.Managers = @(Invoke-PveApi "$b/ceph/mgr")
                $d.Ceph.MDS = @(Invoke-PveApi "$b/ceph/mds")
                $d.Ceph.FS = @(Invoke-PveApi "$b/ceph/fs")
            }

            if ($script:Cfg.InfoLevel.VM -ge 1 -or $EnableHealthCheck) {
                $list = @(Invoke-PveApi "$b/qemu" | Sort-Object { [int]$_.vmid })
                $i = 0
                foreach ($vm in $list) {
                    $i++
                    Write-Progress -Activity "Collecting VMs on $name" -Status "$($vm.vmid) $($vm.name)" -PercentComplete (100 * $i / [math]::Max(1, $list.Count))
                    $vms.Add((ConvertTo-PveGuest -Type 'qemu' -Node $name -Summary $vm))
                }
                Write-Progress -Activity "Collecting VMs on $name" -Completed
            }
            if ($script:Cfg.InfoLevel.Container -ge 1 -or $EnableHealthCheck) {
                $list = @(Invoke-PveApi "$b/lxc" | Sort-Object { [int]$_.vmid })
                $i = 0
                foreach ($ct in $list) {
                    $i++
                    Write-Progress -Activity "Collecting containers on $name" -Status "$($ct.vmid) $($ct.name)" -PercentComplete (100 * $i / [math]::Max(1, $list.Count))
                    $cts.Add((ConvertTo-PveGuest -Type 'lxc' -Node $name -Summary $ct))
                }
                Write-Progress -Activity "Collecting containers on $name" -Completed
            }
        }
        $nodes.Add([pscustomobject]$node)
    }
    $d.Nodes = $nodes.ToArray()
    $d.VMs = @($vms.ToArray() | Sort-Object VMID)
    $d.Containers = @($cts.ToArray() | Sort-Object VMID)
    return [pscustomobject]$d
}
#endregion

#region ---------------------------------------------------------------- Health analysis
function Get-PveStorageUsageRows {
    # One row per storage per node; shared storage is listed once.
    $rows = New-Object System.Collections.Generic.List[object]
    $seenShared = @{}
    foreach ($n in ($script:Pve.Nodes | Where-Object Online)) {
        foreach ($s in ($n.StorageStatus | Sort-Object storage)) {
            $shared = Test-PveTrue (Get-PveProp $s 'shared')
            if ($shared) { if ($seenShared.ContainsKey($s.storage)) { continue }; $seenShared[$s.storage] = $true }
            $pct = Get-PvePercent (Get-PveProp $s 'used') (Get-PveProp $s 'total')
            $rows.Add([pscustomobject]@{
                    Storage = $s.storage; Node = $(if ($shared) { 'Shared' } else { $n.Name }); Type = $s.type
                    Enabled = (Format-PveBool (Get-PveProp $s 'enabled') -Default $true)
                    Active  = (Format-PveBool (Get-PveProp $s 'active'))
                    Total   = (Get-PveProp $s 'total'); Used = (Get-PveProp $s 'used'); Avail = (Get-PveProp $s 'avail')
                    Percent = $pct
                })
        }
    }
    return $rows.ToArray()
}

function Get-PveCephOsds {
    $out = New-Object System.Collections.Generic.List[object]
    $root = Get-PveProp $script:Pve.Ceph.OSD 'root'
    if (-not $root) { return @() }
    $walk = {
        param($item, $hostName)
        if ($item.type -eq 'host') { $hostName = $item.name }
        if ($item.type -eq 'osd') {
            $out.Add([pscustomobject]@{
                    OSD = $item.name; Host = $hostName; Status = (Get-PveProp $item 'status')
                    In = (Format-PveBool (Get-PveProp $item 'in')); Class = (Get-PveProp $item 'device_class')
                    Type = (Get-PveProp $item 'osdtype'); Size = (Get-PveProp $item 'total_space')
                    Used = (Get-PveProp $item 'percent_used'); Weight = (Get-PveProp $item 'crush_weight')
                    Version = (Get-PveProp $item 'version')
                })
        }
        foreach ($c in @(Get-PveProp $item 'children')) { if ($c) { & $walk $c $hostName } }
    }
    & $walk $root $null
    return $out.ToArray()
}

function Invoke-PveHealthAnalysis {
    $hc = $script:Cfg.HealthCheck
    $th = $script:Cfg.Thresholds
    $pve = $script:Pve
    $now = Get-Date
    $onlineNodes = @($pve.Nodes | Where-Object Online)

    # ---- Cluster
    if ($pve.Cluster) {
        if ($hc.Cluster.Quorum -and "$($pve.Cluster.quorate)" -ne '1') {
            Add-PveFinding Critical 'Cluster' $pve.Cluster.name 'Cluster is not quorate.' 'Restore corosync connectivity / bring nodes online; without quorum /etc/pve is read-only and HA is suspended.'
        }
        if ($hc.Cluster.CorosyncRedundancy -and $pve.CorosyncNodes.Count -gt 1) {
            $single = @($pve.CorosyncNodes | Where-Object { -not ($_.PSObject.Properties.Name -match '^ring[1-7]_addr$') })
            if ($single.Count -gt 0) {
                Add-PveFinding Info 'Cluster' $pve.Cluster.name "Corosync uses a single link on $($single.Count) node(s)." 'Configure a second corosync link (ideally on a separate network) for redundancy.'
            }
        }
    }
    if ($hc.Cluster.NodeStatus) {
        foreach ($n in ($pve.Nodes | Where-Object { -not $_.Online })) {
            Add-PveFinding Critical 'Node' $n.Name "Node is $($n.Summary.status)." 'Investigate why the node is not online.'
        }
    }
    if ($hc.Cluster.VersionConsistency) {
        $vers = @($onlineNodes | ForEach-Object { Get-PveProp $_.Version 'version' } | Where-Object { $_ } | Sort-Object -Unique)
        if ($vers.Count -gt 1) {
            Add-PveFinding Warning 'Cluster' 'All nodes' "Nodes run different Proxmox VE versions ($($vers -join ', '))." 'Update all nodes to the same version.'
        }
    }

    # ---- Nodes
    foreach ($n in $onlineNodes) {
        $st = $n.Status
        $subActive = ("$(Get-PveProp $n.Subscription 'status')" -eq 'active')
        if ($hc.Node.Subscription -and -not $subActive) {
            Add-PveFinding Warning 'Node' $n.Name "No active subscription (status: $(Format-PveValue (Get-PveProp $n.Subscription 'status')))." 'A subscription provides access to the stable Enterprise repository and support.'
        }
        if ($hc.Node.Repositories -and $n.Repositories) {
            $std = @(Get-PveProp $n.Repositories 'standard-repos')
            $ent = $std | Where-Object { $_.handle -eq 'enterprise' -and "$($_.status)" -eq '1' }
            if ($ent -and -not $subActive) {
                Add-PveFinding Warning 'Node' $n.Name 'Enterprise repository is enabled without an active subscription.' 'apt updates will fail; disable it or use the no-subscription repository.'
            }
            if (-not ($std | Where-Object { "$($_.status)" -eq '1' -and $_.handle -match '^(enterprise|no-subscription|test)$' })) {
                Add-PveFinding Warning 'Node' $n.Name 'No Proxmox VE package repository is enabled.' 'Enable the enterprise or no-subscription repository so updates can be installed.'
            }
        }
        if ($hc.Node.PendingUpdates -and $null -ne $n.Updates -and $n.Updates.Count -gt 0) {
            Add-PveFinding Warning 'Node' $n.Name "$($n.Updates.Count) package update(s) pending." 'Plan a maintenance window to apply updates (migrate guests, update, reboot if a new kernel is installed).'
        }
        if ($hc.Node.Certificate) {
            foreach ($c in $n.Certificates) {
                $exp = ConvertFrom-PveEpoch (Get-PveProp $c 'notafter') -AsDate
                if (-not $exp) { continue }
                $days = [math]::Floor(($exp - $now).TotalDays)
                if ($days -lt 0) { Add-PveFinding Critical 'Node' $n.Name "Certificate $($c.filename) expired on $($exp.ToString('yyyy-MM-dd'))." 'Renew the certificate (pvenode cert / ACME).' }
                elseif ($days -le $th.CertificateExpiryDays) { Add-PveFinding Warning 'Node' $n.Name "Certificate $($c.filename) expires in $days day(s)." 'Renew the certificate before it expires.' }
            }
        }
        if ($hc.Node.Uptime -and $st) {
            $days = [math]::Floor([double]("0$(Get-PveProp $st 'uptime')") / 86400)
            if ($days -gt $th.UptimeDays) { Add-PveFinding Warning 'Node' $n.Name "Uptime is $days days." 'Long uptime usually means kernel/security updates are not active; schedule a reboot.' }
        }
        if ($hc.Node.Services) {
            foreach ($s in $n.Services) {
                $svc = Get-PveProp $s 'service'; if (-not $svc) { $svc = $s.name }
                if (-not $pve.Cluster -and $svc -eq 'corosync') { continue }
                if ("$(Get-PveProp $s 'unit-state')" -eq 'enabled' -and "$($s.state)" -ne 'running') {
                    Add-PveFinding Warning 'Node' $n.Name "Service $svc is enabled but $($s.state)." "Check: systemctl status $svc"
                }
            }
        }
        if ($hc.Node.Resources -and $st) {
            $mp = Get-PvePercent $st.memory.used $st.memory.total
            if ($mp -ge $th.MemoryWarningPercent) { Add-PveFinding Warning 'Node' $n.Name "Memory usage is $mp%." 'Rebalance guests or add memory.' }
            $rp = Get-PvePercent $st.rootfs.used $st.rootfs.total
            if ($rp -ge $th.StorageCriticalPercent) { Add-PveFinding Critical 'Node' $n.Name "Root filesystem is $rp% used." 'Free space on the root filesystem (logs, ISO/backup files on local storage).' }
            elseif ($rp -ge $th.StorageWarningPercent) { Add-PveFinding Warning 'Node' $n.Name "Root filesystem is $rp% used." 'Free space on the root filesystem.' }
        }
        if ($hc.Node.DiskHealth) {
            foreach ($dk in $n.Disks) {
                $h = "$(Get-PveProp $dk 'health')"
                if ($h -and $h -notin @('PASSED', 'OK', 'UNKNOWN')) { Add-PveFinding Critical 'Node' $n.Name "Disk $($dk.devpath) ($($dk.model)) SMART health: $h." 'Replace the disk.' }
                $w = 0
                if ([int]::TryParse("$(Get-PveProp $dk 'wearout')", [ref]$w) -and (100 - $w) -ge $th.DiskWearoutWarningPercent) {
                    Add-PveFinding Warning 'Node' $n.Name "SSD $($dk.devpath) ($($dk.model)) wearout is $(100 - $w)%." 'Plan disk replacement.'
                }
            }
        }
        if ($hc.Node.ZFS) {
            foreach ($z in $n.ZFS) {
                if ("$($z.health)" -ne 'ONLINE') { Add-PveFinding Critical 'Node' $n.Name "ZFS pool $($z.name) health is $($z.health)." "Check: zpool status $($z.name)" }
                $zp = Get-PvePercent $z.alloc $z.size
                if ($zp -ge 80) { Add-PveFinding Warning 'Node' $n.Name "ZFS pool $($z.name) is $zp% allocated." 'Keep ZFS pools below 80% to avoid performance degradation.' }
            }
        }
        if ($hc.Node.LvmThin) {
            foreach ($t in $n.LVMThin) {
                $mp = Get-PvePercent (Get-PveProp $t 'metadata_used') (Get-PveProp $t 'metadata_size')
                if ($mp -ge $th.LvmThinMetadataWarningPercent) { Add-PveFinding Warning 'Node' $n.Name "LVM-thin pool $($t.vg)/$($t.lv) metadata is $mp% used." 'Extend the thin pool metadata (lvextend --poolmetadatasize) before it fills up.' }
            }
        }
        if ($hc.Node.Replication) {
            foreach ($r in $n.ReplicationStatus) {
                if ([int]("0$(Get-PveProp $r 'fail_count')") -gt 0) {
                    Add-PveFinding Critical 'Replication' $r.id "Replication job failed $($r.fail_count) time(s): $(Get-PveProp $r 'error')" 'Check replication target and storage.'
                }
            }
        }
    }

    # ---- Storage
    foreach ($r in (Get-PveStorageUsageRows)) {
        $obj = "$($r.Storage) ($($r.Node))"
        if ($hc.Storage.Active -and $r.Enabled -eq 'Yes' -and $r.Active -ne 'Yes') { Add-PveFinding Warning 'Storage' $obj 'Storage is enabled but not active.' 'Check connectivity/mount of the storage on this node, or restrict it to the nodes that can access it.' }
        if ($hc.Storage.Capacity -and $null -ne $r.Percent) {
            if ($r.Percent -ge $th.StorageCriticalPercent) { Add-PveFinding Critical 'Storage' $obj "Storage is $($r.Percent)% used." 'Free or add capacity.' }
            elseif ($r.Percent -ge $th.StorageWarningPercent) { Add-PveFinding Warning 'Storage' $obj "Storage is $($r.Percent)% used." 'Monitor growth and plan capacity.' }
        }
    }

    # ---- Ceph
    if ($pve.Ceph) {
        $health = Get-PveProp $pve.Ceph.Status 'health'
        $hs = "$(Get-PveProp $health 'status')"
        if ($hc.Ceph.Health -and $hs -and $hs -ne 'HEALTH_OK') {
            $sev = $(if ($hs -eq 'HEALTH_ERR') { 'Critical' } else { 'Warning' })
            $checks = Get-PveProp $health 'checks'
            $msgs = @()
            if ($checks) { foreach ($p in $checks.PSObject.Properties) { $msgs += "$($p.Name): $(Get-PveProp (Get-PveProp $p.Value 'summary') 'message')" } }
            Add-PveFinding $sev 'Ceph' 'Ceph cluster' "Ceph health is $hs. $($msgs -join '; ')" 'Resolve the reported Ceph health checks.'
        }
        if ($hc.Ceph.OSD) {
            foreach ($o in (Get-PveCephOsds)) {
                if ($o.Status -ne 'up') { Add-PveFinding Critical 'Ceph' "$($o.OSD) ($($o.Host))" 'OSD is down.' 'Check the OSD service and underlying disk.' }
                elseif ($o.In -ne 'Yes') { Add-PveFinding Warning 'Ceph' "$($o.OSD) ($($o.Host))" 'OSD is out.' 'Mark the OSD in once it is healthy, or replace it.' }
            }
        }
        if ($hc.Ceph.PoolReplicas) {
            foreach ($p in $pve.Ceph.Pools) {
                if ("$(Get-PveProp $p 'type')" -eq 'erasure') { continue }
                $size = [int]("0$($p.size)"); $min = [int]("0$($p.min_size)")
                if ($size -lt 3 -or $min -lt 2) { Add-PveFinding Warning 'Ceph' $p.pool_name "Pool size/min_size is $size/$min." 'Use size 3 / min_size 2 for replicated pools to avoid data loss.' }
            }
        }
    }

    # ---- HA
    if ($hc.HA.Resources) {
        foreach ($s in $pve.HA.Status) {
            if ("$(Get-PveProp $s 'status')" -match 'error|fence' -or "$(Get-PveProp $s 'state')" -match 'error|fence') {
                Add-PveFinding Critical 'HA' $s.id "HA status: $(Get-PveProp $s 'status')" 'Investigate the HA resource/node (ha-manager status).'
            }
        }
    }

    # ---- Backup
    if ($hc.Backup.Jobs) {
        if ($pve.BackupJobs.Count -eq 0) { Add-PveFinding Critical 'Backup' 'Datacenter' 'No scheduled backup jobs are configured.' 'Create backup jobs (ideally to Proxmox Backup Server) for all guests.' }
        foreach ($j in $pve.BackupJobs) {
            if (-not (Test-PveTrue (Get-PveProp $j 'enabled') -Default $true)) { Add-PveFinding Warning 'Backup' $j.id 'Backup job is disabled.' 'Enable or remove the job.' }
        }
    }
    if ($hc.Backup.Coverage) {
        $templates = @($pve.Resources | Where-Object { (Test-PveTrue (Get-PveProp $_ 'template')) } | ForEach-Object { "$($_.vmid)" })
        foreach ($g in $pve.NotBackedUp) {
            if ("$($g.vmid)" -in $templates) { continue }
            Add-PveFinding Warning 'Backup' "$($g.vmid) $(Get-PveProp $g 'name')" "Guest ($($g.type)) is not included in any backup job." 'Add the guest to a backup job.'
        }
    }

    # ---- Guests
    $hcv = $hc.VM; $hcc = $hc.Container
    foreach ($g in @($pve.VMs) + @($pve.Containers)) {
        if ($g.Template) { continue }
        $isVm = ($g.Type -eq 'qemu')
        $h = $(if ($isVm) { $hcv } else { $hcc })
        $cat = $(if ($isVm) { 'VM' } else { 'Container' })
        $obj = "$($g.VMID) $($g.Name)"
        if ($h.PowerState -and $g.Status -ne 'running') { Add-PveFinding Info $cat $obj "Guest is $($g.Status)." 'Confirm the guest is still required; remove or archive unused guests.' }
        if ($h.StartOnBoot -and $g.Status -eq 'running' -and -not $g.OnBoot) { Add-PveFinding Info $cat $obj 'Start at boot is disabled for a running guest.' 'Enable "Start at boot" if the guest must come up after a node reboot.' }
        if ($h.Lock -and $g.Lock) { Add-PveFinding Warning $cat $obj "Guest is locked ($($g.Lock))." "If no task is running, clear it with: $(if ($isVm) {'qm'} else {'pct'}) unlock $($g.VMID)" }
        if ($h.Snapshots) {
            foreach ($s in $g.Snapshots) {
                if ($s.Created -and ($now - $s.Created).TotalDays -gt $th.SnapshotAgeDays) {
                    Add-PveFinding Warning $cat $obj "Snapshot '$($s.Name)' is $([math]::Floor(($now - $s.Created).TotalDays)) days old." 'Snapshots are not backups; remove old snapshots.'
                }
            }
        }
        if ($isVm) {
            if ($hcv.GuestAgent -and -not $g.AgentEnabled) { Add-PveFinding Warning 'VM' $obj 'QEMU guest agent is not enabled.' 'Install qemu-guest-agent in the guest and enable it in VM Options (consistent backups, clean shutdown, IP reporting).' }
            if ($hcv.CdRom) {
                foreach ($dk in ($g.Disks | Where-Object { $_.IsCdRom -and $_.Volume -and $_.Volume -notin @('none', 'cdrom') })) {
                    Add-PveFinding Warning 'VM' $obj "ISO mounted on $($dk.Slot): $($dk.Volume)." 'Eject ISOs that are no longer needed (they can block migration and storage removal).'
                }
            }
            if ($hcv.UnusedDisks -and $g.Unused.Count -gt 0) { Add-PveFinding Warning 'VM' $obj "$($g.Unused.Count) unused disk(s) attached to config." 'Delete or re-attach unused disks to reclaim space.' }
            if ($hcv.DiskBus -and ($g.Disks | Where-Object { -not $_.IsCdRom -and $_.Bus -in @('ide', 'sata') })) { Add-PveFinding Info 'VM' $obj 'Disk(s) use IDE/SATA bus.' 'Use VirtIO SCSI (single) with IO thread for best performance.' }
            if ($hcv.NicModel -and ($g.Nics | Where-Object { $_.Model -and $_.Model -notin @('virtio') })) { Add-PveFinding Info 'VM' $obj "Emulated NIC model in use ($((($g.Nics | Where-Object { $_.Model -ne 'virtio' }).Model | Sort-Object -Unique) -join ', '))." 'Use VirtIO network adapters where the guest supports them.' }
        }
        else {
            if ($hcc.Privileged -and -not (Test-PveTrue (Get-PveProp $g.Config 'unprivileged'))) { Add-PveFinding Warning 'Container' $obj 'Container is privileged.' 'Use unprivileged containers unless privileged access is required.' }
        }
    }

    # ---- Access
    if ($hc.Access.TokenPrivilegeSeparation) {
        foreach ($u in $pve.Access.Users) {
            foreach ($t in @(Get-PveProp $u 'tokens')) {
                if ($t -and -not (Test-PveTrue (Get-PveProp $t 'privsep') -Default $true)) {
                    Add-PveFinding Warning 'Access' "$($u.userid)!$($t.tokenid)" 'API token has privilege separation disabled (inherits all user permissions).' 'Enable privilege separation and grant the token only the permissions it needs.'
                }
            }
        }
    }
    if ($hc.Access.ExpiredUsers) {
        foreach ($u in $pve.Access.Users) {
            $exp = ConvertFrom-PveEpoch (Get-PveProp $u 'expire') -AsDate
            if ($exp -and $exp -lt $now -and (Test-PveTrue (Get-PveProp $u 'enable') -Default $true)) {
                Add-PveFinding Info 'Access' $u.userid "User account expired on $($exp.ToString('yyyy-MM-dd'))." 'Remove or disable expired accounts.'
            }
        }
    }

    # ---- Firewall
    if ($hc.Firewall.Enabled -and $pve.Firewall.Options -and -not (Test-PveTrue (Get-PveProp $pve.Firewall.Options 'enable'))) {
        Add-PveFinding Info 'Firewall' 'Datacenter' 'Datacenter firewall is disabled.' 'Consider enabling the Proxmox firewall to restrict management access.'
    }
}
#endregion

#region ---------------------------------------------------------------- Report helpers
function Write-PveTable {
    param(
        [AllowNull()][AllowEmptyCollection()][object[]]$InputObject,
        [Parameter(Mandatory)][string]$Name,
        [switch]$List,
        [int[]]$ColumnWidths
    )
    $rows = @($InputObject | Where-Object { $null -ne $_ })
    if ($rows.Count -eq 0) { return }
    $p = @{ Name = $Name }
    if ($List) { $p.List = $true; if (-not $ColumnWidths) { $p.ColumnWidths = 40, 60 } }
    if ($ColumnWidths) { $p.ColumnWidths = $ColumnWidths }
    if ($script:Cfg.Report.ShowTableCaptions) { $p.Caption = "- $Name" }
    # Pass rows via -InputObject, NOT the pipeline: PScribo's Table binds pipeline objects'
    # properties to its own parameters by name (Key, Columns, Headers, Style, Width...).
    Table @p -InputObject $rows
}

function Set-PveStyle {
    # Marks rows/cells with a PScribo style. Does the same as PScribo's Set-Style (adds '__Style' /
    # '<Property>__Style' note properties) but without its [ref] pipeline binding, which throws
    # "Argument types do not match" on some PowerShell versions.
    param(
        [object[]]$Rows,
        [scriptblock]$Filter = { $true },
        [ValidateSet('Critical', 'Warning', 'Info', 'OK')][string]$Style,
        [string[]]$Property,
        [switch]$Force
    )
    if ((-not $EnableHealthCheck -and -not $Force) -or -not $Rows) { return }
    foreach ($row in $Rows) {
        if ($null -eq $row) { continue }
        # Evaluate the filter with $_ bound to the row
        $hit = [bool](@($row) | Where-Object $Filter)
        if (-not $hit) { continue }
        if ($Property) {
            foreach ($p in $Property) { Add-Member -InputObject $row -MemberType NoteProperty -Name ('{0}__Style' -f $p) -Value $Style -Force }
        }
        else { Add-Member -InputObject $row -MemberType NoteProperty -Name '__Style' -Value $Style -Force }
    }
}

function Get-PveKeyValueRows {
    # Turns an API object into Setting/Value rows (for "advanced" tables)
    param($Object, [string[]]$Exclude = @('digest'))
    if (-not $Object) { return @() }
    $Object.PSObject.Properties | Where-Object { $_.Name -notin $Exclude } | Sort-Object Name | ForEach-Object {
        [pscustomobject][ordered]@{ 'Setting' = $_.Name; 'Value' = (Format-PveValue $_.Value) }
    }
}
#endregion

#region ---------------------------------------------------------------- Report sections
function Write-PveHealthSummarySection {
    # Build all rows up-front (plain loops, no pipelines) and only then hand them to PScribo
    $crit = 0; $warn = 0; $info = 0
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($f in @($script:Findings | Sort-Object -Property Rank, Category, Object)) {
        switch ($f.Severity) { 'Critical' { $crit++ } 'Warning' { $warn++ } default { $info++ } }
        $row = New-Object -TypeName PSObject
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Severity' -Value ([string]$f.Severity)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Category' -Value ([string]$f.Category)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Object' -Value ([string]$f.Object)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Finding' -Value ([string]$f.Finding)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Recommendation' -Value ([string]$f.Recommendation)
        if ($EnableHealthCheck) { Add-Member -InputObject $row -MemberType NoteProperty -Name '__Style' -Value ([string]$f.Severity) }
        $rows.Add($row)
    }
    $counts = New-Object -TypeName PSObject
    Add-Member -InputObject $counts -MemberType NoteProperty -Name 'Critical' -Value ([string]$crit)
    Add-Member -InputObject $counts -MemberType NoteProperty -Name 'Warning' -Value ([string]$warn)
    Add-Member -InputObject $counts -MemberType NoteProperty -Name 'Info' -Value ([string]$info)
    Add-Member -InputObject $counts -MemberType NoteProperty -Name 'Total' -Value ([string]$rows.Count)
    $rowArray = $rows.ToArray()

    Section -Style Heading1 'Health Check Summary' {
        Paragraph 'The following findings were identified by the automated health checks. Thresholds and individual checks can be adjusted in the report configuration file.'
        BlankLine
        if ($rowArray.Count -eq 0) {
            Paragraph 'No health check findings were identified.'
        }
        else {
            Write-PveTable -InputObject @($counts) -Name 'Findings by Severity'
            BlankLine
            Write-PveTable -InputObject $rowArray -Name 'Health Check Findings' -ColumnWidths 10, 11, 17, 31, 31
        }
    }
}

function Invoke-PveReportSection {
    # Runs one report section; if it fails, the rest of the report is still generated and the
    # exact failing line is shown.
    param([string]$Name, [scriptblock]$Body)
    try { & $Body }
    catch {
        $err = $_
        $script:SectionErrors++
        $stack = (@($err.ScriptStackTrace -split "`n") | Select-Object -First 4) -join ' <- '
        $inner = '--'
        if ($err.Exception.InnerException) { $inner = $err.Exception.InnerException.Message }
        Write-Warning "Section '$Name' failed: $($err.Exception.Message)"
        Write-Warning "  at: $stack"
        Write-Warning "  inner: $inner"
        Paragraph "The '$Name' section could not be generated: $($err.Exception.Message)"
    }
}

function Write-PveClusterSection {
    $IL = $script:Cfg.InfoLevel.Cluster
    if ($IL -lt 1) { return }
    $pve = $script:Pve
    Section -Style Heading1 'Proxmox VE Cluster' {
        Paragraph "This section summarises the Proxmox VE $(if ($pve.Cluster) { "cluster $($pve.Cluster.name)" } else { 'standalone host' }) documented in this report."
        BlankLine
        $nodeRes = @($pve.Resources | Where-Object { $_.type -eq 'node' })
        $vmRes = @($pve.Resources | Where-Object { $_.type -eq 'qemu' -and -not (Test-PveTrue (Get-PveProp $_ 'template')) })
        $ctRes = @($pve.Resources | Where-Object { $_.type -eq 'lxc' -and -not (Test-PveTrue (Get-PveProp $_ 'template')) })
        $tplCount = @($pve.Resources | Where-Object { $_.type -in 'qemu', 'lxc' -and (Test-PveTrue (Get-PveProp $_ 'template')) }).Count
        $cpu = ($nodeRes | Measure-Object -Property maxcpu -Sum).Sum
        $mem = ($nodeRes | Measure-Object -Property maxmem -Sum).Sum

        $summary = [pscustomobject][ordered]@{
            'Cluster Name'            = $(if ($pve.Cluster) { $pve.Cluster.name } else { 'N/A (standalone)' })
            'Proxmox VE Version'      = "$($pve.Version.version) (release $($pve.Version.release))"
            'Quorate'                 = $(if ($pve.Cluster) { Format-PveBool $pve.Cluster.quorate } else { 'N/A' })
            'Nodes (online / total)'  = "$(@($nodeRes | Where-Object { $_.status -eq 'online' }).Count) / $($nodeRes.Count)"
            'Virtual Machines'        = "$($vmRes.Count) ($(@($vmRes | Where-Object status -eq 'running').Count) running)"
            'Containers'              = "$($ctRes.Count) ($(@($ctRes | Where-Object status -eq 'running').Count) running)"
            'Templates'               = $tplCount
            'Total Logical CPUs'      = $cpu
            'Total Memory'            = (Format-PveBytes $mem)
            'Storage Definitions'     = $pve.Storage.Count
            'Ceph'                    = $(if ($pve.Ceph) { 'Installed' } else { 'Not installed' })
            'Report Collected'        = $pve.CollectedAt.ToString('yyyy-MM-dd HH:mm')
        }
        Set-PveStyle -Rows $summary -Filter { $_.'Quorate' -eq 'No' } -Style Critical -Property 'Quorate'
        Write-PveTable -InputObject $summary -Name 'Cluster Summary' -List

        if ($IL -ge 2 -and $pve.Cluster) {
            Section -Style Heading2 'Cluster Membership' {
                $rows = @($pve.ClusterStatus | Where-Object { $_.type -eq 'node' } | Sort-Object name | ForEach-Object {
                        $cn = $_.name
                        $co = $pve.CorosyncNodes | Where-Object { $_.name -eq $cn } | Select-Object -First 1
                        $links = @()
                        if ($co) { foreach ($p in ($co.PSObject.Properties | Where-Object { $_.Name -match '^ring\d_addr$' } | Sort-Object Name)) { $links += "$($p.Name -replace '_addr','' -replace 'ring','link'): $($p.Value)" } }
                        [pscustomobject][ordered]@{
                            'Node' = $cn; 'Node ID' = $_.nodeid; 'IP Address' = (Get-PveProp $_ 'ip')
                            'Online' = (Format-PveBool $_.online); 'Votes' = (Format-PveValue (Get-PveProp $co 'quorum_votes'))
                            'Corosync Links' = (Format-PveValue $links)
                        }
                    })
                Set-PveStyle -Rows $rows -Filter { $_.Online -eq 'No' } -Style Critical -Property 'Online'
                Write-PveTable -InputObject $rows -Name 'Cluster Membership'
                if ($IL -ge 3 -and $pve.CorosyncTotem) {
                    BlankLine
                    $t = $pve.CorosyncTotem
                    $totem = [pscustomobject][ordered]@{
                        'Cluster Name' = (Format-PveValue (Get-PveProp $t 'cluster_name')); 'Config Version' = (Format-PveValue (Get-PveProp $t 'config_version'))
                        'IP Version' = (Format-PveValue (Get-PveProp $t 'ip_version')); 'Link Mode' = (Format-PveValue (Get-PveProp $t 'link_mode'))
                        'Secure Auth' = (Format-PveValue (Get-PveProp $t 'secauth')); 'Totem Version' = (Format-PveValue (Get-PveProp $t 'version'))
                        'Interfaces' = $(if (Get-PveProp $t 'interface') { (@((Get-PveProp $t 'interface').PSObject.Properties.Name) -join ', ') } else { '--' })
                    }
                    Write-PveTable -InputObject $totem -Name 'Corosync Totem' -List
                }
            }
        }

        if ($IL -ge 3 -and $pve.ClusterOptions) {
            Section -Style Heading2 'Datacenter Options' {
                $names = @{
                    keyboard = 'Keyboard Layout'; language = 'Language'; console = 'Default Console'; migration = 'Migration Settings'
                    ha = 'HA Settings'; crs = 'Cluster Resource Scheduling'; mac_prefix = 'MAC Address Prefix'; bwlimit = 'Bandwidth Limits'
                    max_workers = 'Maximal Workers/Bulk Action'; email_from = 'Email From Address'; http_proxy = 'HTTP Proxy'
                    'next-id' = 'Next Free VMID Range'; 'tag-style' = 'Tag Style'; 'registered-tags' = 'Registered Tags'
                    'user-tag-access' = 'User Tag Access'; fencing = 'Fencing Mode'; description = 'Notes'
                }
                $rows = @($pve.ClusterOptions.PSObject.Properties | Sort-Object Name | ForEach-Object {
                        $v = $_.Value
                        if ($v -is [System.Management.Automation.PSCustomObject]) { $v = (@($v.PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ', ') }
                        [pscustomobject][ordered]@{ 'Option' = $(if ($names[$_.Name]) { $names[$_.Name] } else { $_.Name }); 'Value' = (Format-PveValue $v) }
                    })
                Write-PveTable -InputObject $rows -Name 'Datacenter Options' -ColumnWidths 40, 60
            }
        }

        if ($IL -ge 4) {
            if ($pve.MetricServers.Count) {
                Section -Style Heading2 'Metric Servers' {
                    $rows = @($pve.MetricServers | ForEach-Object {
                            [pscustomobject][ordered]@{ 'Name' = $_.id; 'Type' = $_.type; 'Server' = $_.server; 'Port' = $_.port; 'Enabled' = $(if (Test-PveTrue (Get-PveProp $_ 'disable')) { 'No' } else { 'Yes' }) }
                        })
                    Write-PveTable -InputObject $rows -Name 'Metric Servers'
                }
            }
            if ($pve.NotificationEndpoints.Count -or $pve.NotificationMatchers.Count) {
                Section -Style Heading2 'Notifications' {
                    $rows = @($pve.NotificationEndpoints | ForEach-Object {
                            [pscustomobject][ordered]@{ 'Target' = $_.name; 'Type' = $_.type; 'Origin' = (Format-PveValue (Get-PveProp $_ 'origin')); 'Disabled' = (Format-PveBool (Get-PveProp $_ 'disable')); 'Comment' = (Format-PveValue (Get-PveProp $_ 'comment')) }
                        })
                    Write-PveTable -InputObject $rows -Name 'Notification Targets'
                    BlankLine
                    $rows = @($pve.NotificationMatchers | ForEach-Object {
                            [pscustomobject][ordered]@{ 'Matcher' = $_.name; 'Targets' = (Format-PveValue (Get-PveProp $_ 'target')); 'Match Severity' = (Format-PveValue (Get-PveProp $_ 'match-severity')); 'Mode' = (Format-PveValue (Get-PveProp $_ 'mode')); 'Disabled' = (Format-PveBool (Get-PveProp $_ 'disable')) }
                        })
                    Write-PveTable -InputObject $rows -Name 'Notification Matchers'
                }
            }
        }
    }
}

function Write-PveNodeSection {
    $IL = $script:Cfg.InfoLevel.Node
    $NIL = $script:Cfg.InfoLevel.Network
    if ($IL -lt 1 -and $NIL -lt 1) { return }
    $pve = $script:Pve
    $th = $script:Cfg.Thresholds
    Section -Style Heading1 'Nodes' {
        Paragraph 'This section documents the Proxmox VE nodes, their hardware, software and host-level configuration.'
        BlankLine
        if ($IL -ge 1) {
            $rows = @($pve.Nodes | ForEach-Object {
                    $s = $_.Status
                    $r = [ordered]@{
                        'Node'        = $_.Name
                        'Status'      = $_.Summary.status
                        'PVE Version' = (Format-PveValue (Get-PveProp $_.Version 'version'))
                        'CPU'         = $(if ($s) { "$($s.cpuinfo.sockets) S / $($s.cpuinfo.cores * $s.cpuinfo.sockets) C / $($s.cpuinfo.cpus) T" } else { "$($_.Summary.maxcpu) T" })
                        'Memory'      = (Format-PveBytes (Get-PveProp $_.Summary 'maxmem'))
                        'Mem Used'    = (Format-PvePercent (Get-PvePercent (Get-PveProp $_.Summary 'mem') (Get-PveProp $_.Summary 'maxmem')))
                        'Uptime'      = (Format-PveUptime (Get-PveProp $_.Summary 'uptime'))
                    }
                    if ($IL -ge 2) {
                        $r['Kernel'] = $(if ($s) { ($s.kversion -split ' ')[1] } else { '--' })
                        $r['Subscription'] = (Format-PveValue (Get-PveProp $_.Subscription 'status'))
                    }
                    [pscustomobject]$r
                })
            Set-PveStyle -Rows $rows -Filter { $_.Status -ne 'online' } -Style Critical -Property 'Status'
            Set-PveStyle -Rows $rows -Filter { $_.Subscription -and $_.Subscription -ne 'active' -and $_.Subscription -ne '--' } -Style Warning -Property 'Subscription'
            Write-PveTable -InputObject $rows -Name 'Node Summary'
        }

        if ($IL -lt 3 -and $NIL -lt 1) { return }
        foreach ($n in ($pve.Nodes | Where-Object Online)) {
            $s = $n.Status
            Section -Style Heading2 $n.Name {
                if ($IL -ge 3 -and $s) {
                    Section -Style Heading3 'Hardware & System' {
                        $boot = Get-PveProp $s 'boot-info'
                        $ci = $s.cpuinfo
                        $obj = [ordered]@{
                            'Node'                = $n.Name
                            'CPU Model'           = $ci.model
                            'CPU Sockets'         = $ci.sockets
                            'CPU Cores (total)'   = ($ci.cores * $ci.sockets)
                            'Logical Processors'  = $ci.cpus
                            'CPU Speed'           = "$([math]::Round([double]$ci.mhz)) MHz"
                            'Memory'              = "$(Format-PveBytes $s.memory.total) ($(Format-PvePercent (Get-PvePercent $s.memory.used $s.memory.total)) used)"
                            'Swap'                = "$(Format-PveBytes $s.swap.total) ($(Format-PveBytes $s.swap.used) used)"
                            'Root Filesystem'     = "$(Format-PveBytes $s.rootfs.total) ($(Format-PvePercent (Get-PvePercent $s.rootfs.used $s.rootfs.total)) used)"
                            'Proxmox VE Version'  = "$(Get-PveProp $n.Version 'version') ($(Get-PveProp $n.Version 'repoid'))"
                            'Package Manager'     = (Format-PveValue (Get-PveProp $s 'pveversion'))
                            'Kernel'              = (Format-PveValue (Get-PveProp $s 'kversion'))
                            'Boot Mode'           = $(if ($boot) { "$("$(Get-PveProp $boot 'mode')".ToUpper())$(if (Test-PveTrue (Get-PveProp $boot 'secureboot')) { ' (Secure Boot)' })" } else { '--' })
                            'Uptime'              = (Format-PveUptime $s.uptime)
                            'Load Average'        = (Format-PveValue (Get-PveProp $s 'loadavg'))
                        }
                        if ($IL -ge 4) {
                            $obj['KSM Shared'] = (Format-PveBytes (Get-PveProp (Get-PveProp $s 'ksm') 'shared'))
                            $obj['CPU Flags (excerpt)'] = $(if ($ci.flags) { (($ci.flags -split ' ') | Where-Object { $_ -in 'vmx', 'svm', 'aes', 'avx', 'avx2', 'avx512f', 'sse4_2', 'x2apic' }) -join ', ' } else { '--' })
                        }
                        $row = [pscustomobject]$obj
                        Write-PveTable -InputObject $row -Name "Hardware - $($n.Name)" -List
                    }

                    Section -Style Heading3 'Subscription' {
                        $sub = $n.Subscription
                        $key = Get-PveProp $sub 'key'
                        if ($key -and -not $script:Cfg.Options.ShowSubscriptionKeys) { $key = ($key -replace '.(?=.{4})', '*') }
                        $row = [pscustomobject][ordered]@{
                            'Status' = (Format-PveValue (Get-PveProp $sub 'status')); 'Product' = (Format-PveValue (Get-PveProp $sub 'productname'))
                            'Level' = (Format-PveValue (Get-PveProp $sub 'level')); 'Subscription Key' = (Format-PveValue $key)
                            'Sockets' = (Format-PveValue (Get-PveProp $sub 'sockets')); 'Registration Date' = (Format-PveValue (Get-PveProp $sub 'regdate'))
                            'Next Due Date' = (Format-PveValue (Get-PveProp $sub 'nextduedate')); 'Server ID' = (Format-PveValue (Get-PveProp $sub 'serverid'))
                        }
                        Set-PveStyle -Rows $row -Filter { $_.Status -ne 'active' } -Style Warning -Property 'Status'
                        Write-PveTable -InputObject $row -Name "Subscription - $($n.Name)" -List
                    }

                    Section -Style Heading3 'Time & DNS' {
                        $row = [pscustomobject][ordered]@{
                            'Time Zone'     = (Format-PveValue (Get-PveProp $n.Time 'timezone'))
                            'Local Time'    = $(if (Get-PveProp $n.Time 'localtime') { [DateTimeOffset]::FromUnixTimeSeconds([long]$n.Time.localtime).UtcDateTime.ToString('yyyy-MM-dd HH:mm:ss') } else { '--' })
                            'DNS Servers'   = (Format-PveValue (@((Get-PveProp $n.DNS 'dns1'), (Get-PveProp $n.DNS 'dns2'), (Get-PveProp $n.DNS 'dns3')) | Where-Object { $_ }))
                            'Search Domain' = (Format-PveValue (Get-PveProp $n.DNS 'search'))
                        }
                        Write-PveTable -InputObject $row -Name "Time and DNS - $($n.Name)" -List
                    }
                }

                if ($NIL -ge 1 -and $n.Network.Count) {
                    Section -Style Heading3 'Network' {
                        $order = @{ eth = 0; bond = 1; vlan = 2; bridge = 3; OVSBridge = 4; OVSBond = 5; OVSIntPort = 6; OVSPort = 7; alias = 8 }
                        $rows = @($n.Network | Sort-Object @{ Expression = { if ($order.ContainsKey($_.type)) { $order[$_.type] } else { 9 } } }, iface | ForEach-Object {
                                $members = @((Get-PveProp $_ 'bridge_ports'), (Get-PveProp $_ 'slaves'), (Get-PveProp $_ 'ovs_ports'), (Get-PveProp $_ 'vlan-raw-device')) | Where-Object { $_ }
                                $r = [ordered]@{
                                    'Interface' = $_.iface; 'Type' = $_.type; 'Active' = (Format-PveBool (Get-PveProp $_ 'active'))
                                    'IPv4 Address' = (Format-PveValue $(if (Get-PveProp $_ 'cidr') { $_.cidr } else { Get-PveProp $_ 'address' }))
                                    'Gateway' = (Format-PveValue (Get-PveProp $_ 'gateway'))
                                    'Ports / Slaves' = (Format-PveValue $members)
                                }
                                if ($NIL -ge 3) {
                                    $r['Method'] = (Format-PveValue (Get-PveProp $_ 'method'))
                                    $r['MTU'] = (Format-PveValue (Get-PveProp $_ 'mtu'))
                                    $r['VLAN Aware'] = $(if ($_.type -eq 'bridge') { Format-PveBool (Get-PveProp $_ 'bridge_vlan_aware') } else { '--' })
                                    $r['Bond Mode'] = (Format-PveValue (Get-PveProp $_ 'bond_mode'))
                                }
                                if ($NIL -ge 4) {
                                    $r['IPv6 Address'] = (Format-PveValue (Get-PveProp $_ 'cidr6'))
                                    $r['Autostart'] = (Format-PveBool (Get-PveProp $_ 'autostart'))
                                    $r['Comment'] = (Format-PveValue (Get-PveProp $_ 'comments'))
                                }
                                [pscustomobject]$r
                            })
                        Set-PveStyle -Rows $rows -Filter { $_.Active -eq 'No' -and $_.Type -ne 'eth' } -Style Warning -Property 'Active'
                        Write-PveTable -InputObject $rows -Name "Network Interfaces - $($n.Name)"
                    }
                }

                if ($IL -ge 3) {
                    if ($n.Disks.Count) {
                        Section -Style Heading3 'Physical Disks' {
                            $rows = @($n.Disks | Sort-Object devpath | ForEach-Object {
                                    $w = 0
                                    $wear = $(if ([int]::TryParse("$(Get-PveProp $_ 'wearout')", [ref]$w)) { "$(100 - $w)%" } else { 'N/A' })
                                    [pscustomobject][ordered]@{
                                        'Device' = $_.devpath; 'Type' = (Format-PveValue (Get-PveProp $_ 'type')); 'Model' = (Format-PveValue (Get-PveProp $_ 'model'))
                                        'Serial' = (Format-PveValue (Get-PveProp $_ 'serial')); 'Size' = (Format-PveBytes (Get-PveProp $_ 'size'))
                                        'Health' = (Format-PveValue (Get-PveProp $_ 'health')); 'Wearout' = $wear; 'Usage' = (Format-PveValue (Get-PveProp $_ 'used'))
                                    }
                                })
                            Set-PveStyle -Rows $rows -Filter { $_.Health -notin @('PASSED', 'OK', 'UNKNOWN', '--') } -Style Critical -Property 'Health'
                            Set-PveStyle -Rows $rows -Filter { $_.Wearout -ne 'N/A' -and [int]($_.Wearout.TrimEnd('%')) -ge $th.DiskWearoutWarningPercent } -Style Warning -Property 'Wearout'
                            Write-PveTable -InputObject $rows -Name "Physical Disks - $($n.Name)"
                        }
                    }
                    if ($n.ZFS.Count) {
                        Section -Style Heading3 'ZFS Pools' {
                            $rows = @($n.ZFS | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Pool' = $_.name; 'Health' = $_.health; 'Size' = (Format-PveBytes $_.size); 'Allocated' = (Format-PveBytes $_.alloc)
                                        'Free' = (Format-PveBytes $_.free); 'Used %' = (Format-PvePercent (Get-PvePercent $_.alloc $_.size))
                                        'Fragmentation' = "$(Get-PveProp $_ 'frag')%"; 'Dedup' = (Format-PveValue (Get-PveProp $_ 'dedup'))
                                    }
                                })
                            Set-PveStyle -Rows $rows -Filter { $_.Health -ne 'ONLINE' } -Style Critical -Property 'Health'
                            Write-PveTable -InputObject $rows -Name "ZFS Pools - $($n.Name)"
                        }
                    }
                    $vgs = @(Get-PveProp $n.LVM 'children')
                    if ($vgs.Count -and $vgs[0]) {
                        Section -Style Heading3 'LVM' {
                            $rows = @($vgs | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Volume Group' = $_.name; 'Size' = (Format-PveBytes $_.size); 'Free' = (Format-PveBytes $_.free)
                                        'Physical Volumes' = (Format-PveValue (@(Get-PveProp $_ 'children') | ForEach-Object { Get-PveProp $_ 'name' }))
                                    }
                                })
                            Write-PveTable -InputObject $rows -Name "LVM Volume Groups - $($n.Name)"
                            if ($n.LVMThin.Count) {
                                BlankLine
                                $rows = @($n.LVMThin | ForEach-Object {
                                        [pscustomobject][ordered]@{
                                            'Thin Pool' = $_.lv; 'Volume Group' = $_.vg; 'Size' = (Format-PveBytes $_.lv_size)
                                            'Data Used' = (Format-PvePercent (Get-PvePercent $_.used $_.lv_size))
                                            'Metadata Size' = (Format-PveBytes (Get-PveProp $_ 'metadata_size'))
                                            'Metadata Used' = (Format-PvePercent (Get-PvePercent (Get-PveProp $_ 'metadata_used') (Get-PveProp $_ 'metadata_size')))
                                        }
                                    })
                                Set-PveStyle -Rows $rows -Filter { $_.'Metadata Used' -ne '--' -and [double]($_.'Metadata Used'.TrimEnd('%')) -ge $th.LvmThinMetadataWarningPercent } -Style Warning -Property 'Metadata Used'
                                Write-PveTable -InputObject $rows -Name "LVM Thin Pools - $($n.Name)"
                            }
                        }
                    }
                    if ($n.Certificates.Count) {
                        Section -Style Heading3 'Certificates' {
                            $rows = @($n.Certificates | ForEach-Object {
                                    $exp = ConvertFrom-PveEpoch (Get-PveProp $_ 'notafter') -AsDate
                                    [pscustomobject][ordered]@{
                                        'File' = $_.filename; 'Subject' = (Format-PveValue (Get-PveProp $_ 'subject')); 'Issuer' = (Format-PveValue (Get-PveProp $_ 'issuer'))
                                        'Valid Until' = $(if ($exp) { $exp.ToString('yyyy-MM-dd') } else { '--' })
                                        'Days Left' = $(if ($exp) { [math]::Floor(($exp - (Get-Date)).TotalDays) } else { '--' })
                                        'SANs' = (Format-PveValue (Get-PveProp $_ 'san'))
                                    }
                                })
                            Set-PveStyle -Rows $rows -Filter { $_.'Days Left' -ne '--' -and [int]$_.'Days Left' -lt 0 } -Style Critical -Property 'Days Left'
                            Set-PveStyle -Rows $rows -Filter { $_.'Days Left' -ne '--' -and [int]$_.'Days Left' -ge 0 -and [int]$_.'Days Left' -le $th.CertificateExpiryDays } -Style Warning -Property 'Days Left'
                            Write-PveTable -InputObject $rows -Name "Certificates - $($n.Name)" -ColumnWidths 14, 22, 22, 12, 8, 22
                        }
                    }
                    Section -Style Heading3 'Updates & Repositories' {
                        if ($null -eq $n.Updates) { Paragraph 'Pending updates could not be read (insufficient privileges).' }
                        else {
                            Paragraph "Pending package updates: $($n.Updates.Count)"
                            if ($IL -ge 4 -and $n.Updates.Count) {
                                BlankLine
                                $rows = @($n.Updates | Sort-Object Package | ForEach-Object {
                                        [pscustomobject][ordered]@{ 'Package' = $_.Package; 'Installed' = (Format-PveValue (Get-PveProp $_ 'OldVersion')); 'Available' = (Format-PveValue (Get-PveProp $_ 'Version')); 'Origin' = (Format-PveValue (Get-PveProp $_ 'Origin')) }
                                    })
                                Write-PveTable -InputObject $rows -Name "Pending Updates - $($n.Name)"
                            }
                        }
                        $std = @(Get-PveProp $n.Repositories 'standard-repos')
                        if ($std.Count -and $std[0]) {
                            BlankLine
                            $rows = @($std | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Repository' = $_.name
                                        'Status'     = $(switch ("$(Get-PveProp $_ 'status')") { '1' { 'Enabled' } '0' { 'Disabled' } default { 'Not configured' } })
                                    }
                                })
                            Write-PveTable -InputObject $rows -Name "Standard Repositories - $($n.Name)" -ColumnWidths 60, 40
                        }
                    }
                }

                if ($IL -ge 4 -and $n.Services.Count) {
                    Section -Style Heading3 'Services' {
                        $rows = @($n.Services | Sort-Object name | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Service' = $(if (Get-PveProp $_ 'service') { $_.service } else { $_.name }); 'Description' = (Format-PveValue (Get-PveProp $_ 'desc'))
                                    'State' = (Format-PveValue (Get-PveProp $_ 'state')); 'Unit State' = (Format-PveValue (Get-PveProp $_ 'unit-state'))
                                }
                            })
                        Set-PveStyle -Rows $rows -Filter { $_.'Unit State' -eq 'enabled' -and $_.State -ne 'running' -and -not (-not $script:Pve.Cluster -and $_.Service -eq 'corosync') } -Style Warning -Property 'State'
                        Write-PveTable -InputObject $rows -Name "Services - $($n.Name)"
                    }
                }

                if ($IL -ge 5 -and $n.PCI.Count) {
                    Section -Style Heading3 'PCI Devices' {
                        $rows = @($n.PCI | Sort-Object id | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Address' = $_.id; 'Vendor' = (Format-PveValue (Get-PveProp $_ 'vendor_name')); 'Device' = (Format-PveValue (Get-PveProp $_ 'device_name'))
                                    'Class' = (Format-PveValue (Get-PveProp $_ 'class')); 'IOMMU Group' = (Format-PveValue (Get-PveProp $_ 'iommugroup'))
                                }
                            })
                        Write-PveTable -InputObject $rows -Name "PCI Devices - $($n.Name)"
                    }
                }
            }
        }
    }
}

function Get-PveStorageLocation {
    param($s)
    switch ($s.type) {
        'dir' { return (Format-PveValue (Get-PveProp $s 'path')) }
        'btrfs' { return (Format-PveValue (Get-PveProp $s 'path')) }
        'nfs' { return "$(Get-PveProp $s 'server'):$(Get-PveProp $s 'export')" }
        'cifs' { return "//$(Get-PveProp $s 'server')/$(Get-PveProp $s 'share')" }
        'pbs' { $ns = Get-PveProp $s 'namespace'; return "$(Get-PveProp $s 'server'):$(Get-PveProp $s 'datastore')$(if ($ns) { " (ns: $ns)" })" }
        'lvm' { return "VG: $(Get-PveProp $s 'vgname')" }
        'lvmthin' { return "VG: $(Get-PveProp $s 'vgname') / Thin pool: $(Get-PveProp $s 'thinpool')" }
        'zfspool' { return "Pool: $(Get-PveProp $s 'pool')" }
        'rbd' { return "Pool: $(Get-PveProp $s 'pool')$(if (Get-PveProp $s 'monhost') { " (external: $(Get-PveProp $s 'monhost'))" })" }
        'cephfs' { return "CephFS$(if (Get-PveProp $s 'fs-name') { " $(Get-PveProp $s 'fs-name')" }) mounted at $(Get-PveProp $s 'path')" }
        'iscsi' { return "$(Get-PveProp $s 'portal') $(Get-PveProp $s 'target')" }
        'iscsidirect' { return "$(Get-PveProp $s 'portal') $(Get-PveProp $s 'target')" }
        'zfs' { return "$(Get-PveProp $s 'portal') $(Get-PveProp $s 'pool')" }
        'glusterfs' { return "$(Get-PveProp $s 'server'):$(Get-PveProp $s 'volume')" }
        'esxi' { return (Format-PveValue (Get-PveProp $s 'server')) }
        default { return '--' }
    }
}

function Write-PveStorageSection {
    $IL = $script:Cfg.InfoLevel.Storage
    if ($IL -lt 1 -or $script:Pve.Storage.Count -eq 0) { return }
    $pve = $script:Pve
    $th = $script:Cfg.Thresholds
    $sharedTypes = @('nfs', 'cifs', 'rbd', 'cephfs', 'pbs', 'iscsi', 'iscsidirect', 'glusterfs', 'zfs')
    Section -Style Heading1 'Storage' {
        Paragraph 'This section documents the datacenter storage definitions and their capacity.'
        BlankLine
        $rows = @($pve.Storage | ForEach-Object {
                $r = [ordered]@{
                    'Storage' = $_.storage; 'Type' = $_.type
                    'Content' = (Format-PveValue ((Get-PveProp $_ 'content') -replace ',', ', '))
                    'Shared'  = $(if ($_.type -in $sharedTypes -or (Test-PveTrue (Get-PveProp $_ 'shared'))) { 'Yes' } else { 'No' })
                    'Enabled' = $(if (Test-PveTrue (Get-PveProp $_ 'disable')) { 'No' } else { 'Yes' })
                    'Nodes'   = $(if (Get-PveProp $_ 'nodes') { (Get-PveProp $_ 'nodes') -replace ',', ', ' } else { 'All' })
                }
                if ($IL -ge 2) { $r['Location'] = (Get-PveStorageLocation $_) }
                [pscustomobject]$r
            })
        Write-PveTable -InputObject $rows -Name 'Storage Configuration'

        if ($IL -ge 2) {
            Section -Style Heading2 'Storage Capacity' {
                $rows = @(Get-PveStorageUsageRows | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Storage' = $_.Storage; 'Node' = $_.Node; 'Type' = $_.Type; 'Active' = $_.Active
                            'Total' = (Format-PveBytes $_.Total); 'Used' = (Format-PveBytes $_.Used); 'Free' = (Format-PveBytes $_.Avail)
                            'Used %' = (Format-PvePercent $_.Percent); '_pct' = $_.Percent; '_enabled' = $_.Enabled
                        }
                    })
                Set-PveStyle -Rows $rows -Filter { $null -ne $_._pct -and $_._pct -ge $th.StorageCriticalPercent } -Style Critical -Property 'Used %'
                Set-PveStyle -Rows $rows -Filter { $null -ne $_._pct -and $_._pct -ge $th.StorageWarningPercent -and $_._pct -lt $th.StorageCriticalPercent } -Style Warning -Property 'Used %'
                Set-PveStyle -Rows $rows -Filter { $_._enabled -eq 'Yes' -and $_.Active -ne 'Yes' } -Style Warning -Property 'Active'
                $rows = @($rows | Select-Object -Property * -ExcludeProperty '_pct', '_enabled')
                Write-PveTable -InputObject $rows -Name 'Storage Capacity'
            }
        }

        if ($IL -ge 3) {
            Section -Style Heading2 'Storage Details' {
                foreach ($s in $pve.Storage) {
                    Section -Style Heading3 -ExcludeFromTOC $s.storage {
                        $rows = @(Get-PveKeyValueRows -Object $s -Exclude @('digest', 'storage'))
                        Write-PveTable -InputObject $rows -Name "Storage - $($s.storage)" -ColumnWidths 40, 60
                    }
                }
            }
        }
    }
}

function Write-PveCephSection {
    $IL = $script:Cfg.InfoLevel.Ceph
    $ceph = $script:Pve.Ceph
    if ($IL -lt 1 -or -not $ceph) { return }
    Section -Style Heading1 'Ceph' {
        Paragraph 'This section documents the hyper-converged Ceph cluster managed by Proxmox VE.'
        BlankLine
        $st = $ceph.Status
        $health = Get-PveProp $st 'health'
        $osdmap = Get-PveProp $st 'osdmap'
        if (Get-PveProp $osdmap 'osdmap') { $osdmap = Get-PveProp $osdmap 'osdmap' }   # older Ceph nests osdmap
        $pgmap = Get-PveProp $st 'pgmap'
        $monmap = Get-PveProp $st 'monmap'
        $summary = [pscustomobject][ordered]@{
            'Health'        = (Format-PveValue (Get-PveProp $health 'status'))
            'FSID'          = (Format-PveValue (Get-PveProp $st 'fsid'))
            'Monitors'      = (Format-PveValue $(if (Get-PveProp $monmap 'num_mons') { Get-PveProp $monmap 'num_mons' } else { @(Get-PveProp $monmap 'mons').Count }))
            'Quorum'        = (Format-PveValue (Get-PveProp $st 'quorum_names'))
            'OSDs (up / in / total)' = "$(Get-PveProp $osdmap 'num_up_osds') / $(Get-PveProp $osdmap 'num_in_osds') / $(Get-PveProp $osdmap 'num_osds')"
            'Placement Groups' = (Format-PveValue (Get-PveProp $pgmap 'num_pgs'))
            'Raw Capacity'  = (Format-PveBytes (Get-PveProp $pgmap 'bytes_total'))
            'Raw Used'      = "$(Format-PveBytes (Get-PveProp $pgmap 'bytes_used')) ($(Format-PvePercent (Get-PvePercent (Get-PveProp $pgmap 'bytes_used') (Get-PveProp $pgmap 'bytes_total'))))"
            'Raw Available' = (Format-PveBytes (Get-PveProp $pgmap 'bytes_avail'))
        }
        Set-PveStyle -Rows $summary -Filter { $_.Health -eq 'HEALTH_WARN' } -Style Warning -Property 'Health'
        Set-PveStyle -Rows $summary -Filter { $_.Health -eq 'HEALTH_ERR' } -Style Critical -Property 'Health'
        Write-PveTable -InputObject $summary -Name 'Ceph Summary' -List

        $checks = Get-PveProp $health 'checks'
        if ($checks -and @($checks.PSObject.Properties).Count) {
            BlankLine
            $rows = @($checks.PSObject.Properties | ForEach-Object {
                    [pscustomobject][ordered]@{ 'Check' = $_.Name; 'Severity' = (Get-PveProp $_.Value 'severity'); 'Message' = (Get-PveProp (Get-PveProp $_.Value 'summary') 'message') }
                })
            Set-PveStyle -Rows $rows -Filter { $_.Severity -eq 'HEALTH_ERR' } -Style Critical
            Set-PveStyle -Rows $rows -Filter { $_.Severity -eq 'HEALTH_WARN' } -Style Warning
            Write-PveTable -InputObject $rows -Name 'Ceph Health Checks' -ColumnWidths 25, 15, 60
        }

        if ($IL -ge 2) {
            Section -Style Heading2 'Monitors & Managers' {
                $rows = @($ceph.Monitors | ForEach-Object {
                        [pscustomobject][ordered]@{ 'Name' = $_.name; 'Role' = 'Monitor'; 'Host' = (Format-PveValue (Get-PveProp $_ 'host')); 'Address' = (Format-PveValue (Get-PveProp $_ 'addr')); 'State' = (Format-PveValue (Get-PveProp $_ 'state')); 'Quorum' = (Format-PveBool (Get-PveProp $_ 'quorum')) }
                    }) + @($ceph.Managers | ForEach-Object {
                        [pscustomobject][ordered]@{ 'Name' = $_.name; 'Role' = 'Manager'; 'Host' = (Format-PveValue (Get-PveProp $_ 'host')); 'Address' = (Format-PveValue (Get-PveProp $_ 'addr')); 'State' = (Format-PveValue (Get-PveProp $_ 'state')); 'Quorum' = '--' }
                    }) + @($ceph.MDS | ForEach-Object {
                        [pscustomobject][ordered]@{ 'Name' = $_.name; 'Role' = 'Metadata Server'; 'Host' = (Format-PveValue (Get-PveProp $_ 'host')); 'Address' = (Format-PveValue (Get-PveProp $_ 'addr')); 'State' = (Format-PveValue (Get-PveProp $_ 'state')); 'Quorum' = '--' }
                    })
                Write-PveTable -InputObject $rows -Name 'Ceph Services'
            }

            Section -Style Heading2 'Pools' {
                $rows = @($ceph.Pools | Sort-Object pool_name | ForEach-Object {
                        $r = [ordered]@{
                            'Pool' = $_.pool_name; 'Type' = (Format-PveValue (Get-PveProp $_ 'type'))
                            'Size / Min' = "$($_.size) / $($_.min_size)"; 'PGs' = (Format-PveValue (Get-PveProp $_ 'pg_num'))
                            'Autoscale' = (Format-PveValue (Get-PveProp $_ 'pg_autoscale_mode'))
                            'Used' = (Format-PveBytes (Get-PveProp $_ 'bytes_used'))
                            'Used %' = $(if ($null -ne (Get-PveProp $_ 'percent_used')) { Format-PvePercent ([double](Get-PveProp $_ 'percent_used') * 100) } else { '--' })
                        }
                        if ($IL -ge 3) {
                            $r['CRUSH Rule'] = (Format-PveValue (Get-PveProp $_ 'crush_rule_name'))
                            $r['Application'] = $(if (Get-PveProp $_ 'application_metadata') { (@((Get-PveProp $_ 'application_metadata').PSObject.Properties.Name) -join ', ') } else { '--' })
                        }
                        [pscustomobject]$r
                    })
                Set-PveStyle -Rows $rows -Filter { $_.Type -ne 'erasure' -and ($_.'Size / Min' -notmatch '^([3-9]|\d{2,}) / ([2-9]|\d{2,})$') } -Style Warning -Property 'Size / Min'
                Write-PveTable -InputObject $rows -Name 'Ceph Pools'
            }

            $osds = @(Get-PveCephOsds)
            if ($osds.Count) {
                Section -Style Heading2 'OSDs' {
                    $rows = @($osds | Sort-Object Host, { [int]($_.OSD -replace '\D', '') } | ForEach-Object {
                            [pscustomobject][ordered]@{
                                'OSD' = $_.OSD; 'Host' = $_.Host; 'Status' = $_.Status; 'In' = $_.In; 'Class' = (Format-PveValue $_.Class)
                                'Type' = (Format-PveValue $_.Type); 'Size' = (Format-PveBytes $_.Size)
                                'Used %' = $(if ($null -ne $_.Used) { Format-PvePercent ([double]$_.Used) } else { '--' })
                                'Version' = (Format-PveValue $_.Version)
                            }
                        })
                    Set-PveStyle -Rows $rows -Filter { $_.Status -ne 'up' } -Style Critical -Property 'Status'
                    Set-PveStyle -Rows $rows -Filter { $_.In -ne 'Yes' } -Style Warning -Property 'In'
                    Write-PveTable -InputObject $rows -Name 'Ceph OSDs'
                }
            }

            if ($ceph.FS.Count) {
                Section -Style Heading2 'CephFS' {
                    $rows = @($ceph.FS | ForEach-Object { [pscustomobject][ordered]@{ 'Name' = $_.name; 'Data Pool' = (Format-PveValue (Get-PveProp $_ 'data_pool')); 'Metadata Pool' = (Format-PveValue (Get-PveProp $_ 'metadata_pool')) } })
                    Write-PveTable -InputObject $rows -Name 'CephFS'
                }
            }
        }
    }
}

function Write-PveHASection {
    $IL = $script:Cfg.InfoLevel.HA
    $ha = $script:Pve.HA
    if ($IL -lt 1 -or -not $script:Pve.Cluster) { return }
    Section -Style Heading1 'High Availability' {
        Paragraph 'This section documents the Proxmox VE HA manager configuration.'
        BlankLine
        if ($ha.Resources.Count -eq 0) { Paragraph 'No HA resources are configured.' }
        $rows = @($ha.Status | ForEach-Object {
                [pscustomobject][ordered]@{ 'Item' = $_.id; 'Type' = (Format-PveValue (Get-PveProp $_ 'type')); 'Node' = (Format-PveValue (Get-PveProp $_ 'node')); 'Status' = (Format-PveValue (Get-PveProp $_ 'status')) }
            })
        Set-PveStyle -Rows $rows -Filter { $_.Status -match 'error|fence' } -Style Critical -Property 'Status'
        Write-PveTable -InputObject $rows -Name 'HA Status' -ColumnWidths 25, 15, 15, 45

        if ($IL -ge 2 -and $ha.Resources.Count) {
            Section -Style Heading2 'HA Resources' {
                $rows = @($ha.Resources | Sort-Object sid | ForEach-Object {
                        $r = [ordered]@{
                            'Resource' = $_.sid; 'Requested State' = (Format-PveValue (Get-PveProp $_ 'state'))
                            'Max Restart' = (Format-PveValue (Get-PveProp $_ 'max_restart')); 'Max Relocate' = (Format-PveValue (Get-PveProp $_ 'max_relocate'))
                        }
                        if ($ha.Groups.Count) { $r['Group'] = (Format-PveValue (Get-PveProp $_ 'group')) }
                        if ($ha.Rules.Count) { $r['Failback'] = (Format-PveBool (Get-PveProp $_ 'failback') -Default $true) }
                        $r['Comment'] = (Format-PveValue (Get-PveProp $_ 'comment'))
                        [pscustomobject]$r
                    })
                Write-PveTable -InputObject $rows -Name 'HA Resources'
            }
        }
        if ($IL -ge 2 -and $ha.Groups.Count) {
            Section -Style Heading2 'HA Groups' {
                $rows = @($ha.Groups | Sort-Object group | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Group' = $_.group; 'Nodes (priority)' = (Format-PveValue ((Get-PveProp $_ 'nodes') -replace ',', ', '))
                            'Restricted' = (Format-PveBool (Get-PveProp $_ 'restricted')); 'No Failback' = (Format-PveBool (Get-PveProp $_ 'nofailback'))
                            'Comment' = (Format-PveValue (Get-PveProp $_ 'comment'))
                        }
                    })
                Write-PveTable -InputObject $rows -Name 'HA Groups'
            }
        }
        if ($IL -ge 2 -and $ha.Rules.Count) {
            Section -Style Heading2 'HA Rules' {
                $rows = @($ha.Rules | Sort-Object rule | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Rule' = $_.rule; 'Type' = (Format-PveValue (Get-PveProp $_ 'type'))
                            'Resources' = (Format-PveValue ((Get-PveProp $_ 'resources') -replace ',', ', '))
                            'Nodes' = (Format-PveValue ((Get-PveProp $_ 'nodes') -replace ',', ', '))
                            'Affinity' = (Format-PveValue (Get-PveProp $_ 'affinity')); 'Strict' = (Format-PveBool (Get-PveProp $_ 'strict'))
                            'Enabled' = $(if (Test-PveTrue (Get-PveProp $_ 'disable')) { 'No' } else { 'Yes' })
                        }
                    })
                Write-PveTable -InputObject $rows -Name 'HA Rules'
            }
        }
    }
}

function Write-PveReplicationSection {
    $IL = $script:Cfg.InfoLevel.Replication
    $pve = $script:Pve
    if ($IL -lt 1 -or $pve.Replication.Count -eq 0) { return }
    Section -Style Heading1 'Storage Replication' {
        Paragraph 'This section documents the storage replication jobs (ZFS) configured in the datacenter.'
        BlankLine
        $status = @($pve.Nodes | ForEach-Object { $_.ReplicationStatus } | Where-Object { $_ })
        $rows = @($pve.Replication | Sort-Object id | ForEach-Object {
                $jid = $_.id
                $s = $status | Where-Object { $_.id -eq $jid } | Select-Object -First 1
                $r = [ordered]@{
                    'Job' = $jid; 'Guest' = $_.guest; 'Source' = (Format-PveValue (Get-PveProp $_ 'source')); 'Target' = $_.target
                    'Schedule' = $(if (Get-PveProp $_ 'schedule') { $_.schedule } else { '*/15 (default)' })
                    'Enabled' = $(if (Test-PveTrue (Get-PveProp $_ 'disable')) { 'No' } else { 'Yes' })
                }
                if ($IL -ge 2) {
                    $r['Rate Limit'] = $(if (Get-PveProp $_ 'rate') { "$($_.rate) MB/s" } else { 'Unlimited' })
                    $r['Last Sync'] = (ConvertFrom-PveEpoch (Get-PveProp $s 'last_sync'))
                    $r['Failures'] = (Format-PveValue (Get-PveProp $s 'fail_count'))
                }
                [pscustomobject]$r
            })
        Set-PveStyle -Rows $rows -Filter { $_.Failures -and $_.Failures -ne '--' -and [int]$_.Failures -gt 0 } -Style Critical -Property 'Failures'
        Write-PveTable -InputObject $rows -Name 'Replication Jobs'
    }
}

function Write-PveBackupSection {
    $IL = $script:Cfg.InfoLevel.Backup
    $pve = $script:Pve
    if ($IL -lt 1) { return }
    Section -Style Heading1 'Backup' {
        Paragraph 'This section documents the scheduled backup (vzdump) jobs and backup coverage.'
        BlankLine
        if ($pve.BackupJobs.Count -eq 0) {
            $p = 'No scheduled backup jobs are configured in the datacenter.'
            Paragraph $p
        }
        else {
            $rows = @($pve.BackupJobs | Sort-Object id | ForEach-Object {
                    $sel = $(if (Test-PveTrue (Get-PveProp $_ 'all')) { "All guests$(if (Get-PveProp $_ 'exclude') { " (exclude: $($_.exclude))" })" }
                        elseif (Get-PveProp $_ 'pool') { "Pool: $($_.pool)" }
                        else { "VMIDs: $(Get-PveProp $_ 'vmid')" })
                    $sched = $(if (Get-PveProp $_ 'schedule') { $_.schedule } elseif (Get-PveProp $_ 'starttime') { "$(Get-PveProp $_ 'dow') $($_.starttime)" } else { '--' })
                    $r = [ordered]@{
                        'Job' = $_.id; 'Enabled' = (Format-PveBool (Get-PveProp $_ 'enabled') -Default $true); 'Schedule' = $sched
                        'Storage' = (Format-PveValue (Get-PveProp $_ 'storage')); 'Mode' = (Format-PveValue (Get-PveProp $_ 'mode')); 'Selection' = $sel
                    }
                    if ($IL -ge 2) {
                        $r['Node'] = $(if (Get-PveProp $_ 'node') { $_.node } else { 'All' })
                        $r['Compression'] = (Format-PveValue (Get-PveProp $_ 'compress'))
                        $r['Retention'] = $(if (Get-PveProp $_ 'prune-backups') { (Get-PveProp $_ 'prune-backups') -replace ',', ', ' } else { 'Storage default' })
                        $r['Next Run'] = (ConvertFrom-PveEpoch (Get-PveProp $_ 'next-run'))
                    }
                    [pscustomobject]$r
                })
            Set-PveStyle -Rows $rows -Filter { $_.Enabled -eq 'No' } -Style Warning -Property 'Enabled'
            Write-PveTable -InputObject $rows -Name 'Backup Jobs'

            if ($IL -ge 3) {
                foreach ($j in ($pve.BackupJobs | Sort-Object id)) {
                    Section -Style Heading2 -ExcludeFromTOC "Backup Job $($j.id)" {
                        $kv = @(Get-PveKeyValueRows -Object $j -Exclude @('digest', 'type', 'id'))
                        Write-PveTable -InputObject $kv -Name "Backup Job - $($j.id)" -ColumnWidths 40, 60
                    }
                }
            }
        }
        $templates = @($pve.Resources | Where-Object { Test-PveTrue (Get-PveProp $_ 'template') } | ForEach-Object { "$($_.vmid)" })
        $nb = @($pve.NotBackedUp | Where-Object { "$($_.vmid)" -notin $templates })
        Section -Style Heading2 'Guests Not Covered by a Backup Job' {
            if ($nb.Count -eq 0) { Paragraph 'All guests are included in at least one backup job.' }
            else {
                $rows = @($nb | Sort-Object { [int]$_.vmid } | ForEach-Object { [pscustomobject][ordered]@{ 'VMID' = $_.vmid; 'Name' = (Format-PveValue (Get-PveProp $_ 'name')); 'Type' = $_.type } })
                Set-PveStyle -Rows $rows -Filter { $true } -Style Warning
                Write-PveTable -InputObject $rows -Name 'Guests Without Backup' -ColumnWidths 20, 50, 30
            }
        }
    }
}

function Write-PvePoolSection {
    $IL = $script:Cfg.InfoLevel.Pool
    $pve = $script:Pve
    if ($IL -lt 1 -or $pve.Pools.Count -eq 0) { return }
    Section -Style Heading1 'Resource Pools' {
        $rows = @($pve.Pools | ForEach-Object {
                [pscustomobject][ordered]@{
                    'Pool' = $_.PoolId; 'Guests' = @($_.Members | Where-Object { $_.type -in 'qemu', 'lxc' }).Count
                    'Storage' = @($_.Members | Where-Object { $_.type -eq 'storage' }).Count; 'Comment' = (Format-PveValue $_.Comment)
                }
            })
        Write-PveTable -InputObject $rows -Name 'Resource Pools'
        if ($IL -ge 3) {
            foreach ($p in ($pve.Pools | Where-Object { $_.Members.Count })) {
                Section -Style Heading2 -ExcludeFromTOC "Pool $($p.PoolId)" {
                    $rows = @($p.Members | ForEach-Object {
                            [pscustomobject][ordered]@{ 'Member' = $(if ($_.type -eq 'storage') { $_.storage } else { "$($_.vmid) $(Get-PveProp $_ 'name')" }); 'Type' = $_.type; 'Node' = (Format-PveValue (Get-PveProp $_ 'node')) }
                        })
                    Write-PveTable -InputObject $rows -Name "Pool Members - $($p.PoolId)"
                }
            }
        }
    }
}

function Write-PveSdnSection {
    $IL = $script:Cfg.InfoLevel.SDN
    $sdn = $script:Pve.SDN
    if ($IL -lt 1 -or ($sdn.Zones.Count -eq 0 -and $sdn.VNets.Count -eq 0)) { return }
    Section -Style Heading1 'Software Defined Networking' {
        $rows = @($sdn.Zones | ForEach-Object {
                [pscustomobject][ordered]@{
                    'Zone' = $_.zone; 'Type' = $_.type; 'Bridge' = (Format-PveValue (Get-PveProp $_ 'bridge')); 'MTU' = (Format-PveValue (Get-PveProp $_ 'mtu'))
                    'Nodes' = (Format-PveValue (Get-PveProp $_ 'nodes')); 'IPAM' = (Format-PveValue (Get-PveProp $_ 'ipam'))
                }
            })
        Write-PveTable -InputObject $rows -Name 'SDN Zones'
        if ($sdn.VNets.Count) {
            BlankLine
            $rows = @($sdn.VNets | ForEach-Object {
                    [pscustomobject][ordered]@{
                        'VNet' = $_.vnet; 'Zone' = $_.zone; 'Tag' = (Format-PveValue (Get-PveProp $_ 'tag')); 'Alias' = (Format-PveValue (Get-PveProp $_ 'alias'))
                        'VLAN Aware' = (Format-PveBool (Get-PveProp $_ 'vlanaware'))
                    }
                })
            Write-PveTable -InputObject $rows -Name 'SDN VNets'
        }
        if ($IL -ge 2 -and $sdn.Subnets.Count) {
            BlankLine
            $rows = @($sdn.Subnets | ForEach-Object {
                    [pscustomobject][ordered]@{
                        'Subnet' = (Format-PveValue (Get-PveProp $_ 'cidr')); 'VNet' = $_.vnet; 'Gateway' = (Format-PveValue (Get-PveProp $_ 'gateway'))
                        'SNAT' = (Format-PveBool (Get-PveProp $_ 'snat')); 'DHCP Ranges' = (Format-PveValue (@(Get-PveProp $_ 'dhcp-range') | ForEach-Object { if ($_ -is [string]) { $_ } else { "$(Get-PveProp $_ 'start-address')-$(Get-PveProp $_ 'end-address')" } }))
                    }
                })
            Write-PveTable -InputObject $rows -Name 'SDN Subnets'
        }
    }
}

function Format-PveFwRule {
    param($r)
    [pscustomobject][ordered]@{
        'Pos' = $r.pos; 'Enabled' = (Format-PveBool (Get-PveProp $r 'enable')); 'Direction' = (Format-PveValue (Get-PveProp $r 'type'))
        'Action' = (Format-PveValue $(if (Get-PveProp $r 'macro') { "$($r.action) ($($r.macro))" } else { $r.action }))
        'Source' = (Format-PveValue (Get-PveProp $r 'source')); 'Destination' = (Format-PveValue (Get-PveProp $r 'dest'))
        'Protocol' = (Format-PveValue (Get-PveProp $r 'proto')); 'Dest Port' = (Format-PveValue (Get-PveProp $r 'dport'))
        'Interface' = (Format-PveValue (Get-PveProp $r 'iface')); 'Comment' = (Format-PveValue (Get-PveProp $r 'comment'))
    }
}

function Write-PveFirewallSection {
    $IL = $script:Cfg.InfoLevel.Firewall
    $fw = $script:Pve.Firewall
    if ($IL -lt 1 -or -not $fw.Options) { return }
    Section -Style Heading1 'Datacenter Firewall' {
        $o = $fw.Options
        $row = [pscustomobject][ordered]@{
            'Firewall Enabled' = (Format-PveBool (Get-PveProp $o 'enable')); 'Input Policy' = (Format-PveValue (Get-PveProp $o 'policy_in'))
            'Output Policy' = (Format-PveValue (Get-PveProp $o 'policy_out')); 'Forward Policy' = (Format-PveValue (Get-PveProp $o 'policy_forward'))
            'ebtables' = (Format-PveBool (Get-PveProp $o 'ebtables') -Default $true); 'Log Rate Limit' = (Format-PveValue (Get-PveProp $o 'log_ratelimit'))
            'Rules' = $fw.Rules.Count; 'Security Groups' = $fw.Groups.Count; 'Aliases' = $fw.Aliases.Count; 'IP Sets' = $fw.IPSets.Count
        }
        Set-PveStyle -Rows $row -Filter { $_.'Firewall Enabled' -eq 'No' } -Style Warning -Property 'Firewall Enabled'
        Write-PveTable -InputObject $row -Name 'Firewall Options' -List

        if ($IL -ge 2) {
            if ($fw.Rules.Count) {
                Section -Style Heading2 'Datacenter Rules' {
                    Write-PveTable -InputObject @($fw.Rules | Sort-Object pos | ForEach-Object { Format-PveFwRule $_ }) -Name 'Datacenter Firewall Rules'
                }
            }
            if ($fw.Aliases.Count -or $fw.IPSets.Count) {
                Section -Style Heading2 'Aliases & IP Sets' {
                    Write-PveTable -InputObject @($fw.Aliases | Sort-Object name | ForEach-Object { [pscustomobject][ordered]@{ 'Alias' = $_.name; 'CIDR' = $_.cidr; 'Comment' = (Format-PveValue (Get-PveProp $_ 'comment')) } }) -Name 'Firewall Aliases'
                    BlankLine
                    Write-PveTable -InputObject @($fw.IPSets | Sort-Object name | ForEach-Object { [pscustomobject][ordered]@{ 'IP Set' = $_.name; 'Comment' = (Format-PveValue (Get-PveProp $_ 'comment')) } }) -Name 'Firewall IP Sets' -ColumnWidths 40, 60
                }
            }
            if ($fw.Groups.Count) {
                Section -Style Heading2 'Security Groups' {
                    Write-PveTable -InputObject @($fw.Groups | Sort-Object group | ForEach-Object { [pscustomobject][ordered]@{ 'Security Group' = $_.group; 'Rules' = @($fw.GroupRules[$_.group]).Count; 'Comment' = (Format-PveValue (Get-PveProp $_ 'comment')) } }) -Name 'Security Groups'
                    if ($IL -ge 3) {
                        foreach ($g in ($fw.Groups | Sort-Object group)) {
                            $gr = @($fw.GroupRules[$g.group])
                            if ($gr.Count -and $gr[0]) {
                                Section -Style Heading3 -ExcludeFromTOC "Security Group $($g.group)" {
                                    Write-PveTable -InputObject @($gr | Sort-Object pos | ForEach-Object { Format-PveFwRule $_ }) -Name "Security Group Rules - $($g.group)"
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}

function Write-PveAccessSection {
    $IL = $script:Cfg.InfoLevel.Access
    $acc = $script:Pve.Access
    if ($IL -lt 1) { return }
    Section -Style Heading1 'Access Control' {
        Paragraph 'This section documents authentication realms, users, API tokens, groups, roles and permissions.'
        BlankLine
        $rows = @($acc.Domains | ForEach-Object {
                [pscustomobject][ordered]@{
                    'Realm' = $_.realm; 'Type' = $_.type; 'Default' = (Format-PveBool (Get-PveProp $_ 'default'))
                    'TFA' = (Format-PveValue (Get-PveProp $_ 'tfa')); 'Comment' = (Format-PveValue (Get-PveProp $_ 'comment'))
                }
            })
        Write-PveTable -InputObject $rows -Name 'Authentication Realms'

        Section -Style Heading2 'Users' {
            $rows = @($acc.Users | ForEach-Object {
                    $exp = ConvertFrom-PveEpoch (Get-PveProp $_ 'expire') -AsDate
                    $grp = Get-PveProp $_ 'groups'
                    $r = [ordered]@{
                        'User' = $_.userid; 'Enabled' = (Format-PveBool (Get-PveProp $_ 'enable') -Default $true)
                        'Name' = (Format-PveValue ("$(Get-PveProp $_ 'firstname') $(Get-PveProp $_ 'lastname')".Trim()))
                        'Groups' = (Format-PveValue $(if ($grp -is [string]) { $grp -replace ',', ', ' } else { $grp }))
                        'Expires' = $(if ($exp) { $exp.ToString('yyyy-MM-dd') } else { 'Never' })
                    }
                    if ($IL -ge 2) {
                        $r['Email'] = (Format-PveValue (Get-PveProp $_ 'email'))
                        $r['API Tokens'] = @(Get-PveProp $_ 'tokens' | Where-Object { $_ }).Count
                    }
                    [pscustomobject]$r
                })
            Write-PveTable -InputObject $rows -Name 'Users'
        }

        $tokens = @($acc.Users | ForEach-Object {
                $u = $_.userid
                foreach ($t in @(Get-PveProp $_ 'tokens')) {
                    if (-not $t) { continue }
                    $exp = ConvertFrom-PveEpoch (Get-PveProp $t 'expire') -AsDate
                    [pscustomobject][ordered]@{
                        'Token' = "$u!$($t.tokenid)"; 'Privilege Separation' = (Format-PveBool (Get-PveProp $t 'privsep') -Default $true)
                        'Expires' = $(if ($exp) { $exp.ToString('yyyy-MM-dd') } else { 'Never' }); 'Comment' = (Format-PveValue (Get-PveProp $t 'comment'))
                    }
                }
            })
        if ($IL -ge 2 -and $tokens.Count) {
            Section -Style Heading2 'API Tokens' {
                Set-PveStyle -Rows $tokens -Filter { $_.'Privilege Separation' -eq 'No' } -Style Warning -Property 'Privilege Separation'
                Write-PveTable -InputObject $tokens -Name 'API Tokens'
            }
        }

        if ($acc.Groups.Count) {
            Section -Style Heading2 'Groups' {
                $rows = @($acc.Groups | ForEach-Object {
                        [pscustomobject][ordered]@{ 'Group' = $_.groupid; 'Members' = (Format-PveValue ((Get-PveProp $_ 'users') -replace ',', ', ')); 'Comment' = (Format-PveValue (Get-PveProp $_ 'comment')) }
                    })
                Write-PveTable -InputObject $rows -Name 'Groups'
            }
        }

        if ($IL -ge 2) {
            Section -Style Heading2 'Permissions' {
                $rows = @($acc.ACL | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Path' = $_.path; 'Type' = $_.type; 'User / Group / Token' = $_.ugid; 'Role' = $_.roleid
                            'Propagate' = (Format-PveBool (Get-PveProp $_ 'propagate') -Default $true)
                        }
                    })
                if ($rows.Count -eq 0) { Paragraph 'No ACL entries are defined (root@pam has full access by default).' }
                Write-PveTable -InputObject $rows -Name 'Access Control List'
            }
        }

        if ($IL -ge 3) {
            $roles = @($acc.Roles | Where-Object { $script:Cfg.Options.ShowBuiltInRoles -or $IL -ge 5 -or -not (Test-PveTrue (Get-PveProp $_ 'special')) })
            if ($roles.Count) {
                Section -Style Heading2 'Roles' {
                    $rows = @($roles | ForEach-Object {
                            [pscustomobject][ordered]@{
                                'Role' = $_.roleid; 'Built-in' = (Format-PveBool (Get-PveProp $_ 'special'))
                                'Privileges' = (Format-PveValue ((Get-PveProp $_ 'privs') -replace ',', ', '))
                            }
                        })
                    Write-PveTable -InputObject $rows -Name 'Roles' -ColumnWidths 20, 10, 70
                }
            }
        }
    }
}

function Write-PveGuestSection {
    param([ValidateSet('qemu', 'lxc')][string]$Type)
    $isVm = ($Type -eq 'qemu')
    $IL = $(if ($isVm) { $script:Cfg.InfoLevel.VM } else { $script:Cfg.InfoLevel.Container })
    $guests = @($(if ($isVm) { $script:Pve.VMs } else { $script:Pve.Containers }))
    if ($IL -lt 1 -or $guests.Count -eq 0) { return }
    $title = $(if ($isVm) { 'Virtual Machines' } else { 'Containers' })
    $th = $script:Cfg.Thresholds
    $hcCfg = $(if ($isVm) { $script:Cfg.HealthCheck.VM } else { $script:Cfg.HealthCheck.Container })

    Section -Style Heading1 $title {
        Paragraph "This section documents the $($title.ToLower()) in the environment."
        BlankLine
        $nonTpl = @($guests | Where-Object { -not $_.Template })
        $running = @($nonTpl | Where-Object Status -eq 'running')
        $summary = [pscustomobject][ordered]@{
            "Total $title"            = $nonTpl.Count
            'Running'                 = $running.Count
            'Stopped'                 = ($nonTpl.Count - $running.Count)
            'Templates'               = @($guests | Where-Object Template).Count
            'vCPUs (all / running)'   = "$(($nonTpl | Measure-Object CPUs -Sum).Sum) / $(($running | Measure-Object CPUs -Sum).Sum)"
            'Memory (all / running)'  = "$(Format-PveBytes ($nonTpl | Measure-Object MaxMem -Sum).Sum) / $(Format-PveBytes ($running | Measure-Object MaxMem -Sum).Sum)"
            'Provisioned Disk'        = (Format-PveBytes ($nonTpl | Measure-Object MaxDisk -Sum).Sum)
        }
        Write-PveTable -InputObject $summary -Name "$title Summary" -List

        if ($IL -ge 2) {
            BlankLine
            $rows = @($guests | ForEach-Object {
                    [pscustomobject][ordered]@{
                        'VMID' = $_.VMID; 'Name' = $_.Name; 'Node' = $_.Node
                        'Status' = $(if ($_.Template) { 'template' } else { $_.Status })
                        'vCPU' = $_.CPUs; 'Memory' = (Format-PveBytes $_.MaxMem); 'Disk' = (Format-PveBytes $_.MaxDisk)
                        'HA' = (Format-PveValue $_.HAState); 'Tags' = (Format-PveValue $_.Tags)
                    }
                })
            if ($hcCfg.PowerState) { Set-PveStyle -Rows $rows -Filter { $_.Status -eq 'stopped' } -Style Info -Property 'Status' }
            Write-PveTable -InputObject $rows -Name "$title Inventory"
        }

        if ($IL -ge 3) {
            foreach ($g in $guests) {
                Section -Style Heading2 "$($g.VMID) - $($g.Name)" {
                    $c = $g.Config
                    if ($isVm) {
                        $mem = "$(Get-PveProp $c 'memory')"
                        if ($mem -match '=') { $mem = (ConvertFrom-PvePropertyString $mem)['current'] }
                        $gen = [ordered]@{
                            'VMID' = $g.VMID; 'Name' = $g.Name; 'Node' = $g.Node
                            'Status' = $(if ($g.Template) { 'template' } else { $g.Status }); 'Uptime' = (Format-PveUptime $g.Uptime)
                            'OS Type' = (Format-PveValue (Get-PveProp $c 'ostype')); 'Guest OS (agent)' = (Format-PveValue $g.GuestOS)
                            'IP Addresses (agent)' = (Format-PveValue $g.GuestIPs)
                            'BIOS' = $(if (Get-PveProp $c 'bios') { $c.bios } else { 'seabios' }); 'Machine' = (Format-PveValue (Get-PveProp $c 'machine'))
                            'CPU Type' = (Format-PveValue (Get-PveProp $c 'cpu'))
                            'Sockets x Cores' = "$($g.Sockets) x $($g.Cores) ($($g.Sockets * $g.Cores) vCPU)"
                            'Memory' = $(if ($mem) { "$mem MiB" } else { '--' }); 'Balloon (min)' = $(if ($null -ne (Get-PveProp $c 'balloon')) { "$($c.balloon) MiB" } else { 'Default' })
                            'NUMA' = (Format-PveBool (Get-PveProp $c 'numa')); 'SCSI Controller' = (Format-PveValue (Get-PveProp $c 'scsihw'))
                            'Boot Order' = (Format-PveValue ((Get-PveProp $c 'boot') -replace '^order=', '' -replace ';', ', '))
                            'Start at Boot' = (Format-PveBool (Get-PveProp $c 'onboot')); 'Startup Order' = (Format-PveValue (Get-PveProp $c 'startup'))
                            'QEMU Guest Agent' = $(if ($g.AgentEnabled) { 'Enabled' } else { 'Disabled' }); 'Protection' = (Format-PveBool (Get-PveProp $c 'protection'))
                            'HA State' = (Format-PveValue $g.HAState); 'Lock' = (Format-PveValue $g.Lock); 'Tags' = (Format-PveValue $g.Tags)
                        }
                        if ($IL -ge 4) { $gen['Hotplug'] = (Format-PveValue (Get-PveProp $c 'hotplug')); $gen['Notes'] = (Format-PveValue (Get-PveProp $c 'description')) }
                        $gen = [pscustomobject]$gen
                        if ($hcCfg.GuestAgent -and -not $g.Template) { Set-PveStyle -Rows $gen -Filter { $_.'QEMU Guest Agent' -eq 'Disabled' } -Style Warning -Property 'QEMU Guest Agent' }
                        if ($hcCfg.Lock) { Set-PveStyle -Rows $gen -Filter { $_.Lock -ne '--' } -Style Warning -Property 'Lock' }
                        Write-PveTable -InputObject $gen -Name "General - $($g.VMID) $($g.Name)" -List

                        if ($g.Disks.Count) {
                            BlankLine
                            $rows = @($g.Disks | Sort-Object Slot | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Device' = $_.Slot; 'Type' = $(if ($_.IsCdRom) { 'CD/DVD' } elseif ($_.Slot -match 'efidisk') { 'EFI' } elseif ($_.Slot -match 'tpmstate') { 'TPM' } else { 'Disk' })
                                        'Storage' = $_.Storage; 'Volume' = (Format-PveValue $_.Volume); 'Size' = (Format-PveValue $_.Size)
                                        'Cache' = $(if ($_.IsCdRom) { '--' } elseif ($_.Cache) { $_.Cache } else { 'Default (none)' })
                                        'Discard' = $(if ($_.IsCdRom) { '--' } else { Format-PveBool $_.Discard })
                                        'IO Thread' = $(if ($_.IsCdRom) { '--' } else { Format-PveBool $_.IOThread })
                                        'Backup' = $(if ($_.IsCdRom) { '--' } else { Format-PveBool $_.Backup -Default $true })
                                    }
                                })
                            if ($hcCfg.CdRom) { Set-PveStyle -Rows $rows -Filter { $_.Type -eq 'CD/DVD' -and $_.Volume -notin @('none', 'cdrom', '--') } -Style Warning -Property 'Volume' }
                            if ($hcCfg.DiskBus) { Set-PveStyle -Rows $rows -Filter { $_.Type -eq 'Disk' -and $_.Device -match '^(ide|sata)' } -Style Info -Property 'Device' }
                            Set-PveStyle -Rows $rows -Filter { $_.Backup -eq 'No' } -Style Warning -Property 'Backup'
                            Write-PveTable -InputObject $rows -Name "Hard Disks - $($g.VMID) $($g.Name)"
                        }
                        if ($g.Nics.Count) {
                            BlankLine
                            $rows = @($g.Nics | Sort-Object Slot | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Device' = $_.Slot; 'Model' = (Format-PveValue $_.Model); 'MAC Address' = (Format-PveValue $_.MAC)
                                        'Bridge' = (Format-PveValue $_.Bridge); 'VLAN' = (Format-PveValue $_.VLAN)
                                        'Firewall' = (Format-PveBool $_.Firewall); 'Rate Limit' = $(if ($_.Rate) { "$($_.Rate) MB/s" } else { '--' })
                                        'Link Down' = (Format-PveBool $_.LinkDown)
                                    }
                                })
                            if ($hcCfg.NicModel) { Set-PveStyle -Rows $rows -Filter { $_.Model -ne 'virtio' } -Style Info -Property 'Model' }
                            Set-PveStyle -Rows $rows -Filter { $_.'Link Down' -eq 'Yes' } -Style Warning -Property 'Link Down'
                            Write-PveTable -InputObject $rows -Name "Network Adapters - $($g.VMID) $($g.Name)"
                        }
                        if ($g.Unused.Count) {
                            BlankLine
                            $rows = @($g.Unused | ForEach-Object { $kv = $_ -split ' = ', 2; [pscustomobject][ordered]@{ 'Device' = $kv[0]; 'Volume' = $kv[1] } })
                            if ($hcCfg.UnusedDisks) { Set-PveStyle -Rows $rows -Filter { $true } -Style Warning }
                            Write-PveTable -InputObject $rows -Name "Unused Disks - $($g.VMID) $($g.Name)" -ColumnWidths 25, 75
                        }
                        if ($IL -ge 4) {
                            if ($g.Passthrough.Count) {
                                BlankLine
                                Write-PveTable -InputObject @($g.Passthrough | ForEach-Object { [pscustomobject][ordered]@{ 'Device' = $_.Device; 'Configuration' = $_.Value } }) -Name "Passthrough Devices - $($g.VMID) $($g.Name)" -ColumnWidths 25, 75
                            }
                            $ci = @($c.PSObject.Properties | Where-Object { $_.Name -match '^(ciuser|citype|ipconfig\d+|nameserver|searchdomain|cicustom|ciupgrade|sshkeys)$' })
                            if ($ci.Count) {
                                BlankLine
                                Write-PveTable -InputObject @($ci | ForEach-Object { [pscustomobject][ordered]@{ 'Setting' = $_.Name; 'Value' = $(if ($_.Name -eq 'sshkeys') { '(configured)' } else { "$($_.Value)" }) } }) -Name "Cloud-Init - $($g.VMID) $($g.Name)" -ColumnWidths 30, 70
                            }
                        }
                    }
                    else {
                        $feat = Get-PveProp $c 'features'
                        $gen = [ordered]@{
                            'VMID' = $g.VMID; 'Hostname' = $g.Name; 'Node' = $g.Node
                            'Status' = $(if ($g.Template) { 'template' } else { $g.Status }); 'Uptime' = (Format-PveUptime $g.Uptime)
                            'OS Type' = (Format-PveValue (Get-PveProp $c 'ostype')); 'Architecture' = (Format-PveValue (Get-PveProp $c 'arch'))
                            'Unprivileged' = (Format-PveBool (Get-PveProp $c 'unprivileged'))
                            'Cores' = $(if (Get-PveProp $c 'cores') { $c.cores } else { 'Unlimited' }); 'CPU Limit' = (Format-PveValue (Get-PveProp $c 'cpulimit'))
                            'Memory' = "$(Get-PveProp $c 'memory') MiB"; 'Swap' = "$(Get-PveProp $c 'swap') MiB"
                            'IP Addresses' = (Format-PveValue $g.GuestIPs)
                            'DNS' = (Format-PveValue (@((Get-PveProp $c 'nameserver'), (Get-PveProp $c 'searchdomain')) | Where-Object { $_ }))
                            'Features' = (Format-PveValue ($feat -replace ',', ', '))
                            'Start at Boot' = (Format-PveBool (Get-PveProp $c 'onboot')); 'Startup Order' = (Format-PveValue (Get-PveProp $c 'startup'))
                            'Protection' = (Format-PveBool (Get-PveProp $c 'protection')); 'HA State' = (Format-PveValue $g.HAState)
                            'Lock' = (Format-PveValue $g.Lock); 'Tags' = (Format-PveValue $g.Tags)
                        }
                        if ($IL -ge 4) { $gen['Notes'] = (Format-PveValue (Get-PveProp $c 'description')) }
                        $gen = [pscustomobject]$gen
                        if ($hcCfg.Privileged -and -not $g.Template) { Set-PveStyle -Rows $gen -Filter { $_.Unprivileged -eq 'No' } -Style Warning -Property 'Unprivileged' }
                        if ($hcCfg.Lock) { Set-PveStyle -Rows $gen -Filter { $_.Lock -ne '--' } -Style Warning -Property 'Lock' }
                        Write-PveTable -InputObject $gen -Name "General - $($g.VMID) $($g.Name)" -List

                        if ($g.Disks.Count) {
                            BlankLine
                            $rows = @($g.Disks | Sort-Object @{ Expression = { if ($_.Slot -eq 'rootfs') { 0 } else { 1 } } }, Slot | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Mount' = $_.Slot; 'Path' = (Format-PveValue $_.MountPoint); 'Storage' = $_.Storage; 'Volume' = (Format-PveValue $_.Volume)
                                        'Size' = (Format-PveValue $_.Size); 'Backup' = $(if ($_.Slot -eq 'rootfs') { 'Yes' } else { Format-PveBool $_.Backup })
                                        'Read Only' = (Format-PveBool $_.ReadOnly)
                                    }
                                })
                            Write-PveTable -InputObject $rows -Name "Mount Points - $($g.VMID) $($g.Name)"
                        }
                        if ($g.Nics.Count) {
                            BlankLine
                            $rows = @($g.Nics | Sort-Object Slot | ForEach-Object {
                                    [pscustomobject][ordered]@{
                                        'Device' = $_.Slot; 'Name' = (Format-PveValue $_.Name); 'Bridge' = (Format-PveValue $_.Bridge); 'VLAN' = (Format-PveValue $_.VLAN)
                                        'IPv4' = (Format-PveValue $_.IP); 'Gateway' = (Format-PveValue $_.Gateway); 'IPv6' = (Format-PveValue $_.IP6)
                                        'MAC Address' = (Format-PveValue $_.MAC); 'Firewall' = (Format-PveBool $_.Firewall)
                                    }
                                })
                            Write-PveTable -InputObject $rows -Name "Network Interfaces - $($g.VMID) $($g.Name)"
                        }
                        if ($IL -ge 4 -and $g.Passthrough.Count) {
                            BlankLine
                            Write-PveTable -InputObject @($g.Passthrough | ForEach-Object { [pscustomobject][ordered]@{ 'Device' = $_.Device; 'Configuration' = $_.Value } }) -Name "Device Passthrough - $($g.VMID) $($g.Name)" -ColumnWidths 25, 75
                        }
                    }

                    if ($script:Cfg.Options.ShowVMSnapshots -and $g.Snapshots.Count) {
                        BlankLine
                        $rows = @($g.Snapshots | Sort-Object Created | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Snapshot' = $_.Name; 'Created' = $(if ($_.Created) { $_.Created.ToString('yyyy-MM-dd HH:mm') } else { '--' })
                                    'Age (days)' = $(if ($_.Created) { [math]::Floor(((Get-Date) - $_.Created).TotalDays) } else { '--' })
                                    'Includes RAM' = $_.VMState; 'Parent' = (Format-PveValue $_.Parent); 'Description' = (Format-PveValue $_.Description)
                                }
                            })
                        if ($hcCfg.Snapshots) { Set-PveStyle -Rows $rows -Filter { $_.'Age (days)' -ne '--' -and [int]$_.'Age (days)' -gt $th.SnapshotAgeDays } -Style Warning -Property 'Age (days)' }
                        Write-PveTable -InputObject $rows -Name "Snapshots - $($g.VMID) $($g.Name)"
                    }

                    if ($IL -ge 5 -and $c) {
                        BlankLine
                        $kv = @(Get-PveKeyValueRows -Object $c -Exclude @('digest', 'sshkeys'))
                        Write-PveTable -InputObject $kv -Name "Full Configuration - $($g.VMID) $($g.Name)" -ColumnWidths 30, 70
                    }
                }
            }
        }
    }
}
#endregion

#region ---------------------------------------------------------------- Main
# --- Configuration
$script:Cfg = ConvertTo-PveHashtable ($script:DefaultConfigJson | ConvertFrom-Json)

if (-not $OutputFolderPath) {
    if ($IsLinux -or $IsMacOS) { $OutputFolderPath = Join-Path $HOME 'AsBuiltReport' } else { $OutputFolderPath = 'C:\temp' }
}

if ($GenerateConfig) {
    if (-not $ReportConfigFilePath) { $ReportConfigFilePath = Join-Path $OutputFolderPath 'Proxmox.VE.AsBuiltReport.json' }
    $dir = Split-Path -Path $ReportConfigFilePath -Parent
    if ($dir -and -not (Test-Path $dir)) { $null = New-Item -Path $dir -ItemType Directory -Force }
    $script:DefaultConfigJson | Set-Content -Path $ReportConfigFilePath -Encoding UTF8
    Write-Host "Default report configuration written to $ReportConfigFilePath" -ForegroundColor Green
    return
}

if ($ReportConfigFilePath) {
    if (-not (Test-Path $ReportConfigFilePath)) { throw "Report configuration file not found: $ReportConfigFilePath" }
    $userCfg = ConvertTo-PveHashtable (Get-Content -Path $ReportConfigFilePath -Raw | ConvertFrom-Json)
    $script:Cfg = Merge-PveConfig -Base $script:Cfg -Override $userCfg
    Write-PveLog "Loaded report configuration from $ReportConfigFilePath"
}
$script:ApiTimeoutSec = $ApiTimeoutSec
$script:Findings = New-Object System.Collections.Generic.List[object]
$script:SectionErrors = 0

# --- PScribo
if (-not (Get-Module -ListAvailable -Name PScribo)) {
    Write-PveLog 'PScribo module not found - installing for the current user'
    try {
        if ($PSVersionTable.PSVersion.Major -lt 6) { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 }
        Install-Module -Name PScribo -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    }
    catch { throw "PScribo is required. Install it with 'Install-Module PScribo' and re-run. ($($_.Exception.Message))" }
}
Import-Module PScribo -ErrorAction Stop

if (-not (Test-Path $OutputFolderPath)) { $null = New-Item -Path $OutputFolderPath -ItemType Directory -Force }

# --- Connect & collect
Initialize-PveTls
Write-PveLog "Connecting to https://$($Target):$Port"
$ver = Connect-PveApi
Write-PveLog "Connected as $script:PveAuthUser - Proxmox VE $($ver.version)"

$script:Pve = Get-PveData
if ($EnableHealthCheck) {
    Write-PveLog 'Running health checks'
    Invoke-PveHealthAnalysis
    Write-PveLog "Health checks complete: $($script:Findings.Count) finding(s)"
}

# --- Build the report
$clusterLabel = $(if ($script:Pve.Cluster) { $script:Pve.Cluster.name } else { ($script:Pve.Nodes | Select-Object -First 1).Name })
$fileName = "$($script:Cfg.Report.Name) - $clusterLabel" -replace '[\\/:*?"<>|]', '_'
if ($Timestamp) { $fileName += " - $(Get-Date -Format 'yyyy-MM-dd_HH-mm-ss')" }

Write-PveLog 'Generating report document'
$document = Document -Name $fileName {
    DocumentOption -EnableSectionNumbering -PageSize $PageSize -DefaultFont 'Arial' -MarginLeftAndRight 71 -MarginTopAndBottom 71 -Orientation Portrait

    Style -Name 'Title' -Size 24 -Color '005B80' -Align Center
    Style -Name 'Title2' -Size 18 -Color '00A0C6' -Align Center
    Style -Name 'Title3' -Size 12 -Color '00A0C6' -Align Left
    Style -Name 'Heading1' -Size 16 -Color '005B80'
    Style -Name 'Heading2' -Size 14 -Color '005B80'
    Style -Name 'Heading3' -Size 12 -Color '005B80'
    Style -Name 'Heading4' -Size 11 -Color '005B80'
    Style -Name 'Normal' -Size 10 -Color '565656' -Default
    Style -Name 'Caption' -Size 10 -Color '565656' -Italic -Align Left
    Style -Name 'Header' -Size 10 -Color '565656' -Align Center
    Style -Name 'Footer' -Size 10 -Color '565656' -Align Center
    Style -Name 'TOC' -Size 16 -Color '005B80'
    Style -Name 'TableDefaultHeading' -Size 10 -Color 'FAFAFA' -BackgroundColor '005B80'
    Style -Name 'TableDefaultRow' -Size 10 -Color '565656'
    Style -Name 'Critical' -Size 10 -Color '565656' -BackgroundColor 'FEDDD7'
    Style -Name 'Warning' -Size 10 -Color '565656' -BackgroundColor 'FFF4C7'
    Style -Name 'Info' -Size 10 -Color '565656' -BackgroundColor 'E3F5FC'
    Style -Name 'OK' -Size 10 -Color '565656' -BackgroundColor 'DFF0D0'
    TableStyle -Id 'TableDefaultStyle' -HeaderStyle 'TableDefaultHeading' -RowStyle 'TableDefaultRow' -BorderColor '005B80' -Align Left -CaptionStyle 'Caption' -CaptionLocation Below -BorderWidth 0.25 -PaddingTop 1 -PaddingBottom 1.5 -PaddingLeft 2 -PaddingRight 2 -Default

    if ($script:Cfg.Report.ShowHeaderFooter) {
        Header -Default { Paragraph -Style Header "$($script:Cfg.Report.Name) - $clusterLabel" }
        Footer -Default { Paragraph -Style Footer "Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') - v$($script:Cfg.Report.Version)" }
    }

    # Cover page
    BlankLine -Count 11
    Paragraph -Style Title $script:Cfg.Report.Name
    if ($CompanyName) { BlankLine; Paragraph -Style Title2 $CompanyName }
    BlankLine -Count 3
    $cover = [pscustomobject][ordered]@{
        'Environment'  = $(if ($script:Pve.Cluster) { "Cluster: $clusterLabel" } else { "Standalone host: $clusterLabel" })
        'Target'       = "$($Target):$Port"
        'PVE Version'  = $script:Pve.Version.version
        'Report Date'  = (Get-Date -Format 'MMMM d, yyyy')
        'Prepared By'  = $(if ($env:USERNAME) { $env:USERNAME } elseif ($env:USER) { $env:USER } else { '--' })
        'Status'       = $script:Cfg.Report.Status
    }
    Table -Name 'Cover Page' -List -ColumnWidths 35, 65 -InputObject $cover
    PageBreak

    if ($script:Cfg.Report.ShowTableOfContents) {
        TOC -Name 'Table of Contents'
        PageBreak
    }

    if ($EnableHealthCheck) { Invoke-PveReportSection 'Health Check Summary' { Write-PveHealthSummarySection }; PageBreak }
    Invoke-PveReportSection 'Cluster' { Write-PveClusterSection }
    Invoke-PveReportSection 'Nodes' { Write-PveNodeSection }
    Invoke-PveReportSection 'Storage' { Write-PveStorageSection }
    Invoke-PveReportSection 'Ceph' { Write-PveCephSection }
    Invoke-PveReportSection 'High Availability' { Write-PveHASection }
    Invoke-PveReportSection 'Replication' { Write-PveReplicationSection }
    Invoke-PveReportSection 'Backup' { Write-PveBackupSection }
    Invoke-PveReportSection 'Resource Pools' { Write-PvePoolSection }
    Invoke-PveReportSection 'SDN' { Write-PveSdnSection }
    Invoke-PveReportSection 'Firewall' { Write-PveFirewallSection }
    Invoke-PveReportSection 'Access Control' { Write-PveAccessSection }
    Invoke-PveReportSection 'Virtual Machines' { Write-PveGuestSection -Type qemu }
    Invoke-PveReportSection 'Containers' { Write-PveGuestSection -Type lxc }
}

$files = $document | Export-Document -Path $OutputFolderPath -Format $Format -Options @{ TextWidth = 240 } -PassThru
if ($ExportJson) {
    $jsonPath = Join-Path $OutputFolderPath "$fileName.json"
    $script:Pve | ConvertTo-Json -Depth 12 | Set-Content -Path $jsonPath -Encoding UTF8
    Write-PveLog "Raw data exported to $jsonPath"
}

Write-Host ''
if ($script:SectionErrors) { Write-Host "Report generated with $script:SectionErrors section error(s) - see warnings above." -ForegroundColor Yellow }
else { Write-Host 'Report generation complete.' -ForegroundColor Green }
foreach ($f in @($files)) { if ($f) { Write-Host "  $f" -ForegroundColor Green } }
if ($EnableHealthCheck) {
    $c = @($script:Findings | Where-Object Severity -eq 'Critical').Count
    $w = @($script:Findings | Where-Object Severity -eq 'Warning').Count
    Write-Host ("  Health checks: {0} critical, {1} warning, {2} info" -f $c, $w, ($script:Findings.Count - $c - $w)) -ForegroundColor Yellow
}
#endregion
