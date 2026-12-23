<#
.SYNOPSIS
    Generates an As-Built report for HPE Morpheus VM Essentials (VME).

.DESCRIPTION
    Connects to the VM Essentials Manager REST API (Morpheus API, HTTPS 443) and documents:
      - VME Manager appliance (version, health of CPU/memory/database/search/queues, settings)
      - License (tier, term, limits and current usage)
      - Clouds and Groups
      - Clusters (status, hosts, datastores, affinity groups, configuration)
      - Hosts (hardware, OS, utilisation, agent, network interfaces, volumes)
      - Storage (datastores, storage servers)
      - Networking (networks, IP pools, domains)
      - Virtual Machines / Instances (configuration, disks, NICs, snapshots)
      - Backups (settings, jobs, protected workloads, recent results, unprotected VMs)
      - Access Control (users, roles, user groups), Policies
      - Library (virtual images, service plans) and open alarms

    Modelled on AsBuiltReport.VMware.vSphere and New-ProxmoxAsBuiltReport.ps1:
      - InfoLevel 0-5 per section (0 Disabled, 1 Summary, 2 Advanced Summary, 3 Detailed,
        4 Advanced Detailed, 5 Comprehensive)
      - Optional health checks (-EnableHealthCheck): highlighted cells + Health Check Summary
      - HTML / Word / Text output through PScribo
      - Optional JSON report configuration (-GenerateConfig creates a default one)

    The script is read-only (GET requests only, plus the OAuth token request).
    A user with a read-only role across all clouds/groups is enough; anything the account
    cannot read is skipped (run with -Verbose to see which calls were refused).
    Works with Windows PowerShell 5.1 and PowerShell 7.x.

.PARAMETER Target
    VM Essentials Manager FQDN or IP (the URL you log into, without https://).

.PARAMETER Port
    HTTPS port. Default 443.

.PARAMETER Username
    VME user. For a sub-tenant user use "subdomain\username". Prompted for if omitted.

.PARAMETER Password
    Password for -Username (plain text, for menu/automation use). Prompted for if omitted.

.PARAMETER Credential
    PSCredential alternative to -Username/-Password.

.PARAMETER ApiToken
    Existing API access token (User Settings > API Access) instead of username/password.

.PARAMETER Format
    One or more of Html, Word, Text. Default Html, Word.

.PARAMETER OutputFolderPath
    Folder for the report. Default C:\temp (or ~/AsBuiltReport on Linux/macOS).

.PARAMETER ReportConfigFilePath
    Optional JSON configuration (InfoLevels, health checks, thresholds). Missing keys use defaults.

.PARAMETER GenerateConfig
    Writes the default JSON configuration to -ReportConfigFilePath (or the output folder) and exits.

.PARAMETER EnableHealthCheck
    Runs health checks, highlights findings and adds a Health Check Summary section.

.PARAMETER ExportJson
    Also saves all raw collected API data as JSON next to the report.

.PARAMETER StrictCertificateCheck
    Validate the manager's TLS certificate. By default it is NOT validated (self-signed is common).

.EXAMPLE
    .\New-VMEssentialsAsBuiltReport.ps1 -Target vme01.lab.local -Username admin -Password 'P@ss' -EnableHealthCheck

.EXAMPLE
    .\New-VMEssentialsAsBuiltReport.ps1 -Target vme01.lab.local -ApiToken 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx' -Format Html -CompanyName 'Contoso'

.NOTES
    Version : 1.0.1
    Requires: PScribo module (installed automatically for the current user if missing)
#>
[CmdletBinding(DefaultParameterSetName = 'Password')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Password', Position = 0)]
    [Parameter(Mandatory, ParameterSetName = 'Credential', Position = 0)]
    [Parameter(Mandatory, ParameterSetName = 'Token', Position = 0)]
    [string]$Target,

    [ValidateRange(1, 65535)]
    [int]$Port = 443,

    [Parameter(ParameterSetName = 'Password')]
    [string]$Username,

    [Parameter(ParameterSetName = 'Password')]
    [string]$Password,

    [Parameter(Mandatory, ParameterSetName = 'Credential')]
    [System.Management.Automation.PSCredential]$Credential,

    [Parameter(Mandatory, ParameterSetName = 'Token')]
    [string]$ApiToken,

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
    [int]$ApiTimeoutSec = 120
)

Set-StrictMode -Off
$ErrorActionPreference = 'Stop'
$script:ParamSet = $PSCmdlet.ParameterSetName
$script:ScriptVersion = '1.0.1'

#region ---------------------------------------------------------------- Default configuration
$script:DefaultConfigJson = @'
{
    "Report": {
        "Name": "HPE VM Essentials As Built Report",
        "Version": "1.0",
        "Status": "Released",
        "ShowTableOfContents": true,
        "ShowHeaderFooter": true,
        "ShowTableCaptions": true
    },
    "Options": {
        "Clusters": ["*"],
        "ShowVMSnapshots": true,
        "ShowLicenseKeys": false,
        "BackupResultDays": 7,
        "MaxAlarms": 100
    },
    "InfoLevel": {
        "Appliance": 3,
        "License": 2,
        "Cloud": 2,
        "Cluster": 3,
        "Host": 3,
        "Storage": 3,
        "Network": 2,
        "VM": 2,
        "Backup": 3,
        "Access": 2,
        "Policy": 2,
        "Library": 1,
        "Alarm": 2
    },
    "HealthCheck": {
        "Appliance": { "Health": true, "Settings": true },
        "License": { "Expiry": true, "Limits": true },
        "Cloud": { "Status": true, "Sync": true },
        "Cluster": { "Status": true, "Redundancy": true },
        "Host": { "PowerState": true, "Status": true, "Resources": true, "Agent": true },
        "Storage": { "Capacity": true, "Online": true },
        "VM": { "PowerState": true, "Snapshots": true, "BackupCoverage": true },
        "Backup": { "Enabled": true, "Jobs": true, "Results": true },
        "Access": { "LockedUsers": true },
        "Alarm": { "Open": true }
    },
    "Thresholds": {
        "StorageWarningPercent": 75,
        "StorageCriticalPercent": 90,
        "MemoryWarningPercent": 90,
        "CpuWarningPercent": 85,
        "SnapshotAgeDays": 7,
        "LicenseExpiryDays": 60,
        "LicenseUsageWarningPercent": 90,
        "CloudSyncHours": 24
    }
}
'@
#endregion

#region ---------------------------------------------------------------- Generic helpers
function ConvertTo-VmeHashtable {
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [string] -or $InputObject.GetType().IsValueType) { return $InputObject }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $h = @{}
        foreach ($k in $InputObject.Keys) { $h[$k] = ConvertTo-VmeHashtable $InputObject[$k] }
        return $h
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $h = @{}
        foreach ($p in $InputObject.PSObject.Properties) { $h[$p.Name] = ConvertTo-VmeHashtable $p.Value }
        return $h
    }
    if ($InputObject -is [System.Collections.IEnumerable]) {
        return , @($InputObject | ForEach-Object { ConvertTo-VmeHashtable $_ })
    }
    return $InputObject
}

function Merge-VmeConfig {
    param([hashtable]$Base, [hashtable]$Override)
    foreach ($k in @($Override.Keys)) {
        if ($Base.ContainsKey($k) -and $Base[$k] -is [hashtable] -and $Override[$k] -is [hashtable]) {
            $null = Merge-VmeConfig -Base $Base[$k] -Override $Override[$k]
        }
        else { $Base[$k] = $Override[$k] }
    }
    return $Base
}

function Get-VmeProp {
    # Safe (nested) property read: Get-VmeProp $obj 'zone.name'
    param($Object, [string]$Name)
    $cur = $Object
    foreach ($part in ($Name -split '\.')) {
        if ($null -eq $cur) { return $null }
        if ($cur -is [System.Collections.IDictionary]) { $cur = $cur[$part]; continue }
        $p = $cur.PSObject.Properties[$part]
        if ($p) { $cur = $p.Value } else { return $null }
    }
    return $cur
}

function Format-VmeBytes {
    param($Bytes)
    if ($null -eq $Bytes -or "$Bytes" -eq '') { return '--' }
    $b = 0.0
    if (-not [double]::TryParse("$Bytes", [Globalization.NumberStyles]::Any, [cultureinfo]::InvariantCulture, [ref]$b)) { return "$Bytes" }
    if ($b -ge 1PB) { return [string]::Format([cultureinfo]::InvariantCulture, '{0:0.00} PiB', $b / 1PB) }
    if ($b -ge 1TB) { return [string]::Format([cultureinfo]::InvariantCulture, '{0:0.00} TiB', $b / 1TB) }
    if ($b -ge 1GB) { return [string]::Format([cultureinfo]::InvariantCulture, '{0:0.00} GiB', $b / 1GB) }
    if ($b -ge 1MB) { return [string]::Format([cultureinfo]::InvariantCulture, '{0:0.00} MiB', $b / 1MB) }
    if ($b -ge 1KB) { return [string]::Format([cultureinfo]::InvariantCulture, '{0:0} KiB', $b / 1KB) }
    return [string]::Format([cultureinfo]::InvariantCulture, '{0:0} B', $b)
}

function Get-VmePercent {
    param($Used, $Total)
    $u = 0.0; $t = 0.0
    $ok1 = [double]::TryParse("$Used", [Globalization.NumberStyles]::Any, [cultureinfo]::InvariantCulture, [ref]$u)
    $ok2 = [double]::TryParse("$Total", [Globalization.NumberStyles]::Any, [cultureinfo]::InvariantCulture, [ref]$t)
    if (-not $ok1 -or -not $ok2 -or $t -le 0) { return $null }
    return [math]::Round(100 * $u / $t, 1)
}

function Format-VmePercent {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return '--' }
    return [string]::Format([cultureinfo]::InvariantCulture, '{0:0.0}%', [double]$Value)
}

function ConvertFrom-VmeDate {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return $null }
    if ($Value -is [datetime]) { return $Value.ToLocalTime() }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse("$Value", [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$d)) {
        return $d.ToLocalTime()
    }
    return $null
}

function Format-VmeDate {
    param($Value, [switch]$DateOnly)
    $d = ConvertFrom-VmeDate $Value
    if (-not $d) { return '--' }
    if ($DateOnly) { return $d.ToString('yyyy-MM-dd') }
    return $d.ToString('yyyy-MM-dd HH:mm')
}

function Format-VmeBool {
    param($Value, [bool]$Default = $false)
    if ($null -eq $Value -or "$Value" -eq '') { if ($Default) { return 'Yes' } else { return 'No' } }
    if ("$Value" -in @('1', 'True', 'true', 'yes', 'on')) { return 'Yes' }
    return 'No'
}

function Format-VmeValue {
    param($Value)
    if ($null -eq $Value) { return '--' }
    if ($Value -is [System.Management.Automation.PSCustomObject]) {
        $n = Get-VmeProp $Value 'name'
        if ($n) { return "$n" }
        return ((@($Value.PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" })) -join ', ')
    }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        $items = @($Value | ForEach-Object {
                if ($_ -is [System.Management.Automation.PSCustomObject]) {
                    $n = Get-VmeProp $_ 'name'; if (-not $n) { $n = Get-VmeProp $_ 'value' }
                    if (-not $n) { $n = (@($_.PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ' ') }
                    "$n"
                }
                else { "$_" }
            } | Where-Object { $_ -ne '' })
        if ($items.Count -eq 0) { return '--' }
        return ($items -join ', ')
    }
    if ("$Value" -eq '') { return '--' }
    return "$Value"
}

function Format-VmeNumber {
    param($Value, [int]$Decimals = 2)
    $n = 0.0
    if (-not [double]::TryParse("$Value", [Globalization.NumberStyles]::Any, [cultureinfo]::InvariantCulture, [ref]$n)) { return (Format-VmeValue $Value) }
    return [string]::Format([cultureinfo]::InvariantCulture, "{0:0.$('0' * $Decimals)}", $n)
}

function Get-VmeSlowQueryCount {
    # slowQueries is a list of {count, time, query}; report the number of distinct slow queries
    # and total occurrences instead of dumping the SQL text.
    param($SlowQueries)
    if ($null -eq $SlowQueries) { return '--' }
    if ($SlowQueries -is [string] -or $SlowQueries.GetType().IsValueType) { return "$SlowQueries" }
    $items = @($SlowQueries | Where-Object { $null -ne $_ })
    if ($items.Count -eq 0) { return '0' }
    $total = 0L
    foreach ($q in $items) { $c = 0L; if ([long]::TryParse("$(Get-VmeProp $q 'count')", [ref]$c)) { $total += $c } else { $total++ } }
    return "$($items.Count) distinct ($total occurrences)"
}

function Format-VmeUptime {
    param($Seconds)
    $s = 0L
    if (-not [long]::TryParse("$Seconds", [ref]$s) -or $s -le 0) { return '--' }
    $ts = [TimeSpan]::FromSeconds($s)
    return ('{0}d {1}h {2}m' -f [math]::Floor($ts.TotalDays), $ts.Hours, $ts.Minutes)
}

function Test-VmeClusterFilter {
    param([string]$Name)
    foreach ($f in @($script:Cfg.Options.Clusters)) { if ($Name -like $f) { return $true } }
    return $false
}

function Add-VmeFinding {
    param(
        [ValidateSet('Critical', 'Warning', 'Info')][string]$Severity,
        [string]$Category, [string]$Object, [string]$Finding, [string]$Recommendation
    )
    $rank = 2
    if ($Severity -eq 'Critical') { $rank = 0 } elseif ($Severity -eq 'Warning') { $rank = 1 }
    $o = New-Object -TypeName PSObject
    Add-Member -InputObject $o -MemberType NoteProperty -Name Severity -Value $Severity
    Add-Member -InputObject $o -MemberType NoteProperty -Name Rank -Value $rank
    Add-Member -InputObject $o -MemberType NoteProperty -Name Category -Value ([string]$Category)
    Add-Member -InputObject $o -MemberType NoteProperty -Name Object -Value ([string]$Object)
    Add-Member -InputObject $o -MemberType NoteProperty -Name Finding -Value ([string]$Finding)
    Add-Member -InputObject $o -MemberType NoteProperty -Name Recommendation -Value ([string]$Recommendation)
    $script:Findings.Add($o)
}

function Write-VmeLog {
    param([string]$Message)
    Write-Host ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message) -ForegroundColor Cyan
}
#endregion

#region ---------------------------------------------------------------- VME / Morpheus API
function Initialize-VmeTls {
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        if (-not $StrictCertificateCheck) {
            if (-not ('VmeTrustAllCertsPolicy' -as [type])) {
                Add-Type -TypeDefinition @'
using System.Net;
using System.Security.Cryptography.X509Certificates;
public class VmeTrustAllCertsPolicy : ICertificatePolicy {
    public bool CheckValidationResult(ServicePoint sp, X509Certificate cert, WebRequest req, int problem) { return true; }
}
'@
            }
            [Net.ServicePointManager]::CertificatePolicy = New-Object VmeTrustAllCertsPolicy
        }
    }
}

function Get-VmeRestParams {
    param([int]$TimeoutSec = $script:ApiTimeoutSec)
    $p = @{ TimeoutSec = $TimeoutSec; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        if (-not $StrictCertificateCheck) { $p.SkipCertificateCheck = $true }
    }
    else { $p.UseBasicParsing = $true }
    return $p
}

function Connect-VmeApi {
    $script:VmeBaseUri = "https://{0}:{1}" -f $Target, $Port
    if ($Port -eq 443) { $script:VmeBaseUri = "https://$Target" }

    if ($script:ParamSet -eq 'Token') {
        $token = $ApiToken
        $script:VmeAuthUser = '(API token)'
    }
    else {
        if ($script:ParamSet -eq 'Credential') {
            $user = $Credential.UserName; $pass = $Credential.GetNetworkCredential().Password
        }
        elseif (-not $Username) {
            $c = Get-Credential -Message "VM Essentials Manager credentials for $Target"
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
        $script:VmeAuthUser = $user
        $rp = Get-VmeRestParams
        $body = @{ grant_type = 'password'; scope = 'write'; client_id = 'morph-api'; username = $user; password = $pass }
        try {
            $auth = Invoke-RestMethod @rp -Method Post -Uri "$script:VmeBaseUri/oauth/token" -Body $body -ContentType 'application/x-www-form-urlencoded'
        }
        catch { throw "Authentication to $Target failed: $($_.Exception.Message)" }
        $token = Get-VmeProp $auth 'access_token'
        if (-not $token) { throw "Authentication to $Target failed: no access token returned." }
    }
    $script:VmeHeaders = @{ Authorization = "Bearer $token"; Accept = 'application/json' }

    $who = Invoke-VmeApi -Path '/api/whoami'
    if (-not $who) { throw "Connected to $Target but /api/whoami failed. Check the credentials/token." }
    $u = Get-VmeProp $who 'user.username'
    if ($u) { $script:VmeAuthUser = $u }
    return $who
}

function Invoke-VmeApi {
    <#
        GET a Morpheus API path.
        -Property : name of the list/object property in the response (e.g. 'servers'); omitted = whole response
        Paged lists (responses with meta.total) are followed automatically.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$Property,
        [hashtable]$Query = @{},
        [switch]$NoPaging,
        [int]$PageSize = 250,
        [int]$TimeoutSec = $script:ApiTimeoutSec
    )
    $all = New-Object System.Collections.Generic.List[object]
    $offset = 0
    while ($true) {
        $q = @{}
        foreach ($k in $Query.Keys) { $q[$k] = $Query[$k] }
        if ($Property -and -not $NoPaging) { $q['max'] = $PageSize; $q['offset'] = $offset }
        $qs = (@($q.Keys | Sort-Object | ForEach-Object { '{0}={1}' -f [uri]::EscapeDataString($_), [uri]::EscapeDataString("$($q[$_])") })) -join '&'
        $uri = "$script:VmeBaseUri$Path"
        if ($qs) { $uri = "$uri`?$qs" }

        $p = Get-VmeRestParams -TimeoutSec $TimeoutSec
        $p.Method = 'Get'; $p.Uri = $uri; $p.Headers = $script:VmeHeaders
        try { $r = Invoke-RestMethod @p }
        catch {
            Write-Verbose "API GET $Path failed: $($_.Exception.Message)"
            break
        }
        if (-not $Property) { return $r }
        $items = Get-VmeProp $r $Property
        if ($null -eq $items) { break }
        if ($items -isnot [array]) { return $items }
        foreach ($i in $items) { $all.Add($i) }

        $total = Get-VmeProp $r 'meta.total'
        if ($NoPaging -or $null -eq $total -or $items.Count -eq 0) { break }
        $offset += $items.Count
        if ($offset -ge [long]$total) { break }
    }
    return $all.ToArray()
}
#endregion

#region ---------------------------------------------------------------- Data collection
function Get-VmeData {
    $d = [ordered]@{}
    $d.CollectedAt = Get-Date

    Write-VmeLog 'Collecting appliance, health and license information'
    $d.WhoAmI = $script:WhoAmI
    $d.Health = Invoke-VmeApi -Path '/api/health' -Property 'health'
    $d.Settings = Invoke-VmeApi -Path '/api/appliance-settings' -Property 'applianceSettings'
    $d.License = Invoke-VmeApi -Path '/api/license'
    $d.Alarms = @(Invoke-VmeApi -Path '/api/health/alarms' -Property 'alarms')

    Write-VmeLog 'Collecting clouds, groups and clusters'
    $d.Clouds = @(Invoke-VmeApi -Path '/api/zones' -Property 'zones' | Sort-Object name)
    $d.Groups = @(Invoke-VmeApi -Path '/api/groups' -Property 'groups' | Sort-Object name)
    $allClusters = @(Invoke-VmeApi -Path '/api/clusters' -Property 'clusters' | Sort-Object name)
    $d.Clusters = @($allClusters | Where-Object { Test-VmeClusterFilter $_.name })

    $d.ClusterDatastores = @{}
    $d.ClusterAffinity = @{}
    foreach ($c in $d.Clusters) {
        $d.ClusterDatastores["$($c.id)"] = @(Invoke-VmeApi -Path "/api/clusters/$($c.id)/datastores" -Property 'datastores')
        $d.ClusterAffinity["$($c.id)"] = @(Invoke-VmeApi -Path "/api/clusters/$($c.id)/affinity-groups" -Property 'affinityGroups')
    }

    Write-VmeLog 'Collecting hosts'
    $hosts = @(Invoke-VmeApi -Path '/api/servers' -Property 'servers' -Query @{ vmHypervisor = 'true' } | Sort-Object name)
    # Map host id -> cluster
    $hostCluster = @{}
    foreach ($c in $allClusters) { foreach ($s in @(Get-VmeProp $c 'servers')) { if ($s) { $hostCluster["$($s.id)"] = $c } } }
    $d.HostCluster = $hostCluster
    $filteredClusterIds = @($d.Clusters | ForEach-Object { "$($_.id)" })
    $d.Hosts = @($hosts | Where-Object {
            $hc = $hostCluster["$($_.id)"]
            (-not $hc -and $script:Cfg.Options.Clusters -contains '*') -or ($hc -and "$($hc.id)" -in $filteredClusterIds)
        })

    Write-VmeLog 'Collecting virtual machines and instances'
    $vms = @(Invoke-VmeApi -Path '/api/servers' -Property 'servers' -Query @{ vm = 'true' } | Sort-Object name)
    $hostIds = @($d.Hosts | ForEach-Object { "$($_.id)" })
    $d.VMs = @($vms | Where-Object {
            $ph = "$(Get-VmeProp $_ 'parentServer.id')"
            ($script:Cfg.Options.Clusters -contains '*') -or ($ph -and $ph -in $hostIds)
        })
    $d.Instances = @(Invoke-VmeApi -Path '/api/instances' -Property 'instances' | Sort-Object name)
    # Map server id -> instance
    $serverInstance = @{}
    foreach ($i in $d.Instances) {
        foreach ($sid in @(Get-VmeProp $i 'servers')) { if ($null -ne $sid) { $serverInstance["$sid"] = $i } }
    }
    $d.ServerInstance = $serverInstance

    $d.Snapshots = @{}
    if ($script:Cfg.Options.ShowVMSnapshots -or $EnableHealthCheck) {
        $n = 0
        foreach ($vm in $d.VMs) {
            $n++
            Write-Progress -Activity 'Collecting VM snapshots' -Status $vm.name -PercentComplete (100 * $n / [math]::Max(1, $d.VMs.Count))
            $snaps = @(Invoke-VmeApi -Path "/api/servers/$($vm.id)/snapshots" -Property 'snapshots')
            if ($snaps.Count) { $d.Snapshots["$($vm.id)"] = $snaps }
        }
        Write-Progress -Activity 'Collecting VM snapshots' -Completed
    }

    Write-VmeLog 'Collecting storage and networking'
    $d.Datastores = @(Invoke-VmeApi -Path '/api/datastores' -Property 'datastores' | Sort-Object name)
    $d.StorageServers = @(Invoke-VmeApi -Path '/api/storage-servers' -Property 'storageServers' | Sort-Object name)
    $d.Networks = @(Invoke-VmeApi -Path '/api/networks' -Property 'networks' | Sort-Object name)
    $d.NetworkPools = @(Invoke-VmeApi -Path '/api/networks/pools' -Property 'networkPools' | Sort-Object name)
    $d.NetworkDomains = @(Invoke-VmeApi -Path '/api/networks/domains' -Property 'networkDomains' | Sort-Object name)

    Write-VmeLog 'Collecting backups'
    $d.BackupSettings = Invoke-VmeApi -Path '/api/backup-settings' -Property 'backupSettings'
    $d.BackupJobs = @(Invoke-VmeApi -Path '/api/backups/jobs' -Property 'jobs' | Sort-Object name)
    $d.Backups = @(Invoke-VmeApi -Path '/api/backups' -Property 'backups' | Sort-Object name)
    $d.BackupResults = @(Invoke-VmeApi -Path '/api/backups/results' -Property 'results' -NoPaging -Query @{ max = 500; sort = 'dateCreated'; direction = 'desc' })

    Write-VmeLog 'Collecting access control, policies and library'
    $d.Users = @(Invoke-VmeApi -Path '/api/users' -Property 'users' | Sort-Object username)
    $d.Roles = @(Invoke-VmeApi -Path '/api/roles' -Property 'roles' | Sort-Object authority)
    $d.UserGroups = @(Invoke-VmeApi -Path '/api/user-groups' -Property 'userGroups' | Sort-Object name)
    $d.Policies = @(Invoke-VmeApi -Path '/api/policies' -Property 'policies' | Sort-Object name)
    $d.VirtualImages = @(Invoke-VmeApi -Path '/api/virtual-images' -Property 'virtualImages' -Query @{ filterType = 'User' } | Sort-Object name)
    $d.ServicePlans = @(Invoke-VmeApi -Path '/api/service-plans' -Property 'servicePlans' | Sort-Object name)

    return [pscustomobject]$d
}

function Get-VmeVmRows {
    # Normalised VM objects used by both the health analysis and the report
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($vm in $script:Vme.VMs) {
        $inst = $script:Vme.ServerInstance["$($vm.id)"]
        $hostName = Get-VmeProp $vm 'parentServer.name'
        $cl = $null
        $ph = Get-VmeProp $vm 'parentServer.id'
        if ($null -ne $ph) { $cl = $script:Vme.HostCluster["$ph"] }
        $ip = Get-VmeProp $vm 'internalIp'; if (-not $ip) { $ip = Get-VmeProp $vm 'externalIp' }
        $o = [pscustomobject]@{
            Id         = $vm.id
            Name       = $vm.name
            PowerState = (Get-VmeProp $vm 'powerState')
            Status     = (Get-VmeProp $vm 'status')
            Host       = $hostName
            Cluster    = $(if ($cl) { $cl.name } else { $null })
            Cloud      = (Get-VmeProp $vm 'zone.name')
            Instance   = $inst
            Group      = (Get-VmeProp $inst 'group.name')
            Plan       = (Get-VmeProp $vm 'plan.name')
            Cores      = (Get-VmeProp $vm 'maxCores')
            CoresPerSocket = (Get-VmeProp $vm 'coresPerSocket')
            Memory     = (Get-VmeProp $vm 'maxMemory')
            Storage    = (Get-VmeProp $vm 'maxStorage')
            OS         = $(if (Get-VmeProp $vm 'serverOs.name') { Get-VmeProp $vm 'serverOs.name' } else { Get-VmeProp $vm 'osType' })
            IP         = $ip
            Managed    = (Get-VmeProp $vm 'computeServerType.managed')
            Agent      = (Get-VmeProp $vm 'agentInstalled')
            GuestAgent = (Get-VmeProp $vm 'guestAgentStatus')
            Snapshots  = @($script:Vme.Snapshots["$($vm.id)"] | Where-Object { $_ })
            Raw        = $vm
        }
        $out.Add($o)
    }
    return $out.ToArray()
}

function Get-VmeProtectedIds {
    # Returns @{ Servers = ids; Instances = ids } of workloads that have a backup configured
    $srv = @{}; $ins = @{}
    foreach ($b in $script:Vme.Backups) {
        if ("$(Get-VmeProp $b 'enabled')" -eq 'False') { continue }
        $iid = Get-VmeProp $b 'instance.id'; if ($null -ne $iid) { $ins["$iid"] = $true }
        $sid = Get-VmeProp $b 'server.id'; if ($null -ne $sid) { $srv["$sid"] = $true }
    }
    return @{ Servers = $srv; Instances = $ins }
}

function Get-VmeDatastoreRows {
    $rows = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $all = @($script:Vme.Datastores)
    foreach ($k in $script:Vme.ClusterDatastores.Keys) { $all += @($script:Vme.ClusterDatastores[$k]) }
    foreach ($ds in $all) {
        if (-not $ds -or $seen.ContainsKey("$($ds.id)")) { continue }
        $seen["$($ds.id)"] = $true
        $size = Get-VmeProp $ds 'storageSize'; $free = Get-VmeProp $ds 'freeSpace'
        $used = $null
        if ($null -ne $size -and $null -ne $free) { $used = [double]$size - [double]$free }
        $clusterName = $null
        foreach ($k in $script:Vme.ClusterDatastores.Keys) {
            if (@($script:Vme.ClusterDatastores[$k] | Where-Object { $_.id -eq $ds.id }).Count) {
                $cl = $script:Vme.Clusters | Where-Object { "$($_.id)" -eq $k } | Select-Object -First 1
                if ($cl) { $clusterName = $cl.name }
            }
        }
        $rows.Add([pscustomobject]@{
                Id = $ds.id; Name = $ds.name; Type = $(if (Get-VmeProp $ds 'datastoreType.name') { Get-VmeProp $ds 'datastoreType.name' } else { Get-VmeProp $ds 'type' })
                Cluster = $clusterName; Cloud = (Get-VmeProp $ds 'zone.name'); Size = $size; Free = $free; Used = $used
                Percent = (Get-VmePercent $used $size); Online = (Get-VmeProp $ds 'online'); Active = (Get-VmeProp $ds 'active')
                Default = (Get-VmeProp $ds 'defaultStore'); Status = (Get-VmeProp $ds 'status'); Raw = $ds
            })
    }
    return $rows.ToArray()
}
#endregion

#region ---------------------------------------------------------------- Health analysis
function Invoke-VmeHealthAnalysis {
    $hc = $script:Cfg.HealthCheck
    $th = $script:Cfg.Thresholds
    $v = $script:Vme
    $now = Get-Date

    # ---- Appliance
    if ($hc.Appliance.Health -and $v.Health) {
        if ("$(Get-VmeProp $v.Health 'success')" -eq 'False') {
            Add-VmeFinding Critical 'Appliance' 'VME Manager' "Appliance health check failed: $(Get-VmeProp $v.Health 'statusMessage')" 'Review Administration > Health in the VME Manager.'
        }
        foreach ($sub in 'cpu', 'memory', 'database', 'elastic', 'rabbit', 'storage') {
            $s = Get-VmeProp $v.Health $sub
            if (-not $s) { continue }
            $ok = Get-VmeProp $s 'success'
            $st = "$(Get-VmeProp $s 'status')"
            if ("$ok" -eq 'False' -or $st -match '^(error|red|critical|fail)') {
                Add-VmeFinding Critical 'Appliance' "VME Manager - $sub" "$sub health is '$st'." 'Investigate the appliance service (Administration > Health).'
            }
            elseif ($st -match '^(warn|yellow)') {
                Add-VmeFinding Warning 'Appliance' "VME Manager - $sub" "$sub health is '$st'." 'Investigate the appliance service (Administration > Health).'
            }
        }
    }
    if ($hc.Appliance.Settings -and $v.Settings) {
        if (Test-VmeTrue (Get-VmeProp $v.Settings 'maintenanceMode')) {
            Add-VmeFinding Warning 'Appliance' 'VME Manager' 'Appliance is in maintenance mode.' 'Disable maintenance mode when maintenance is complete.'
        }
        if (-not (Get-VmeProp $v.Settings 'smtpServer')) {
            Add-VmeFinding Info 'Appliance' 'VME Manager' 'No SMTP server is configured.' 'Configure SMTP (Administration > Settings > Appliance) so alerts and notifications can be emailed.'
        }
        $pwl = Get-VmeProp $v.Settings 'passwordMinLength'
        if ($null -ne $pwl -and [int]$pwl -lt 8) {
            Add-VmeFinding Info 'Appliance' 'VME Manager' "Minimum password length is $pwl." 'Set a minimum password length of at least 8 (12+ recommended).'
        }
    }

    # ---- License
    if ($v.License) {
        $lic = Get-VmeProp $v.License 'license'
        if ($hc.License.Expiry -and $lic) {
            $end = ConvertFrom-VmeDate (Get-VmeProp $lic 'endDate')
            if ($end) {
                $days = [math]::Floor(($end - $now).TotalDays)
                if ($days -lt 0) { Add-VmeFinding Critical 'License' 'VME License' "License expired on $($end.ToString('yyyy-MM-dd'))." 'Renew and install a new license.' }
                elseif ($days -le $th.LicenseExpiryDays) { Add-VmeFinding Warning 'License' 'VME License' "License expires in $days day(s) ($($end.ToString('yyyy-MM-dd')))." 'Plan license renewal.' }
            }
        }
        if ($hc.License.Limits) {
            foreach ($l in @(Get-VmeProp $v.License 'licenseLimits')) {
                if (-not $l) { continue }
                $pct = Get-VmeProp $l 'percentUsed'
                if (Test-VmeTrue (Get-VmeProp $l 'limitReached')) { Add-VmeFinding Critical 'License' "Limit: $($l.code)" "License limit reached ($($l.used) of $($l.max))." 'Add licensed capacity before deploying more resources.' }
                elseif ((Test-VmeTrue (Get-VmeProp $l 'warning')) -or ($null -ne $pct -and [double]$pct -ge $th.LicenseUsageWarningPercent)) {
                    Add-VmeFinding Warning 'License' "Limit: $($l.code)" "License usage is $(Format-VmePercent $pct) ($($l.used) of $($l.max))." 'Plan additional license capacity.'
                }
            }
        }
    }

    # ---- Clouds
    foreach ($z in $v.Clouds) {
        $st = "$(Get-VmeProp $z 'status')"
        if ($hc.Cloud.Status) {
            if (-not (Test-VmeTrue (Get-VmeProp $z 'enabled') -Default $true)) { Add-VmeFinding Info 'Cloud' $z.name 'Cloud is disabled.' 'Remove the cloud if no longer used.' }
            elseif ($st -and $st -notin @('ok', 'syncing')) { Add-VmeFinding Warning 'Cloud' $z.name "Cloud status is '$st'. $(Get-VmeProp $z 'statusMessage')" 'Check the cloud connection and credentials.' }
        }
        if ($hc.Cloud.Sync) {
            $ls = ConvertFrom-VmeDate (Get-VmeProp $z 'lastSync')
            if ($ls -and ($now - $ls).TotalHours -gt $th.CloudSyncHours) { Add-VmeFinding Warning 'Cloud' $z.name "Cloud last synchronised $([math]::Floor(($now - $ls).TotalHours)) hours ago." 'Check that cloud inventory sync is running.' }
        }
    }

    # ---- Clusters
    foreach ($c in $v.Clusters) {
        $st = "$(Get-VmeProp $c 'status')"
        if ($hc.Cluster.Status) {
            if ($st -and $st -notin @('ok', 'syncing', 'provisioned')) { Add-VmeFinding Critical 'Cluster' $c.name "Cluster status is '$st'. $(Get-VmeProp $c 'statusMessage')" 'Review the cluster in Infrastructure > Clusters.' }
            if (-not (Test-VmeTrue (Get-VmeProp $c 'enabled') -Default $true)) { Add-VmeFinding Info 'Cluster' $c.name 'Cluster is disabled.' 'Enable or remove the cluster.' }
        }
        if ($hc.Cluster.Redundancy) {
            $n = @(Get-VmeProp $c 'servers' | Where-Object { $_ }).Count
            if ($n -eq 1) { Add-VmeFinding Warning 'Cluster' $c.name 'Cluster has a single host.' 'Add hosts so VMs can be restarted elsewhere after a host failure (HA) and hosts can be patched without downtime.' }
            elseif ($n -eq 2) { Add-VmeFinding Info 'Cluster' $c.name 'Cluster has two hosts.' 'Three or more hosts are recommended for HA capacity during maintenance and for shared GFS2 storage quorum.' }
        }
    }

    # ---- Hosts
    foreach ($h in $v.Hosts) {
        $ps = "$(Get-VmeProp $h 'powerState')"; $st = "$(Get-VmeProp $h 'status')"
        if ($hc.Host.PowerState -and $ps -and $ps -ne 'on') { Add-VmeFinding Critical 'Host' $h.name "Host power state is '$ps'." 'Investigate why the host is not running.' }
        if ($hc.Host.Status -and $st) {
            if ($st -match 'maint') { Add-VmeFinding Warning 'Host' $h.name 'Host is in maintenance mode.' 'Exit maintenance mode when work is complete.' }
            elseif ($st -match 'fail|error|unknown|offline|deprovision') { Add-VmeFinding Critical 'Host' $h.name "Host status is '$st'. $(Get-VmeProp $h 'statusMessage')" 'Investigate the host.' }
        }
        if ($hc.Host.Resources) {
            $mp = Get-VmePercent (Get-VmeProp $h 'stats.usedMemory') (Get-VmeProp $h 'stats.maxMemory')
            if ($null -ne $mp -and $mp -ge $th.MemoryWarningPercent) { Add-VmeFinding Warning 'Host' $h.name "Memory usage is $mp%." 'Rebalance VMs or add memory/hosts.' }
            $cpu = Get-VmeProp $h 'stats.cpuUsage'
            if ($null -ne $cpu -and [double]$cpu -ge $th.CpuWarningPercent) { Add-VmeFinding Warning 'Host' $h.name "CPU usage is $(Format-VmePercent $cpu)." 'Rebalance VMs or add capacity.' }
            $sp = Get-VmePercent (Get-VmeProp $h 'stats.usedStorage') (Get-VmeProp $h 'stats.maxStorage')
            if ($null -ne $sp -and $sp -ge $th.StorageCriticalPercent) { Add-VmeFinding Critical 'Host' $h.name "Local storage is $sp% used." 'Free local disk space on the host.' }
            elseif ($null -ne $sp -and $sp -ge $th.StorageWarningPercent) { Add-VmeFinding Warning 'Host' $h.name "Local storage is $sp% used." 'Monitor local disk space on the host.' }
        }
        if ($hc.Host.Agent -and "$(Get-VmeProp $h 'agentInstalled')" -eq 'False') {
            Add-VmeFinding Warning 'Host' $h.name 'Agent is not installed/reporting on the host.' 'Install or repair the agent so host statistics and operations work.'
        }
    }

    # ---- Datastores
    foreach ($r in (Get-VmeDatastoreRows)) {
        if ($hc.Storage.Online -and "$($r.Online)" -eq 'False') { Add-VmeFinding Critical 'Storage' $r.Name 'Datastore is offline.' 'Check storage connectivity from all hosts.' }
        if ($hc.Storage.Capacity -and $null -ne $r.Percent) {
            if ($r.Percent -ge $th.StorageCriticalPercent) { Add-VmeFinding Critical 'Storage' $r.Name "Datastore is $($r.Percent)% used." 'Free or add capacity.' }
            elseif ($r.Percent -ge $th.StorageWarningPercent) { Add-VmeFinding Warning 'Storage' $r.Name "Datastore is $($r.Percent)% used." 'Monitor growth and plan capacity.' }
        }
    }

    # ---- VMs
    $prot = Get-VmeProtectedIds
    foreach ($vm in (Get-VmeVmRows)) {
        $obj = $vm.Name
        if ($hc.VM.PowerState -and $vm.PowerState -and $vm.PowerState -ne 'on') { Add-VmeFinding Info 'VM' $obj "VM is powered $($vm.PowerState)." 'Confirm the VM is still required; remove unused VMs.' }
        if ($hc.VM.Snapshots) {
            foreach ($s in $vm.Snapshots) {
                $sd = ConvertFrom-VmeDate (Get-VmeProp $s 'snapshotCreated'); if (-not $sd) { $sd = ConvertFrom-VmeDate (Get-VmeProp $s 'dateCreated') }
                if ($sd -and ($now - $sd).TotalDays -gt $th.SnapshotAgeDays) {
                    Add-VmeFinding Warning 'VM' $obj "Snapshot '$($s.name)' is $([math]::Floor(($now - $sd).TotalDays)) days old." 'Snapshots are not backups; remove old snapshots.'
                }
            }
        }
        if ($hc.VM.BackupCoverage -and $v.Backups.Count -ge 0) {
            $covered = $prot.Servers.ContainsKey("$($vm.Id)") -or ($vm.Instance -and $prot.Instances.ContainsKey("$($vm.Instance.id)"))
            if (-not $covered) { Add-VmeFinding Warning 'Backup' $obj 'VM has no backup configured.' 'Add the VM/instance to a backup job.' }
        }
    }

    # ---- Backups
    if ($hc.Backup.Enabled -and $v.BackupSettings -and "$(Get-VmeProp $v.BackupSettings 'backupsEnabled')" -eq 'False') {
        Add-VmeFinding Critical 'Backup' 'Backup Settings' 'Backups are disabled at the appliance level.' 'Enable backups in Administration > Settings > Backups.'
    }
    if ($hc.Backup.Jobs) {
        if ($v.BackupJobs.Count -eq 0) { Add-VmeFinding Warning 'Backup' 'Backup Jobs' 'No backup jobs are configured.' 'Create backup jobs with schedules and retention for all workloads.' }
        foreach ($j in $v.BackupJobs) {
            if ("$(Get-VmeProp $j 'enabled')" -eq 'False') { Add-VmeFinding Warning 'Backup' $j.name 'Backup job is disabled.' 'Enable or remove the job.' }
        }
    }
    if ($hc.Backup.Results) {
        $since = $now.AddDays(-1 * [int]$script:Cfg.Options.BackupResultDays)
        $failed = @($v.BackupResults | Where-Object {
                $sd = ConvertFrom-VmeDate (Get-VmeProp $_ 'startDate'); if (-not $sd) { $sd = ConvertFrom-VmeDate (Get-VmeProp $_ 'dateCreated') }
                ("$(Get-VmeProp $_ 'status')" -match 'fail|error') -and $sd -and $sd -ge $since
            })
        foreach ($f in ($failed | Group-Object { Get-VmeProp $_ 'backup.name' })) {
            Add-VmeFinding Critical 'Backup' $f.Name "$($f.Count) failed backup run(s) in the last $($script:Cfg.Options.BackupResultDays) days: $(Get-VmeProp ($f.Group | Select-Object -First 1) 'errorMessage')" 'Investigate the backup failures.'
        }
    }

    # ---- Access
    if ($hc.Access.LockedUsers) {
        foreach ($u in $v.Users) {
            if (Test-VmeTrue (Get-VmeProp $u 'accountLocked')) { Add-VmeFinding Info 'Access' $u.username 'User account is locked.' 'Unlock or remove the account.' }
            if (Test-VmeTrue (Get-VmeProp $u 'accountExpired')) { Add-VmeFinding Info 'Access' $u.username 'User account is expired.' 'Remove expired accounts.' }
        }
    }

    # ---- Alarms
    if ($hc.Alarm.Open) {
        $max = [int]$script:Cfg.Options.MaxAlarms
        foreach ($a in @($v.Alarms | Select-Object -First $max)) {
            if (-not $a) { continue }
            $sev = 'Warning'
            if ("$(Get-VmeProp $a 'severity')" -match 'crit|error') { $sev = 'Critical' }
            $ref = Get-VmeProp $a 'refName'; if (-not $ref) { $ref = Get-VmeProp $a 'resourceName' }; if (-not $ref) { $ref = 'Alarm' }
            Add-VmeFinding $sev 'Alarm' $ref "Open alarm: $($a.name) (since $(Format-VmeDate (Get-VmeProp $a 'dateCreated')))" 'Investigate and acknowledge the alarm.'
        }
    }
}

function Test-VmeTrue {
    param($Value, [bool]$Default = $false)
    return ((Format-VmeBool -Value $Value -Default $Default) -eq 'Yes')
}
#endregion

#region ---------------------------------------------------------------- Report helpers
function Write-VmeTable {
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
    # Rows go in via -InputObject, never the pipeline: PScribo's Table binds pipeline objects'
    # properties to its own parameters by name (Key, Columns, Headers, Style, Width...).
    Table @p -InputObject $rows
}

function Set-VmeStyle {
    # Marks rows/cells for PScribo highlighting (same note properties PScribo's Set-Style adds)
    param(
        [object[]]$Rows,
        [scriptblock]$Filter = { $true },
        [ValidateSet('Critical', 'Warning', 'Info', 'OK')][string]$Style,
        [string[]]$Property
    )
    if (-not $EnableHealthCheck -or -not $Rows) { return }
    foreach ($row in $Rows) {
        if ($null -eq $row) { continue }
        $hit = [bool](@($row) | Where-Object $Filter)
        if (-not $hit) { continue }
        if ($Property) {
            foreach ($pn in $Property) { Add-Member -InputObject $row -MemberType NoteProperty -Name ('{0}__Style' -f $pn) -Value $Style -Force }
        }
        else { Add-Member -InputObject $row -MemberType NoteProperty -Name '__Style' -Value $Style -Force }
    }
}

function Get-VmeKeyValueRows {
    param($Object, [string[]]$Exclude = @())
    if (-not $Object) { return @() }
    $Object.PSObject.Properties | Where-Object { $_.Name -notin $Exclude -and $_.Name -notmatch '(?i)password|secret|token|hash|key$' } | Sort-Object Name | ForEach-Object {
        [pscustomobject][ordered]@{ 'Setting' = $_.Name; 'Value' = (Format-VmeValue $_.Value) }
    }
}

function Invoke-VmeReportSection {
    # Runs one report section; a failure is reported (with the exact line) and the report continues.
    param([string]$Name, [scriptblock]$Body)
    try { & $Body }
    catch {
        $err = $_
        $script:SectionErrors++
        $stack = (@($err.ScriptStackTrace -split "`n") | Select-Object -First 4) -join ' <- '
        Write-Warning "Section '$Name' failed: $($err.Exception.Message)"
        Write-Warning "  at: $stack"
        Paragraph "The '$Name' section could not be generated: $($err.Exception.Message)"
    }
}
#endregion

#region ---------------------------------------------------------------- Report sections
function Write-VmeHealthSummarySection {
    $crit = 0; $warn = 0; $info = 0
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($f in @($script:Findings | Sort-Object -Property Rank, Category, Object)) {
        if ($f.Severity -eq 'Critical') { $crit++ } elseif ($f.Severity -eq 'Warning') { $warn++ } else { $info++ }
        $row = New-Object -TypeName PSObject
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Severity' -Value ([string]$f.Severity)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Category' -Value ([string]$f.Category)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Object' -Value ([string]$f.Object)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Finding' -Value ([string]$f.Finding)
        Add-Member -InputObject $row -MemberType NoteProperty -Name 'Recommendation' -Value ([string]$f.Recommendation)
        Add-Member -InputObject $row -MemberType NoteProperty -Name '__Style' -Value ([string]$f.Severity)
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
        if ($rowArray.Count -eq 0) { Paragraph 'No health check findings were identified.' }
        else {
            Write-VmeTable -InputObject @($counts) -Name 'Findings by Severity'
            BlankLine
            Write-VmeTable -InputObject $rowArray -Name 'Health Check Findings' -ColumnWidths 10, 11, 17, 31, 31
        }
    }
}

function Write-VmeApplianceSection {
    $IL = $script:Cfg.InfoLevel.Appliance
    if ($IL -lt 1) { return }
    $v = $script:Vme
    $h = $v.Health
    $s = $v.Settings
    Section -Style Heading1 'VM Essentials Manager' {
        Paragraph 'This section documents the HPE VM Essentials Manager appliance that manages the environment.'
        BlankLine
        $row = [pscustomobject][ordered]@{
            'Appliance URL'     = (Format-VmeValue $(if (Get-VmeProp $s 'applianceUrl') { Get-VmeProp $s 'applianceUrl' } else { Get-VmeProp $h 'applianceUrl' }))
            'Version'           = (Format-VmeValue (Get-VmeProp $h 'buildVersion'))
            'Appliance UUID'    = (Format-VmeValue $(if (Get-VmeProp $h 'uuid') { Get-VmeProp $h 'uuid' } else { Get-VmeProp $s 'uuid' }))
            'VME Appliance'     = (Format-VmeBool (Get-VmeProp $s 'vmeAppliance'))
            'Overall Health'    = $(if ("$(Get-VmeProp $h 'success')" -eq 'False') { 'Error' } elseif ($h) { 'OK' } else { '--' })
            'Health Message'    = (Format-VmeValue (Get-VmeProp $h 'statusMessage'))
            'Maintenance Mode'  = (Format-VmeBool (Get-VmeProp $s 'maintenanceMode'))
            'Documented As'     = $script:VmeAuthUser
            'Report Collected'  = $v.CollectedAt.ToString('yyyy-MM-dd HH:mm')
        }
        Set-VmeStyle -Rows $row -Filter { $_.'Overall Health' -eq 'Error' } -Style Critical -Property 'Overall Health'
        Set-VmeStyle -Rows $row -Filter { $_.'Maintenance Mode' -eq 'Yes' } -Style Warning -Property 'Maintenance Mode'
        Write-VmeTable -InputObject $row -Name 'Appliance Summary' -List

        if ($IL -ge 2 -and $h) {
            Section -Style Heading2 'Appliance Health' {
                $rows = New-Object System.Collections.Generic.List[object]
                $cpu = Get-VmeProp $h 'cpu'; $mem = Get-VmeProp $h 'memory'; $db = Get-VmeProp $h 'database'
                $es = Get-VmeProp $h 'elastic'; $mq = Get-VmeProp $h 'rabbit'; $st = Get-VmeProp $h 'storage'
                if ($cpu) { $rows.Add([pscustomobject][ordered]@{ 'Component' = 'CPU'; 'Status' = (Format-VmeValue (Get-VmeProp $cpu 'status')); 'Details' = "Processors: $(Get-VmeProp $cpu 'processorCount'); system load: $(Format-VmeNumber (Get-VmeProp $cpu 'systemLoad')); total load: $(Format-VmeNumber (Get-VmeProp $cpu 'cpuTotalLoad'))" }) }
                if ($mem) { $rows.Add([pscustomobject][ordered]@{ 'Component' = 'Memory'; 'Status' = (Format-VmeValue (Get-VmeProp $mem 'status')); 'Details' = "System memory: $(Format-VmeBytes (Get-VmeProp $mem 'systemMemory')), free: $(Format-VmeBytes (Get-VmeProp $mem 'systemFreeMemory')); JVM max: $(Format-VmeBytes (Get-VmeProp $mem 'maxMemory'))" }) }
                if ($db) { $rows.Add([pscustomobject][ordered]@{ 'Component' = 'Database'; 'Status' = (Format-VmeValue (Get-VmeProp $db 'status')); 'Details' = "Connections used: $(Get-VmeProp $db 'usedConnections') of $(Get-VmeProp $db 'maxConnections') (peak $(Format-VmeValue (Get-VmeProp $db 'maxUsedConnections'))); slow queries: $(Get-VmeSlowQueryCount (Get-VmeProp $db 'slowQueries'))" }) }
                if ($es) { $rows.Add([pscustomobject][ordered]@{ 'Component' = 'Search (Elasticsearch/OpenSearch)'; 'Status' = (Format-VmeValue (Get-VmeProp $es 'status')); 'Details' = "Nodes: $(@(Get-VmeProp $es 'nodes').Count); bad indices: $(@(Get-VmeProp $es 'badIndices' | Where-Object { $_ }).Count)" }) }
                if ($mq) { $rows.Add([pscustomobject][ordered]@{ 'Component' = 'Message Queue (RabbitMQ)'; 'Status' = (Format-VmeValue (Get-VmeProp $mq 'status')); 'Details' = "Busy queues: $(@(Get-VmeProp $mq 'busyQueues' | Where-Object { $_ }).Count); error queues: $(@(Get-VmeProp $mq 'errorQueues' | Where-Object { $_ }).Count)" }) }
                if ($st) { $rows.Add([pscustomobject][ordered]@{ 'Component' = 'Storage'; 'Status' = (Format-VmeValue (Get-VmeProp $st 'status')); 'Details' = '--' }) }
                $arr = $rows.ToArray()
                Set-VmeStyle -Rows $arr -Filter { $_.Status -match '^(error|red|critical|fail)' } -Style Critical -Property 'Status'
                Set-VmeStyle -Rows $arr -Filter { $_.Status -match '^(warn|yellow)' } -Style Warning -Property 'Status'
                Write-VmeTable -InputObject $arr -Name 'Appliance Health' -ColumnWidths 25, 15, 60
            }
        }

        if ($IL -ge 3 -and $s) {
            Section -Style Heading2 'Appliance Settings' {
                $row = [pscustomobject][ordered]@{
                    'Default Locale'               = (Format-VmeValue (Get-VmeProp $s 'defaultLocale'))
                    'Registration Enabled'         = (Format-VmeBool (Get-VmeProp $s 'registrationEnabled'))
                    'Cloud Sync Interval (s)'      = (Format-VmeValue (Get-VmeProp $s 'cloudSyncIntervalSeconds'))
                    'Cluster Sync Interval (s)'    = (Format-VmeValue (Get-VmeProp $s 'clusterSyncIntervalSeconds'))
                    'Stats Retention (days)'       = (Format-VmeValue (Get-VmeProp $s 'statsRetainmentPeriod'))
                    'Agent SSL Verify'             = (Format-VmeBool (Get-VmeProp $s 'agentSSLVerify'))
                    'Disable SSH Password Auth'    = (Format-VmeBool (Get-VmeProp $s 'disableSSHPasswordAuth'))
                    'Password Min Length'          = (Format-VmeValue (Get-VmeProp $s 'passwordMinLength'))
                    'Password Min Upper/Num/Sym'   = "$(Format-VmeValue (Get-VmeProp $s 'passwordMinUpperCase')) / $(Format-VmeValue (Get-VmeProp $s 'passwordMinNumbers')) / $(Format-VmeValue (Get-VmeProp $s 'passwordMinSymbols'))"
                    'Password Expiry (days)'       = (Format-VmeValue (Get-VmeProp $s 'expirePwdDays'))
                    'Lock After Failed Attempts'   = (Format-VmeValue (Get-VmeProp $s 'disableAfterAttempts'))
                    'Disable After Inactive (days)' = (Format-VmeValue (Get-VmeProp $s 'disableAfterDaysInactive'))
                    'Session Timeout (s)'          = (Format-VmeValue (Get-VmeProp $s 'userBrowserSessionTimeout'))
                    'SMTP Server'                  = $(if (Get-VmeProp $s 'smtpServer') { "$(Get-VmeProp $s 'smtpServer'):$(Get-VmeProp $s 'smtpPort') (TLS: $(Format-VmeBool (Get-VmeProp $s 'smtpTLS')), SSL: $(Format-VmeBool (Get-VmeProp $s 'smtpSSL')))" } else { 'Not configured' })
                    'Mail From'                    = (Format-VmeValue (Get-VmeProp $s 'smtpMailFrom'))
                    'Proxy'                        = $(if (Get-VmeProp $s 'proxyHost') { "$(Get-VmeProp $s 'proxyHost'):$(Get-VmeProp $s 'proxyPort')" } else { 'Not configured' })
                    'No Proxy'                     = (Format-VmeValue (Get-VmeProp $s 'noProxy'))
                }
                Set-VmeStyle -Rows $row -Filter { $_.'SMTP Server' -eq 'Not configured' } -Style Info -Property 'SMTP Server'
                Write-VmeTable -InputObject $row -Name 'Appliance Settings' -List
            }
        }
    }
}

function Write-VmeLicenseSection {
    $IL = $script:Cfg.InfoLevel.License
    $lic = $script:Vme.License
    if ($IL -lt 1 -or -not $lic) { return }
    $th = $script:Cfg.Thresholds
    Section -Style Heading1 'License' {
        $l = Get-VmeProp $lic 'license'
        $end = ConvertFrom-VmeDate (Get-VmeProp $l 'endDate')
        $keyId = Get-VmeProp $l 'keyId'
        if ($keyId -and -not $script:Cfg.Options.ShowLicenseKeys) { $keyId = ($keyId -replace '.(?=.{4})', '*') }
        $row = [pscustomobject][ordered]@{
            'Product Tier'  = (Format-VmeValue (Get-VmeProp $l 'productTier'))
            'Account Name'  = (Format-VmeValue (Get-VmeProp $l 'accountName'))
            'Key ID'        = (Format-VmeValue $keyId)
            'Start Date'    = (Format-VmeDate (Get-VmeProp $l 'startDate') -DateOnly)
            'End Date'      = (Format-VmeDate (Get-VmeProp $l 'endDate') -DateOnly)
            'Days Left'     = $(if ($end) { [string][math]::Floor(($end - (Get-Date)).TotalDays) } else { '--' })
            'Support Level' = (Format-VmeValue (Get-VmeProp $l 'supportLevel'))
            'Limit Type'    = (Format-VmeValue (Get-VmeProp $l 'limitType'))
            'Hard Limit'    = (Format-VmeBool (Get-VmeProp $l 'hardLimit'))
            'Free Trial'    = (Format-VmeBool (Get-VmeProp $l 'freeTrial'))
            'Installed Licenses' = @(Get-VmeProp $lic 'installedLicenses' | Where-Object { $_ }).Count
        }
        Set-VmeStyle -Rows $row -Filter { $_.'Days Left' -ne '--' -and [int]$_.'Days Left' -lt 0 } -Style Critical -Property 'Days Left'
        Set-VmeStyle -Rows $row -Filter { $_.'Days Left' -ne '--' -and [int]$_.'Days Left' -ge 0 -and [int]$_.'Days Left' -le $th.LicenseExpiryDays } -Style Warning -Property 'Days Left'
        Write-VmeTable -InputObject $row -Name 'License' -List

        if ($IL -ge 2) {
            $rows = @(Get-VmeProp $lic 'licenseLimits' | Where-Object { $_ } | ForEach-Object {
                    [pscustomobject][ordered]@{
                        'Limit' = (Format-VmeValue (Get-VmeProp $_ 'code')); 'Used' = (Format-VmeValue (Get-VmeProp $_ 'used'))
                        'Maximum' = $(if ($null -eq (Get-VmeProp $_ 'max') -or "$(Get-VmeProp $_ 'max')" -eq '0') { 'Unlimited' } else { "$(Get-VmeProp $_ 'max')" })
                        'Used %' = (Format-VmePercent (Get-VmeProp $_ 'percentUsed')); 'Unit' = (Format-VmeValue (Get-VmeProp $_ 'unit'))
                        'Limit Reached' = (Format-VmeBool (Get-VmeProp $_ 'limitReached'))
                    }
                })
            if ($rows.Count) {
                BlankLine
                Set-VmeStyle -Rows $rows -Filter { $_.'Limit Reached' -eq 'Yes' } -Style Critical
                Write-VmeTable -InputObject $rows -Name 'License Limits and Usage'
            }
            else {
                $u = Get-VmeProp $lic 'currentUsage'
                if ($u) {
                    BlankLine
                    $urow = [pscustomobject][ordered]@{
                        'HPE VM Hosts' = "$(Format-VmeValue (Get-VmeProp $u 'mvm')) of $(Format-VmeValue (Get-VmeProp $l 'maxMvm'))"
                        'HPE VM Sockets' = "$(Format-VmeValue (Get-VmeProp $u 'mvmSockets')) of $(Format-VmeValue (Get-VmeProp $l 'maxMvmSockets'))"
                        'Workloads' = "$(Format-VmeValue (Get-VmeProp $u 'workloads')) of $(Format-VmeValue (Get-VmeProp $l 'maxInstances'))"
                        'Managed Servers' = (Format-VmeValue (Get-VmeProp $u 'managedServers'))
                        'Memory Used' = (Format-VmeBytes (Get-VmeProp $u 'memory'))
                        'Storage Used' = (Format-VmeBytes (Get-VmeProp $u 'storage'))
                    }
                    Write-VmeTable -InputObject $urow -Name 'License Usage' -List
                }
            }
        }
    }
}

function Write-VmeCloudSection {
    $IL = $script:Cfg.InfoLevel.Cloud
    $v = $script:Vme
    if ($IL -lt 1 -or ($v.Clouds.Count -eq 0 -and $v.Groups.Count -eq 0)) { return }
    Section -Style Heading1 'Clouds and Groups' {
        Paragraph 'Clouds are the infrastructure endpoints managed by VM Essentials; groups organise resources and access.'
        BlankLine
        $rows = @($v.Clouds | ForEach-Object {
                $r = [ordered]@{
                    'Cloud' = $_.name; 'Type' = (Format-VmeValue (Get-VmeProp $_ 'zoneType.name'))
                    'Status' = (Format-VmeValue (Get-VmeProp $_ 'status')); 'Enabled' = (Format-VmeBool (Get-VmeProp $_ 'enabled') -Default $true)
                    'Hosts' = (Format-VmeValue (Get-VmeProp $_ 'stats.serverCounts.hypervisor')); 'VMs' = (Format-VmeValue (Get-VmeProp $_ 'stats.serverCounts.vm'))
                    'Last Sync' = (Format-VmeDate (Get-VmeProp $_ 'lastSync'))
                }
                if ($IL -ge 2) {
                    $r['Groups'] = (Format-VmeValue (Get-VmeProp $_ 'groups'))
                    $r['Location'] = (Format-VmeValue (Get-VmeProp $_ 'location'))
                }
                [pscustomobject]$r
            })
        Set-VmeStyle -Rows $rows -Filter { $_.Status -ne 'ok' -and $_.Status -ne 'syncing' -and $_.Status -ne '--' } -Style Warning -Property 'Status'
        Write-VmeTable -InputObject $rows -Name 'Clouds'

        if ($IL -ge 3) {
            foreach ($z in $v.Clouds) {
                Section -Style Heading2 -ExcludeFromTOC "Cloud $($z.name)" {
                    $row = [pscustomobject][ordered]@{
                        'Name' = $z.name; 'Type' = (Format-VmeValue (Get-VmeProp $z 'zoneType.name')); 'Code' = (Format-VmeValue (Get-VmeProp $z 'code'))
                        'Status Message' = (Format-VmeValue (Get-VmeProp $z 'statusMessage')); 'Timezone' = (Format-VmeValue (Get-VmeProp $z 'timezone'))
                        'Inventory Level' = (Format-VmeValue (Get-VmeProp $z 'inventoryLevel')); 'Guidance Mode' = (Format-VmeValue (Get-VmeProp $z 'guidanceMode'))
                        'Agent Mode' = (Format-VmeValue (Get-VmeProp $z 'agentMode')); 'Console Keymap' = (Format-VmeValue (Get-VmeProp $z 'consoleKeymap'))
                        'Auto Recover Power State' = (Format-VmeBool (Get-VmeProp $z 'autoRecoverPowerState'))
                        'Domain' = (Format-VmeValue (Get-VmeProp $z 'domainName')); 'Visibility' = (Format-VmeValue (Get-VmeProp $z 'visibility'))
                        'Created' = (Format-VmeDate (Get-VmeProp $z 'dateCreated'))
                    }
                    Write-VmeTable -InputObject $row -Name "Cloud - $($z.name)" -List
                }
            }
        }

        if ($v.Groups.Count) {
            Section -Style Heading2 'Groups' {
                $rows = @($v.Groups | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Group' = $_.name; 'Code' = (Format-VmeValue (Get-VmeProp $_ 'code')); 'Location' = (Format-VmeValue (Get-VmeProp $_ 'location'))
                            'Clouds' = (Format-VmeValue (Get-VmeProp $_ 'zones')); 'Instances' = (Format-VmeValue (Get-VmeProp $_ 'stats.instanceCounts.all'))
                        }
                    })
                Write-VmeTable -InputObject $rows -Name 'Groups'
            }
        }
    }
}

function Write-VmeClusterSection {
    $IL = $script:Cfg.InfoLevel.Cluster
    $v = $script:Vme
    if ($IL -lt 1 -or $v.Clusters.Count -eq 0) { return }
    $th = $script:Cfg.Thresholds
    Section -Style Heading1 'Clusters' {
        Paragraph 'This section documents the HPE VM Essentials (KVM) clusters and other clusters managed by the VME Manager.'
        BlankLine
        $rows = @($v.Clusters | ForEach-Object {
                $ws = Get-VmeProp $_ 'workerStats'
                $r = [ordered]@{
                    'Cluster' = $_.name; 'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name')); 'Cloud' = (Format-VmeValue (Get-VmeProp $_ 'zone.name'))
                    'Status' = (Format-VmeValue (Get-VmeProp $_ 'status')); 'Hosts' = @(Get-VmeProp $_ 'servers' | Where-Object { $_ }).Count
                    'Memory Used' = (Format-VmePercent (Get-VmePercent (Get-VmeProp $ws 'usedMemory') (Get-VmeProp $ws 'maxMemory')))
                    'Storage Used' = (Format-VmePercent (Get-VmePercent (Get-VmeProp $ws 'usedStorage') (Get-VmeProp $ws 'maxStorage')))
                }
                if ($IL -ge 2) {
                    $r['Total Memory'] = (Format-VmeBytes (Get-VmeProp $ws 'maxMemory'))
                    $r['CPU Usage'] = (Format-VmePercent (Get-VmeProp $ws 'cpuUsage'))
                    $r['Version'] = (Format-VmeValue (Get-VmeProp $_ 'serviceVersion'))
                }
                [pscustomobject]$r
            })
        Set-VmeStyle -Rows $rows -Filter { $_.Status -notin @('ok', 'syncing', 'provisioned', '--') } -Style Critical -Property 'Status'
        Set-VmeStyle -Rows $rows -Filter { $_.Hosts -eq 1 } -Style Warning -Property 'Hosts'
        Write-VmeTable -InputObject $rows -Name 'Cluster Summary'

        if ($IL -ge 3) {
            foreach ($c in $v.Clusters) {
                Section -Style Heading2 $c.name {
                    $ws = Get-VmeProp $c 'workerStats'
                    $row = [pscustomobject][ordered]@{
                        'Name' = $c.name; 'Type' = (Format-VmeValue (Get-VmeProp $c 'type.name')); 'Layout' = (Format-VmeValue (Get-VmeProp $c 'layout.name'))
                        'Cloud' = (Format-VmeValue (Get-VmeProp $c 'zone.name')); 'Group' = (Format-VmeValue (Get-VmeProp $c 'site.name'))
                        'Status' = (Format-VmeValue (Get-VmeProp $c 'status')); 'Status Message' = (Format-VmeValue (Get-VmeProp $c 'statusMessage'))
                        'Enabled' = (Format-VmeBool (Get-VmeProp $c 'enabled') -Default $true); 'Managed' = (Format-VmeBool (Get-VmeProp $c 'managed'))
                        'CPU Placement Mode' = (Format-VmeValue (Get-VmeProp $c 'cpuPlacementMode'))
                        'Auto Recover Power State' = (Format-VmeBool (Get-VmeProp $c 'autoRecoverPowerState'))
                        'Version' = (Format-VmeValue (Get-VmeProp $c 'serviceVersion'))
                        'CPU Usage (avg / peak)' = "$(Format-VmePercent (Get-VmeProp $ws 'cpuUsageAvg')) / $(Format-VmePercent (Get-VmeProp $ws 'cpuUsagePeak'))"
                        'Memory' = "$(Format-VmeBytes (Get-VmeProp $ws 'usedMemory')) of $(Format-VmeBytes (Get-VmeProp $ws 'maxMemory'))"
                        'Storage' = "$(Format-VmeBytes (Get-VmeProp $ws 'usedStorage')) of $(Format-VmeBytes (Get-VmeProp $ws 'maxStorage'))"
                        'Last Sync' = (Format-VmeDate (Get-VmeProp $c 'lastSync'))
                        'Created' = "$(Format-VmeDate (Get-VmeProp $c 'dateCreated')) by $(Format-VmeValue (Get-VmeProp $c 'createdBy.username'))"
                    }
                    Write-VmeTable -InputObject $row -Name "Cluster - $($c.name)" -List

                    $members = @(Get-VmeProp $c 'servers' | Where-Object { $_ })
                    if ($members.Count) {
                        BlankLine
                        $hrows = @($members | ForEach-Object {
                                $sid = $_.id
                                $h = $v.Hosts | Where-Object { $_.id -eq $sid } | Select-Object -First 1
                                [pscustomobject][ordered]@{
                                    'Host' = $_.name; 'Role' = (Format-VmeValue (Get-VmeProp $_ 'computeServerType.nodeType'))
                                    'Power' = (Format-VmeValue (Get-VmeProp $h 'powerState')); 'Status' = (Format-VmeValue (Get-VmeProp $h 'status'))
                                    'Cores' = (Format-VmeValue (Get-VmeProp $h 'maxCores')); 'Memory' = (Format-VmeBytes (Get-VmeProp $h 'maxMemory'))
                                    'VMs' = @($v.VMs | Where-Object { "$(Get-VmeProp $_ 'parentServer.id')" -eq "$sid" }).Count
                                }
                            })
                        Set-VmeStyle -Rows $hrows -Filter { $_.Power -ne 'on' -and $_.Power -ne '--' } -Style Critical -Property 'Power'
                        Write-VmeTable -InputObject $hrows -Name "Cluster Hosts - $($c.name)"
                    }

                    $cds = @($v.ClusterDatastores["$($c.id)"] | Where-Object { $_ })
                    if ($cds.Count) {
                        BlankLine
                        $drows = @($cds | ForEach-Object {
                                $size = Get-VmeProp $_ 'storageSize'; $free = Get-VmeProp $_ 'freeSpace'
                                $used = $null; if ($null -ne $size -and $null -ne $free) { $used = [double]$size - [double]$free }
                                [pscustomobject][ordered]@{
                                    'Datastore' = $_.name; 'Type' = (Format-VmeValue $(if (Get-VmeProp $_ 'datastoreType.name') { Get-VmeProp $_ 'datastoreType.name' } else { Get-VmeProp $_ 'type' }))
                                    'Capacity' = (Format-VmeBytes $size); 'Free' = (Format-VmeBytes $free); 'Used %' = (Format-VmePercent (Get-VmePercent $used $size))
                                    'Online' = (Format-VmeBool (Get-VmeProp $_ 'online') -Default $true); 'Default' = (Format-VmeBool (Get-VmeProp $_ 'defaultStore'))
                                    '_pct' = (Get-VmePercent $used $size)
                                }
                            })
                        Set-VmeStyle -Rows $drows -Filter { $null -ne $_._pct -and $_._pct -ge $th.StorageCriticalPercent } -Style Critical -Property 'Used %'
                        Set-VmeStyle -Rows $drows -Filter { $null -ne $_._pct -and $_._pct -ge $th.StorageWarningPercent -and $_._pct -lt $th.StorageCriticalPercent } -Style Warning -Property 'Used %'
                        Set-VmeStyle -Rows $drows -Filter { $_.Online -eq 'No' } -Style Critical -Property 'Online'
                        $drows = @($drows | Select-Object -Property * -ExcludeProperty '_pct')
                        Write-VmeTable -InputObject $drows -Name "Cluster Datastores - $($c.name)"
                    }

                    $ags = @($v.ClusterAffinity["$($c.id)"] | Where-Object { $_ })
                    if ($IL -ge 3 -and $ags.Count) {
                        BlankLine
                        $arows = @($ags | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Affinity Group' = $_.name; 'Type' = (Format-VmeValue (Get-VmeProp $_ 'affinityType'))
                                    'Members' = (Format-VmeValue (Get-VmeProp $_ 'servers')); 'Active' = (Format-VmeBool (Get-VmeProp $_ 'active') -Default $true)
                                }
                            })
                        Write-VmeTable -InputObject $arows -Name "Affinity Groups - $($c.name)"
                    }

                    if ($IL -ge 5 -and (Get-VmeProp $c 'config')) {
                        BlankLine
                        Write-VmeTable -InputObject @(Get-VmeKeyValueRows (Get-VmeProp $c 'config')) -Name "Cluster Configuration - $($c.name)" -ColumnWidths 35, 65
                    }
                }
            }
        }
    }
}

function Write-VmeHostSection {
    $IL = $script:Cfg.InfoLevel.Host
    $v = $script:Vme
    if ($IL -lt 1 -or $v.Hosts.Count -eq 0) { return }
    $th = $script:Cfg.Thresholds
    Section -Style Heading1 'Hosts' {
        Paragraph 'This section documents the hypervisor hosts managed by the VME Manager.'
        BlankLine
        $rows = @($v.Hosts | ForEach-Object {
                $cl = $v.HostCluster["$($_.id)"]
                $r = [ordered]@{
                    'Host' = $_.name; 'Cluster' = $(if ($cl) { $cl.name } else { '--' })
                    'Power' = (Format-VmeValue (Get-VmeProp $_ 'powerState')); 'Status' = (Format-VmeValue (Get-VmeProp $_ 'status'))
                    'IP Address' = (Format-VmeValue $(if (Get-VmeProp $_ 'externalIp') { Get-VmeProp $_ 'externalIp' } else { Get-VmeProp $_ 'internalIp' }))
                    'Cores' = (Format-VmeValue (Get-VmeProp $_ 'maxCores')); 'Memory' = (Format-VmeBytes (Get-VmeProp $_ 'maxMemory'))
                    'Mem Used' = (Format-VmePercent (Get-VmePercent (Get-VmeProp $_ 'stats.usedMemory') (Get-VmeProp $_ 'stats.maxMemory')))
                    'CPU Used' = (Format-VmePercent (Get-VmeProp $_ 'stats.cpuUsage'))
                }
                if ($IL -ge 2) {
                    $r['OS'] = (Format-VmeValue $(if (Get-VmeProp $_ 'serverOs.name') { Get-VmeProp $_ 'serverOs.name' } else { Get-VmeProp $_ 'osType' }))
                    $r['Agent'] = (Format-VmeValue (Get-VmeProp $_ 'agentVersion'))
                }
                [pscustomobject]$r
            })
        Set-VmeStyle -Rows $rows -Filter { $_.Power -ne 'on' -and $_.Power -ne '--' } -Style Critical -Property 'Power'
        Set-VmeStyle -Rows $rows -Filter { $_.Status -match 'maint' } -Style Warning -Property 'Status'
        Set-VmeStyle -Rows $rows -Filter { $_.Status -match 'fail|error|unknown|offline' } -Style Critical -Property 'Status'
        Write-VmeTable -InputObject $rows -Name 'Host Summary'

        if ($IL -ge 3) {
            foreach ($h in $v.Hosts) {
                Section -Style Heading2 $h.name {
                    $cl = $v.HostCluster["$($h.id)"]
                    $os = Get-VmeProp $h 'serverOs'
                    $row = [ordered]@{
                        'Name' = $h.name; 'Hostname' = (Format-VmeValue (Get-VmeProp $h 'hostname'))
                        'Cluster' = $(if ($cl) { $cl.name } else { '--' }); 'Cloud' = (Format-VmeValue (Get-VmeProp $h 'zone.name'))
                        'Host Type' = (Format-VmeValue (Get-VmeProp $h 'computeServerType.name'))
                        'Power State' = (Format-VmeValue (Get-VmeProp $h 'powerState')); 'Status' = (Format-VmeValue (Get-VmeProp $h 'status'))
                        'Status Message' = (Format-VmeValue (Get-VmeProp $h 'statusMessage'))
                        'Operating System' = $(if ($os) { "$(Get-VmeProp $os 'name') $(Get-VmeProp $os 'osVersion')".Trim() } else { Format-VmeValue (Get-VmeProp $h 'osType') })
                        'Platform Version' = (Format-VmeValue (Get-VmeProp $h 'platformVersion'))
                        'Internal IP' = (Format-VmeValue (Get-VmeProp $h 'internalIp')); 'External IP' = (Format-VmeValue (Get-VmeProp $h 'externalIp'))
                        'SSH' = "$(Format-VmeValue (Get-VmeProp $h 'sshUsername'))@$(Format-VmeValue (Get-VmeProp $h 'sshHost')):$(Format-VmeValue (Get-VmeProp $h 'sshPort'))"
                        'CPU Cores' = (Format-VmeValue (Get-VmeProp $h 'maxCores')); 'Cores per Socket' = (Format-VmeValue (Get-VmeProp $h 'coresPerSocket'))
                        'CPU Usage' = (Format-VmePercent (Get-VmeProp $h 'stats.cpuUsage'))
                        'Memory' = "$(Format-VmeBytes (Get-VmeProp $h 'stats.usedMemory')) used of $(Format-VmeBytes (Get-VmeProp $h 'maxMemory')) ($(Format-VmePercent (Get-VmePercent (Get-VmeProp $h 'stats.usedMemory') (Get-VmeProp $h 'stats.maxMemory'))))"
                        'Local Storage' = "$(Format-VmeBytes (Get-VmeProp $h 'stats.usedStorage')) used of $(Format-VmeBytes (Get-VmeProp $h 'maxStorage')) ($(Format-VmePercent (Get-VmePercent (Get-VmeProp $h 'stats.usedStorage') (Get-VmeProp $h 'stats.maxStorage'))))"
                        'Swap Used' = (Format-VmeBytes (Get-VmeProp $h 'stats.usedSwap'))
                        'Agent Installed' = (Format-VmeBool (Get-VmeProp $h 'agentInstalled')); 'Agent Version' = (Format-VmeValue (Get-VmeProp $h 'agentVersion'))
                        'Last Agent Update' = (Format-VmeDate (Get-VmeProp $h 'lastAgentUpdate'))
                        'VMs' = @($v.VMs | Where-Object { "$(Get-VmeProp $_ 'parentServer.id')" -eq "$($h.id)" }).Count
                        'Added' = (Format-VmeDate (Get-VmeProp $h 'dateCreated'))
                    }
                    if ($IL -ge 4) {
                        $row['Labels'] = (Format-VmeValue (Get-VmeProp $h 'labels'))
                        $row['Tags'] = (Format-VmeValue (Get-VmeProp $h 'tags'))
                        $row['Description'] = (Format-VmeValue (Get-VmeProp $h 'description'))
                    }
                    $row = [pscustomobject]$row
                    Set-VmeStyle -Rows $row -Filter { $_.'Power State' -ne 'on' } -Style Critical -Property 'Power State'
                    Set-VmeStyle -Rows $row -Filter { $_.'Agent Installed' -eq 'No' } -Style Warning -Property 'Agent Installed'
                    Write-VmeTable -InputObject $row -Name "Host - $($h.name)" -List

                    $nics = @(Get-VmeProp $h 'interfaces' | Where-Object { $_ })
                    if ($nics.Count) {
                        BlankLine
                        $nrows = @($nics | Sort-Object name | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Interface' = (Format-VmeValue (Get-VmeProp $_ 'name')); 'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name'))
                                    'IP Address' = (Format-VmeValue (Get-VmeProp $_ 'ipAddress')); 'MAC Address' = (Format-VmeValue (Get-VmeProp $_ 'macAddress'))
                                    'Network' = (Format-VmeValue (Get-VmeProp $_ 'network.name')); 'Primary' = (Format-VmeBool (Get-VmeProp $_ 'primaryInterface'))
                                    'DHCP' = (Format-VmeBool (Get-VmeProp $_ 'dhcp')); 'Active' = (Format-VmeBool (Get-VmeProp $_ 'active') -Default $true)
                                }
                            })
                        Write-VmeTable -InputObject $nrows -Name "Network Interfaces - $($h.name)"
                    }
                    $vols = @(Get-VmeProp $h 'volumes' | Where-Object { $_ })
                    if ($IL -ge 4 -and $vols.Count) {
                        BlankLine
                        $vrows = @($vols | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Volume' = (Format-VmeValue (Get-VmeProp $_ 'name')); 'Device' = (Format-VmeValue (Get-VmeProp $_ 'deviceDisplayName'))
                                    'Size' = (Format-VmeBytes (Get-VmeProp $_ 'maxStorage')); 'Used' = (Format-VmeBytes (Get-VmeProp $_ 'usedStorage'))
                                    'Datastore' = (Format-VmeValue (Get-VmeProp $_ 'datastore.name')); 'Root' = (Format-VmeBool (Get-VmeProp $_ 'rootVolume'))
                                }
                            })
                        Write-VmeTable -InputObject $vrows -Name "Volumes - $($h.name)"
                    }
                    if ($IL -ge 5 -and (Get-VmeProp $h 'config')) {
                        BlankLine
                        Write-VmeTable -InputObject @(Get-VmeKeyValueRows (Get-VmeProp $h 'config')) -Name "Host Configuration - $($h.name)" -ColumnWidths 35, 65
                    }
                }
            }
        }
    }
}

function Write-VmeStorageSection {
    $IL = $script:Cfg.InfoLevel.Storage
    $v = $script:Vme
    if ($IL -lt 1) { return }
    $th = $script:Cfg.Thresholds
    $dsRows = @(Get-VmeDatastoreRows)
    if ($dsRows.Count -eq 0 -and $v.StorageServers.Count -eq 0) { return }
    Section -Style Heading1 'Storage' {
        Paragraph 'This section documents the datastores and storage servers available to VM Essentials.'
        BlankLine
        $rows = @($dsRows | ForEach-Object {
                $r = [ordered]@{
                    'Datastore' = $_.Name; 'Type' = (Format-VmeValue $_.Type); 'Cluster' = (Format-VmeValue $_.Cluster)
                    'Capacity' = (Format-VmeBytes $_.Size); 'Free' = (Format-VmeBytes $_.Free); 'Used %' = (Format-VmePercent $_.Percent)
                    'Online' = (Format-VmeBool $_.Online -Default $true)
                }
                if ($IL -ge 2) {
                    $r['Active'] = (Format-VmeBool $_.Active -Default $true); $r['Default'] = (Format-VmeBool $_.Default)
                    $r['Cloud'] = (Format-VmeValue $_.Cloud)
                }
                $r['_pct'] = $_.Percent
                [pscustomobject]$r
            })
        Set-VmeStyle -Rows $rows -Filter { $null -ne $_._pct -and $_._pct -ge $th.StorageCriticalPercent } -Style Critical -Property 'Used %'
        Set-VmeStyle -Rows $rows -Filter { $null -ne $_._pct -and $_._pct -ge $th.StorageWarningPercent -and $_._pct -lt $th.StorageCriticalPercent } -Style Warning -Property 'Used %'
        Set-VmeStyle -Rows $rows -Filter { $_.Online -eq 'No' } -Style Critical -Property 'Online'
        $rows = @($rows | Select-Object -Property * -ExcludeProperty '_pct')
        Write-VmeTable -InputObject $rows -Name 'Datastores'

        if ($IL -ge 3) {
            foreach ($ds in $dsRows) {
                Section -Style Heading2 -ExcludeFromTOC "Datastore $($ds.Name)" {
                    $kv = @(Get-VmeKeyValueRows -Object $ds.Raw -Exclude @('id', 'datastores', 'locations', 'tenants', 'resourcePermissions', 'owner'))
                    Write-VmeTable -InputObject $kv -Name "Datastore - $($ds.Name)" -ColumnWidths 35, 65
                }
            }
        }

        if ($v.StorageServers.Count) {
            Section -Style Heading2 'Storage Servers' {
                $rows = @($v.StorageServers | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Storage Server' = $_.name; 'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name'))
                            'Vendor / Model' = "$(Format-VmeValue (Get-VmeProp $_ 'serverVendor')) $(Format-VmeValue (Get-VmeProp $_ 'serverModel'))"
                            'Serial' = (Format-VmeValue (Get-VmeProp $_ 'serialNumber')); 'Address' = (Format-VmeValue $(if (Get-VmeProp $_ 'serviceUrl') { Get-VmeProp $_ 'serviceUrl' } else { Get-VmeProp $_ 'serviceHost' }))
                            'Status' = (Format-VmeValue (Get-VmeProp $_ 'status')); 'Capacity' = (Format-VmeBytes (Get-VmeProp $_ 'maxStorage'))
                            'Used' = (Format-VmeBytes (Get-VmeProp $_ 'usedStorage'))
                        }
                    })
                Set-VmeStyle -Rows $rows -Filter { $_.Status -notin @('ok', '--') } -Style Warning -Property 'Status'
                Write-VmeTable -InputObject $rows -Name 'Storage Servers'
            }
        }
    }
}

function Write-VmeNetworkSection {
    $IL = $script:Cfg.InfoLevel.Network
    $v = $script:Vme
    if ($IL -lt 1 -or $v.Networks.Count -eq 0) { return }
    Section -Style Heading1 'Networking' {
        Paragraph 'This section documents the networks, IP pools and domains defined in VM Essentials.'
        BlankLine
        $rows = @($v.Networks | ForEach-Object {
                $r = [ordered]@{
                    'Network' = $(if (Get-VmeProp $_ 'displayName') { Get-VmeProp $_ 'displayName' } else { $_.name })
                    'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name')); 'Cloud' = (Format-VmeValue (Get-VmeProp $_ 'zone.name'))
                    'VLAN' = (Format-VmeValue (Get-VmeProp $_ 'vlanId')); 'CIDR' = (Format-VmeValue (Get-VmeProp $_ 'cidr'))
                    'Gateway' = (Format-VmeValue (Get-VmeProp $_ 'gateway')); 'DHCP' = (Format-VmeBool (Get-VmeProp $_ 'dhcpServer'))
                }
                if ($IL -ge 2) {
                    $r['Interface / Bridge'] = (Format-VmeValue $(if (Get-VmeProp $_ 'bridgeName') { Get-VmeProp $_ 'bridgeName' } else { Get-VmeProp $_ 'interfaceName' }))
                    $r['IP Pool'] = (Format-VmeValue (Get-VmeProp $_ 'pool.name'))
                    $r['DNS'] = (Format-VmeValue (@((Get-VmeProp $_ 'dnsPrimary'), (Get-VmeProp $_ 'dnsSecondary')) | Where-Object { $_ }))
                    $r['Active'] = (Format-VmeBool (Get-VmeProp $_ 'active') -Default $true)
                }
                [pscustomobject]$r
            })
        Write-VmeTable -InputObject $rows -Name 'Networks'

        if ($IL -ge 2 -and $v.NetworkPools.Count) {
            Section -Style Heading2 'IP Pools' {
                $rows = @($v.NetworkPools | ForEach-Object {
                        $ranges = @(Get-VmeProp $_ 'ipRanges' | Where-Object { $_ } | ForEach-Object { "$(Get-VmeProp $_ 'startAddress')-$(Get-VmeProp $_ 'endAddress')" })
                        [pscustomobject][ordered]@{
                            'Pool' = $_.name; 'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name')); 'Ranges' = (Format-VmeValue $ranges)
                            'Gateway' = (Format-VmeValue (Get-VmeProp $_ 'gateway')); 'DNS' = (Format-VmeValue (@((Get-VmeProp $_ 'dnsServers')) | Where-Object { $_ }))
                            'Used / Total' = "$(Format-VmeValue (Get-VmeProp $_ 'ipCount')) / $(Format-VmeValue (Get-VmeProp $_ 'freeCount'))"
                        }
                    })
                Write-VmeTable -InputObject $rows -Name 'IP Pools'
            }
        }
        if ($IL -ge 2 -and $v.NetworkDomains.Count) {
            Section -Style Heading2 'Domains' {
                $rows = @($v.NetworkDomains | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Domain' = $_.name; 'Description' = (Format-VmeValue (Get-VmeProp $_ 'description'))
                            'Join Domain Controller' = (Format-VmeBool (Get-VmeProp $_ 'domainController')); 'DC Server' = (Format-VmeValue (Get-VmeProp $_ 'dcServer'))
                            'Public Zone' = (Format-VmeBool (Get-VmeProp $_ 'publicZone'))
                        }
                    })
                Write-VmeTable -InputObject $rows -Name 'Network Domains'
            }
        }
    }
}

function Write-VmeVmSection {
    $IL = $script:Cfg.InfoLevel.VM
    $v = $script:Vme
    if ($IL -lt 1 -or $v.VMs.Count -eq 0) { return }
    $th = $script:Cfg.Thresholds
    $vms = @(Get-VmeVmRows)
    $prot = Get-VmeProtectedIds
    Section -Style Heading1 'Virtual Machines' {
        Paragraph 'This section documents the virtual machines and the VM Essentials instances they belong to.'
        BlankLine
        $on = @($vms | Where-Object { $_.PowerState -eq 'on' })
        $sum = [pscustomobject][ordered]@{
            'Total VMs' = $vms.Count; 'Powered On' = $on.Count; 'Powered Off / Other' = ($vms.Count - $on.Count)
            'Managed Instances' = $v.Instances.Count
            'vCPUs (all / on)' = "$(($vms | Measure-Object Cores -Sum).Sum) / $(($on | Measure-Object Cores -Sum).Sum)"
            'Memory (all / on)' = "$(Format-VmeBytes ($vms | Measure-Object Memory -Sum).Sum) / $(Format-VmeBytes ($on | Measure-Object Memory -Sum).Sum)"
            'Provisioned Storage' = (Format-VmeBytes ($vms | Measure-Object Storage -Sum).Sum)
            'VMs with Snapshots' = @($vms | Where-Object { $_.Snapshots.Count -gt 0 }).Count
        }
        Write-VmeTable -InputObject $sum -Name 'Virtual Machine Summary' -List

        if ($IL -ge 2) {
            BlankLine
            $rows = @($vms | ForEach-Object {
                    $covered = $prot.Servers.ContainsKey("$($_.Id)") -or ($_.Instance -and $prot.Instances.ContainsKey("$($_.Instance.id)"))
                    [pscustomobject][ordered]@{
                        'VM' = $_.Name; 'Power' = (Format-VmeValue $_.PowerState); 'Host' = (Format-VmeValue $_.Host); 'Cluster' = (Format-VmeValue $_.Cluster)
                        'vCPU' = (Format-VmeValue $_.Cores); 'Memory' = (Format-VmeBytes $_.Memory); 'Storage' = (Format-VmeBytes $_.Storage)
                        'OS' = (Format-VmeValue $_.OS); 'IP Address' = (Format-VmeValue $_.IP)
                        'Backup' = $(if ($covered) { 'Yes' } else { 'No' })
                    }
                })
            Set-VmeStyle -Rows $rows -Filter { $_.Power -ne 'on' } -Style Info -Property 'Power'
            Set-VmeStyle -Rows $rows -Filter { $_.Backup -eq 'No' } -Style Warning -Property 'Backup'
            Write-VmeTable -InputObject $rows -Name 'Virtual Machine Inventory'
        }

        if ($IL -ge 3) {
            foreach ($vm in $vms) {
                Section -Style Heading2 $vm.Name {
                    $raw = $vm.Raw
                    $inst = $vm.Instance
                    $row = [ordered]@{
                        'Name' = $vm.Name; 'Power State' = (Format-VmeValue $vm.PowerState); 'Status' = (Format-VmeValue $vm.Status)
                        'Host' = (Format-VmeValue $vm.Host); 'Cluster' = (Format-VmeValue $vm.Cluster); 'Cloud' = (Format-VmeValue $vm.Cloud)
                        'Group' = (Format-VmeValue $vm.Group); 'Instance' = (Format-VmeValue (Get-VmeProp $inst 'name'))
                        'Instance Type / Layout' = "$(Format-VmeValue (Get-VmeProp $inst 'instanceType.name')) / $(Format-VmeValue (Get-VmeProp $inst 'layout.name'))"
                        'Plan' = (Format-VmeValue $vm.Plan); 'Environment' = (Format-VmeValue (Get-VmeProp $inst 'environment'))
                        'Operating System' = (Format-VmeValue $vm.OS); 'Source Image' = (Format-VmeValue (Get-VmeProp $raw 'sourceImage.name'))
                        'vCPU (cores per socket)' = "$(Format-VmeValue $vm.Cores) ($(Format-VmeValue $vm.CoresPerSocket))"
                        'Memory' = (Format-VmeBytes $vm.Memory); 'Storage' = (Format-VmeBytes $vm.Storage)
                        'IP Address' = (Format-VmeValue $vm.IP); 'Hostname' = (Format-VmeValue (Get-VmeProp $raw 'hostname'))
                        'Managed' = (Format-VmeBool $vm.Managed); 'Agent Installed' = (Format-VmeBool $vm.Agent)
                        'Guest Agent' = (Format-VmeValue $vm.GuestAgent)
                        'Owner' = (Format-VmeValue (Get-VmeProp $raw 'owner.username'))
                        'Created' = (Format-VmeDate (Get-VmeProp $raw 'dateCreated'))
                    }
                    if ($IL -ge 4) {
                        $row['Labels'] = (Format-VmeValue (Get-VmeProp $raw 'labels')); $row['Tags'] = (Format-VmeValue (Get-VmeProp $raw 'tags'))
                        $row['Nested Virtualization'] = (Format-VmeValue (Get-VmeProp $raw 'config.nestedVirtualization'))
                        $row['Description'] = (Format-VmeValue (Get-VmeProp $raw 'description'))
                    }
                    Write-VmeTable -InputObject ([pscustomobject]$row) -Name "VM - $($vm.Name)" -List

                    $vols = @(Get-VmeProp $raw 'volumes' | Where-Object { $_ })
                    if ($vols.Count) {
                        BlankLine
                        $vrows = @($vols | Sort-Object { [int](Get-VmeProp $_ 'displayOrder') } | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Disk' = (Format-VmeValue (Get-VmeProp $_ 'name')); 'Size' = (Format-VmeBytes (Get-VmeProp $_ 'maxStorage'))
                                    'Datastore' = (Format-VmeValue (Get-VmeProp $_ 'datastore.name')); 'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name'))
                                    'Controller' = (Format-VmeValue (Get-VmeProp $_ 'controllerMountPoint')); 'Root' = (Format-VmeBool (Get-VmeProp $_ 'rootVolume'))
                                }
                            })
                        Write-VmeTable -InputObject $vrows -Name "Disks - $($vm.Name)"
                    }
                    $nics = @(Get-VmeProp $raw 'interfaces' | Where-Object { $_ })
                    if ($nics.Count) {
                        BlankLine
                        $nrows = @($nics | ForEach-Object {
                                [pscustomobject][ordered]@{
                                    'Interface' = (Format-VmeValue (Get-VmeProp $_ 'name')); 'Network' = (Format-VmeValue (Get-VmeProp $_ 'network.name'))
                                    'IP Address' = (Format-VmeValue (Get-VmeProp $_ 'ipAddress')); 'MAC Address' = (Format-VmeValue (Get-VmeProp $_ 'macAddress'))
                                    'Type' = (Format-VmeValue (Get-VmeProp $_ 'type.name')); 'IP Mode' = (Format-VmeValue (Get-VmeProp $_ 'ipMode'))
                                    'Primary' = (Format-VmeBool (Get-VmeProp $_ 'primaryInterface'))
                                }
                            })
                        Write-VmeTable -InputObject $nrows -Name "Network Interfaces - $($vm.Name)"
                    }
                    if ($script:Cfg.Options.ShowVMSnapshots -and $vm.Snapshots.Count) {
                        BlankLine
                        $srows = @($vm.Snapshots | ForEach-Object {
                                $sd = ConvertFrom-VmeDate (Get-VmeProp $_ 'snapshotCreated'); if (-not $sd) { $sd = ConvertFrom-VmeDate (Get-VmeProp $_ 'dateCreated') }
                                [pscustomobject][ordered]@{
                                    'Snapshot' = (Format-VmeValue (Get-VmeProp $_ 'name')); 'Created' = $(if ($sd) { $sd.ToString('yyyy-MM-dd HH:mm') } else { '--' })
                                    'Age (days)' = $(if ($sd) { [string][math]::Floor(((Get-Date) - $sd).TotalDays) } else { '--' })
                                    'Memory' = (Format-VmeBool (Get-VmeProp $_ 'memorySnapshot')); 'Status' = (Format-VmeValue (Get-VmeProp $_ 'status'))
                                    'Description' = (Format-VmeValue (Get-VmeProp $_ 'description'))
                                }
                            })
                        Set-VmeStyle -Rows $srows -Filter { $_.'Age (days)' -ne '--' -and [int]$_.'Age (days)' -gt $th.SnapshotAgeDays } -Style Warning -Property 'Age (days)'
                        Write-VmeTable -InputObject $srows -Name "Snapshots - $($vm.Name)"
                    }
                }
            }
        }
    }
}

function Write-VmeBackupSection {
    $IL = $script:Cfg.InfoLevel.Backup
    $v = $script:Vme
    if ($IL -lt 1) { return }
    Section -Style Heading1 'Backups' {
        Paragraph 'This section documents the VM Essentials backup configuration, jobs and recent results.'
        BlankLine
        $bs = $v.BackupSettings
        if ($bs) {
            $row = [pscustomobject][ordered]@{
                'Backups Enabled' = (Format-VmeBool (Get-VmeProp $bs 'backupsEnabled')); 'Create Backups by Default' = (Format-VmeBool (Get-VmeProp $bs 'createBackups'))
                'Back Up the Appliance' = (Format-VmeBool (Get-VmeProp $bs 'backupAppliance'))
                'Default Backup Target' = (Format-VmeValue (Get-VmeProp $bs 'defaultStorageBucket')); 'Default Schedule' = (Format-VmeValue (Get-VmeProp $bs 'defaultSchedule'))
                'Default Retention Count' = (Format-VmeValue (Get-VmeProp $bs 'retentionCount'))
                'Synthetic Full Backups' = (Format-VmeBool (Get-VmeProp $bs 'defaultSyntheticFullBackupsEnabled'))
            }
            Set-VmeStyle -Rows $row -Filter { $_.'Backups Enabled' -eq 'No' } -Style Critical -Property 'Backups Enabled'
            Set-VmeStyle -Rows $row -Filter { $_.'Back Up the Appliance' -eq 'No' } -Style Warning -Property 'Back Up the Appliance'
            Write-VmeTable -InputObject $row -Name 'Backup Settings' -List
        }

        Section -Style Heading2 'Backup Jobs' {
            if ($v.BackupJobs.Count -eq 0) { Paragraph 'No backup jobs are configured.' }
            else {
                $rows = @($v.BackupJobs | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Job' = $_.name; 'Enabled' = (Format-VmeBool (Get-VmeProp $_ 'enabled') -Default $true)
                            'Schedule' = (Format-VmeValue $(if (Get-VmeProp $_ 'schedule.name') { Get-VmeProp $_ 'schedule.name' } elseif (Get-VmeProp $_ 'cronExpression') { Get-VmeProp $_ 'cronExpression' } else { Get-VmeProp $_ 'schedule' }))
                            'Retention' = (Format-VmeValue (Get-VmeProp $_ 'retentionCount'))
                            'Provider' = (Format-VmeValue (Get-VmeProp $_ 'backupProvider'))
                            'Next Run' = (Format-VmeDate (Get-VmeProp $_ 'nextFire'))
                            'Backups' = @(Get-VmeProp $_ 'backups' | Where-Object { $_ }).Count
                        }
                    })
                Set-VmeStyle -Rows $rows -Filter { $_.Enabled -eq 'No' } -Style Warning -Property 'Enabled'
                Write-VmeTable -InputObject $rows -Name 'Backup Jobs'
            }
        }

        if ($IL -ge 2 -and $v.Backups.Count) {
            Section -Style Heading2 'Protected Workloads' {
                $rows = @($v.Backups | ForEach-Object {
                        $wl = Get-VmeProp $_ 'instance.name'; if (-not $wl) { $wl = Get-VmeProp $_ 'server.name' }
                        [pscustomobject][ordered]@{
                            'Backup' = $_.name; 'Workload' = (Format-VmeValue $wl); 'Job' = (Format-VmeValue (Get-VmeProp $_ 'job.name'))
                            'Type' = (Format-VmeValue (Get-VmeProp $_ 'backupType.name')); 'Enabled' = (Format-VmeBool (Get-VmeProp $_ 'enabled') -Default $true)
                            'Last Status' = (Format-VmeValue (Get-VmeProp $_ 'lastStatus')); 'Success Rate' = (Format-VmePercent (Get-VmeProp $_ 'stats.successRate'))
                            'Total Size' = (Format-VmeBytes (Get-VmeProp $_ 'stats.totalSize'))
                        }
                    })
                Set-VmeStyle -Rows $rows -Filter { $_.'Last Status' -match 'fail|error' } -Style Critical -Property 'Last Status'
                Write-VmeTable -InputObject $rows -Name 'Protected Workloads'
            }
        }

        if ($IL -ge 3 -and $v.BackupResults.Count) {
            $days = [int]$script:Cfg.Options.BackupResultDays
            $since = (Get-Date).AddDays(-1 * $days)
            $recent = @($v.BackupResults | Where-Object {
                    $sd = ConvertFrom-VmeDate (Get-VmeProp $_ 'startDate'); if (-not $sd) { $sd = ConvertFrom-VmeDate (Get-VmeProp $_ 'dateCreated') }
                    $sd -and $sd -ge $since
                })
            if ($recent.Count) {
                Section -Style Heading2 "Backup Results (last $days days)" {
                    $rows = @($recent | ForEach-Object {
                            $ms = 0L; [void][long]::TryParse("$(Get-VmeProp $_ 'durationMillis')", [ref]$ms)
                            [pscustomobject][ordered]@{
                                'Backup' = (Format-VmeValue (Get-VmeProp $_ 'backup.name')); 'Status' = (Format-VmeValue (Get-VmeProp $_ 'status'))
                                'Started' = (Format-VmeDate (Get-VmeProp $_ 'startDate')); 'Duration' = $(if ($ms -gt 0) { Format-VmeUptime ([math]::Round($ms / 1000)) } else { '--' })
                                'Size' = (Format-VmeBytes (Get-VmeProp $_ 'sizeInBytes')); 'Error' = (Format-VmeValue (Get-VmeProp $_ 'errorMessage'))
                            }
                        })
                    Set-VmeStyle -Rows $rows -Filter { $_.Status -match 'fail|error' } -Style Critical -Property 'Status'
                    Write-VmeTable -InputObject $rows -Name 'Recent Backup Results'
                }
            }
        }

        $vms = @(Get-VmeVmRows)
        $prot = Get-VmeProtectedIds
        $unprot = @($vms | Where-Object { -not ($prot.Servers.ContainsKey("$($_.Id)") -or ($_.Instance -and $prot.Instances.ContainsKey("$($_.Instance.id)"))) })
        Section -Style Heading2 'VMs Without Backup' {
            if ($unprot.Count -eq 0) { Paragraph 'All virtual machines have a backup configured.' }
            else {
                $rows = @($unprot | ForEach-Object { [pscustomobject][ordered]@{ 'VM' = $_.Name; 'Cluster' = (Format-VmeValue $_.Cluster); 'Power' = (Format-VmeValue $_.PowerState) } })
                Set-VmeStyle -Rows $rows -Style Warning
                Write-VmeTable -InputObject $rows -Name 'VMs Without Backup' -ColumnWidths 50, 30, 20
            }
        }
    }
}

function Write-VmeAccessSection {
    $IL = $script:Cfg.InfoLevel.Access
    $v = $script:Vme
    if ($IL -lt 1 -or $v.Users.Count -eq 0) { return }
    Section -Style Heading1 'Access Control' {
        Paragraph 'This section documents the users, roles and user groups configured in VM Essentials.'
        BlankLine
        $rows = @($v.Users | ForEach-Object {
                $r = [ordered]@{
                    'Username' = $_.username; 'Name' = (Format-VmeValue $(if (Get-VmeProp $_ 'displayName') { Get-VmeProp $_ 'displayName' } else { "$(Get-VmeProp $_ 'firstName') $(Get-VmeProp $_ 'lastName')".Trim() }))
                    'Roles' = (Format-VmeValue (@(Get-VmeProp $_ 'roles' | Where-Object { $_ } | ForEach-Object { if (Get-VmeProp $_ 'authority') { Get-VmeProp $_ 'authority' } else { Get-VmeProp $_ 'name' } })))
                    'Enabled' = (Format-VmeBool (Get-VmeProp $_ 'enabled') -Default $true)
                    'Locked' = (Format-VmeBool (Get-VmeProp $_ 'accountLocked'))
                    'Last Login' = (Format-VmeDate (Get-VmeProp $_ 'lastLoginDate'))
                }
                if ($IL -ge 2) {
                    $r['Email'] = (Format-VmeValue (Get-VmeProp $_ 'email'))
                    $r['2FA'] = (Format-VmeBool (Get-VmeProp $_ 'isUsing2FA'))
                }
                [pscustomobject]$r
            })
        Set-VmeStyle -Rows $rows -Filter { $_.Locked -eq 'Yes' } -Style Info -Property 'Locked'
        Write-VmeTable -InputObject $rows -Name 'Users'

        if ($IL -ge 2 -and $v.Roles.Count) {
            Section -Style Heading2 'Roles' {
                $rows = @($v.Roles | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Role' = $(if (Get-VmeProp $_ 'authority') { Get-VmeProp $_ 'authority' } else { $_.name }); 'Type' = (Format-VmeValue (Get-VmeProp $_ 'roleType'))
                            'Scope' = (Format-VmeValue (Get-VmeProp $_ 'scope')); 'Description' = (Format-VmeValue (Get-VmeProp $_ 'description'))
                            'Users' = 0
                        }
                    })
                # count users per role
                foreach ($role in $v.Roles) {
                    $cnt = 0
                    foreach ($u in $v.Users) { foreach ($ur in @(Get-VmeProp $u 'roles')) { if ($ur -and "$($ur.id)" -eq "$($role.id)") { $cnt++ } } }
                    $label = $(if (Get-VmeProp $role 'authority') { Get-VmeProp $role 'authority' } else { $role.name })
                    foreach ($r in $rows) { if ($r.Role -eq $label) { $r.Users = $cnt } }
                }
                Write-VmeTable -InputObject $rows -Name 'Roles'
            }
        }
        if ($IL -ge 2 -and $v.UserGroups.Count) {
            Section -Style Heading2 'User Groups' {
                $rows = @($v.UserGroups | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'User Group' = $_.name; 'Description' = (Format-VmeValue (Get-VmeProp $_ 'description'))
                            'Members' = (Format-VmeValue (@(Get-VmeProp $_ 'users' | Where-Object { $_ } | ForEach-Object { Get-VmeProp $_ 'username' })))
                            'Sudo' = (Format-VmeBool (Get-VmeProp $_ 'sudoUser')); 'Server Group' = (Format-VmeValue (Get-VmeProp $_ 'serverGroup'))
                        }
                    })
                Write-VmeTable -InputObject $rows -Name 'User Groups'
            }
        }
    }
}

function Write-VmePolicySection {
    $IL = $script:Cfg.InfoLevel.Policy
    $v = $script:Vme
    if ($IL -lt 1 -or $v.Policies.Count -eq 0) { return }
    Section -Style Heading1 'Policies' {
        $rows = @($v.Policies | ForEach-Object {
                $scope = 'Global'
                if (Get-VmeProp $_ 'zone') { $scope = "Cloud: $(Get-VmeProp $_ 'zone.name')" }
                elseif (Get-VmeProp $_ 'site') { $scope = "Group: $(Get-VmeProp $_ 'site.name')" }
                elseif (Get-VmeProp $_ 'user') { $scope = "User: $(Get-VmeProp $_ 'user.username')" }
                elseif (Get-VmeProp $_ 'role') { $scope = "Role: $(Get-VmeProp $_ 'role.authority')" }
                [pscustomobject][ordered]@{
                    'Policy' = $(if ($_.name) { $_.name } else { Get-VmeProp $_ 'policyType.name' }); 'Type' = (Format-VmeValue (Get-VmeProp $_ 'policyType.name'))
                    'Scope' = $scope; 'Enabled' = (Format-VmeBool (Get-VmeProp $_ 'enabled') -Default $true)
                    'Description' = (Format-VmeValue (Get-VmeProp $_ 'description'))
                }
            })
        Write-VmeTable -InputObject $rows -Name 'Policies'
    }
}

function Write-VmeLibrarySection {
    $IL = $script:Cfg.InfoLevel.Library
    $v = $script:Vme
    if ($IL -lt 1 -or ($v.VirtualImages.Count -eq 0 -and $v.ServicePlans.Count -eq 0)) { return }
    Section -Style Heading1 'Library' {
        if ($v.VirtualImages.Count) {
            Section -Style Heading2 'Virtual Images' {
                $rows = @($v.VirtualImages | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Image' = $_.name; 'Type' = (Format-VmeValue (Get-VmeProp $_ 'imageType')); 'OS' = (Format-VmeValue (Get-VmeProp $_ 'osType'))
                            'Size' = (Format-VmeBytes (Get-VmeProp $_ 'rawSize')); 'UEFI' = (Format-VmeBool (Get-VmeProp $_ 'uefi'))
                            'Cloud-Init' = (Format-VmeBool (Get-VmeProp $_ 'isCloudInit')); 'VirtIO' = (Format-VmeBool (Get-VmeProp $_ 'virtioSupported'))
                            'Status' = (Format-VmeValue (Get-VmeProp $_ 'status'))
                        }
                    })
                Write-VmeTable -InputObject $rows -Name 'Virtual Images'
            }
        }
        if ($IL -ge 2 -and $v.ServicePlans.Count) {
            Section -Style Heading2 'Service Plans' {
                $rows = @($v.ServicePlans | Where-Object { "$(Get-VmeProp $_ 'active')" -ne 'False' } | ForEach-Object {
                        [pscustomobject][ordered]@{
                            'Plan' = $_.name; 'Provision Type' = (Format-VmeValue (Get-VmeProp $_ 'provisionType.name'))
                            'Cores' = (Format-VmeValue (Get-VmeProp $_ 'maxCores')); 'Memory' = (Format-VmeBytes (Get-VmeProp $_ 'maxMemory'))
                            'Storage' = (Format-VmeBytes (Get-VmeProp $_ 'maxStorage')); 'Custom Sizes' = (Format-VmeBool (Get-VmeProp $_ 'customMaxMemory'))
                        }
                    })
                Write-VmeTable -InputObject $rows -Name 'Service Plans'
            }
        }
    }
}

function Write-VmeAlarmSection {
    $IL = $script:Cfg.InfoLevel.Alarm
    $v = $script:Vme
    if ($IL -lt 1) { return }
    Section -Style Heading1 'Open Alarms' {
        $alarms = @($v.Alarms | Where-Object { $_ } | Select-Object -First ([int]$script:Cfg.Options.MaxAlarms))
        if ($alarms.Count -eq 0) { Paragraph 'There are no open (unacknowledged) alarms.'; return }
        $rows = @($alarms | ForEach-Object {
                $ref = Get-VmeProp $_ 'refName'; if (-not $ref) { $ref = Get-VmeProp $_ 'resourceName' }
                [pscustomobject][ordered]@{
                    'Alarm' = (Format-VmeValue $_.name); 'Severity' = (Format-VmeValue (Get-VmeProp $_ 'severity'))
                    'Resource' = (Format-VmeValue $ref); 'Status' = (Format-VmeValue (Get-VmeProp $_ 'status'))
                    'Raised' = (Format-VmeDate (Get-VmeProp $_ 'dateCreated'))
                }
            })
        Set-VmeStyle -Rows $rows -Filter { $_.Severity -match 'crit|error' } -Style Critical
        Set-VmeStyle -Rows $rows -Filter { $_.Severity -notmatch 'crit|error' } -Style Warning
        Write-VmeTable -InputObject $rows -Name 'Open Alarms'
    }
}
#endregion

#region ---------------------------------------------------------------- Main
$script:Cfg = ConvertTo-VmeHashtable ($script:DefaultConfigJson | ConvertFrom-Json)

if (-not $OutputFolderPath) {
    if ($IsLinux -or $IsMacOS) { $OutputFolderPath = Join-Path $HOME 'AsBuiltReport' } else { $OutputFolderPath = 'C:\temp' }
}

if ($GenerateConfig) {
    if (-not $ReportConfigFilePath) { $ReportConfigFilePath = Join-Path $OutputFolderPath 'HPE.VMEssentials.AsBuiltReport.json' }
    $dir = Split-Path -Path $ReportConfigFilePath -Parent
    if ($dir -and -not (Test-Path $dir)) { $null = New-Item -Path $dir -ItemType Directory -Force }
    $script:DefaultConfigJson | Set-Content -Path $ReportConfigFilePath -Encoding UTF8
    Write-Host "Default report configuration written to $ReportConfigFilePath" -ForegroundColor Green
    return
}

if ($ReportConfigFilePath) {
    if (-not (Test-Path $ReportConfigFilePath)) { throw "Report configuration file not found: $ReportConfigFilePath" }
    $userCfg = ConvertTo-VmeHashtable (Get-Content -Path $ReportConfigFilePath -Raw | ConvertFrom-Json)
    $script:Cfg = Merge-VmeConfig -Base $script:Cfg -Override $userCfg
    Write-VmeLog "Loaded report configuration from $ReportConfigFilePath"
}
$script:ApiTimeoutSec = $ApiTimeoutSec
$script:Findings = New-Object System.Collections.Generic.List[object]
$script:SectionErrors = 0

if (-not (Get-Module -ListAvailable -Name PScribo)) {
    Write-VmeLog 'PScribo module not found - installing for the current user'
    try {
        if ($PSVersionTable.PSVersion.Major -lt 6) { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 }
        Install-Module -Name PScribo -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    }
    catch { throw "PScribo is required. Install it with 'Install-Module PScribo' and re-run. ($($_.Exception.Message))" }
}
Import-Module PScribo -ErrorAction Stop
if (-not (Test-Path $OutputFolderPath)) { $null = New-Item -Path $OutputFolderPath -ItemType Directory -Force }

Initialize-VmeTls
Write-VmeLog "Connecting to $Target"
$script:WhoAmI = Connect-VmeApi
Write-VmeLog "Connected as $script:VmeAuthUser"

$script:Vme = Get-VmeData
$verText = Get-VmeProp $script:Vme.Health 'buildVersion'
Write-VmeLog ("VME Manager version {0}: {1} cluster(s), {2} host(s), {3} VM(s)" -f $(if ($verText) { $verText } else { '?' }), $script:Vme.Clusters.Count, $script:Vme.Hosts.Count, $script:Vme.VMs.Count)

if ($EnableHealthCheck) {
    Write-VmeLog 'Running health checks'
    Invoke-VmeHealthAnalysis
    Write-VmeLog "Health checks complete: $($script:Findings.Count) finding(s)"
}

$label = $Target
$applianceName = Get-VmeProp $script:Vme.Settings 'applianceUrl'
if ($applianceName) { $label = ($applianceName -replace '^https?://', '' -replace '/.*$', '') }
$fileName = "$($script:Cfg.Report.Name) - $label" -replace '[\\/:*?"<>|]', '_'
if ($Timestamp) { $fileName += " - $(Get-Date -Format 'yyyy-MM-dd_HH-mm-ss')" }

Write-VmeLog 'Generating report document'
$document = Document -Name $fileName {
    DocumentOption -EnableSectionNumbering -PageSize $PageSize -DefaultFont 'Arial' -MarginLeftAndRight 71 -MarginTopAndBottom 71 -Orientation Portrait

    Style -Name 'Title' -Size 24 -Color '01A982' -Align Center
    Style -Name 'Title2' -Size 18 -Color '425563' -Align Center
    Style -Name 'Title3' -Size 12 -Color '425563' -Align Left
    Style -Name 'Heading1' -Size 16 -Color '01A982'
    Style -Name 'Heading2' -Size 14 -Color '01A982'
    Style -Name 'Heading3' -Size 12 -Color '01A982'
    Style -Name 'Heading4' -Size 11 -Color '01A982'
    Style -Name 'Normal' -Size 10 -Color '565656' -Default
    Style -Name 'Caption' -Size 10 -Color '565656' -Italic -Align Left
    Style -Name 'Header' -Size 10 -Color '565656' -Align Center
    Style -Name 'Footer' -Size 10 -Color '565656' -Align Center
    Style -Name 'TOC' -Size 16 -Color '01A982'
    Style -Name 'TableDefaultHeading' -Size 10 -Color 'FFFFFF' -BackgroundColor '01A982'
    Style -Name 'TableDefaultRow' -Size 10 -Color '565656'
    Style -Name 'Critical' -Size 10 -Color '565656' -BackgroundColor 'FEDDD7'
    Style -Name 'Warning' -Size 10 -Color '565656' -BackgroundColor 'FFF4C7'
    Style -Name 'Info' -Size 10 -Color '565656' -BackgroundColor 'E3F5FC'
    Style -Name 'OK' -Size 10 -Color '565656' -BackgroundColor 'DFF0D0'
    TableStyle -Id 'TableDefaultStyle' -HeaderStyle 'TableDefaultHeading' -RowStyle 'TableDefaultRow' -BorderColor '01A982' -Align Left -CaptionStyle 'Caption' -CaptionLocation Below -BorderWidth 0.25 -PaddingTop 1 -PaddingBottom 1.5 -PaddingLeft 2 -PaddingRight 2 -Default

    if ($script:Cfg.Report.ShowHeaderFooter) {
        Header -Default { Paragraph -Style Header "$($script:Cfg.Report.Name) - $label" }
        Footer -Default { Paragraph -Style Footer "Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') - v$($script:Cfg.Report.Version)" }
    }

    BlankLine -Count 11
    Paragraph -Style Title $script:Cfg.Report.Name
    if ($CompanyName) { BlankLine; Paragraph -Style Title2 $CompanyName }
    BlankLine -Count 3
    $cover = [pscustomobject][ordered]@{
        'VME Manager' = $label
        'Version'     = $(if ($verText) { $verText } else { '--' })
        'Clusters'    = "$($script:Vme.Clusters.Count)"
        'Hosts'       = "$($script:Vme.Hosts.Count)"
        'VMs'         = "$($script:Vme.VMs.Count)"
        'Report Date' = (Get-Date -Format 'MMMM d, yyyy')
        'Prepared By' = $(if ($env:USERNAME) { $env:USERNAME } elseif ($env:USER) { $env:USER } else { '--' })
        'Status'      = $script:Cfg.Report.Status
    }
    Table -Name 'Cover Page' -List -ColumnWidths 35, 65 -InputObject $cover
    PageBreak

    if ($script:Cfg.Report.ShowTableOfContents) { TOC -Name 'Table of Contents'; PageBreak }

    if ($EnableHealthCheck) { Invoke-VmeReportSection 'Health Check Summary' { Write-VmeHealthSummarySection }; PageBreak }
    Invoke-VmeReportSection 'VM Essentials Manager' { Write-VmeApplianceSection }
    Invoke-VmeReportSection 'License' { Write-VmeLicenseSection }
    Invoke-VmeReportSection 'Clouds and Groups' { Write-VmeCloudSection }
    Invoke-VmeReportSection 'Clusters' { Write-VmeClusterSection }
    Invoke-VmeReportSection 'Hosts' { Write-VmeHostSection }
    Invoke-VmeReportSection 'Storage' { Write-VmeStorageSection }
    Invoke-VmeReportSection 'Networking' { Write-VmeNetworkSection }
    Invoke-VmeReportSection 'Virtual Machines' { Write-VmeVmSection }
    Invoke-VmeReportSection 'Backups' { Write-VmeBackupSection }
    Invoke-VmeReportSection 'Access Control' { Write-VmeAccessSection }
    Invoke-VmeReportSection 'Policies' { Write-VmePolicySection }
    Invoke-VmeReportSection 'Library' { Write-VmeLibrarySection }
    Invoke-VmeReportSection 'Open Alarms' { Write-VmeAlarmSection }
}

$files = $document | Export-Document -Path $OutputFolderPath -Format $Format -Options @{ TextWidth = 240 } -PassThru
if ($ExportJson) {
    $jsonPath = Join-Path $OutputFolderPath "$fileName.json"
    $script:Vme | ConvertTo-Json -Depth 10 | Set-Content -Path $jsonPath -Encoding UTF8
    Write-VmeLog "Raw data exported to $jsonPath"
}

Write-Host ''
if ($script:SectionErrors) { Write-Host "Report generated with $script:SectionErrors section error(s) - see warnings above." -ForegroundColor Yellow }
else { Write-Host 'Report generation complete.' -ForegroundColor Green }
foreach ($f in @($files)) { if ($f) { Write-Host "  $f" -ForegroundColor Green } }
if ($EnableHealthCheck) {
    $c = @($script:Findings | Where-Object { $_.Severity -eq 'Critical' }).Count
    $w = @($script:Findings | Where-Object { $_.Severity -eq 'Warning' }).Count
    Write-Host ("  Health checks: {0} critical, {1} warning, {2} info" -f $c, $w, ($script:Findings.Count - $c - $w)) -ForegroundColor Yellow
}
#endregion
