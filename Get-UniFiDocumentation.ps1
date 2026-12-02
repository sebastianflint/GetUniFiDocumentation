<#
.SYNOPSIS
    Creates a complete HTML documentation of a UniFi environment (multiple sites in a UniFi Fabric).

.DESCRIPTION
    Uses a Site Manager / Fabric API key (unifi.ui.com > API) to read:

      * Site Manager API (api.ui.com/v1): consoles, sites, devices, ISP metrics, SD-WAN (Site Magic)
      * Network Integration API of every console, through the Site Manager cloud connector
        (api.ui.com/v1/connector/consoles/{id}/proxy/network/integration/v1/...):
        devices with ports, radios and live stats, uplink topology, clients, networks/VLANs, DHCP,
        Wi-Fi broadcasts, WANs, VPN servers, site-to-site tunnels, firewall zones and policies,
        switch ACLs, DNS policies, traffic matching lists, LAGs, switch stacks, MC-LAG,
        RADIUS profiles, device tags and hotspot vouchers.

    Everything is written to a single self-contained HTML file (sortable and filterable tables,
    dark mode, print layout). No modules are required. Works with Windows PowerShell 5.1 and PowerShell 7+.

    The key is used read-only: the script only sends GET requests.

.PARAMETER ApiKey
    One or more Site Manager / Fabric API keys. Keys are scoped to one fabric (or to the account's
    independent sites), so pass several keys to document several fabrics in one report.
    Defaults to the UNIFI_API_KEY environment variable (comma-separated for several keys).
    If nothing is given, the script prompts for the key without echoing it.

.PARAMETER OutputPath
    Path of the HTML file. Default: .\UniFi-Documentation_<date>_<time>.html

.PARAMETER Title
    Title shown in the report.

.PARAMETER SiteName
    Only document sites whose name matches one of these wildcard patterns, e.g. 'Berlin*','Hamburg*'.

.PARAMETER SkipLocalApi
    Only use the Site Manager API (fast, but no VLANs, SSIDs, firewall, ports, topology...).

.PARAMETER SkipDeviceDetails
    Do not request per-device details and statistics (ports, radios, CPU, memory, uplink).
    Saves two requests per device on large sites.

.PARAMETER SkipClients
    Do not list connected clients.

.PARAMETER IncludeSecrets
    Include Wi-Fi passphrases and hotspot voucher codes in the report. Off by default (masked).

.PARAMETER IspMetrics
    Time range for WAN latency/uptime metrics: 24h (5-minute values), 7d or 30d (hourly values), or none.

.PARAMETER ExportJson
    Also write the collected raw data as JSON next to the HTML file.

.PARAMETER Open
    Open the report in the default browser when done.

.EXAMPLE
    .\Get-UniFiDocumentation.ps1 -ApiKey 'xxxxxxxx' -Open

.EXAMPLE
    $env:UNIFI_API_KEY = 'key-fabric-1,key-fabric-2'
    .\Get-UniFiDocumentation.ps1 -OutputPath C:\Docs\UniFi.html -ExportJson

.EXAMPLE
    .\Get-UniFiDocumentation.ps1 -SiteName 'Berlin*' -SkipClients -IspMetrics 7d

.NOTES
    Create the key in UniFi Site Manager (unifi.ui.com) inside the fabric: API > Create API Key.
    Give it the Site Manager and Network scopes. A key created outside the fabric only sees
    independent sites.
#>
[CmdletBinding()]
param(
    [string[]]$ApiKey,
    [string]$OutputPath,
    [string]$Title = 'UniFi Environment Documentation',
    [string[]]$SiteName,
    [switch]$SkipLocalApi,
    [switch]$SkipDeviceDetails,
    [switch]$SkipClients,
    [switch]$IncludeSecrets,
    [ValidateSet('24h', '7d', '30d', 'none')]
    [string]$IspMetrics = '24h',
    [switch]$ExportJson,
    [switch]$Open,
    [int]$MaxRetries = 5,
    [int]$TimeoutSec = 90
)

$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.0.1'
$BaseUrl = 'https://api.ui.com'
$script:RequestCount = 0
$script:Errors = New-Object System.Collections.Generic.List[object]
$started = Get-Date
$Mask = '********'

# Windows PowerShell 5.1: without this, arrays can end up serialized as {"value":[...],"Count":n}
if ($PSVersionTable.PSVersion.Major -lt 6) { Remove-TypeData -TypeName System.Array -ErrorAction SilentlyContinue }
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }

# ------------------------------------------------------------------ output helpers
function Write-Step([string]$Text) { Write-Host ''; Write-Host "  $Text" -ForegroundColor Cyan }
function Write-Ok([string]$Text)   { Write-Host "    + $Text" -ForegroundColor Green }
function Write-Info([string]$Text) { Write-Host "    $Text" -ForegroundColor Gray }
function Write-Bad([string]$Text)  { Write-Host "    ! $Text" -ForegroundColor Yellow }

function Add-CollectionError([string]$Scope, [string]$Message) {
    $script:Errors.Add([pscustomobject]@{ scope = $Scope; message = $Message })
    Write-Bad "$Scope : $Message"
}

# ------------------------------------------------------------------ API key(s)
if (-not $ApiKey -or $ApiKey.Count -eq 0) {
    if ($env:UNIFI_API_KEY) { $ApiKey = $env:UNIFI_API_KEY -split '[,;\s]+' }
}
if (-not $ApiKey -or $ApiKey.Count -eq 0) {
    $sec = Read-Host -AsSecureString -Prompt 'UniFi Site Manager / Fabric API key'
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try { $ApiKey = @([Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}
$ApiKey = @($ApiKey | ForEach-Object { "$_".Trim() } | Where-Object { $_ } | Select-Object -Unique)
if ($ApiKey.Count -eq 0) { throw 'No API key given. Use -ApiKey or set $env:UNIFI_API_KEY.' }

if (-not $OutputPath) {
    $OutputPath = Join-Path (Get-Location).Path ('UniFi-Documentation_{0:yyyy-MM-dd_HHmm}.html' -f $started)
}
$OutputPath = [IO.Path]::GetFullPath($OutputPath)

# ------------------------------------------------------------------ HTTP
function Invoke-UniFi {
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)][string]$Path,
        [hashtable]$Query
    )
    $ProgressPreference = 'SilentlyContinue'   # the download progress bar slows Invoke-WebRequest down a lot in 5.1
    $uri = $BaseUrl + $Path
    if ($Query -and $Query.Count) {
        $pairs = foreach ($k in $Query.Keys) {
            $v = $Query[$k]
            if ($null -ne $v -and "$v" -ne '') { '{0}={1}' -f [uri]::EscapeDataString([string]$k), [uri]::EscapeDataString([string]$v) }
        }
        if ($pairs) { $uri += '?' + ($pairs -join '&') }
    }
    $attempt = 0
    while ($true) {
        $attempt++
        $script:RequestCount++
        try {
            $resp = Invoke-WebRequest -Uri $uri -Method Get -UseBasicParsing -TimeoutSec $TimeoutSec -ErrorAction Stop `
                -Headers @{ 'X-API-Key' = $Key; 'Accept' = 'application/json' }
            # Decode as UTF-8 ourselves: Windows PowerShell falls back to ISO-8859-1 when no charset is sent,
            # which would break umlauts in site, device and SSID names.
            $text = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
            if ([string]::IsNullOrWhiteSpace($text)) { return $null }
            return ($text | ConvertFrom-Json)
        }
        catch {
            $status = 0
            $response = $_.Exception.Response
            if ($response) { try { $status = [int]$response.StatusCode } catch { } }
            $body = $null
            if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $body = $_.ErrorDetails.Message }

            $retryable = ($status -eq 429) -or ($status -ge 500) -or ($status -eq 0 -and $_.Exception -is [System.Net.WebException]) -or ($status -eq 0 -and $_.Exception.GetType().Name -match 'HttpRequestException|TaskCanceled')
            if ($retryable -and $attempt -le $MaxRetries) {
                $wait = [math]::Min(60, [math]::Pow(2, $attempt))
                $ra = $null
                try {
                    if ($response.Headers -is [System.Net.WebHeaderCollection]) { $ra = $response.Headers['Retry-After'] }
                    elseif ($response.Headers.RetryAfter -and $response.Headers.RetryAfter.Delta) { $ra = $response.Headers.RetryAfter.Delta.TotalSeconds }
                } catch { }
                if (-not $ra -and $body -match 'retry after ([\d.]+)s') { $ra = $Matches[1] }
                if ($ra -as [double]) { $wait = [math]::Min(120, [math]::Ceiling([double]$ra) + 1) }
                Write-Verbose "HTTP $status on $Path, retry $attempt/$MaxRetries in $wait s"
                if ($status -eq 429) { Write-Info "Rate limit reached, waiting $wait s..." }
                Start-Sleep -Seconds $wait
                continue
            }
            $msg = $_.Exception.Message
            if ($body) { $msg = $body }
            if ($msg.Length -gt 300) { $msg = $msg.Substring(0, 300) + '...' }
            throw ('HTTP {0}: {1}' -f $status, ($msg -replace '\s+', ' '))
        }
    }
}

# Site Manager list endpoints (nextToken paging)
function Get-SMList {
    param([string]$Key, [string]$Path, [hashtable]$Query)
    $all = New-Object System.Collections.Generic.List[object]
    $token = $null
    $seen = @{}
    do {
        $q = @{}
        if ($Query) { foreach ($k in $Query.Keys) { $q[$k] = $Query[$k] } }
        if ($token) { $q['nextToken'] = $token }
        $r = Invoke-UniFi -Key $Key -Path $Path -Query $q
        foreach ($i in @($r.data)) { if ($null -ne $i) { $all.Add($i) } }
        $token = $r.nextToken
        if ($token) { if ($seen.ContainsKey($token)) { break }; $seen[$token] = $true }
    } while ($token)
    return , $all.ToArray()
}

# Network Integration API through the cloud connector (offset/limit paging)
function Invoke-Net {
    param([string]$Key, [string]$HostId, [string]$Path, [hashtable]$Query)
    Invoke-UniFi -Key $Key -Path "/v1/connector/consoles/$HostId/proxy/network/integration$Path" -Query $Query
}
function Get-NetList {
    param([string]$Key, [string]$HostId, [string]$Path)
    $all = New-Object System.Collections.Generic.List[object]
    $offset = 0
    $limit = 200
    while ($true) {
        $r = Invoke-Net -Key $Key -HostId $HostId -Path $Path -Query @{ offset = $offset; limit = $limit }
        if ($null -eq $r) { break }
        if ($r -is [array]) { foreach ($i in $r) { $all.Add($i) }; break }   # endpoint without paging envelope
        $items = @(@($r.data) | Where-Object { $null -ne $_ })
        foreach ($i in $items) { $all.Add($i) }
        $offset += $items.Count
        if ($items.Count -eq 0 -or $null -eq $r.totalCount -or $offset -ge [int]$r.totalCount) { break }
    }
    return , $all.ToArray()
}

# Run a block, log failures, return $Default on error
function Try-Get {
    param([string]$Scope, [scriptblock]$Block, $Default = @())
    try { return (& $Block) }
    catch { Add-CollectionError $Scope $_.Exception.Message; return $Default }
}

function Get-Prop($Object, [string]$Path) {
    $v = $Object
    foreach ($p in $Path.Split('.')) {
        if ($null -eq $v) { return $null }
        $prop = $v.PSObject.Properties[$p]
        if (-not $prop) { return $null }
        $v = $prop.Value
    }
    return $v
}

function Get-HostLabel($HostObj) {
    $n = Get-Prop $HostObj 'reportedState.name'
    if (-not $n) { $n = Get-Prop $HostObj 'reportedState.hostname' }
    if (-not $n) { $n = $HostObj.id }
    return $n
}

function Test-SiteSelected([string]$Name) {
    if (-not $SiteName) { return $true }
    foreach ($p in $SiteName) { if ($Name -like $p) { return $true } }
    return $false
}

function Hide-WifiSecrets($Wifi) {
    if ($IncludeSecrets -or $null -eq $Wifi) { return }
    $sc = Get-Prop $Wifi 'securityConfiguration'
    if (-not $sc) { return }
    if ($sc.PSObject.Properties['passphrase'] -and $sc.passphrase) { $sc.passphrase = $Mask }
    foreach ($psk in @(Get-Prop $sc 'presharedKeys')) { if ($psk -and $psk.PSObject.Properties['passphrase']) { $psk.passphrase = $Mask } }
    $rc = Get-Prop $sc 'radiusConfiguration'
    if ($rc) { foreach ($p in @($rc.PSObject.Properties | Where-Object { $_.Name -match 'secret|password' })) { $p.Value = $Mask } }
}

# ------------------------------------------------------------------ collection: Site Manager
Write-Host ''
Write-Host "  UniFi documentation $ScriptVersion" -ForegroundColor White
Write-Info ("{0} API key(s), output: {1}" -f $ApiKey.Count, $OutputPath)

$hostMap   = [ordered]@{}   # hostId -> host
$hostKey   = @{}            # hostId -> key that reaches it
$siteList  = New-Object System.Collections.Generic.List[object]
$siteSeen  = @{}
$devGroups = New-Object System.Collections.Generic.List[object]
$devSeen   = @{}
$ispList   = New-Object System.Collections.Generic.List[object]
$sdwanList = New-Object System.Collections.Generic.List[object]
$sdwanSeen = @{}

$keyNo = 0
foreach ($key in $ApiKey) {
    $keyNo++
    $kl = 'Site Manager'
    if ($ApiKey.Count -gt 1) { $kl = "Key $keyNo" }
    Write-Step "$kl : consoles, sites and devices"

    $hosts = Try-Get "$kl / hosts" { Get-SMList -Key $key -Path '/v1/hosts' }
    foreach ($h in $hosts) {
        if (-not $hostMap.Contains($h.id)) { $hostMap[$h.id] = $h; $hostKey[$h.id] = $key }
    }
    Write-Ok ("{0} console(s)" -f @($hosts).Count)

    $sites = Try-Get "$kl / sites" { Get-SMList -Key $key -Path '/v1/sites' }
    $n = 0
    foreach ($s in $sites) {
        $id = "$($s.hostId)|$($s.siteId)"
        if ($siteSeen.ContainsKey($id)) { continue }
        $nm = Get-Prop $s 'meta.desc'; if (-not $nm) { $nm = Get-Prop $s 'meta.name' }
        if (-not (Test-SiteSelected $nm)) { continue }
        $siteSeen[$id] = $true; $siteList.Add($s); $n++
        if (-not $hostKey.ContainsKey($s.hostId)) { $hostKey[$s.hostId] = $key }
    }
    Write-Ok "$n site(s)"

    $devs = Try-Get "$kl / devices" { Get-SMList -Key $key -Path '/v1/devices' }
    $dc = 0
    foreach ($g in $devs) {
        if ($devSeen.ContainsKey($g.hostId)) { continue }
        $devSeen[$g.hostId] = $true; $devGroups.Add($g); $dc += @($g.devices).Count
    }
    Write-Ok "$dc device(s)"

    if ($IspMetrics -ne 'none') {
        $type = '1h'
        if ($IspMetrics -eq '24h') { $type = '5m' }
        $metrics = Try-Get "$kl / isp-metrics" { Get-SMList -Key $key -Path "/v1/isp-metrics/$type" -Query @{ duration = $IspMetrics } }
        foreach ($m in $metrics) {
            $periods = New-Object System.Collections.Generic.List[object]
            foreach ($p in @($m.periods)) {
                $w = Get-Prop $p 'data.wan'
                if ($w) {
                    $periods.Add([pscustomobject]@{
                        t = $p.metricTime; lat = $w.avgLatency; maxLat = $w.maxLatency; loss = $w.packetLoss
                        upt = $w.uptime; down = $w.download_kbps; up = $w.upload_kbps
                    })
                }
            }
            $ispList.Add([pscustomobject]@{ hostId = $m.hostId; siteId = $m.siteId; metricType = $m.metricType; periods = $periods.ToArray() })
        }
        Write-Ok ("ISP metrics for {0} site(s)" -f @($metrics).Count)
    }

    $configs = Try-Get "$kl / sd-wan-configs" { Get-SMList -Key $key -Path '/v1/sd-wan-configs' }
    foreach ($c in $configs) {
        if ($sdwanSeen.ContainsKey($c.id)) { continue }
        $sdwanSeen[$c.id] = $true
        $cfg = Try-Get "SD-WAN $($c.name)" { (Invoke-UniFi -Key $key -Path "/v1/sd-wan-configs/$($c.id)").data } $c
        $st  = Try-Get "SD-WAN $($c.name) status" { (Invoke-UniFi -Key $key -Path "/v1/sd-wan-configs/$($c.id)/status").data } $null
        $sdwanList.Add([pscustomobject]@{ id = $c.id; config = $cfg; status = $st })
    }
    if (@($configs).Count) { Write-Ok ("{0} SD-WAN configuration(s)" -f @($configs).Count) }
}

# ------------------------------------------------------------------ collection: Network API per console
$localList = New-Object System.Collections.Generic.List[object]

function Get-HostControllers($HostObj) {
    $c = @()
    $c += @(Get-Prop $HostObj 'userData.controllers') | Where-Object { $_ -is [string] }
    $c += @(Get-Prop $HostObj 'reportedState.controllers') | Where-Object { $_ -and $_.PSObject.Properties['name'] } | ForEach-Object { $_.name }
    return @($c | Where-Object { $_ } | Select-Object -Unique)
}

if (-not $SkipLocalApi) {
    $targets = @($hostMap.Values | Where-Object {
        $h = $_
        $hasSite = @($siteList | Where-Object { $_.hostId -eq $h.id }).Count -gt 0
        $ctrl = Get-HostControllers $h
        $hasSite -or ($ctrl -contains 'network') -or ($h.type -eq 'network-server')
    })
    $hi = 0
    foreach ($h in $targets) {
        $hi++
        $hid = $h.id
        $key = $hostKey[$hid]
        $hname = Get-HostLabel $h
        Write-Step ("Console {0}/{1}: {2}" -f $hi, $targets.Count, $hname)
        Write-Progress -Activity 'UniFi documentation' -Status $hname -PercentComplete ([int](100 * ($hi - 1) / [math]::Max(1, $targets.Count)))

        $info = $null
        try { $info = Invoke-Net -Key $key -HostId $hid -Path '/v1/info' }
        catch { Add-CollectionError "$hname / info" ($_.Exception.Message + ' (console offline, Network app missing or older than 9.x?)'); continue }
        Write-Ok ("Network application {0}" -f $info.applicationVersion)

        $lsites = Try-Get "$hname / sites" { Get-NetList -Key $key -HostId $hid -Path '/v1/sites' }
        $smForHost = @($siteList | Where-Object { $_.hostId -eq $hid })
        $outSites = New-Object System.Collections.Generic.List[object]

        foreach ($ls in $lsites) {
            # match the integration site to the Site Manager site
            $sm = $smForHost | Where-Object { (Get-Prop $_ 'meta.name') -eq $ls.internalReference } | Select-Object -First 1
            if (-not $sm -and $smForHost.Count -eq 1 -and @($lsites).Count -eq 1) { $sm = $smForHost[0] }
            if ($SiteName -and -not (Test-SiteSelected $ls.name) -and -not ($sm -and (Test-SiteSelected (Get-Prop $sm 'meta.desc')))) { continue }

            $sid = $ls.id
            $sn = "$hname / $($ls.name)"
            Write-Info "Site $($ls.name)"
            $siteErrStart = $script:Errors.Count
            $base = "/v1/sites/$sid"

            # devices
            $devices = Try-Get "$sn / devices" { Get-NetList -Key $key -HostId $hid -Path "$base/devices" }
            if (-not $SkipDeviceDetails) {
                $di = 0
                $devices = foreach ($d in $devices) {
                    $di++
                    Write-Progress -Id 1 -ParentId 0 -Activity $ls.name -Status ("Device {0}/{1}: {2}" -f $di, @($devices).Count, $d.name) -PercentComplete ([int](100 * $di / [math]::Max(1, @($devices).Count)))
                    $full = Try-Get "$sn / device $($d.name)" { Invoke-Net -Key $key -HostId $hid -Path "$base/devices/$($d.id)" } $d
                    if ($null -eq $full) { $full = $d }
                    if ($d.state -eq 'ONLINE') {
                        $stats = Try-Get "$sn / statistics $($d.name)" { Invoke-Net -Key $key -HostId $hid -Path "$base/devices/$($d.id)/statistics/latest" } $null
                        if ($stats) { $full | Add-Member -NotePropertyName stats -NotePropertyValue $stats -Force }
                    }
                    $full
                }
                Write-Progress -Id 1 -ParentId 0 -Activity $ls.name -Completed
            }
            $devices = @($devices)

            # networks (details carry subnet, DHCP and zone)
            $networks = Try-Get "$sn / networks" { Get-NetList -Key $key -HostId $hid -Path "$base/networks" }
            $networks = @(foreach ($n in $networks) { Try-Get "$sn / network $($n.name)" { Invoke-Net -Key $key -HostId $hid -Path "$base/networks/$($n.id)" } $n })

            # Wi-Fi (details carry security settings)
            $wifi = Try-Get "$sn / wifi" { Get-NetList -Key $key -HostId $hid -Path "$base/wifi/broadcasts" }
            $wifi = @(foreach ($w in $wifi) {
                $full = Try-Get "$sn / wifi $($w.name)" { Invoke-Net -Key $key -HostId $hid -Path "$base/wifi/broadcasts/$($w.id)" } $w
                Hide-WifiSecrets $full
                $full
            })

            $clients = $null
            if (-not $SkipClients) { $clients = @(Try-Get "$sn / clients" { Get-NetList -Key $key -HostId $hid -Path "$base/clients" }) }

            $vouchers = @(Try-Get "$sn / vouchers" { Get-NetList -Key $key -HostId $hid -Path "$base/hotspot/vouchers" })
            if (-not $IncludeSecrets) { foreach ($v in $vouchers) { if ($v.PSObject.Properties['code']) { $v.code = $Mask } } }

            $smSiteId = $null
            if ($sm) { $smSiteId = $sm.siteId }
            $siteObj = [ordered]@{
                site                 = $ls
                smSiteId             = $smSiteId
                devices              = $devices
                clients              = $clients
                networks             = $networks
                wifi                 = $wifi
                wans                 = @(Try-Get "$sn / wans"                { Get-NetList -Key $key -HostId $hid -Path "$base/wans" })
                vpnServers           = @(Try-Get "$sn / vpn servers"         { Get-NetList -Key $key -HostId $hid -Path "$base/vpn/servers" })
                siteToSiteVpn        = @(Try-Get "$sn / site-to-site vpn"    { Get-NetList -Key $key -HostId $hid -Path "$base/vpn/site-to-site-tunnels" })
                firewallZones        = @(Try-Get "$sn / firewall zones"      { Get-NetList -Key $key -HostId $hid -Path "$base/firewall/zones" })
                firewallPolicies     = @(Try-Get "$sn / firewall policies"   { Get-NetList -Key $key -HostId $hid -Path "$base/firewall/policies" })
                aclRules             = @(Try-Get "$sn / acl rules"           { Get-NetList -Key $key -HostId $hid -Path "$base/acl-rules" })
                dnsPolicies          = @(Try-Get "$sn / dns policies"        { Get-NetList -Key $key -HostId $hid -Path "$base/dns/policies" })
                trafficMatchingLists = @(Try-Get "$sn / traffic lists"       { Get-NetList -Key $key -HostId $hid -Path "$base/traffic-matching-lists" })
                radiusProfiles       = @(Try-Get "$sn / radius profiles"     { Get-NetList -Key $key -HostId $hid -Path "$base/radius/profiles" })
                deviceTags           = @(Try-Get "$sn / device tags"         { Get-NetList -Key $key -HostId $hid -Path "$base/device-tags" })
                lags                 = @(Try-Get "$sn / lags"                { Get-NetList -Key $key -HostId $hid -Path "$base/switching/lags" })
                switchStacks         = @(Try-Get "$sn / switch stacks"       { Get-NetList -Key $key -HostId $hid -Path "$base/switching/switch-stacks" })
                mcLagDomains         = @(Try-Get "$sn / mc-lag domains"      { Get-NetList -Key $key -HostId $hid -Path "$base/switching/mc-lag-domains" })
                vouchers             = $vouchers
                errors               = @()
            }
            if ($script:Errors.Count -gt $siteErrStart) { $siteObj.errors = @($script:Errors.GetRange($siteErrStart, $script:Errors.Count - $siteErrStart).ToArray()) }
            $outSites.Add([pscustomobject]$siteObj)
            $clientText = ''
            if ($null -ne $clients) { $clientText = ", $($clients.Count) clients" }
            Write-Ok ("{0}: {1} devices, {2} networks, {3} SSIDs, {4} firewall policies{5}" -f $ls.name, $devices.Count, $networks.Count, $wifi.Count, @($siteObj.firewallPolicies).Count, $clientText)
        }
        $localList.Add([pscustomobject]@{ hostId = $hid; applicationVersion = $info.applicationVersion; sites = $outSites.ToArray() })
    }
    Write-Progress -Activity 'UniFi documentation' -Completed
}

# ------------------------------------------------------------------ apply site filter to Site Manager data
if ($SiteName) {
    $keepHosts = @{}
    foreach ($s in $siteList) { $keepHosts[$s.hostId] = $true }
    foreach ($l in $localList) { if (@($l.sites).Count) { $keepHosts[$l.hostId] = $true } }
    $hostMap2 = [ordered]@{}; foreach ($k in $hostMap.Keys) { if ($keepHosts.ContainsKey($k)) { $hostMap2[$k] = $hostMap[$k] } }; $hostMap = $hostMap2
    $devGroups = @(foreach ($g in $devGroups) { if ($keepHosts.ContainsKey($g.hostId)) { $g } })
}

# ------------------------------------------------------------------ build report
Write-Step 'Writing report'
$duration = [int]((Get-Date) - $started).TotalSeconds
$siteFilterText = 'all'
if ($SiteName) { $siteFilterText = $SiteName -join ', ' }
$smDevArray = @(foreach ($g in $devGroups) { $g })
$model = [ordered]@{
    meta     = [ordered]@{
        title           = $Title
        generatedAt     = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        generatedBy     = [Environment]::UserName
        computer        = [Environment]::MachineName
        scriptVersion   = $ScriptVersion
        keyCount        = $ApiKey.Count
        requestCount    = $script:RequestCount
        durationSec     = $duration
        secretsIncluded = [bool]$IncludeSecrets
        options         = [ordered]@{
            IspMetrics        = $IspMetrics
            SiteName          = $siteFilterText
            SkipLocalApi      = [bool]$SkipLocalApi
            SkipDeviceDetails = [bool]$SkipDeviceDetails
            SkipClients       = [bool]$SkipClients
            IncludeSecrets    = [bool]$IncludeSecrets
            PowerShell        = $PSVersionTable.PSVersion.ToString()
        }
    }
    hosts     = @($hostMap.Values)
    sites     = $siteList.ToArray()
    smDevices = $smDevArray
    isp       = $ispList.ToArray()
    sdwan     = $sdwanList.ToArray()
    local     = $localList.ToArray()
    errors    = $script:Errors.ToArray()
}

$json = ConvertTo-Json -InputObject $model -Depth 40 -Compress
# make the JSON safe to embed inside a <script> element
$jsonEmbed = $json.Replace('<', '\u003c').Replace('>', '\u003e').Replace('&', '\u0026')

$template = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__REPORT_TITLE__</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Barlow:wght@400;500;600&family=Barlow+Semi+Condensed:wght@500;600;700&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
:root{
  --paper:#EDF0F3; --panel:#FFFFFF; --panel-2:#F6F8FA; --ink:#18212D; --ink-2:#4A5666; --ink-3:#7C8796;
  --rule:#D5DBE2; --rule-2:#E6EAEF;
  --cable:#2563C9; --cable-soft:#DCE7F8;
  --up:#1F9D63; --up-soft:#DDF3E8; --warn:#C98A00; --warn-soft:#FBF0D2; --down:#CF3B33; --down-soft:#FADFDD; --idle:#AEB7C2;
  --g10:#6F42C1; --g25:#2563C9; --g1:#1F9D63; --g100:#C98A00;
  --led-off:#C9D0D8;
  --radius-s:3px; --radius-m:6px;
  --f-head:"Barlow Semi Condensed","Arial Narrow","Segoe UI",sans-serif;
  --f-body:"Barlow","Segoe UI",system-ui,sans-serif;
  --f-mono:"JetBrains Mono",Consolas,"Cascadia Mono",monospace;
}
html[data-theme="dark"]{
  --paper:#161C25; --panel:#1E2632; --panel-2:#242D3A; --ink:#E6EBF1; --ink-2:#AEB8C5; --ink-3:#7D8898;
  --rule:#323D4C; --rule-2:#2A3441; --cable:#5B93F0; --cable-soft:#22324B;
  --up:#3CC184; --up-soft:#173729; --warn:#E3A92A; --warn-soft:#3A2F14; --down:#F0625A; --down-soft:#3E1F1E; --idle:#56616F; --led-off:#3A4553;
}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
@media (prefers-reduced-motion:reduce){html{scroll-behavior:auto}*{animation:none!important;transition:none!important}}
body{margin:0;background:var(--paper);color:var(--ink);font:400 15px/1.5 var(--f-body);-webkit-font-smoothing:antialiased}
a{color:var(--cable)}
:focus-visible{outline:2px solid var(--cable);outline-offset:2px}
.mono{font-family:var(--f-mono);font-size:12.5px;letter-spacing:-.01em}
.muted{color:var(--ink-3)}
.shell{display:grid;grid-template-columns:260px minmax(0,1fr);min-height:100vh}
/* ---------- sidebar ---------- */
nav.side{position:sticky;top:0;height:100vh;overflow:auto;background:var(--ink);color:#C8D1DC;padding:22px 0 30px}
html[data-theme="dark"] nav.side{background:#10151C}
.brand{padding:0 22px 18px;border-bottom:1px solid rgba(255,255,255,.08)}
.brand b{display:block;font:700 19px/1.15 var(--f-head);color:#fff;letter-spacing:.01em}
.brand span{font-size:12.5px;color:#8D99A8}
nav.side h4{font:600 12px/1 var(--f-head);color:#7F8B9A;margin:22px 22px 8px;letter-spacing:.04em}
nav.side a{display:flex;align-items:center;gap:10px;padding:6px 22px;color:#C8D1DC;text-decoration:none;font-size:14px;border-left:3px solid transparent}
nav.side a:hover{background:rgba(255,255,255,.05);color:#fff}
nav.side a.on{border-left-color:var(--cable);background:rgba(91,147,240,.12);color:#fff}
nav.side a .n{margin-left:auto;font:500 11.5px var(--f-mono);color:#7F8B9A}
.side-tools{display:flex;gap:8px;padding:18px 22px 0}
.btn{font:500 13px var(--f-body);border:1px solid var(--rule);background:var(--panel);color:var(--ink);border-radius:var(--radius-s);padding:6px 11px;cursor:pointer}
nav.side .btn{background:transparent;border-color:rgba(255,255,255,.18);color:#C8D1DC}
nav.side .btn:hover{border-color:rgba(255,255,255,.4);color:#fff}
/* ---------- main ---------- */
main{padding:34px 44px 80px;max-width:1500px}
header.top{display:flex;flex-wrap:wrap;align-items:flex-end;gap:18px 40px;margin-bottom:26px}
header.top h1{font:700 40px/1.05 var(--f-head);margin:0;letter-spacing:-.005em}
header.top .gen{display:flex;flex-wrap:wrap;gap:4px 22px;color:var(--ink-2);font-size:13.5px}
header.top .gen div b{font-weight:600;color:var(--ink)}
section.block{margin:0 0 38px;scroll-margin-top:18px}
h2{font:700 25px/1.2 var(--f-head);margin:0 0 4px}
h2 + .lede{margin:0 0 16px;color:var(--ink-2);max-width:72ch}
h3{font:600 18px/1.25 var(--f-head);margin:22px 0 10px}
.panel{background:var(--panel);border:1px solid var(--rule);border-radius:var(--radius-m)}
/* ---------- LED wall (signature element) ---------- */
.wall{padding:6px 0;overflow:hidden}
.wall-row{display:grid;grid-template-columns:minmax(170px,240px) minmax(0,1fr) 150px;align-items:center;gap:18px;padding:11px 20px;border-bottom:1px solid var(--rule-2);text-decoration:none;color:inherit}
.wall-row:last-child{border-bottom:0}
.wall-row:hover{background:var(--panel-2)}
.wall-row .nm b{display:block;font:600 16px/1.2 var(--f-head)}
.wall-row .nm span{font-size:12.5px;color:var(--ink-3)}
.leds{display:flex;flex-wrap:wrap;gap:4px;padding:8px 10px;background:var(--panel-2);border:1px solid var(--rule-2);border-radius:var(--radius-s);min-height:30px;align-content:center}
html[data-theme="dark"] .leds{background:#141A22}
.led{width:13px;height:13px;border-radius:2px;background:var(--led-off);position:relative}
.led.gw{width:22px}
.led.on{background:var(--up);box-shadow:0 0 0 1px rgba(0,0,0,.06) inset,0 0 6px color-mix(in srgb,var(--up) 55%,transparent)}
.led.off{background:var(--down);box-shadow:0 0 6px color-mix(in srgb,var(--down) 60%,transparent)}
.led.busy{background:var(--warn)}
.led.upd::after{content:"";position:absolute;right:-2px;top:-2px;width:5px;height:5px;border-radius:50%;background:var(--warn);border:1px solid var(--panel-2)}
.wall-row .tally{font-size:13px;color:var(--ink-2);text-align:right;line-height:1.35}
.wall-row .tally b{font-weight:600;color:var(--ink)}
.wall-legend{display:flex;flex-wrap:wrap;gap:16px;padding:10px 20px;border-top:1px solid var(--rule);font-size:12.5px;color:var(--ink-3)}
.wall-legend span{display:inline-flex;align-items:center;gap:6px}
.wall-legend .led{display:inline-block}
@keyframes boot{0%{opacity:.15}100%{opacity:1}}
.boot .led{animation:boot .5s ease-out both;animation-delay:calc(var(--i) * 12ms)}
.figures{display:grid;grid-template-columns:repeat(auto-fit,minmax(118px,1fr));gap:0;margin-top:14px;border:1px solid var(--rule);border-radius:var(--radius-m);background:var(--panel)}
.figures div{padding:12px 20px;border-right:1px solid var(--rule-2)}
.figures div:last-child{border-right:0}
.figures b{display:block;font:600 24px/1.1 var(--f-head)}
.figures span{font-size:12.5px;color:var(--ink-3)}
/* ---------- attention ---------- */
.att{list-style:none;margin:0;padding:0}
.att li{display:grid;grid-template-columns:10px 180px minmax(0,1fr);gap:14px;align-items:baseline;padding:9px 18px;border-bottom:1px solid var(--rule-2);font-size:14px}
.att li:last-child{border-bottom:0}
.att .dot{width:9px;height:9px;border-radius:50%;align-self:center}
.att .where{color:var(--ink-2);font-size:13px}
.att-empty{padding:16px 18px;color:var(--ink-2)}
/* ---------- tables ---------- */
.tbl-wrap{overflow:auto}
.tbl-tools{display:flex;flex-wrap:wrap;gap:10px;align-items:center;padding:12px 14px;border-bottom:1px solid var(--rule)}
.tbl-tools input[type=search]{font:400 14px var(--f-body);padding:6px 10px;border:1px solid var(--rule);border-radius:var(--radius-s);background:var(--panel-2);color:var(--ink);min-width:240px}
.tbl-tools .cnt{margin-left:auto;font-size:12.5px;color:var(--ink-3)}
table{border-collapse:collapse;width:100%;font-size:13.5px}
th{font:600 12.5px/1.2 var(--f-head);letter-spacing:.02em;color:var(--ink-2);text-align:left;padding:9px 12px;border-bottom:1px solid var(--rule);background:var(--panel-2);position:sticky;top:0;white-space:nowrap;cursor:pointer;user-select:none}
th[aria-sort="ascending"]::after{content:" ▲";font-size:9px}
th[aria-sort="descending"]::after{content:" ▼";font-size:9px}
td{padding:8px 12px;border-bottom:1px solid var(--rule-2);vertical-align:top;white-space:nowrap}
td.wrap{white-space:normal;min-width:220px;max-width:420px}
tr:last-child td{border-bottom:0}
tbody tr:hover td{background:var(--panel-2)}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
.empty{padding:18px;color:var(--ink-3);font-size:14px}
/* ---------- pills, bars ---------- */
.pill{display:inline-flex;align-items:center;gap:6px;font:500 12px/1 var(--f-body);padding:4px 8px;border-radius:20px;background:var(--panel-2);color:var(--ink-2);white-space:nowrap;border:1px solid var(--rule-2)}
.pill::before{content:"";width:7px;height:7px;border-radius:50%;background:var(--idle)}
.pill.ok{background:var(--up-soft);color:var(--up);border-color:transparent}.pill.ok::before{background:var(--up)}
.pill.bad{background:var(--down-soft);color:var(--down);border-color:transparent}.pill.bad::before{background:var(--down)}
.pill.wrn{background:var(--warn-soft);color:var(--warn);border-color:transparent}.pill.wrn::before{background:var(--warn)}
.pill.plain::before{display:none}
.tag{display:inline-block;font:500 11.5px/1 var(--f-body);padding:3px 7px;margin:1px 3px 1px 0;border-radius:var(--radius-s);background:var(--cable-soft);color:var(--cable)}
.bar{display:inline-block;width:64px;height:6px;background:var(--rule-2);border-radius:3px;overflow:hidden;vertical-align:middle;margin-right:6px}
.bar i{display:block;height:100%;background:var(--cable)}
.bar i.hi{background:var(--down)}.bar i.mid{background:var(--warn)}
/* ---------- site ---------- */
.site{padding:0;overflow:hidden}
.site-head{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:18px;padding:20px 24px 16px;border-bottom:1px solid var(--rule)}
.site-head h2{font-size:28px}
.site-head .sub{color:var(--ink-2);font-size:14px}
.facts{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:0;border-bottom:1px solid var(--rule)}
.facts div{padding:11px 24px;border-right:1px solid var(--rule-2);border-bottom:1px solid var(--rule-2);margin:0 -1px -1px 0}
.facts dt{font-size:12px;color:var(--ink-3)}
.facts dd{margin:2px 0 0;font-weight:500;font-size:14.5px;overflow-wrap:anywhere}
.spark{display:block}
.spark path.l{fill:none;stroke:var(--cable);stroke-width:1.5}
.spark path.a{fill:var(--cable-soft)}
.spark line{stroke:var(--down);stroke-width:1.5}
.tabs{display:flex;flex-wrap:wrap;gap:2px;padding:0 16px;border-bottom:1px solid var(--rule);background:var(--panel-2)}
.tabs button{font:600 14px var(--f-head);letter-spacing:.01em;background:none;border:0;border-bottom:3px solid transparent;padding:11px 12px 9px;color:var(--ink-2);cursor:pointer}
.tabs button:hover{color:var(--ink)}
.tabs button[aria-selected="true"]{color:var(--ink);border-bottom-color:var(--cable)}
.tabs button small{font:500 11px var(--f-mono);color:var(--ink-3);margin-left:5px}
.tabpanel{padding:0 0 4px}
.tabpanel[hidden]{display:none}
.tabpanel h3{padding:0 20px}
.tabpanel > .tbl-wrap, .tabpanel > .panel-in{border-bottom:1px solid var(--rule-2)}
.panel-in{padding:16px 20px}
/* ---------- port maps ---------- */
.ports-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(330px,1fr));gap:14px;padding:16px 20px}
.dev-card{border:1px solid var(--rule);border-radius:var(--radius-m);padding:12px 14px;background:var(--panel)}
.dev-card header{display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:10px}
.dev-card header b{font:600 15px/1.2 var(--f-head)}
.dev-card header span{font-size:12px;color:var(--ink-3)}
.plates{display:flex;flex-wrap:wrap;gap:6px}
.faceplate{display:grid;grid-auto-flow:column;grid-template-rows:repeat(2,auto);justify-content:start;gap:4px;padding:8px;background:#2A323D;border-radius:var(--radius-s)}
.dev-card.wide{grid-column:1/-1}
html[data-theme="dark"] .faceplate{background:#0F141A}
.faceplate.one{grid-template-rows:auto}
.port{width:20px;height:16px;border-radius:2px;background:#46505C;position:relative;display:flex;align-items:center;justify-content:center;font:500 8.5px var(--f-mono);color:rgba(255,255,255,.55)}
.port.sfp{border-radius:1px;width:22px;outline:1px solid #6B7683;outline-offset:-1px}
.port.s100{background:var(--g100);color:#fff}.port.s1{background:var(--g1);color:#fff}.port.s25{background:var(--g25);color:#fff}.port.s10{background:var(--g10);color:#fff}
.port.poe::after{content:"";position:absolute;top:-3px;right:-3px;width:6px;height:6px;border-radius:50%;background:#F4C542;border:1px solid #2A323D}
.radios{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
.port-legend{display:flex;flex-wrap:wrap;gap:14px;padding:0 20px 14px;font-size:12px;color:var(--ink-3)}
.port-legend span{display:inline-flex;gap:6px;align-items:center}
.port-legend .port{width:14px;height:11px}
/* ---------- topology ---------- */
.tree,.tree ul{list-style:none;margin:0;padding:0}
.tree ul{margin-left:22px;padding-left:18px;border-left:1px solid var(--rule)}
.tree li{position:relative;padding:5px 0}
.tree ul > li::before{content:"";position:absolute;left:-18px;top:18px;width:14px;border-top:1px solid var(--rule)}
.node{display:inline-flex;align-items:center;gap:10px;padding:6px 12px;border:1px solid var(--rule);border-radius:var(--radius-m);background:var(--panel);font-size:13.5px}
.node .k{font:600 11px var(--f-head);color:#fff;background:var(--ink-2);border-radius:2px;padding:2px 5px}
.node .k.gw{background:var(--cable)}.node .k.sw{background:var(--g1)}.node .k.ap{background:var(--g10)}
.node.offline{border-color:var(--down);border-style:dashed}
/* ---------- misc ---------- */
.kv{display:grid;grid-template-columns:max-content 1fr;gap:4px 16px;font-size:13.5px}
.kv dt{color:var(--ink-3)}.kv dd{margin:0}
.callout{margin:0 20px 16px;padding:10px 14px;border-left:3px solid var(--warn);background:var(--warn-soft);font-size:13.5px;border-radius:0 var(--radius-s) var(--radius-s) 0}
.grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:18px}
details.raw summary{cursor:pointer;color:var(--ink-2);font-size:13px;padding:10px 20px}
details.raw pre{margin:0;padding:12px 20px;max-height:420px;overflow:auto;font:400 12px/1.45 var(--f-mono);background:var(--panel-2)}
footer.foot{margin-top:50px;color:var(--ink-3);font-size:12.5px}
@media (max-width:980px){
  .shell{grid-template-columns:minmax(0,1fr)} nav.side{position:static;height:auto}
  header.top h1{font-size:30px}
  main{padding:24px 16px 60px}
  .wall-row{grid-template-columns:1fr} .wall-row .tally{text-align:left}
  .att li{grid-template-columns:10px 1fr} .att li .where{grid-column:2}
}
@media print{
  @page{size:A4 landscape;margin:12mm}
  body{background:#fff;font-size:11px}
  nav.side,.tbl-tools input,.side-tools,.tabs{display:none!important}
  .shell{display:block} main{padding:0;max-width:none}
  .tabpanel[hidden]{display:block!important}
  .tabpanel::before{content:attr(data-title);display:block;font:700 15px var(--f-head);padding:12px 20px 4px}
  section.block,.dev-card,tr{break-inside:avoid}
  .site{break-before:page}
  th{position:static}
  .led.on,.led.off{box-shadow:none}
  *{-webkit-print-color-adjust:exact;print-color-adjust:exact}
}
</style>
</head>
<body>
<script type="application/json" id="report-data">/*__REPORT_DATA__*/null</script>
<div class="shell">
  <nav class="side" id="nav" aria-label="Report sections"></nav>
  <main id="main"><p style="padding:40px">Loading report…</p></main>
</div>
<script>
(function(){
"use strict";
var D = {};
try { D = JSON.parse(document.getElementById('report-data').textContent) || {}; } catch (e) { document.getElementById('main').innerHTML = '<p class="callout">The embedded report data could not be read: ' + e.message + '</p>'; return; }

/* ---------- helpers ---------- */
function arr(x){ return Array.isArray(x) ? x : (x == null ? [] : [x]); }
function esc(s){ return s == null ? '' : String(s).replace(/[&<>"']/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function pick(o){ for (var i = 1; i < arguments.length; i++){ var p = arguments[i].split('.'), v = o; for (var j = 0; j < p.length && v != null; j++) v = v[p[j]]; if (v != null && v !== '') return v; } return null; }
function dash(v){ return (v == null || v === '') ? '<span class="muted">–</span>' : esc(v); }
function mono(v){ return (v == null || v === '') ? '<span class="muted">–</span>' : '<span class="mono">' + esc(v) + '</span>'; }
function fdate(v){ if (!v) return null; var d = new Date(typeof v === 'number' && v < 1e12 ? v * 1000 : v); if (isNaN(d)) return String(v); return d.toLocaleString(undefined, {year:'numeric',month:'short',day:'2-digit',hour:'2-digit',minute:'2-digit'}); }
function fdur(sec){ if (sec == null) return null; sec = Math.round(sec); var d = Math.floor(sec/86400), h = Math.floor(sec%86400/3600), m = Math.floor(sec%3600/60); return d ? d + 'd ' + h + 'h' : (h ? h + 'h ' + m + 'm' : m + 'm'); }
function fbps(b){ if (b == null) return null; var u = ['bps','kbps','Mbps','Gbps'], i = 0; while (b >= 1000 && i < 3){ b /= 1000; i++; } return (b < 10 && i ? b.toFixed(1) : Math.round(b)) + ' ' + u[i]; }
function fspeed(m){ if (!m) return null; return m >= 1000 ? (m/1000) + ' G' : m + ' M'; }
function yes(v){ return v === true ? 'Yes' : v === false ? 'No' : null; }
function pill(text, cls){ return '<span class="pill ' + (cls||'') + '">' + esc(text) + '</span>'; }
function title(s){ if (!s) return s; return String(s).toLowerCase().replace(/_/g,' ').replace(/^\w/, function(c){ return c.toUpperCase(); }).replace(/\bipv(\d)/gi, 'IPv$1').replace(/\b(vpn|wpa\d?|dhcp|dns|poe|lte|sfp|ip|mac|ids|ips|acl|nat|wan|lan|ssid|ppsk|mdns|radius|iot|udp|tcp|icmp|ipsec)\b/gi, function(w){ return w.toUpperCase(); }).replace(/\bIOT\b/g,'IoT').replace(/\bMDNS\b/g,'mDNS'); }
function stateCls(s){ s = String(s||'').toUpperCase(); if (/^(ONLINE|CONNECTED|OK|UP|ACTIVE)$/.test(s)) return 'ok'; if (/OFFLINE|DISCONNECTED|DOWN|ERROR|FAIL/.test(s)) return 'bad'; if (s) return 'wrn'; return ''; }
function bar(p){ if (p == null) return '<span class="muted">–</span>'; var c = p > 85 ? 'hi' : p > 65 ? 'mid' : ''; return '<span class="bar"><i class="' + c + '" style="width:' + Math.min(100, p) + '%"></i></span>' + Math.round(p) + '%'; }
function slug(s){ return String(s).toLowerCase().replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,''); }
var uid = 0; function nid(p){ return (p||'x') + (++uid); }
function kind(dev){ var f = arr(dev.features).concat(Object.keys(dev.features && !Array.isArray(dev.features) ? dev.features : {})); var m = String(dev.model||'').toUpperCase();
  if (f.indexOf('gateway') >= 0 || /^(UDM|UDR|UCG|UXG|UDW|USG|UX|EFG)/.test(m)) return 'gw';
  if (f.indexOf('switching') >= 0 && f.indexOf('accessPoint') < 0) return 'sw';
  if (f.indexOf('accessPoint') >= 0) return 'ap'; return 'other'; }
var KIND = {gw:'Gateway', sw:'Switch', ap:'AP', other:'Device'};

/* ---------- generic sortable / searchable table ---------- */
function table(rows, cols, opt){
  opt = opt || {}; rows = arr(rows);
  if (!rows.length) return '<div class="empty">' + esc(opt.empty || 'Nothing configured.') + '</div>';
  var id = nid('t');
  var h = '';
  if (opt.search !== false && rows.length > 8) h += '<div class="tbl-tools"><input type="search" placeholder="Filter ' + esc(opt.noun || 'rows') + '" data-filter="' + id + '" aria-label="Filter table"><span class="cnt" id="' + id + 'c">' + rows.length + ' ' + esc(opt.noun || 'rows') + '</span></div>';
  h += '<div class="tbl-wrap"><table id="' + id + '"><thead><tr>';
  cols.forEach(function(c, i){ h += '<th data-col="' + i + '"' + (c.num ? ' class="num"' : '') + '>' + esc(c.h) + '</th>'; });
  h += '</tr></thead><tbody>';
  rows.forEach(function(r){
    h += '<tr>';
    cols.forEach(function(c){ var v = c.v(r), s = c.s ? c.s(r) : null; h += '<td' + (c.num ? ' class="num"' : c.wrap ? ' class="wrap"' : '') + (s != null ? ' data-s="' + esc(s) + '"' : '') + '>' + (v == null ? '<span class="muted">–</span>' : v) + '</td>'; });
    h += '</tr>';
  });
  return h + '</tbody></table></div>';
}
document.addEventListener('input', function(e){
  var t = e.target; if (!t.dataset || !t.dataset.filter) return;
  var q = t.value.toLowerCase(), tb = document.getElementById(t.dataset.filter), n = 0;
  Array.prototype.forEach.call(tb.tBodies[0].rows, function(r){ var show = r.textContent.toLowerCase().indexOf(q) >= 0; r.hidden = !show; if (show) n++; });
  var c = document.getElementById(t.dataset.filter + 'c'); if (c) c.textContent = n + ' shown';
});
document.addEventListener('click', function(e){
  var th = e.target.closest && e.target.closest('th[data-col]'); if (!th) return;
  var tbl = th.closest('table'), i = +th.dataset.col, dir = th.getAttribute('aria-sort') === 'ascending' ? -1 : 1;
  Array.prototype.forEach.call(tbl.querySelectorAll('th'), function(x){ x.removeAttribute('aria-sort'); });
  th.setAttribute('aria-sort', dir === 1 ? 'ascending' : 'descending');
  var rows = Array.prototype.slice.call(tbl.tBodies[0].rows);
  function val(r){ var td = r.cells[i]; var s = td.getAttribute('data-s'); return s != null ? s : td.textContent.trim(); }
  rows.sort(function(a, b){ var x = val(a), y = val(b), nx = parseFloat(x), ny = parseFloat(y);
    if (!isNaN(nx) && !isNaN(ny) && /^-?[\d.]+/.test(x) && /^-?[\d.]+/.test(y)) return (nx - ny) * dir;
    return x.localeCompare(y, undefined, {numeric:true, sensitivity:'base'}) * dir; });
  rows.forEach(function(r){ tbl.tBodies[0].appendChild(r); });
});

/* ---------- model ---------- */
var hosts = arr(D.hosts), smSites = arr(D.sites), smDevGroups = arr(D.smDevices), local = arr(D.local), isp = arr(D.isp), sdwan = arr(D.sdwan), errors = arr(D.errors);
var hostById = {}; hosts.forEach(function(h){ hostById[h.id] = h; });
function hostName(h){ if (!h) return 'Unknown console'; return pick(h, 'reportedState.name', 'reportedState.hostname', 'userData.name') || h.id; }
function hostModel(h){ return pick(h, 'reportedState.hardware.shortname', 'reportedState.hardware.name', 'type'); }
function hostLabel(h){ var n = hostName(h), m = hostModel(h); return m && String(n).toUpperCase().replace(/[^A-Z0-9]/g,'').indexOf(String(m).toUpperCase().replace(/[^A-Z0-9]/g,'')) < 0 ? n + ' (' + m + ')' : n; }
var smDevByHost = {}; smDevGroups.forEach(function(g){ smDevByHost[g.hostId] = arr(g.devices); });
var ispBySite = {}; isp.forEach(function(m){ ispBySite[m.hostId + '|' + m.siteId] = m; });

// Merge Site Manager sites with local (integration API) site data
var sites = [];
var used = {};
local.forEach(function(L){
  arr(L.sites).forEach(function(ls){
    var sm = null;
    smSites.forEach(function(s){ if (s.hostId === L.hostId && (s.siteId === ls.smSiteId || pick(s,'meta.name') === pick(ls,'site.internalReference'))) sm = s; });
    if (sm) used[sm.hostId + '|' + sm.siteId] = 1;
    sites.push({ sm: sm, L: ls, hostId: L.hostId, appVersion: L.applicationVersion });
  });
});
smSites.forEach(function(s){ if (!used[s.hostId + '|' + s.siteId]) sites.push({ sm: s, L: null, hostId: s.hostId }); });
sites.forEach(function(s){
  s.name = pick(s, 'L.site.name') || pick(s, 'sm.meta.desc', 'sm.meta.name') || 'Site';
  s.host = hostById[s.hostId];
  s.devices = s.L ? arr(s.L.devices) : [];
  s.isp = s.sm ? ispBySite[s.hostId + '|' + s.sm.siteId] : null;
  s.anchor = 'site-' + slug(s.name) + '-' + sites.indexOf(s);
});
sites.sort(function(a, b){ return a.name.localeCompare(b.name, undefined, {numeric:true}); });

/* ---------- figures ---------- */
var allSm = []; smDevGroups.forEach(function(g){ arr(g.devices).forEach(function(d){ d._host = g.hostName || hostName(hostById[g.hostId]); d._hostId = g.hostId; allSm.push(d); }); });
var devTotal = 0, devOff = 0, pend = 0, wifiC = 0, wiredC = 0, guestC = 0;
sites.forEach(function(s){ var c = pick(s, 'sm.statistics.counts') || {};
  if (s.devices.length){ devTotal += s.devices.length; devOff += s.devices.filter(function(d){ return d.state !== 'ONLINE'; }).length; pend += s.devices.filter(function(d){ return d.firmwareUpdatable; }).length; }
  else { devTotal += c.totalDevice || 0; devOff += c.offlineDevice || 0; pend += c.pendingUpdateDevice || 0; }
  if (s.L && s.L.clients) { arr(s.L.clients).forEach(function(cl){ if (cl.type === 'WIRELESS') wifiC++; else wiredC++; }); }
  else { wifiC += c.wifiClient || 0; wiredC += c.wiredClient || 0; }
  guestC += c.guestClient || 0;
});

/* ---------- sparkline ---------- */
function spark(m, w, h){
  var p = arr(m && m.periods); if (p.length < 2) return '';
  w = w || 220; h = h || 40;
  var lat = p.map(function(x){ return +pick(x, 'lat') || 0; }), mx = Math.max.apply(null, lat.concat([5]));
  var pts = lat.map(function(v, i){ return [(i/(lat.length-1))*w, h - 2 - (v/mx)*(h-6)]; });
  var line = 'M' + pts.map(function(q){ return q[0].toFixed(1) + ' ' + q[1].toFixed(1); }).join(' L');
  var area = line + ' L' + w + ' ' + h + ' L0 ' + h + ' Z';
  var downs = ''; p.forEach(function(x, i){ if ((x.upt != null && x.upt < 100) || (x.loss || 0) > 1) downs += '<line x1="' + pts[i][0].toFixed(1) + '" x2="' + pts[i][0].toFixed(1) + '" y1="' + (h-6) + '" y2="' + h + '"/>'; });
  return '<svg class="spark" width="' + w + '" height="' + h + '" viewBox="0 0 ' + w + ' ' + h + '" role="img" aria-label="WAN latency, peak ' + mx + ' ms"><path class="a" d="' + area + '"/><path class="l" d="' + line + '"/>' + downs + '</svg>';
}
function ispStats(m){ var p = arr(m && m.periods); if (!p.length) return null; var n = p.length, s = {lat:0, loss:0, upt:0, down:0, up:0, max:0};
  p.forEach(function(x){ s.lat += +x.lat || 0; s.loss += +x.loss || 0; s.upt += x.upt == null ? 100 : +x.upt; s.down = Math.max(s.down, +x.down || 0); s.up = Math.max(s.up, +x.up || 0); s.max = Math.max(s.max, +x.maxLat || +x.lat || 0); });
  return {lat: (s.lat/n).toFixed(1), loss: (s.loss/n).toFixed(2), upt: (s.upt/n).toFixed(2), max: s.max, down: s.down, up: s.up}; }

/* ---------- nav ---------- */
var navH = '<div class="brand"><b>' + esc(pick(D, 'meta.title') || 'UniFi documentation') + '</b><span>' + esc(fdate(pick(D,'meta.generatedAt'))) + '</span></div>';
navH += '<h4>Report</h4><a href="#overview">Fabric overview</a><a href="#attention">Needs attention</a><a href="#consoles">Consoles <span class="n">' + hosts.length + '</span></a>';
if (sdwan.length) navH += '<a href="#sdwan">SD-WAN <span class="n">' + sdwan.length + '</span></a>';
navH += '<a href="#inventory">Device inventory <span class="n">' + allSm.length + '</span></a>';
navH += '<h4>Sites</h4>';
sites.forEach(function(s){ var off = s.devices.length ? s.devices.some(function(d){ return d.state === 'OFFLINE'; }) : (pick(s,'sm.statistics.counts.offlineDevice') || 0) > 0;
  var busy = s.devices.some(function(d){ return d.state !== 'OFFLINE' && d.state !== 'ONLINE'; });
  navH += '<a href="#' + s.anchor + '"><span class="led ' + (off ? 'off' : busy ? 'busy' : 'on') + '" style="width:8px;height:8px;flex:none"></span>' + esc(s.name) + '</a>'; });
navH += '<h4>About</h4><a href="#log">Collection log <span class="n">' + errors.length + '</span></a>';
navH += '<div class="side-tools"><button class="btn" id="themeBtn" type="button">Dark mode</button><button class="btn" type="button" onclick="window.print()">Print</button></div>';
document.getElementById('nav').innerHTML = navH;

/* ---------- main ---------- */
var M = D.meta || {};
var h = '<header class="top" id="overview"><h1>' + esc(M.title || 'UniFi environment documentation') + '</h1><div class="gen">' +
  '<div>Generated <b>' + esc(fdate(M.generatedAt)) + '</b></div>' +
  (M.generatedBy ? '<div>By <b>' + esc(M.generatedBy) + '</b>' + (M.computer ? ' on ' + esc(M.computer) : '') + '</div>' : '') +
  '<div><b>' + (M.keyCount || 1) + '</b> API key' + ((M.keyCount||1) > 1 ? 's' : '') + '</div>' +
  (M.durationSec != null ? '<div>Collected in <b>' + esc(fdur(M.durationSec) || '<1m') + '</b> with ' + esc(M.requestCount) + ' requests</div>' : '') +
  '</div></header>';

// LED wall
h += '<section class="block"><h2>Fabric overview</h2><p class="lede">Every site in the fabric, one light per device. Select a row to jump to the site.</p><div class="panel wall boot">';
var li = 0;
sites.forEach(function(s){
  var leds = '';
  if (s.devices.length){
    s.devices.slice().sort(function(a, b){ var o = {gw:0, sw:1, ap:2, other:3}; return o[kind(a)] - o[kind(b)]; }).forEach(function(d){
      var cls = d.state === 'ONLINE' ? 'on' : (d.state === 'OFFLINE' ? 'off' : 'busy');
      leds += '<span class="led ' + cls + (kind(d) === 'gw' ? ' gw' : '') + (d.firmwareUpdatable ? ' upd' : '') + '" style="--i:' + (li++) + '" title="' + esc((d.name || d.model) + ' (' + d.model + ') ' + title(d.state)) + '"></span>'; });
  } else {
    var c = pick(s, 'sm.statistics.counts') || {}, tot = c.totalDevice || 0, off = c.offlineDevice || 0;
    for (var i = 0; i < tot; i++) leds += '<span class="led ' + (i < tot - off ? 'on' : 'off') + '" style="--i:' + (li++) + '"></span>';
  }
  var on = s.devices.length ? s.devices.filter(function(d){ return d.state === 'ONLINE'; }).length : (pick(s,'sm.statistics.counts.totalDevice')||0) - (pick(s,'sm.statistics.counts.offlineDevice')||0);
  var tot2 = s.devices.length || pick(s,'sm.statistics.counts.totalDevice') || 0;
  var cl = s.L && s.L.clients ? arr(s.L.clients).length : ((pick(s,'sm.statistics.counts.wifiClient')||0) + (pick(s,'sm.statistics.counts.wiredClient')||0));
  h += '<a class="wall-row" href="#' + s.anchor + '"><div class="nm"><b>' + esc(s.name) + '</b><span>' + esc(hostLabel(s.host)) + '</span></div><div class="leds">' + (leds || '<span class="muted" style="font-size:12.5px">No devices</span>') + '</div><div class="tally"><b>' + on + '</b> of ' + tot2 + ' online<br>' + cl + ' clients</div></a>';
});
if (!sites.length) h += '<div class="empty">No sites were returned for the API key(s). Check that the key was created inside the fabric.</div>';
h += '<div class="wall-legend"><span><i class="led on"></i>Online</span><span><i class="led off"></i>Offline</span><span><i class="led busy"></i>Updating or adopting</span><span><i class="led on gw"></i>Gateway</span><span><i class="led on upd"></i>Firmware update available</span></div></div>';
h += '<div class="figures"><div><b>' + hosts.length + '</b><span>Consoles</span></div><div><b>' + sites.length + '</b><span>Sites</span></div><div><b>' + devTotal + '</b><span>Devices</span></div><div><b>' + devOff + '</b><span>Offline</span></div><div><b>' + pend + '</b><span>Updates pending</span></div><div><b>' + wifiC + '</b><span>Wi‑Fi clients</span></div><div><b>' + wiredC + '</b><span>Wired clients</span></div>' + (sdwan.length ? '<div><b>' + sdwan.length + '</b><span>SD-WAN configs</span></div>' : '') + '</div></section>';

// Attention
var att = [];
sites.forEach(function(s){
  s.devices.forEach(function(d){ if (d.state === 'OFFLINE') att.push(['bad', 'Device offline', s.name, (d.name || d.model) + ' (' + d.model + ', ' + (d.ipAddress || 'no IP') + ')']); });
  s.devices.forEach(function(d){ if (d.state && d.state !== 'OFFLINE' && d.state !== 'ONLINE') att.push(['wrn', title(d.state), s.name, (d.name || d.model) + ' (' + d.model + ')']); });
  var c = pick(s, 'sm.statistics.counts') || {};
  if (!s.devices.length && c.offlineDevice) att.push(['bad', 'Devices offline', s.name, c.offlineDevice + ' device(s) offline']);
  if (c.criticalNotification) att.push(['bad', 'Critical notifications', s.name, c.criticalNotification + ' open']);
  arr(pick(s, 'sm.statistics.internetIssues')).forEach(function(i){ att.push(['wrn', 'Internet issue', s.name, typeof i === 'string' ? i : JSON.stringify(i)]); });
  var up = pick(s, 'sm.statistics.percentages.wanUptime'); if (up != null && up < 99.9) att.push(['wrn', 'WAN uptime', s.name, up + ' %']);
  var ups = s.devices.filter(function(d){ return d.firmwareUpdatable; }); if (ups.length) att.push(['wrn', 'Firmware updates', s.name, ups.length + ' device(s): ' + ups.map(function(d){ return d.name || d.model; }).join(', ')]);
  else if (!s.devices.length && c.pendingUpdateDevice) att.push(['wrn', 'Firmware updates', s.name, c.pendingUpdateDevice + ' device(s)']);
  if (pick(s, 'sm.statistics.gateway.ipsMode') === 'disabled') att.push(['', 'IDS/IPS disabled', s.name, 'Threat management is off on ' + (pick(s,'sm.statistics.gateway.shortname') || 'the gateway')]);
});
hosts.forEach(function(x){ if (x.isBlocked) att.push(['bad', 'Console blocked', hostName(x), 'Marked as blocked in Site Manager']);
  var st = pick(x, 'reportedState.state'); if (st && st !== 'connected') att.push(['bad', 'Console ' + st, hostName(x), 'Last change ' + (fdate(x.lastConnectionStateChange) || 'unknown')]);
  if (x.latestBackupTime === '' || x.latestBackupTime == null) { if (x.type !== 'network-server') att.push(['', 'No cloud backup', hostName(x), 'Site Manager reports no recent cloud backup']); }
  else if ((Date.now() - new Date(x.latestBackupTime)) > 7*86400000) att.push(['wrn', 'Backup older than 7 days', hostName(x), fdate(x.latestBackupTime)]); });
if (errors.length) att.push(['wrn', 'Incomplete data', 'Collection', errors.length + ' request(s) failed. See the collection log.']);
var order = {bad:0, wrn:1, '':2}; att.sort(function(a, b){ return order[a[0]] - order[b[0]]; });
var dotc = {bad:'var(--down)', wrn:'var(--warn)', '':'var(--idle)'};
h += '<section class="block" id="attention"><h2>Needs attention</h2><p class="lede">Findings at the time of collection, most severe first.</p><div class="panel">';
h += att.length ? '<ul class="att">' + att.map(function(a){ return '<li><span class="dot" style="background:' + dotc[a[0]] + '"></span><b>' + esc(a[1]) + '</b><span><span class="where">' + esc(a[2]) + '</span><br>' + esc(a[3]) + '</span></li>'; }).join('') + '</ul>' : '<div class="att-empty">Nothing to report. All devices are online and up to date.</div>';
h += '</div></section>';

// Consoles
h += '<section class="block" id="consoles"><h2>Consoles</h2><p class="lede">UniFi OS consoles and self-hosted servers reachable with the API key' + ((M.keyCount||1) > 1 ? 's' : '') + '.</p><div class="panel">';
h += table(hosts, [
  {h:'Name', v:function(x){ return '<b>' + esc(hostName(x)) + '</b>'; }},
  {h:'Model', v:function(x){ return dash(hostModel(x)); }},
  {h:'State', v:function(x){ var s = pick(x, 'reportedState.state'); return s ? pill(title(s), stateCls(s)) : null; }},
  {h:'UniFi OS', v:function(x){ return mono(pick(x, 'reportedState.version')); }},
  {h:'Firmware', v:function(x){ return mono(pick(x, 'reportedState.firmwareVersion', 'reportedState.hardware.firmwareVersion', 'reportedState.firmware_version')); }},
  {h:'Applications', wrap:true, v:function(x){ var c = arr(pick(x, 'reportedState.controllers')); if (c.length && typeof c[0] === 'object') return c.filter(function(a){ return a.isInstalled !== false && (a.isRunning !== false); }).map(function(a){ return '<span class="tag">' + esc(a.name) + (a.version ? ' ' + esc(a.version) : '') + '</span>'; }).join('') || null; return arr(pick(x, 'userData.controllers')).map(function(a){ return '<span class="tag">' + esc(a) + '</span>'; }).join('') || null; }},
  {h:'Public IP', v:function(x){ return mono(x.ipAddress); }},
  {h:'Owner', v:function(x){ return dash(x.owner === true ? 'Yes' : x.owner === false ? 'No' : null); }},
  {h:'Last state change', v:function(x){ return dash(fdate(x.lastConnectionStateChange)); }, s:function(x){ return x.lastConnectionStateChange || ''; }},
  {h:'Last backup', v:function(x){ return dash(fdate(x.latestBackupTime)); }, s:function(x){ return x.latestBackupTime || ''; }},
  {h:'Host ID', v:function(x){ return '<span class="mono muted" style="font-size:11px">' + esc(String(x.id).slice(-24)) + '</span>'; }}
], {noun:'consoles'});
h += '</div></section>';

// SD-WAN
if (sdwan.length){
  h += '<section class="block" id="sdwan"><h2>SD-WAN</h2><p class="lede">Site Magic hub-and-spoke configurations across the fabric.</p>';
  sdwan.forEach(function(w){
    var c = w.config || {}, st = w.status || {}, set = c.settings || {};
    var stBy = {}; arr(st.hubs).concat(arr(st.spokes)).forEach(function(x){ stBy[x.id] = x; });
    function siteName(hid, sid){ var s = sites.filter(function(z){ return z.hostId === hid && z.sm && z.sm.siteId === sid; })[0]; return s ? s.name : (hostName(hostById[hid])); }
    var rows = arr(c.hubs).map(function(x){ x._role = 'Hub'; return x; }).concat(arr(c.spokes).map(function(x){ x._role = 'Spoke'; return x; }));
    h += '<div class="panel" style="margin-bottom:16px"><div class="panel-in"><h3 style="margin:0 0 8px;padding:0">' + esc(c.name || w.id) + '</h3><dl class="kv"><dt>Type</dt><dd>' + dash(c.type) + (c.variant ? ', ' + esc(c.variant) : '') + '</dd><dt>Routing</dt><dd>' + dash(set.spokeToHubRouting) + '</dd><dt>Tunnel mode</dt><dd>' + dash(set.spokeToHubTunnelsMode) + '</dd><dt>Spoke isolation</dt><dd>' + dash(yes(set.spokesIsolate)) + '</dd><dt>Auto-scale range</dt><dd>' + mono(set.spokesAutoScaleAndNatEnabled ? set.spokesAutoScaleAndNatRange : null) + '</dd><dt>Last generated</dt><dd>' + dash(fdate(st.lastGeneratedAt || st.updatedAt)) + '</dd></dl></div>';
    h += table(rows, [
      {h:'Role', v:function(x){ return pill(x._role, 'plain'); }},
      {h:'Site', v:function(x){ return '<b>' + esc(pick(stBy[x.id] || {}, 'name') || siteName(x.hostId, x.siteId)) + '</b>'; }},
      {h:'Primary WAN', v:function(x){ var p = pick(stBy[x.id] || {}, 'primaryWanStatus'); return p ? mono((p.wanId || x.primaryWan) + ' ' + (p.ip || '')) + (p.latency != null ? ' <span class="muted">' + p.latency + ' ms</span>' : '') : dash(x.primaryWan); }},
      {h:'Failover', v:function(x){ return dash(yes(x.wanFailover)); }},
      {h:'Routes', v:function(x){ return arr(x.routes).map(function(r){ return '<span class="tag">' + esc(r) + '</span>'; }).join('') || null; }},
      {h:'Tunnels', v:function(x){ var cs = arr(pick(stBy[x.id] || {}, 'connections')); if (!cs.length) return null; return cs.map(function(cn){ return arr(cn.tunnels).map(function(t){ return pill(t.spokeWanId + '→' + t.hubWanId + ' ' + t.status, stateCls(t.status)); }).join(' '); }).join(' '); }},
      {h:'Apply status', v:function(x){ var a = pick(stBy[x.id] || {}, 'applyStatus'); return a ? pill(a, stateCls(a)) : null; }},
      {h:'Issues', wrap:true, v:function(x){ var s = stBy[x.id] || {}; var e = arr(s.errors).concat(arr(s.warnings)); return e.length ? esc(e.map(function(i){ return typeof i === 'string' ? i : JSON.stringify(i); }).join('; ')) : null; }}
    ], {noun:'members'});
    h += '</div>';
  });
  h += '</section>';
}

// Sites
sites.forEach(function(s){ h += renderSite(s); });

// Inventory
h += '<section class="block" id="inventory"><h2>Device inventory</h2><p class="lede">All UniFi devices across every console, as reported by Site Manager.</p><div class="panel">';
h += table(allSm, [
  {h:'Name', v:function(d){ return '<b>' + esc(d.name || d.model) + '</b>'; }},
  {h:'Model', v:function(d){ return dash(d.model); }},
  {h:'Product line', v:function(d){ return dash(title(d.productLine)); }},
  {h:'Console', v:function(d){ return dash(d._host); }},
  {h:'Status', v:function(d){ return d.status ? pill(title(d.status), stateCls(d.status)) : null; }},
  {h:'IP', v:function(d){ return mono(d.ip); }, s:function(d){ return (d.ip||'').split('.').map(function(o){ return ('00' + o).slice(-3); }).join('.'); }},
  {h:'MAC', v:function(d){ return mono(d.mac); }},
  {h:'Firmware', v:function(d){ return mono(d.version); }},
  {h:'Update', v:function(d){ return d.updateAvailable ? pill(d.updateAvailable, 'wrn') : (d.firmwareStatus ? '<span class="muted">' + esc(title(d.firmwareStatus)) + '</span>' : null); }},
  {h:'Adopted', v:function(d){ return dash(fdate(d.adoptionTime)); }, s:function(d){ return d.adoptionTime || ''; }},
  {h:'Note', v:function(d){ return dash(d.note); }}
], {noun:'devices', empty:'Site Manager returned no devices.'});
h += '</div></section>';

// Log
h += '<section class="block" id="log"><h2>Collection log</h2><p class="lede">How this report was produced and anything that could not be read.</p><div class="panel"><div class="panel-in"><dl class="kv">';
var opts = M.options || {};
Object.keys(opts).forEach(function(k){ h += '<dt>' + esc(k) + '</dt><dd>' + esc(String(opts[k])) + '</dd>'; });
h += '<dt>Script version</dt><dd>' + dash(M.scriptVersion) + '</dd><dt>Secrets in report</dt><dd>' + (M.secretsIncluded ? '<b style="color:var(--down)">Included. Handle this file as confidential.</b>' : 'Masked') + '</dd></dl></div>';
h += table(errors, [{h:'Scope', v:function(e){ return esc(e.scope); }}, {h:'Message', wrap:true, v:function(e){ return '<span class="mono">' + esc(e.message) + '</span>'; }}], {empty:'Every request succeeded.', noun:'entries'});
h += '</div></section><footer class="foot">Built from the UniFi Site Manager API and the Network Integration API through the Site Manager cloud connector.</footer>';

document.getElementById('main').innerHTML = h;

/* ---------- site renderer ---------- */
function renderSite(s){
  var L = s.L || {}, sm = s.sm || {}, st = sm.statistics || {}, c = st.counts || {}, gw = st.gateway || {};
  var devById = {}; s.devices.forEach(function(d){ devById[d.id] = d; });
  var nets = arr(L.networks), netById = {}; nets.forEach(function(n){ netById[n.id] = n; });
  var zones = arr(L.firewallZones), zoneById = {}; zones.forEach(function(z){ zoneById[z.id] = z; });
  var is = ispStats(s.isp);
  var on = s.devices.filter(function(d){ return d.state === 'ONLINE'; }).length;
  var out = '<section class="block" id="' + s.anchor + '"><div class="panel site"><div class="site-head"><div><h2>' + esc(s.name) + '</h2><div class="sub">' + esc(hostLabel(s.host)) + (s.appVersion ? ', Network ' + esc(s.appVersion) : '') + '</div></div>';
  out += '<div>' + (s.isp ? spark(s.isp) + '<div class="muted" style="font-size:12px;text-align:right">WAN latency, last ' + esc(pick(D,'meta.options.IspMetrics') || '24h') + '</div>' : '') + '</div></div>';
  out += '<dl class="facts">';
  function fact(k, v){ if (v == null || v === '') return; out += '<div><dt>' + esc(k) + '</dt><dd>' + v + '</dd></div>'; }
  fact('Devices', s.devices.length ? on + ' of ' + s.devices.length + ' online' : (c.totalDevice != null ? (c.totalDevice - (c.offlineDevice||0)) + ' of ' + c.totalDevice + ' online' : null));
  fact('Clients', L.clients ? esc(arr(L.clients).length) : (c.wifiClient != null ? esc((c.wifiClient||0) + (c.wiredClient||0)) : null));
  fact('Gateway', esc(gw.shortname || (s.devices.filter(function(d){ return kind(d) === 'gw'; })[0] || {}).model || ''));
  fact('ISP', esc(pick(st, 'ispInfo.name') || ''));
  fact('WAN uptime', pick(st, 'percentages.wanUptime') != null ? esc(st.percentages.wanUptime + ' %') : (is ? esc(is.upt + ' %') : null));
  if (is){ fact('Avg latency', esc(is.lat + ' ms (peak ' + is.max + ')')); fact('Packet loss', esc(is.loss + ' %')); if (is.down) fact('Peak throughput', esc('↓ ' + fbps(is.down*1000) + ' ↑ ' + fbps(is.up*1000))); }
  fact('IDS/IPS', gw.ipsMode ? esc({ips:'Prevention (IPS)', ids:'Detection (IDS)', disabled:'Off'}[gw.ipsMode] || title(gw.ipsMode)) + (pick(gw,'ipsSignature.rulesCount') ? ' <span class="muted">(' + esc(gw.ipsSignature.rulesCount) + ' rules)</span>' : '') : null);
  fact('Timezone', esc(pick(sm, 'meta.timezone') || ''));
  fact('Gateway MAC', pick(sm, 'meta.gatewayMac') ? mono(sm.meta.gatewayMac) : null);
  fact('Your role', esc(sm.permission ? title(sm.permission) : ''));
  fact('Site ID', mono(pick(L, 'site.internalReference') || pick(sm, 'meta.name')));
  out += '</dl>';
  if (!s.L) out += '<div class="callout" style="margin-top:16px">Only Site Manager data is available for this site. ' + esc(pick(D,'meta.options.SkipLocalApi') === true || pick(D,'meta.options.SkipLocalApi') === 'True' ? 'The local Network API was skipped.' : 'The console could not be reached through the cloud connector, or it runs a Network version without the Integration API.') + '</div>';
  arr(L.errors).length && (out += '<div class="callout" style="margin-top:16px">' + arr(L.errors).length + ' request(s) for this site failed, so some tabs may be incomplete. See the collection log.</div>');

  var tabs = [];
  function tab(name, count, html){ if (html) tabs.push({n:name, c:count, h:html}); }

  // Devices
  if (s.devices.length){
    var dh = table(s.devices, [
      {h:'Name', v:function(d){ return '<b>' + esc(d.name || d.model) + '</b>'; }},
      {h:'Type', v:function(d){ return esc(KIND[kind(d)]); }},
      {h:'Model', v:function(d){ return dash(d.model); }},
      {h:'State', v:function(d){ return pill(title(d.state), stateCls(d.state)); }},
      {h:'IP', v:function(d){ return mono(d.ipAddress); }, s:function(d){ return (d.ipAddress||'').split('.').map(function(o){ return ('00'+o).slice(-3); }).join('.'); }},
      {h:'MAC', v:function(d){ return mono(d.macAddress); }},
      {h:'Firmware', v:function(d){ return mono(d.firmwareVersion) + (d.firmwareUpdatable ? ' ' + pill('Update', 'wrn') : ''); }},
      {h:'Uptime', v:function(d){ return dash(fdur(pick(d, 'stats.uptimeSec'))); }, s:function(d){ return pick(d,'stats.uptimeSec') || 0; }, num:true},
      {h:'CPU', v:function(d){ return bar(pick(d, 'stats.cpuUtilizationPct')); }, s:function(d){ return pick(d,'stats.cpuUtilizationPct') || 0; }},
      {h:'Memory', v:function(d){ return bar(pick(d, 'stats.memoryUtilizationPct')); }, s:function(d){ return pick(d,'stats.memoryUtilizationPct') || 0; }},
      {h:'Uplink', v:function(d){ var u = pick(d, 'uplink.deviceId'); return u ? esc((devById[u] || {}).name || 'Unknown') + (pick(d,'stats.uplink.rxRateBps') != null ? ' <span class="muted" style="font-size:12px">↓ ' + esc(fbps(d.stats.uplink.rxRateBps)) + ' ↑ ' + esc(fbps(d.stats.uplink.txRateBps)) + '</span>' : '') : null; }},
      {h:'Adopted', v:function(d){ return dash(fdate(d.adoptedAt)); }, s:function(d){ return d.adoptedAt || ''; }}
    ], {noun:'devices'});
    // faceplates
    var withPorts = s.devices.filter(function(d){ return arr(pick(d, 'interfaces.ports')).length || arr(pick(d, 'interfaces.radios')).length; });
    if (withPorts.length){
      dh += '<h3>Ports and radios</h3><div class="port-legend"><span><i class="port s10"></i>10 G+</span><span><i class="port s25"></i>2.5–5 G</span><span><i class="port s1"></i>1 G</span><span><i class="port s100"></i>100 M or less</span><span><i class="port"></i>Down</span><span><i class="port poe" style="background:#46505C"></i>PoE active</span><span><i class="port sfp"></i>SFP cage</span></div><div class="ports-grid">';
      withPorts.forEach(function(d){
        var ports = arr(pick(d, 'interfaces.ports')).slice().sort(function(a, b){ return a.idx - b.idx; });
        var up = ports.filter(function(p){ return p.state === 'UP'; }).length;
        var poeW = ports.filter(function(p){ return p.poe && p.poe.enabled && /UP|ON|DELIVER/i.test(String(p.poe.state||'')); }).length;
        dh += '<div class="dev-card' + (ports.length > 26 ? ' wide' : '') + '"><header><div><b>' + esc(d.name || d.model) + '</b><br><span>' + esc(d.model) + (ports.length ? ', ' + up + ' of ' + ports.length + ' ports up' + (poeW ? ', ' + poeW + ' PoE' : '') : '') + '</span></div>' + pill(title(d.state), stateCls(d.state)) + '</header>';
        if (ports.length){
          // group ports into faceplates: copper and SFP separately, max 24 per plate
          var groups = [], cur = null;
          ports.forEach(function(p){ var sfp = /SFP|QSFP/.test(String(p.connector||'')); if (!cur || cur.sfp !== sfp || cur.p.length >= 24){ cur = {sfp: sfp, p: []}; groups.push(cur); } cur.p.push(p); });
          dh += '<div class="plates">';
          groups.forEach(function(g){
            dh += '<div class="faceplate' + (g.p.length <= 8 ? ' one' : '') + '">';
            g.p.forEach(function(p){
              var sp = p.speedMbps || 0, cls = p.state === 'UP' ? (sp >= 10000 ? 's10' : sp >= 2500 ? 's25' : sp >= 1000 ? 's1' : 's100') : '';
              var poe = p.poe && p.poe.enabled && /UP|ON|DELIVER/i.test(String(p.poe.state||''));
              dh += '<span class="port ' + cls + (g.sfp ? ' sfp' : '') + (poe ? ' poe' : '') + '" title="' + esc('Port ' + p.idx + ': ' + title(p.state) + (p.state === 'UP' && sp ? ' at ' + fspeed(sp) + 'bps' : '') + ', ' + (p.connector || '') + (p.maxSpeedMbps ? ', max ' + fspeed(p.maxSpeedMbps) + 'bps' : '') + (p.poe && p.poe.standard ? ', PoE ' + p.poe.standard + ' ' + title(p.poe.state || '') : '')) + '">' + esc(p.idx) + '</span>';
            });
            dh += '</div>';
          });
          dh += '</div>';
        }
        var radios = arr(pick(d, 'interfaces.radios'));
        if (radios.length) dh += '<div class="radios">' + radios.map(function(r){ var rs = arr(pick(d,'stats.interfaces.radios')).filter(function(x){ return x.frequencyGHz === r.frequencyGHz; })[0];
          return '<span class="tag">' + esc(r.frequencyGHz + ' GHz, ch ' + (r.channel || 'auto') + (r.channelWidthMHz ? ', ' + r.channelWidthMHz + ' MHz' : '') + (r.wlanStandard ? ', ' + r.wlanStandard : '') + (rs && rs.txRetriesPct != null ? ', ' + rs.txRetriesPct.toFixed(1) + ' % retries' : '')) + '</span>'; }).join('') + '</div>';
        dh += '</div>';
      });
      dh += '</div>';
    }
    tab('Devices', s.devices.length, dh);

    // Topology
    var kids = {}, roots = [];
    s.devices.forEach(function(d){ var u = pick(d, 'uplink.deviceId'); if (u && devById[u] && u !== d.id){ (kids[u] = kids[u] || []).push(d); } else roots.push(d); });
    var seen = {};
    function node(d){ if (seen[d.id]) return ''; seen[d.id] = 1; var k = kind(d);
      var r = '<li><span class="node' + (d.state !== 'ONLINE' ? ' offline' : '') + '"><span class="k ' + k + '">' + esc(KIND[k]) + '</span><b>' + esc(d.name || d.model) + '</b><span class="muted">' + esc(d.model) + '</span>' + mono(d.ipAddress) + '</span>';
      var ch = (kids[d.id] || []).slice().sort(function(a, b){ var o = {gw:0, sw:1, ap:2, other:3}; return o[kind(a)] - o[kind(b)] || String(a.name).localeCompare(String(b.name)); });
      if (ch.length) r += '<ul>' + ch.map(node).join('') + '</ul>';
      return r + '</li>'; }
    roots.sort(function(a, b){ return (kind(a) === 'gw' ? 0 : 1) - (kind(b) === 'gw' ? 0 : 1); });
    tab('Topology', null, '<div class="panel-in"><ul class="tree">' + roots.map(node).join('') + '</ul><p class="muted" style="font-size:12.5px;margin:14px 0 0">Built from each device\'s reported uplink. Devices whose uplink is unknown appear at the top level.</p></div>');
  }

  // Networks
  if (nets.length){
    tab('Networks', nets.length, table(nets, [
      {h:'Name', v:function(n){ return '<b>' + esc(n.name) + '</b>' + (n['default'] ? ' <span class="tag">Default</span>' : ''); }},
      {h:'VLAN', v:function(n){ return n.vlanId != null ? esc(n.vlanId) : null; }, num:true},
      {h:'Managed by', v:function(n){ return dash(title(n.management)); }},
      {h:'Subnet', v:function(n){ var a = pick(n, 'ipv4Configuration.hostIpAddress'), p = pick(n, 'ipv4Configuration.prefixLength'); return a ? mono(a + (p != null ? '/' + p : '')) : null; }},
      {h:'DHCP', v:function(n){ var dc = pick(n, 'ipv4Configuration.dhcpConfiguration') || {}; if (!dc.mode) return null;
        var rng = pick(dc, 'ipAddressRange.start') ? ' <span class="mono muted">' + esc(dc.ipAddressRange.start + '–' + (dc.ipAddressRange.stop || dc.ipAddressRange.end || '')) + '</span>' : '';
        var relay = arr(dc.dhcpServerIpAddresses).length ? ' <span class="mono muted">' + esc(arr(dc.dhcpServerIpAddresses).join(', ')) + '</span>' : '';
        return esc(title(dc.mode)) + rng + relay; }},
      {h:'DNS', v:function(n){ var x = arr(pick(n, 'ipv4Configuration.dhcpConfiguration.dnsServerIpAddressesOverride')); return x.length ? mono(x.join(', ')) : null; }},
      {h:'IPv6', v:function(n){ var t = pick(n, 'ipv6Configuration.interfaceType'); return t ? esc(title(t)) : null; }},
      {h:'Zone', v:function(n){ return n.zoneId ? esc((zoneById[n.zoneId] || {}).name || n.zoneId) : null; }},
      {h:'Isolated', v:function(n){ return dash(yes(n.isolationEnabled)); }},
      {h:'Internet', v:function(n){ return dash(yes(n.internetAccessEnabled)); }},
      {h:'mDNS', v:function(n){ return dash(yes(n.mdnsForwardingEnabled)); }},
      {h:'Enabled', v:function(n){ return n.enabled === false ? pill('Disabled', 'bad') : pill('Enabled', 'ok'); }}
    ], {noun:'networks'}));
  }

  // Wi-Fi
  var wifi = arr(L.wifi);
  if (wifi.length){
    tab('Wi‑Fi', wifi.length, table(wifi, [
      {h:'SSID', v:function(w){ return '<b>' + esc(w.name) + '</b>' + (w.hideName ? ' <span class="tag">Hidden</span>' : ''); }},
      {h:'Status', v:function(w){ return w.enabled === false ? pill('Disabled', 'bad') : pill('Broadcasting', 'ok'); }},
      {h:'Security', v:function(w){ return dash(title(String(pick(w, 'securityConfiguration.type') || '').replace(/WPA(\d)/g,'WPA$1 '))); }},
      {h:'Passphrase', v:function(w){ var p = pick(w, 'securityConfiguration.passphrase'); var k = arr(pick(w,'securityConfiguration.presharedKeys')).length; return (p ? mono(p) : '') + (k ? ' <span class="tag">' + k + ' PPSK</span>' : '') || null; }},
      {h:'Network', v:function(w){ var t = pick(w, 'network.type'); if (t === 'NATIVE') return 'Native (untagged)'; var id = pick(w, 'network.networkId'); return id ? esc((netById[id] || {}).name || id) + (netById[id] && netById[id].vlanId ? ' <span class="muted">VLAN ' + netById[id].vlanId + '</span>' : '') : dash(title(t)); }},
      {h:'Bands', v:function(w){ var b = arr(w.broadcastingFrequenciesGHz); return b.length ? b.map(function(x){ return '<span class="tag">' + esc(x) + ' GHz</span>'; }).join('') : null; }},
      {h:'Type', v:function(w){ return dash(title(w.type)); }},
      {h:'Client isolation', v:function(w){ return dash(yes(w.clientIsolationEnabled)); }},
      {h:'Fast roaming', v:function(w){ return dash(yes(pick(w, 'securityConfiguration.fastRoamingEnabled'))); }},
      {h:'Band steering', v:function(w){ return dash(yes(w.bandSteeringEnabled)); }},
      {h:'PMF', v:function(w){ return dash(title(pick(w, 'securityConfiguration.pmfMode'))); }},
      {h:'Hotspot', v:function(w){ var t = pick(w, 'hotspotConfiguration.type'); return t ? esc(title(t)) : null; }},
      {h:'MAC filter', v:function(w){ var f = w.clientFilteringPolicy; return f && arr(f.macAddressFilter).length ? esc(title(f.action) + ' ' + arr(f.macAddressFilter).length + ' MACs') : null; }}
    ], {noun:'SSIDs'}));
  }

  // Internet & VPN
  var wans = arr(L.wans), vs = arr(L.vpnServers), s2s = arr(L.siteToSiteVpn);
  if (wans.length || vs.length || s2s.length){
    var vh = '';
    if (wans.length) vh += '<h3>WAN interfaces</h3>' + table(wans, [{h:'Name', v:function(w){ return '<b>' + esc(w.name) + '</b>'; }}, {h:'ID', v:function(w){ return mono(w.id); }}], {search:false});
    vh += '<h3>VPN servers</h3>' + table(vs, [
      {h:'Name', v:function(v){ return '<b>' + esc(v.name) + '</b>'; }}, {h:'Type', v:function(v){ return dash(title(v.type)); }},
      {h:'Status', v:function(v){ return v.enabled === false ? pill('Disabled', 'bad') : pill('Enabled', 'ok'); }}, {h:'Origin', v:function(v){ return dash(title(pick(v, 'metadata.origin'))); }}
    ], {search:false, empty:'No VPN servers configured.'});
    vh += '<h3>Site-to-site tunnels</h3>' + table(s2s, [
      {h:'Name', v:function(v){ return '<b>' + esc(v.name) + '</b>'; }}, {h:'Type', v:function(v){ return dash(title(v.type)); }}, {h:'Origin', v:function(v){ return dash(title(pick(v, 'metadata.origin'))); }}
    ], {search:false, empty:'No site-to-site tunnels configured.'});
    tab('Internet & VPN', wans.length + vs.length + s2s.length, vh);
  }

  // Firewall
  var pol = arr(L.firewallPolicies);
  if (zones.length || pol.length){
    var fh = '<h3>Zones</h3>' + table(zones, [
      {h:'Zone', v:function(z){ return '<b>' + esc(z.name) + '</b>'; }},
      {h:'Networks', wrap:true, v:function(z){ return arr(z.networkIds).map(function(id){ return '<span class="tag">' + esc((netById[id] || {}).name || id) + '</span>'; }).join('') || null; }},
      {h:'Origin', v:function(z){ return dash(title(pick(z, 'metadata.origin'))); }}
    ], {search:false});
    var custom = pol.filter(function(p){ return pick(p,'metadata.origin') !== 'SYSTEM_DEFINED'; });
    fh += '<h3>Policies</h3>' + (pol.length - custom.length ? '<p class="muted" style="padding:0 20px;margin:-4px 0 10px;font-size:13px">' + custom.length + ' user-defined and ' + (pol.length - custom.length) + ' built-in policies. Filter on "user" to hide built-ins.</p>' : '');
    fh += table(pol.slice().sort(function(a, b){ return (a.index||0) - (b.index||0); }), [
      {h:'#', v:function(p){ return p.index != null ? esc(p.index) : null; }, num:true},
      {h:'Name', wrap:true, v:function(p){ return '<b>' + esc(p.name) + '</b>' + (p.description ? '<br><span class="muted" style="font-size:12.5px">' + esc(p.description) + '</span>' : ''); }},
      {h:'Action', v:function(p){ var a = pick(p, 'action.type'); return a ? pill(title(a), /ALLOW/.test(a) ? 'ok' : /BLOCK|REJECT/.test(a) ? 'bad' : '') : null; }},
      {h:'From', v:function(p){ var z = pick(p, 'source.zoneId'); var f = pick(p,'source.trafficFilter.type'); return esc((zoneById[z] || {}).name || z || 'Any') + (f ? '<br><span class="muted" style="font-size:12px">' + esc(title(f)) + '</span>' : ''); }},
      {h:'To', v:function(p){ var z = pick(p, 'destination.zoneId'); var f = pick(p,'destination.trafficFilter.type'); return esc((zoneById[z] || {}).name || z || 'Any') + (f ? '<br><span class="muted" style="font-size:12px">' + esc(title(f)) + '</span>' : ''); }},
      {h:'IP', v:function(p){ return dash(title(pick(p, 'ipProtocolScope.ipVersion'))); }},
      {h:'States', v:function(p){ return arr(p.connectionStateFilter).map(function(x){ return '<span class="tag">' + esc(title(x)) + '</span>'; }).join('') || null; }},
      {h:'Schedule', v:function(p){ var m = pick(p, 'schedule.mode'); return m && m !== 'ALWAYS' ? esc(title(m)) : null; }},
      {h:'Log', v:function(p){ return dash(yes(p.loggingEnabled)); }},
      {h:'Enabled', v:function(p){ return p.enabled === false ? pill('Off', 'bad') : pill('On', 'ok'); }},
      {h:'Origin', v:function(p){ return esc(pick(p,'metadata.origin') === 'SYSTEM_DEFINED' ? 'Built-in' : 'User'); }}
    ], {noun:'policies', empty:'No firewall policies returned. Zone-based firewall may not be enabled on this site.'});
    tab('Firewall', pol.length, fh);
  }

  // Policies: ACL, DNS, traffic lists
  var acl = arr(L.aclRules), dns = arr(L.dnsPolicies), tml = arr(L.trafficMatchingLists);
  if (acl.length || dns.length || tml.length){
    var ph = '';
    if (acl.length) ph += '<h3>Switch ACL rules</h3>' + table(acl.slice().sort(function(a, b){ return (a.index||0) - (b.index||0); }), [
      {h:'#', v:function(r){ return dash(r.index); }, num:true}, {h:'Name', v:function(r){ return '<b>' + esc(r.name) + '</b>' + (r.description ? '<br><span class="muted">' + esc(r.description) + '</span>' : ''); }},
      {h:'Type', v:function(r){ return dash(title(r.type)); }}, {h:'Action', v:function(r){ return r.action ? pill(title(r.action), r.action === 'ALLOW' ? 'ok' : 'bad') : null; }},
      {h:'Source', v:function(r){ return dash(title(pick(r, 'sourceFilter.type'))); }}, {h:'Destination', v:function(r){ return dash(title(pick(r, 'destinationFilter.type'))); }},
      {h:'Enforced on', v:function(r){ return dash(title(pick(r, 'enforcingDeviceFilter.type'))); }}, {h:'Enabled', v:function(r){ return r.enabled === false ? pill('Off', 'bad') : pill('On', 'ok'); }}
    ], {noun:'rules'});
    if (dns.length) ph += '<h3>DNS policies</h3>' + table(dns, [
      {h:'Domain', v:function(r){ return mono(r.domain); }}, {h:'Type', v:function(r){ return dash(r.type); }},
      {h:'Value', v:function(r){ return mono(pick(r, 'ipv4Address', 'ipv6Address', 'ipAddress', 'targetDomain', 'text', 'mailServerDomain', 'serverDomain')); }},
      {h:'TTL', v:function(r){ return dash(r.ttlSeconds); }, num:true}, {h:'Enabled', v:function(r){ return r.enabled === false ? pill('Off', 'bad') : pill('On', 'ok'); }}
    ], {noun:'records'});
    if (tml.length) ph += '<h3>Traffic matching lists</h3>' + table(tml, [
      {h:'Name', v:function(r){ return '<b>' + esc(r.name) + '</b>'; }}, {h:'Type', v:function(r){ return dash(title(r.type)); }},
      {h:'Entries', wrap:true, v:function(r){ var it = arr(r.items); return it.length ? esc(it.map(function(i){ if (typeof i !== 'object') return i; if (i.value != null) return i.value; if (i.start != null) return i.start + '–' + i.stop; if (i.address != null) return i.address; var v = Object.keys(i).filter(function(k){ return k !== 'type'; }).map(function(k){ return i[k]; }); return v.join(' '); }).slice(0, 12).join(', ')) + (it.length > 12 ? ' …' : '') : null; }}
    ], {noun:'lists'});
    tab('Policies', acl.length + dns.length + tml.length, ph);
  }

  // Switching
  var lags = arr(L.lags), stacks = arr(L.switchStacks), mclag = arr(L.mcLagDomains);
  if (lags.length || stacks.length || mclag.length){
    function dn(id){ return esc((devById[id] || {}).name || id); }
    var sh = '';
    if (stacks.length) sh += '<h3>Switch stacks</h3>' + table(stacks, [{h:'Name', v:function(x){ return '<b>' + esc(x.name) + '</b>'; }}, {h:'Members', v:function(x){ return arr(x.members).map(function(m){ return '<span class="tag">' + dn(m.deviceId) + '</span>'; }).join(''); }}], {search:false});
    if (lags.length) sh += '<h3>Link aggregation</h3>' + table(lags, [{h:'Type', v:function(x){ return dash(title(x.type)); }}, {h:'Members', wrap:true, v:function(x){ return arr(x.members).map(function(m){ return '<span class="tag">' + dn(m.deviceId) + ' ports ' + esc(arr(m.portIdxs).join(', ')) + '</span>'; }).join(''); }}, {h:'Origin', v:function(x){ return dash(title(pick(x,'metadata.origin'))); }}], {search:false});
    if (mclag.length) sh += '<h3>MC-LAG domains</h3>' + table(mclag, [{h:'Name', v:function(x){ return '<b>' + esc(x.name || x.id) + '</b>'; }}, {h:'Peers', v:function(x){ return arr(x.peers || x.members).map(function(m){ return '<span class="tag">' + dn(m.deviceId) + '</span>'; }).join('') || null; }}], {search:false});
    tab('Switching', lags.length + stacks.length + mclag.length, sh);
  }

  // Clients
  if (L.clients){
    var cls = arr(L.clients);
    tab('Clients', cls.length, table(cls, [
      {h:'Name', v:function(x){ return '<b>' + esc(x.name || x.macAddress) + '</b>'; }},
      {h:'Type', v:function(x){ return dash(title(x.type)); }},
      {h:'IP', v:function(x){ return mono(x.ipAddress); }, s:function(x){ return (x.ipAddress||'').split('.').map(function(o){ return ('00'+o).slice(-3); }).join('.'); }},
      {h:'MAC', v:function(x){ return mono(x.macAddress); }},
      {h:'Connected to', v:function(x){ return x.uplinkDeviceId ? esc((devById[x.uplinkDeviceId] || {}).name || 'Unknown') : null; }},
      {h:'Access', v:function(x){ return dash(title(pick(x, 'access.type'))); }},
      {h:'Connected since', v:function(x){ return dash(fdate(x.connectedAt)); }, s:function(x){ return x.connectedAt || ''; }}
    ], {noun:'clients', empty:'No clients connected at collection time.'}));
  }

  // Hotspot & other
  var vou = arr(L.vouchers), rad = arr(L.radiusProfiles), tags = arr(L.deviceTags);
  if (vou.length || rad.length || tags.length){
    var oh = '';
    if (rad.length) oh += '<h3>RADIUS profiles</h3>' + table(rad, [{h:'Name', v:function(x){ return '<b>' + esc(x.name) + '</b>'; }}, {h:'Origin', v:function(x){ return dash(title(pick(x,'metadata.origin'))); }}], {search:false});
    if (tags.length) oh += '<h3>Device tags</h3>' + table(tags, [{h:'Tag', v:function(x){ return '<b>' + esc(x.name) + '</b>'; }}, {h:'Devices', wrap:true, v:function(x){ return arr(x.deviceIds).map(function(id){ return '<span class="tag">' + esc((devById[id] || {}).name || id) + '</span>'; }).join('') || null; }}], {search:false});
    if (vou.length) oh += '<h3>Hotspot vouchers</h3>' + table(vou, [
      {h:'Code', v:function(x){ return mono(x.code); }}, {h:'Note', v:function(x){ return dash(x.name); }},
      {h:'Guests', v:function(x){ return esc((x.authorizedGuestCount || 0) + (x.authorizedGuestLimit ? ' / ' + x.authorizedGuestLimit : '')); }},
      {h:'Time limit', v:function(x){ return dash(x.timeLimitMinutes ? fdur(x.timeLimitMinutes * 60) : null); }},
      {h:'Data limit', v:function(x){ return dash(x.dataUsageLimitMBytes ? x.dataUsageLimitMBytes + ' MB' : null); }},
      {h:'Created', v:function(x){ return dash(fdate(x.createdAt)); }, s:function(x){ return x.createdAt || ''; }},
      {h:'Expires', v:function(x){ return dash(fdate(x.expiresAt)); }, s:function(x){ return x.expiresAt || ''; }},
      {h:'Status', v:function(x){ return x.expired ? pill('Expired', 'bad') : (x.activatedAt ? pill('In use', 'ok') : pill('Unused', 'plain')); }}
    ], {noun:'vouchers'});
    tab('Hotspot & more', vou.length + rad.length + tags.length, oh);
  }

  if (tabs.length){
    var tid = nid('tabs');
    out += '<div class="tabs" role="tablist" aria-label="' + esc(s.name) + ' details">';
    tabs.forEach(function(t, i){ out += '<button type="button" role="tab" id="' + tid + 'b' + i + '" aria-controls="' + tid + 'p' + i + '" aria-selected="' + (i === 0) + '" tabindex="' + (i === 0 ? 0 : -1) + '">' + esc(t.n) + (t.c != null ? '<small>' + t.c + '</small>' : '') + '</button>'; });
    out += '</div>';
    tabs.forEach(function(t, i){ out += '<div class="tabpanel" role="tabpanel" id="' + tid + 'p' + i + '" aria-labelledby="' + tid + 'b' + i + '" data-title="' + esc(t.n) + '"' + (i ? ' hidden' : '') + '>' + t.h + '</div>'; });
  }
  return out + '</div></section>';
}

/* ---------- tabs, theme, nav highlight ---------- */
document.addEventListener('click', function(e){
  var b = e.target.closest && e.target.closest('[role=tab]'); if (!b) return;
  var list = b.parentNode;
  Array.prototype.forEach.call(list.querySelectorAll('[role=tab]'), function(x){ var on = x === b; x.setAttribute('aria-selected', on); x.tabIndex = on ? 0 : -1; document.getElementById(x.getAttribute('aria-controls')).hidden = !on; });
});
document.addEventListener('keydown', function(e){
  var b = e.target; if (!b.getAttribute || b.getAttribute('role') !== 'tab' || (e.key !== 'ArrowRight' && e.key !== 'ArrowLeft')) return;
  var all = Array.prototype.slice.call(b.parentNode.querySelectorAll('[role=tab]')), i = all.indexOf(b);
  var n = all[(i + (e.key === 'ArrowRight' ? 1 : all.length - 1)) % all.length]; n.click(); n.focus();
});
var root = document.documentElement, btn = document.getElementById('themeBtn');
function setTheme(t){ root.setAttribute('data-theme', t); btn.textContent = t === 'dark' ? 'Light mode' : 'Dark mode'; try { localStorage.setItem('unifi-doc-theme', t); } catch (e) {} }
var saved = null; try { saved = localStorage.getItem('unifi-doc-theme'); } catch (e) {}
setTheme(saved || (window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
btn.addEventListener('click', function(){ setTheme(root.getAttribute('data-theme') === 'dark' ? 'light' : 'dark'); });
if ('IntersectionObserver' in window){
  var links = {}; Array.prototype.forEach.call(document.querySelectorAll('nav.side a[href^="#"]'), function(a){ links[a.getAttribute('href').slice(1)] = a; });
  var io = new IntersectionObserver(function(ents){ ents.forEach(function(en){ if (en.isIntersecting && links[en.target.id]){ Array.prototype.forEach.call(document.querySelectorAll('nav.side a.on'), function(x){ x.classList.remove('on'); }); links[en.target.id].classList.add('on'); } }); }, {rootMargin:'-20% 0px -70% 0px'});
  Array.prototype.forEach.call(document.querySelectorAll('main [id]'), function(el){ if (links[el.id]) io.observe(el); });
}
})();
</script>
</body>
</html>
'@

$html = $template.Replace('__REPORT_TITLE__', [System.Net.WebUtility]::HtmlEncode($Title)).Replace('/*__REPORT_DATA__*/null', $jsonEmbed)
$dir = Split-Path -Parent $OutputPath
if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($OutputPath, $html, $utf8)
Write-Ok "HTML: $OutputPath"

if ($ExportJson) {
    $jsonPath = [IO.Path]::ChangeExtension($OutputPath, '.json')
    [IO.File]::WriteAllText($jsonPath, (ConvertTo-Json -InputObject $model -Depth 40), $utf8)
    Write-Ok "JSON: $jsonPath"
}

Write-Host ''
Write-Host ("  Done in {0}s with {1} requests. {2} console(s), {3} site(s), {4} problem(s) while collecting." -f $duration, $script:RequestCount, $hostMap.Count, [math]::Max($siteList.Count, @($localList | ForEach-Object { $_.sites }).Count), $script:Errors.Count) -ForegroundColor White
if ($IncludeSecrets) { Write-Host '  The report contains Wi-Fi passphrases and voucher codes. Store it accordingly.' -ForegroundColor Yellow }
Write-Host ''

if ($Open) { try { Invoke-Item -LiteralPath $OutputPath } catch { Write-Bad "Could not open the report: $($_.Exception.Message)" } }
