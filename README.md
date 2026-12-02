# UniFi Environment Documentation

A single PowerShell script that documents a whole UniFi environment (every console and every site in a UniFi Fabric) and writes it to one self-contained HTML report.

It reads everything through the official UniFi cloud APIs with a Site Manager / Fabric API key. You don't need VPN access to the sites, local accounts on the consoles, or any modules.

![Fabric overview](docs/overview.png)

## What's in the report

**Fabric overview**
- One status light per device for every site, with online counts and client counts
- Fabric-wide totals for consoles, sites, devices, offline devices, pending updates and clients
- A *Needs attention* list: offline devices, devices in a non-online state such as updating, pending firmware, WAN uptime below 99.9 %, critical notifications, IDS/IPS turned off, missing or old cloud backups, and failed requests

**Consoles and inventory**
- Consoles with model, state, UniFi OS and firmware versions, installed applications, public IP, last state change and last backup
- Every device across all consoles, with model, IP, MAC, firmware, available updates and adoption date
- SD-WAN (Site Magic) hub-and-spoke configurations with tunnel and apply status

**Per site, in tabs**

| Tab | Contents |
|---|---|
| Devices | State, IP, MAC, firmware, uptime, CPU and memory, uplink with live rates, port faceplates (speed, PoE, SFP) and radios (band, channel, width, retries) |
| Topology | Uplink tree from gateway to switches to access points |
| Networks | VLAN, subnet, DHCP range and mode, DNS overrides, IPv6, firewall zone, isolation, internet access, mDNS |
| Wi‑Fi | SSIDs with security mode, network/VLAN, bands, hidden, client isolation, fast roaming, band steering, PMF, hotspot, MAC filter |
| Internet & VPN | WAN interfaces, VPN servers, site-to-site tunnels |
| Firewall | Zones with their networks, and every policy with action, source and destination zone, states, schedule, logging. User-defined and built-in policies are marked |
| Policies | Switch ACL rules, DNS policies (local records), traffic matching lists |
| Switching | Link aggregation, switch stacks, MC-LAG domains |
| Clients | Connected clients with IP, MAC, the device they're connected to, and connection time |
| Hotspot & more | Hotspot vouchers, RADIUS profiles, device tags |

The site header also shows the ISP, WAN uptime, average and peak latency, packet loss, peak throughput, gateway, IDS/IPS mode and a latency sparkline for the selected time range.

![Port faceplates and radios](docs/ports.png)

**Report features**
- One HTML file with no external dependencies apart from optional web fonts. You can email it, archive it or open it offline.
- Tables can be sorted by clicking a column header and filtered with the search box
- Dark mode, which follows the system setting and can be switched in the sidebar
- Print layout (A4 landscape) that prints every tab of every site, so *Print → Save as PDF* gives you a complete PDF
- Wi‑Fi passphrases and voucher codes are masked unless you ask for them

![Dark mode](docs/dark-mode.png)

Open [`docs/example-report.html`](docs/example-report.html) in a browser to see a full report built from made-up data.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+ (Windows, macOS or Linux)
- A UniFi Site Manager / Fabric API key
- Consoles that are online in Site Manager and run UniFi Network 9.x or later, for the per-site details

## Create the API key

1. Sign in to UniFi Site Manager at [unifi.ui.com](https://unifi.ui.com).
2. Open the fabric you want to document, then go to the **API** section and create a new key.
3. Give it the **Site Manager** and **Network** scopes. Without the Network scope, only the Site Manager data (consoles, sites, devices, ISP metrics) is available and the per-site tabs stay empty.
4. Copy the key. It's only shown once.

> A key belongs to the fabric it was created in. A key created outside a fabric only sees sites that aren't part of a fabric. To document several fabrics in one report, pass one key per fabric.

## Usage

```powershell
.\Get-UniFiDocumentation.ps1 -ApiKey '<your-api-key>' -Open
```

If you don't pass `-ApiKey`, the script reads the `UNIFI_API_KEY` environment variable. If that isn't set either, it asks for the key without showing it on screen.

```powershell
$env:UNIFI_API_KEY = '<your-api-key>'
.\Get-UniFiDocumentation.ps1 -OutputPath C:\Docs\UniFi.html
```

If Windows blocks the downloaded script, unblock it once:

```powershell
Unblock-File .\Get-UniFiDocumentation.ps1
```

### Parameters

| Parameter | Default | Description |
|---|---|---|
| `-ApiKey` | `$env:UNIFI_API_KEY` | One or more API keys. Separate several keys with commas, either in the parameter or in the environment variable. |
| `-OutputPath` | `.\UniFi-Documentation_<date>_<time>.html` | Where the report is written. Missing folders are created. |
| `-Title` | `UniFi Environment Documentation` | Title shown in the report and the browser tab. |
| `-SiteName` | all sites | Wildcard filter on site names, e.g. `'Berlin*','Hamburg*'`. |
| `-SkipLocalApi` | off | Use only the Site Manager API. Fast, but the report has no VLANs, SSIDs, firewall, ports or topology. |
| `-SkipDeviceDetails` | off | Skip per-device details and statistics (ports, radios, CPU, memory, uplink). Saves two requests per device. |
| `-SkipClients` | off | Don't list connected clients. |
| `-IncludeSecrets` | off | Include Wi‑Fi passphrases and hotspot voucher codes in the report. |
| `-IspMetrics` | `24h` | WAN metrics range: `24h` (5-minute values), `7d` or `30d` (hourly values), or `none`. |
| `-ExportJson` | off | Also save the collected data as JSON next to the HTML file. |
| `-Open` | off | Open the report in the default browser when done. |
| `-MaxRetries` | `5` | Retries per request after rate limiting (HTTP 429), server errors or network errors. |
| `-TimeoutSec` | `90` | Timeout per request, in seconds. |

Run `Get-Help .\Get-UniFiDocumentation.ps1 -Full` for the built-in help.

### Examples

Document two fabrics in one report:

```powershell
.\Get-UniFiDocumentation.ps1 -ApiKey '<key-fabric-1>','<key-fabric-2>'
```

Quick overview of a few sites with a week of WAN history:

```powershell
.\Get-UniFiDocumentation.ps1 -SiteName 'Berlin*','München*' -SkipClients -IspMetrics 7d
```

Full documentation including passphrases, for a password-protected archive:

```powershell
.\Get-UniFiDocumentation.ps1 -IncludeSecrets -ExportJson -OutputPath D:\Archive\UniFi.html
```

### Run it on a schedule

To produce a fresh report every Monday morning with Windows Task Scheduler:

```powershell
# Store the key for the account that runs the task
[Environment]::SetEnvironmentVariable('UNIFI_API_KEY', '<your-api-key>', 'User')

$action  = New-ScheduledTaskAction -Execute 'powershell.exe' `
           -Argument '-NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Get-UniFiDocumentation.ps1" -OutputPath "C:\Docs\UniFi\UniFi-Documentation.html"'
$trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At 6:30
Register-ScheduledTask -TaskName 'UniFi documentation' -Action $action -Trigger $trigger
```

Without `-OutputPath`, every run writes a new file with a timestamp in the name. That's useful if you want to keep a history of reports.

## How it works

The script only sends `GET` requests. It never changes anything in your environment.

1. **Site Manager API** (`https://api.ui.com/v1`) for consoles (`/hosts`), sites (`/sites`), devices (`/devices`), ISP metrics (`/isp-metrics`) and SD-WAN (`/sd-wan-configs`).
2. **Network Integration API** of every console, called through the Site Manager cloud connector:
   `https://api.ui.com/v1/connector/consoles/{hostId}/proxy/network/integration/v1/...`
   This gives the per-site data: devices and their statistics, clients, networks, Wi‑Fi, WANs, VPN, firewall, ACLs, DNS, traffic lists, switching, RADIUS, tags and vouchers.
3. The data is combined into one model, embedded as JSON in the HTML file and rendered in the browser by a small built-in script.

All list endpoints are read page by page. If the API rate-limits a request (HTTP 429), the script waits as long as the API asks and retries.

Run time depends mostly on the number of devices. Every request goes through the cloud, and device details take two requests per device. If large sites are slow, use `-SkipDeviceDetails`.

## Security notes

- The API key is never written to the report or the JSON export.
- Wi‑Fi passphrases, PPSKs, RADIUS secrets in Wi‑Fi settings, and voucher codes are replaced with `********` unless you use `-IncludeSecrets`. A report made with that switch is confidential, and the script prints a reminder when it's done.
- The report still contains internal details: IP plans, MAC addresses, firewall rules, public WAN IPs and client names. Store and share it like any other network documentation.
- Don't commit API keys or generated reports to the repository. A `.gitignore` like this helps:

  ```gitignore
  UniFi-Documentation_*.html
  UniFi-Documentation_*.json
  ```

## Troubleshooting

**"Die Argumenttypen stimmen nicht überein" / "Argument types do not match" right at the start**
Windows PowerShell 5.1 has compiler bugs that some script constructs trigger. Version 1.0.1 avoids the known ones. Make sure you're running the current version. If the error still appears, open an issue with the output of `$Error[0].Exception.GetBaseException() | Format-List * -Force`, or run the script in PowerShell 7 (`pwsh`).

**HTTP 401 or 403**
The key is wrong, has expired, or lacks a scope. A 403 on the connector calls usually means the key doesn't have the **Network** scope, or the console belongs to a different fabric than the key.

**Sites only show Site Manager data**
The yellow note in the site header means the console couldn't be reached through the cloud connector. Check that the console is online in Site Manager and runs UniFi Network 9.x or later. The *Collection log* at the end of the report lists the exact error for each failed request.

**Empty columns**
The Network Integration API is still evolving. Some fields may not exist on older Network versions. Open an issue and include the console's Network version.

**Umlauts or other special characters look wrong**
Don't re-save the script with an editor that changes the encoding. It must stay UTF-8 *with* BOM so that Windows PowerShell 5.1 reads the embedded report template correctly.

## License

<!-- Choose a license, add a LICENSE file, and name it here. -->
