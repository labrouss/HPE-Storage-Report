# HPE Storage Comprehensive Report

A PowerShell 7 script that connects to **HPE 3PAR / Primera / Alletra 9000** arrays and generates a self-contained HTML report with interactive charts, sortable tables, and collapsible sections — plus optional CSV exports of every dataset.

![Report Preview](docs/preview.png)

---

## Features

| Section | Data source | What you get |
|---|---|---|
| **1 · Hardware** | API + CLI | Array info, controller nodes, drive cages, physical disk health (state, SED), FC/iSCSI ports, active alerts |
| **2 · Capacity** | API | System totals (TiB), CPG breakdown with utilisation bars |
| **3 · Volumes** | API | All VVs with size, used, fill%, CPG, WWN, state; VV-set membership |
| **4 · Hosts** | API | Hosts with persona/OS/WWNs/IQNs, host sets, full VLUN mapping table |
| **5 · Performance** | API + CLI | Port IOPS/BW/latency charts, VLUN I/O, VV space over time, CPG space over time, SR port stats, CPU utilisation |

**Report UX**

- **Interactive Chart.js charts** — Port IOPS, throughput, latency, busy%; VLUN IOPS & latency; VV/CPG space trends
- **Sortable tables** — click any column header to sort ascending/descending (numeric-aware)
- **Collapsible panels** — every performance sub-section can be collapsed to reduce scrolling
- **Colour-coded utilisation bars** — green → yellow → orange → red at 60/75/90%
- **Disk health highlighting** — non-normal disk states shown with red row background
- Single self-contained `.html` file — no server required, open in any browser

---

## Prerequisites

| Requirement | Version | Notes |
|---|---|---|
| PowerShell | 7.0+ | `pwsh` must be in PATH |
| HPEStoragePowerShellToolkit | 4.x | Clone from GitHub (see below) |
| Posh-SSH | 3.x | Auto-installed by the script if missing |

### 1 · Clone the HPE toolkit

```bash
git clone https://github.com/HewlettPackard/HPEStoragePowerShellToolkit
cd HPEStoragePowerShellToolkit
```

### 2 · Place the script

Copy `HPE-Storage-Report.ps1` into the `HPEStoragePowerShellToolkit` folder (where `HPEStorage.psd1` lives), **or** pass `-ModulePath` to point at it from anywhere.

### 3 · Install Posh-SSH (optional — auto-installed)

The script installs Posh-SSH automatically on first run if it is missing. To install it manually:

```powershell
Find-Module Posh-SSH | Install-Module -Scope CurrentUser
```

> **Without Posh-SSH** the CLI/SSH-based cmdlets will be skipped. WSAPI (REST) data — capacity, volumes, hosts, port statistics, VLUN statistics, CPG statistics — is always collected regardless.

---

## Usage

Run from inside the cloned toolkit folder:

```powershell
# Minimal — HTML report, last 60 minutes, prompts for credentials
pwsh ./HPE-Storage-Report.ps1 -StorageIP 10.10.1.11

# Full options
pwsh ./HPE-Storage-Report.ps1 `
    -StorageIP        10.10.1.11 `
    -ArrayType        3par `
    -OutputFormat     Both `
    -ReportPath       /var/www/reports `
    -PerfSampleMinutes 1440

# Run from a different directory using -ModulePath
pwsh /opt/scripts/HPE-Storage-Report.ps1 `
    -StorageIP  10.10.1.11 `
    -ModulePath /opt/HPEStoragePowerShellToolkit/HPEStorage.psd1
```

---

## Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-StorageIP` | String | *(required)* | IP address or FQDN of the array |
| `-ArrayType` | String | `3par` | Platform: `3par`, `Primera`, `Alletra9000`, `AlletraMP-B10000` |
| `-Credential` | PSCredential | *(prompted)* | Array credentials. Pass a `PSCredential` object for automation |
| `-ModulePath` | String | `.\HPEStorage.psd1` | Path to `HPEStorage.psd1` — defaults to current directory |
| `-ReportPath` | String | current directory | Folder where output files are written |
| `-OutputFormat` | String | `HTML` | `HTML`, `CSV`, or `Both` |
| `-PerfSampleMinutes` | Int | `60` | Performance window. Auto-selects resolution: ≤180 min → Hires (5-min), ≤1440 → Hourly, >1440 → Daily |

### Performance window examples

```powershell
-PerfSampleMinutes 60     # last hour,  5-min samples (Hires)
-PerfSampleMinutes 360    # last 6 h,   hourly samples
-PerfSampleMinutes 1440   # last 24 h,  hourly samples
-PerfSampleMinutes 10080  # last 7 d,   daily samples
```

---

## Output files

| File | Description |
|---|---|
| `HPE_Storage_Report_YYYYMMDD_HHmmss.html` | Self-contained interactive report |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_System.csv` | Array system info |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_Volumes.csv` | Volume list |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_Hosts.csv` | Host list |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_VLUNs.csv` | VLUN mappings |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_Port_VsTime.csv` | Port I/O time series |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_VLUN_VsTime.csv` | VLUN I/O time series |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_VV_Space.csv` | VV space history |
| `HPE_Storage_Report_YYYYMMDD_HHmmss_CPG_Space.csv` | CPG space history |
| `…_SR_Port.csv`, `…_SR_CPU.csv`, `…_SR_Link.csv` | System Reporter CLI data |
| *(+ 15 more CSV files)* | One per data category |

---

## Supported arrays

| Array type | `-ArrayType` value | WSAPI | SSH/CLI |
|---|---|---|---|
| HPE 3PAR | `3par` | ✅ | ✅ |
| HPE Primera | `Primera` | ✅ | ✅ |
| HPE Alletra 9000 | `Alletra9000` | ✅ | ✅ |
| HPE Alletra MP B10000 | `AlletraMP-B10000` | ✅ | ✅ |

> **Note:** Tested against HPE 3PAR OS 3.2.2 (firmware 3.2.2.709). Some CLI System Reporter cmdlets have known bugs in the HPEStoragePowerShellToolkit v4.0 that affect specific data sources (see [Known limitations](#known-limitations)).

---

## Automating with scheduled tasks

### Linux — cron

```bash
# Daily report at 06:00, last 24 hours
0 6 * * * cd /opt/HPEStoragePowerShellToolkit && \
  pwsh ./HPE-Storage-Report.ps1 \
    -StorageIP 10.10.1.11 \
    -ArrayType 3par \
    -Credential (Import-Clixml /etc/hpe/cred.xml) \
    -OutputFormat Both \
    -ReportPath /var/www/reports \
    -PerfSampleMinutes 1440 2>&1 >> /var/log/hpe-report.log
```

### Saving credentials securely

```powershell
# Save once (interactive)
Get-Credential | Export-Clixml /etc/hpe/cred.xml

# Use in script
$cred = Import-Clixml /etc/hpe/cred.xml
pwsh ./HPE-Storage-Report.ps1 -StorageIP 10.10.1.11 -Credential $cred
```

---

## Known limitations

| Issue | Affected cmdlet | Workaround |
|---|---|---|
| Internal `Get-A9Version_CLI` error | `Get-A9SystemReporterStatVLun`, `Get-A9SystemReporterVvSpace`, `Get-A9SystemReporterStatCacheMemoryPages` | Known toolkit v4.0 bug; use the API-based equivalents (`Get-A9vLunStatisticsReports`, `Get-A9VvSpaceReports`) which are used instead |
| `Validat3eSet` typo | `Get-A9SystemReporterStatLD` | Toolkit source bug; skipped automatically |
| `Get-A9Health` parameter error on 3PAR | `Get-A9Health` | 3PAR requires different parameter set; non-fatal warning, skipped |
| `Get-A9Cage` parameter warning | `Get-A9Cage` | 3PAR-specific parameter set mismatch; data still collected |

---

## Report interactivity

### Sorting tables
Click any column header to sort the table by that column. Click again to reverse. An arrow indicator (↑ / ↓) shows the active sort. Works on all tables across all five sections.

### Collapsing performance panels
Click the dark header bar of any performance sub-section to collapse it. Click again to expand. Useful when sharing the report or printing.

---

## Project structure

```
HPEStoragePowerShellToolkit/          ← cloned HPE toolkit
├── HPEStorage.psd1                   ← root module (required)
├── HPEAlletra9000andPrimeraand3Par_API.psd1
├── HPEAlletra9000andPrimeraand3Par_CLI.psd1
├── HPE3ParFilePersona.psd1
├── HPE-Storage-Report.ps1            ← this script
└── README.md                         ← this file
```

---

## Dependencies

| Dependency | Source | Purpose |
|---|---|---|
| [HPEStoragePowerShellToolkit](https://github.com/HewlettPackard/HPEStoragePowerShellToolkit) | GitHub | Array connectivity and all data cmdlets |
| [Posh-SSH](https://www.powershellgallery.com/packages/Posh-SSH) | PSGallery | SSH transport for CLI cmdlets |
| [Chart.js 4.4.1](https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js) | cdnjs (CDN) | Interactive charts in the HTML report |

Chart.js is loaded from CDN in the generated HTML. For air-gapped environments, download `chart.umd.min.js` locally and update the `<script src="">` tag in the report or in the script's heredoc section.

---

## Contributing

Pull requests welcome. Please test against at least one array type before submitting. Key areas for improvement:

- Support for additional array types (Nimble, Alletra 6000, MSA)
- Per-host and per-VV performance drill-down charts
- Email delivery of the report
- Multi-array loop support (pass a CSV of IPs)

---

## License

MIT License — see [LICENSE](LICENSE) for details.

---

## Author

Built on top of the [HPE Storage PowerShell Toolkit](https://github.com/HewlettPackard/HPEStoragePowerShellToolkit) by Hewlett Packard Enterprise.
