#Requires -Version 7.0
<#
.SYNOPSIS
    HPE Storage Comprehensive Report Generator

.DESCRIPTION
    Generates a thorough HTML + CSV storage report for HPE 3PAR / Primera / Alletra 9000 arrays
    using the HPEStoragePowerShellToolkit GitHub edition (v4.x).

    Prerequisites
    ─────────────
    1. Clone the toolkit:
           git clone https://github.com/HewlettPackard/HPEStoragePowerShellToolkit
    2. Install Posh-SSH (needed for CLI/SSH commands):
           Find-Module Posh-SSH | Install-Module
    3. Run this script from the toolkit folder, or pass -ModulePath to it.

    Report sections
    ───────────────
    1. System & Hardware    – array info, nodes, cages, FC ports, physical disks, health/alerts
    2. Capacity             – system totals, CPG breakdown with utilisation bars
    3. Volumes & VV Sets    – every VV with size/used/CPG/WWN, VV-set membership
    4. Hosts & Mappings     – hosts, personas, WWNs/IQNs, host sets, VLUN table
    5. Performance          – live VV stats, live port stats, VLUN stats, histogram summaries

.PARAMETER StorageIP
    IP address or FQDN of the storage array.

.PARAMETER ArrayType
    Array platform: 3par, Primera, Alletra9000, AlletraMP-B10000.  Default: 3par

.PARAMETER Credential
    PSCredential.  Prompted if omitted.

.PARAMETER ModulePath
    Full path to HPEStorage.psd1.  Defaults to '.\HPEStorage.psd1'
    (i.e. run the script from inside the cloned toolkit folder).

.PARAMETER ReportPath
    Output folder.  Defaults to current directory.

.PARAMETER OutputFormat
    HTML | CSV | Both.  Default: HTML

.PARAMETER PerfSampleMinutes
    Performance history window (informational label only – live stats use 1 iteration).
    Default: 60

.EXAMPLE
    cd C:\HPEStoragePowerShellToolkit
    .\HPE-Storage-Report.ps1 -StorageIP 10.1.2.39 -ArrayType 3par -OutputFormat Both

.NOTES
    Version : 3.0  – rewritten against real v4.0.0.0 cmdlet list
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$StorageIP,

    [Parameter()]
    [string]$ArrayType = '3par',

    [Parameter()]
    [PSCredential]$Credential,

    [Parameter()]
    [string]$ModulePath = '.\HPEStorage.psd1',

    [Parameter()]
    [string]$ReportPath = (Get-Location).Path,

    [Parameter()]
    [ValidateSet('HTML','CSV','Both')]
    [string]$OutputFormat = 'HTML',

    [Parameter()]
    [int]$PerfSampleMinutes = 60
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Normalise ArrayType to the exact casing that Connect-HPESAN's ValidateSet requires.
# Valid values: 3PAR, Primera, Alletra9000, AlletraMP-B10000, Nimble, Alletra6000, MSA
# Canonical values exactly as Connect-HPESAN ValidateSet requires them
# (confirmed from error: '3par,Primera,Alletra9000,AlletraMP-B10000')
$_typeMap = [ordered]@{
    '3par'            = '3par'
    'Primera'         = 'Primera'
    'Alletra9000'     = 'Alletra9000'
    'AlletraMP-B10000'= 'AlletraMP-B10000'
}
$_normType = $null
foreach ($_k in $_typeMap.Keys) {
    if ($_k -ieq $ArrayType.Trim()) { $_normType = $_typeMap[$_k]; break }
}
if (-not $_normType) {
    Write-Error "Invalid -ArrayType '$ArrayType'. Valid: 3PAR, Primera, Alletra9000, AlletraMP-B10000, Nimble, Alletra6000, MSA"
    exit 1
}
Write-Host "  Array type normalised to: $_normType" -ForegroundColor DarkGray

#region ── Helpers ───────────────────────────────────────────────────────────────

function Write-Section ([string]$Title) {
    Write-Host "`n=== $Title ===" -ForegroundColor Cyan
}

function ConvertTo-GiB ([double]$MiB) { [math]::Round($MiB / 1024,      2) }
function ConvertTo-TiB ([double]$MiB) { [math]::Round($MiB / 1048576,   4) }

function Get-Pct ([double]$Used, [double]$Total) {
    if ($Total -le 0) { return 0 }
    [math]::Round(($Used / $Total) * 100, 1)
}

function Get-UsageBar ([double]$Pct) {
    $c = if     ($Pct -ge 90) { '#e74c3c' }
         elseif ($Pct -ge 75) { '#e67e22' }
         elseif ($Pct -ge 60) { '#f1c40f' }
         else                 { '#2ecc71' }
    $w = [math]::Min($Pct, 100)
    "<div style='display:inline-flex;align-items:center;gap:6px;'>" +
    "<div style='background:#ddd;border-radius:3px;width:100px;height:9px;'>" +
    "<div style='background:$c;width:$($w)%;border-radius:3px;height:9px;'></div></div>" +
    "<span style='font-size:.82em;'>$($Pct)%</span></div>"
}

# Safe property reader – handles PSObjects, hashtables, strings, and arrays
function gv ($obj, [string]$prop) {
    if ($null -eq $obj) { return '-' }
    # Strings and primitives have no properties to read
    if ($obj -is [string] -or $obj -is [int] -or $obj -is [double] -or $obj -is [bool]) { return [string]$obj }
    try {
        # Hashtable / ordered dictionary
        if ($obj -is [System.Collections.IDictionary]) {
            $val = $obj[$prop]
            if ($null -eq $val) {
                $matchKey = $obj.Keys | Where-Object { $_ -ieq $prop } | Select-Object -First 1
                if ($matchKey) { $val = $obj[$matchKey] }
            }
            if ($null -eq $val) { return '-' }
            return [string]$val
        }
        # Array – return count as indicator
        if ($obj -is [System.Array] -or $obj -is [System.Collections.IList]) {
            return "[$($obj.Count) items]"
        }
        # PSObject / regular object – try direct property access first
        $direct = $obj.$prop
        if ($null -ne $direct) { return [string]$direct }
        # Fallback to PSObject.Properties
        $p = $obj.PSObject.Properties[$prop]
        if ($null -eq $p -or $null -eq $p.Value) { return '-' }
        return [string]$p.Value
    } catch { return '-' }
}

# Run a collection scriptblock; warn and return $null on failure
$script:_collectTotal = 0
$script:_collectOk    = 0
function Collect ([scriptblock]$sb, [string]$label) {
    $script:_collectTotal++
    try {
        # Stop on non-terminating errors too, otherwise failures are reported as [OK] with no data
        $r = & { $ErrorActionPreference = 'Stop'; & $sb }
        $n = @($r | Where-Object { $null -ne $_ }).Count
        if ($n -eq 0) {
            Write-Warning "    [--] $label : returned no data"
            return $null
        }
        $script:_collectOk++
        Write-Host "    [OK] $label ($n)" -ForegroundColor Green
        return $r
    } catch {
        Write-Warning "    [--] $label : $($_.Exception.Message)"
        return $null
    }
}

# Convert an object array to an HTML <table>
function To-HtmlTable ($rows) {
    if (-not $rows) { return '<p><em>No data.</em></p>' }
    ($rows | Where-Object { $_ }) -join "`n"
}

#endregion

#region ── Module Load ───────────────────────────────────────────────────────────

Write-Section 'Loading module'

$resolvedModule = Resolve-Path $ModulePath -ErrorAction SilentlyContinue
if (-not $resolvedModule) {
    Write-Error ("Cannot find HPEStorage.psd1 at '$ModulePath'.`n" +
                 "Clone the toolkit first:  git clone https://github.com/HewlettPackard/HPEStoragePowerShellToolkit`n" +
                 "Then run this script from inside that folder, or pass -ModulePath.")
    exit 1
}

Import-Module $resolvedModule.Path -Force -ErrorAction Stop

# Install and import Posh-SSH (required for all CLI/SSH cmdlets)
if (-not (Get-Module -ListAvailable -Name 'Posh-SSH')) {
    Write-Host "  Installing Posh-SSH..." -ForegroundColor Yellow
    try { Find-Module Posh-SSH | Install-Module -Force -AllowClobber -Scope CurrentUser } catch {}
}
try {
    Import-Module Posh-SSH -ErrorAction Stop
    Write-Host "  [OK] Posh-SSH loaded" -ForegroundColor Green
} catch {
    Write-Warning "  Posh-SSH could not be loaded: $_  CLI cmdlets will fail."
}

Write-Host "  [OK] HPEStorage loaded from $($resolvedModule.Path)" -ForegroundColor Green

#endregion

#region ── Connection ────────────────────────────────────────────────────────────

Write-Section 'Connecting'

if (-not $Credential) {
    $Credential = Get-Credential -Message "Enter credentials for $StorageIP"
}

try {
    Connect-HPESAN -ArrayNameOrIPAddress $StorageIP `
                   -ArrayType            $_normType  `
                   -Credential           $Credential
    Write-Host "  [OK] Connected to $StorageIP" -ForegroundColor Green
} catch {
    Write-Error "Connection failed: $_"
    exit 1
}

# Newer toolkit builds reload the module after connect, which can leave the
# Get-A9* commands outside this script's scope. Re-import globally if needed.
if (-not (Get-Command Get-A9System -ErrorAction SilentlyContinue)) {
    Write-Host '  [..] Get-A9* commands not visible - re-importing globally' -ForegroundColor Yellow
    $tkDir = Split-Path -Parent $resolvedModule.Path
    try { Import-Module $resolvedModule.Path -Force -Global -ErrorAction Stop } catch { Write-Warning "Global re-import failed: $_" }
    foreach ($sub in (Get-ChildItem -Path $tkDir -Recurse -Filter '*.psd1' -ErrorAction SilentlyContinue |
                      Where-Object { $_.Name -match 'HPEAlletra9000andPrimeraand3Par_(API|CLI)|HPE3ParFilePersona' })) {
        try { Import-Module $sub.FullName -Force -Global -ErrorAction Stop } catch { Write-Warning "Could not import $($sub.Name): $_" }
    }
}
if (-not (Get-Command Get-A9System -ErrorAction SilentlyContinue)) {
    Write-Host '  Available commands in loaded HPE modules:' -ForegroundColor Yellow
    Get-Command -Module HPE* -ErrorAction SilentlyContinue | Select-Object -First 30 -ExpandProperty Name | ForEach-Object { Write-Host "    $_" }
    Write-Error 'Get-A9* commands are not available after Connect-HPESAN. Aborting instead of producing an empty report. Run: Get-Command -Module HPEStorage | Select Name'
    exit 1
}

#endregion

#region ── Data Collection ───────────────────────────────────────────────────────

Write-Section 'Collecting data'

#── 1. System / Hardware  (API + CLI) ────────────────────────────────────────
Write-Host '  [Hardware]'
$sysInfo    = Collect { Get-A9System }                                'System info (API)'
$nodeList   = Collect { Get-A9Node }                                  'Nodes (CLI)'
$cageList   = Collect { Get-A9Cage }                                  'Cages (CLI)'
$portList   = Collect { Get-A9Port }                                  'Ports (API)'
$fcPorts    = Collect { Get-A9HostPorts_CLI | Where-Object { $p = $_.PSObject.Properties; $p['Type'] -and $p['Protocol'] -and $p['Type'].Value -eq 'host' -and $p['Protocol'].Value -eq 'FC' } }                               'FC Ports detail (CLI)'
$diskList   = Collect { Get-A9PDCapacityReports }                     'Physical disks (API)'
$healthInfo = Collect { try { Get-A9Health -Lite } catch { Get-A9Health } }                                'Health (CLI)'
$alertList  = Collect { Get-A9Alert }                                 'Alerts (CLI)'
$inventory  = Collect { Get-A9Inventory }                             'Inventory (CLI)'

#── 2. Capacity  (API + CLI) ─────────────────────────────────────────────────
Write-Host '  [Capacity]'
$capInfo    = Collect { Get-A9CapacityInfo }                          'System capacity (API)'
$cpgList    = Collect { Get-A9CPG }                                   'CPGs (API)'
$cpgSpace   = Collect { Get-A9SystemReporterStatPort }                 'CPG/port reporter (CLI)'
$spaceInfo  = Collect { Get-A9Space }                                 'Space summary (CLI)'

#── 3. Volumes  (API + CLI) ──────────────────────────────────────────────────
Write-Host '  [Volumes]'
$vvList     = Collect { Get-A9Vv }                                    'Volumes (API)'
$vvSetList  = Collect { Get-A9VvSet }                                 'VV Sets (API)'
$vvSpaceRpt = Collect { Get-A9VvSpaceReports }                        'VV space reports (API)'
$vvSrSpace  = Collect { & (Get-Module HPEStorage | Select-Object -First 1) { Get-A9VvList } }                                 'VV list (CLI)'

#── 4. Hosts  (API) ──────────────────────────────────────────────────────────
Write-Host '  [Hosts]'
$hostList   = Collect { Get-A9Host }                                  'Hosts (API)'
$hostSets   = Collect { Get-A9HostSet }                               'Host Sets (API)'
$vlunList   = Collect { Get-A9vLun }                                  'VLUNs (API)'
$hostPorts  = Collect { Get-A9HostPorts_CLI }                         'Host ports (CLI)'

#── 5. Performance – confirmed working API + CLI cmdlets ─────────────────────
Write-Host '  [Performance]'

# Resolution: Hires=5min, Hourly, Daily based on PerfSampleMinutes
$script:_bt = "-${PerfSampleMinutes}m"
if ($PerfSampleMinutes -gt 1440) {
    $script:_bt = "-$([math]::Ceiling($PerfSampleMinutes/1440))d"
    $script:_freq = 'Daily'
} elseif ($PerfSampleMinutes -gt 180) {
    $script:_bt = "-$([math]::Ceiling($PerfSampleMinutes/60))h"
    $script:_freq = 'Hourly'
} else {
    $script:_freq = 'Hires'
}
Write-Host "    Resolution: $($script:_freq)  window: $($script:_bt)" -ForegroundColor DarkGray

# ── API reports (VersusTime with nested objects) ──────────────────────────────
# Port stats – properties: sampleTime, IO{read,write,total}, KBytes{r,w,t}, serviceTimeMS, IOSizeKB, queueLength, busyPct
$apiPortStat = Collect {
    switch ($script:_freq) {
        'Daily'  { Get-A9PortStatisticsReports -VersusTime -Frequency_Daily  }
        'Hourly' { Get-A9PortStatisticsReports -VersusTime -Frequency_Hourly }
        default  { Get-A9PortStatisticsReports -VersusTime -Frequency_Hires  }
    }
} 'Port stats VersusTime   (API)'

# VLUN stats – same nested structure + Summary max for top consumers
$apiVlunStat = Collect {
    switch ($script:_freq) {
        'Daily'  { Get-A9vLunStatisticsReports -VersusTime -Frequency_Daily  }
        'Hourly' { Get-A9vLunStatisticsReports -VersusTime -Frequency_Hourly }
        default  { Get-A9vLunStatisticsReports -VersusTime -Frequency_Hires  }
    }
} 'VLUN stats VersusTime   (API)'

# Per-VV space history (all VVs, daily for space trend)
$apiVvSpace = Collect {
    Get-A9VvSpaceReports -VersusTime -Frequency_Daily
} 'VV space VersusTime     (API)'

# Per-VV space top 10 by used (daily)
$apiVvSpaceTop = Collect {
    Get-A9VvSpaceReports -VersusTime -Frequency_Daily -Summary max -Compareby top -NoOfRecords 10
} 'VV space top10          (API)'

# CPG space history
$apiCpgSpace = Collect {
    switch ($script:_freq) {
        'Daily'  { Get-A9CPGSpaceDataReports -VersusTime -Frequency_Daily  }
        'Hourly' { Get-A9CPGSpaceDataReports -VersusTime -Frequency_Hourly }
        default  { Get-A9CPGSpaceDataReports -VersusTime -Frequency_Hires  }
    }
} 'CPG space VersusTime    (API)'

# ── CLI System Reporter (SSH required) ────────────────────────────────────────
# Properties confirmed: Date,Time,TimeZone,Secs,IO/s_Rd,IO/s_Wr,IO/s_Tot,
#   KBytes/s_Rd,KBytes/s_Wr,KBytes/s_Tot,Svct/ms_Rd,Svct/ms_Wr,Svct/ms_Tot,
#   IOSz/KBytes_Rd,IOSz/KBytes_Wr,IOSz/KBytes_Tot,QLen,AvgBusy%
$srPort = Collect {
    switch ($script:_freq) {
        'Daily'  { Get-A9SystemReporterStatPort -btsecs $script:_bt -Daily  -portType 'host' }
        'Hourly' { Get-A9SystemReporterStatPort -btsecs $script:_bt -Hourly -portType 'host' }
        default  { Get-A9SystemReporterStatPort -btsecs $script:_bt -Hires  -portType 'host' }
    }
} 'SR Port stats           (CLI)'

$srCPU = Collect {
    switch ($script:_freq) {
        'Daily'  { Get-A9SystemReporterStatCPU -btsecs $script:_bt -Daily  }
        'Hourly' { Get-A9SystemReporterStatCPU -btsecs $script:_bt -Hourly }
        default  { Get-A9SystemReporterStatCPU -btsecs $script:_bt -Hires  }
    }
} 'SR CPU stats            (CLI)'

$srLink = Collect {
    switch ($script:_freq) {
        'Daily'  { Get-A9SystemReporterStatlink -btsecs $script:_bt -Daily  }
        'Hourly' { Get-A9SystemReporterStatlink -btsecs $script:_bt -Hourly }
        default  { Get-A9SystemReporterStatlink -btsecs $script:_bt -Hires  }
    }
} 'SR Link stats           (CLI)'

# Disk info (API – confirmed: Id, CagePos, Type, State, Detailed_State, SedState)
$diskInfo = Collect { Get-A9Disk -State } 'Disk state              (API)'

$cpgStatApi  = Collect { Get-A9CPGStatisticalDataReports } 'CPG stats              (API)'

if (-not $script:_collectOk) {
    Write-Error "No data could be collected from $StorageIP ($($script:_collectTotal) queries all failed or were empty). Report not generated - see [--] lines above."
    exit 2
}
Write-Host "  Collected $($script:_collectOk)/$($script:_collectTotal) datasets" -ForegroundColor Cyan

#endregion

#region ── File paths ────────────────────────────────────────────────────────────

$stamp     = Get-Date -Format 'yyyyMMdd_HHmmss'
$htmlFile  = Join-Path $ReportPath "HPE_Storage_Report_${stamp}.html"
$csvPrefix = Join-Path $ReportPath "HPE_Storage_Report_${stamp}"

#endregion

#region ── CSV Export ────────────────────────────────────────────────────────────

if ($OutputFormat -in 'CSV','Both') {
    Write-Section 'Exporting CSV'
    $map = [ordered]@{
        System        = $sysInfo;    Nodes       = $nodeList;   Cages     = $cageList
        Ports         = $portList;   FCPorts     = $fcPorts;    Disks     = $diskList
        Health        = $healthInfo; Alerts      = $alertList;  Inventory = $inventory
        Capacity      = $capInfo;    CPGs        = $cpgList;    Space     = $spaceInfo
        Volumes       = $vvList;     VVSets      = $vvSetList;  VVSpace   = $vvSpaceRpt
        Hosts         = $hostList;   HostSets    = $hostSets;   VLUNs     = $vlunList
        SR_Port       = $srPort;       SR_CPU      = $srCPU;       SR_Link     = $srLink
        Port_VsTime   = $apiPortStat; VLUN_VsTime = $apiVlunStat; VV_Space    = $apiVvSpace
        CPG_Space     = $apiCpgSpace; DiskState   = $diskInfo;    CPG_Stats   = $cpgStatApi
    }
    foreach ($k in $map.Keys) {
        if ($map[$k]) {
            $map[$k] | Export-Csv "${csvPrefix}_${k}.csv" -NoTypeInformation -Force
            Write-Host "    ${k}.csv" -ForegroundColor Green
        }
    }
}

#endregion

#region ── HTML ──────────────────────────────────────────────────────────────────


#region ── HTML helper functions (script scope) ────────────────────────────────

# Flatten Port/VLUN stat objects (nested IO, KBytes, serviceTimeMS sub-objects)
function Flatten-StatRows ($data) {
    if (-not $data) { return @() }
    $out = [System.Collections.Generic.List[object]]::new()
    foreach ($r in @($data)) {
        $io  = $r.IO;            $kb  = $r.KBytes
        $svc = $r.serviceTimeMS; $isz = $r.IOSizeKB
        $row = '' | Select-Object Time,Read_IOPS,Write_IOPS,Total_IOPS,Rd_KBs,Wr_KBs,Tot_KBs,Svc_Rd_ms,Svc_Wr_ms,Svc_Tot_ms,QLen,BusyPct
        $row.Time       = try { [string]$r.sampleTime } catch { '-' }
        $row.Read_IOPS  = try { [double]$io.read      } catch { 0 }
        $row.Write_IOPS = try { [double]$io.write     } catch { 0 }
        $row.Total_IOPS = try { [double]$io.total     } catch { 0 }
        $row.Rd_KBs     = try { [math]::Round([double]$kb.read,1)  } catch { 0 }
        $row.Wr_KBs     = try { [math]::Round([double]$kb.write,1) } catch { 0 }
        $row.Tot_KBs    = try { [math]::Round([double]$kb.total,1) } catch { 0 }
        $row.Svc_Rd_ms  = try { [double]$svc.read    } catch { 0 }
        $row.Svc_Wr_ms  = try { [double]$svc.write   } catch { 0 }
        $row.Svc_Tot_ms = try { [double]$svc.total   } catch { 0 }
        $row.QLen       = try { [double]$r.queueLength } catch { 0 }
        $row.BusyPct    = try { [double]$r.busyPct     } catch { 0 }
        $out.Add($row)
    }
    return $out
}

# Flatten VV space objects (nested userSpace, snapSpace, adminSpace, totalSpace sub-objects)
function Flatten-VvSpaceRows ($data) {
    if (-not $data) { return @() }
    $out = [System.Collections.Generic.List[object]]::new()
    foreach ($r in @($data)) {
        $us = $r.userSpace; $ss = $r.snapSpace; $as = $r.adminSpace
        $ts = $r.totalSpace; $ce = $r.capacityEfficiency
        $row = '' | Select-Object Time,Usr_Used_GiB,Usr_Free_GiB,Snp_Used_GiB,Adm_Used_GiB,Total_Used_GiB,VSize_GiB,Compaction
        $row.Time           = try { [string]$r.sampleTime } catch { '-' }
        $row.Usr_Used_GiB   = try { [math]::Round([double]$us.usedMiB/1024,1)        } catch { 0 }
        $row.Usr_Free_GiB   = try { [math]::Round([double]$us.freeMiB/1024,1)        } catch { 0 }
        $row.Snp_Used_GiB   = try { [math]::Round([double]$ss.usedMiB/1024,1)        } catch { 0 }
        $row.Adm_Used_GiB   = try { [math]::Round([double]$as.usedMiB/1024,1)        } catch { 0 }
        $row.Total_Used_GiB = try { [math]::Round([double]$ts.usedMiB/1024,1)        } catch { 0 }
        $row.VSize_GiB      = try { [math]::Round([double]$ts.virtualSizeMiB/1024,1) } catch { 0 }
        $row.Compaction     = try { [double]$ce.compaction } catch { 0 }
        $out.Add($row)
    }
    return $out
}

# Flatten CPG space objects (nested usedSpace, freeSpace, totalSpace sub-objects)
function Flatten-CpgSpaceRows ($data) {
    if (-not $data) { return @() }
    $out = [System.Collections.Generic.List[object]]::new()
    foreach ($r in @($data)) {
        $us = $r.usedSpace; $fr = $r.freeSpace
        $ts = $r.totalSpace; $ce = $r.capacityEfficiency
        $row = '' | Select-Object Time,Used_Usr_GiB,Used_Snp_GiB,Used_Adm_GiB,Used_Tot_GiB,Free_Tot_GiB,Total_GiB,Compaction
        $row.Time         = try { [string]$r.sampleTime } catch { '-' }
        $row.Used_Usr_GiB = try { [math]::Round([double]$us.userMiB/1024,1)  } catch { 0 }
        $row.Used_Snp_GiB = try { [math]::Round([double]$us.snapMiB/1024,1)  } catch { 0 }
        $row.Used_Adm_GiB = try { [math]::Round([double]$us.adminMiB/1024,1) } catch { 0 }
        $row.Used_Tot_GiB = try { [math]::Round([double]$us.totalMiB/1024,1) } catch { 0 }
        $row.Free_Tot_GiB = try { [math]::Round([double]$fr.totalMiB/1024,1) } catch { 0 }
        $row.Total_GiB    = try { [math]::Round([double]$ts.totalMiB/1024,1) } catch { 0 }
        $row.Compaction   = try { [double]$ce.compaction } catch { 0 }
        $out.Add($row)
    }
    return $out
}

# Generic object-to-HTML-table-body (auto-discovers properties)
function Obj-ToRows ($data, [int]$max = 50) {
    if (-not $data -or @($data).Count -eq 0) {
        return '<tr><td colspan="15"><em>No data</em></td></tr>'
    }
    $arr   = @($data) | Select-Object -First $max
    $props = $arr[0].PSObject.Properties.Name
    $hdr   = ($props | ForEach-Object { "<th>$_</th>" }) -join ''
    $rows  = foreach ($r in $arr) {
        $cells = foreach ($p in $props) { "<td>$(try{$r.$p}catch{'-'})</td>" }
        "<tr>$($cells -join '')</tr>"
    }
    "<thead><tr>$hdr</tr></thead><tbody>$($rows -join '')</tbody>"
}

# Produce a JSON array string from a flat property of an object array
function To-Json-Array ($arr, [string]$prop) {
    if (-not $arr) { return '[]' }
    $vals = foreach ($item in @($arr)) {
        try { $v = $item.$prop; if ($null -eq $v) { 'null' } else { "$v" } } catch { 'null' }
    }
    '[' + ($vals -join ',') + ']'
}

# Produce a JSON label array from a flat property (defaults to Time)
function To-Json-Labels ($arr, [string]$prop = 'Time') {
    if (-not $arr) { return '[]' }
    $vals = foreach ($item in @($arr)) {
        try { '"' + [string]($item.$prop) + '"' } catch { '""' }
    }
    '[' + ($vals -join ',') + ']'
}

#endregion


if ($OutputFormat -in 'HTML','Both') {

    Write-Section 'Building HTML report'

    #── Summary numbers ──────────────────────────────────────────────────────────
    # Get-A9System returns a PSCustomObject; use direct property access for safety
    function sprop ([object]$obj, [string]$prop) {
        try {
            $v = $obj.$prop
            if ($null -eq $v) { return '-' }
            return [string]$v
        } catch { return '-' }
    }
    function spropN ([object]$obj, [string]$prop) {
        try {
            $v = $obj.$prop
            if ($null -eq $v) { return 0.0 }
            return [double]$v
        } catch { return 0.0 }
    }

    $arrayName    = sprop  $sysInfo 'Name'
    $arrayModel   = sprop  $sysInfo 'Model'
    $arrayFW      = sprop  $sysInfo 'SystemVersion'
    $arraySerial  = sprop  $sysInfo 'SerialNumber'
    $arrayIP      = sprop  $sysInfo 'IPAddress'

    $totalMiB = spropN $sysInfo 'TotalCapacityMiB'
    $freeMiB  = spropN $sysInfo 'FreeCapacityMiB'
    $allocMiB = spropN $sysInfo 'AllocatedCapacityMiB'
    # Fallback to capInfo if sysInfo fields are zero
    if ($totalMiB -eq 0 -and $capInfo) {
        $totalMiB = spropN $capInfo 'totalCapacityMiB'
        $allocMiB = spropN $capInfo 'allocatedCapacityMiB'
        $freeMiB  = spropN $capInfo 'freeCapacityMiB'
    }
    $totalTiB = ConvertTo-TiB $totalMiB
    $allocTiB = ConvertTo-TiB $allocMiB
    $freeTiB  = ConvertTo-TiB $freeMiB
    $usedPct  = Get-Pct $allocMiB $totalMiB
    $usageBar = Get-UsageBar $usedPct

    $nVols   = if ($vvList)   { @($vvList).Count   } else { 0 }
    $nHosts  = if ($hostList) { @($hostList).Count  } else { 0 }
    $nCPGs   = if ($cpgList)  { @($cpgList).Count   } else { 0 }
    $nVluns  = if ($vlunList) { @($vlunList).Count  } else { 0 }
    $nHsets  = if ($hostSets) { @($hostSets).Count  } else { 0 }
    $nVvsets = if ($vvSetList){ @($vvSetList).Count } else { 0 }
    $nAlerts = if ($alertList){ @($alertList).Count } else { 0 }
    $nDisks  = if ($diskInfo) { @($diskInfo).Count } elseif ($diskList) { @($diskList).Count } else { 0 }

    #── Section 1 – Hardware rows ────────────────────────────────────────────────

    # Dump all properties of CLI objects dynamically (field names vary by firmware)
    function Dump-ObjRow ($obj) {
        try {
            if ($obj -is [string]) { return "<tr><td colspan='8'>$obj</td></tr>" }
            $cells = $obj.PSObject.Properties | ForEach-Object {
                "<td><b style='font-size:.7em;color:#888;'>$($_.Name)</b><br>$($_.Value)</td>"
            }
            return "<tr>$($cells -join '')</tr>"
        } catch { return "<tr><td colspan='8'><em>$obj</em></td></tr>" }
    }

    $nodeRows = if ($nodeList) {
        @($nodeList) | ForEach-Object { try { Dump-ObjRow $_ } catch { "<tr><td colspan='8'><em>$_</em></td></tr>" } }
    } else { @('<tr><td colspan="7"><em>No data</em></td></tr>') }

    $cageRows = if ($cageList) {
        @($cageList) | ForEach-Object { try { Dump-ObjRow $_ } catch { "<tr><td colspan='8'><em>$_</em></td></tr>" } }
    } else { @('<tr><td colspan="6"><em>No data</em></td></tr>') }

    $portRows = if ($portList) {
        @($portList) | ForEach-Object {
            $r      = $_
            $posStr = try {
                $pos = $r.portPos
                if ($null -eq $pos) { '-' }
                else { '{0}:{1}:{2}' -f $pos.node, $pos.slot, $pos.cardPort }
            } catch { '-' }
            $type  = try { [string]$r.type       } catch { '-' }
            $proto = try { [string]$r.protocol    } catch { '-' }
            $lnk   = try { [string]$r.linkState   } catch { '-' }
            $mode  = try { [string]$r.mode        } catch { '-' }
            $wwn   = try { [string]$r.portWWN     } catch { '-' }
            "<tr><td>$posStr</td><td>$type</td><td>$proto</td><td>$lnk</td><td>$mode</td><td style='font-size:.74em;'>$wwn</td></tr>"
        }
    } else { @('<tr><td colspan="6"><em>No data</em></td></tr>') }

    $diskRows = if ($diskList) {
        @($diskList) | ForEach-Object {
            $r   = $_
            $did = try { [string]$r.diskId        } catch { '-' }
            $dtp = try { [string]$r.diskType       } catch { '-' }
            $dst = try { [string]$r.state          } catch { '-' }
            $tot = try { ConvertTo-GiB ([double]$r.totalSpaceMiB) } catch { '-' }
            $usd = try { ConvertTo-GiB ([double]$r.usedSpaceMiB)  } catch { '-' }
            $fp  = try { [string]$r.freePct        } catch { '-' }
            $rpm = try { [string]$r.RPM            } catch { '-' }
            "<tr><td>$did</td><td>$dtp</td><td>$dst</td><td>$tot GiB</td><td>$usd GiB</td><td>$fp%</td><td>$rpm</td></tr>"
        }
    } else { @('<tr><td colspan="7"><em>No data</em></td></tr>') }

    $alertRows = if ($alertList) {
        @($alertList) | ForEach-Object { try { Dump-ObjRow $_ } catch { "<tr><td colspan='8'><em>$_</em></td></tr>" } }
    } else { @('<tr><td colspan="6"><em>No alerts</em></td></tr>') }

    #── Section 2 – Capacity rows ────────────────────────────────────────────────

    $cpgRows = if ($cpgList) {
        @($cpgList) | ForEach-Object {
            $r    = $_
            $usrU = try { $r.UsrUsage } catch { $null }
            $tot  = try { [double]$usrU.totalMiB } catch { 0 }
            $used = try { [double]$usrU.usedMiB  } catch { 0 }
            $free = $tot - $used
            $pct  = Get-Pct $used $tot
            $bar  = Get-UsageBar $pct
            $nm   = try { [string]$r.name       } catch { '-' }
            $raid = try { [string]$r.RAIDType    } catch { '-' }
            $dtp  = try { [string]$r.diskType    } catch { '-' }
            $tT   = ConvertTo-TiB $tot;  $uT = ConvertTo-TiB $used;  $fT = ConvertTo-TiB $free
            $tp   = try { [string]$r.numTPVVs   } catch { '-' }
            $fp   = try { [string]$r.numFPVVs   } catch { '-' }
            $td   = try { [string]$r.numTDVVs   } catch { '-' }
            "<tr><td>$nm</td><td>$raid</td><td>$dtp</td><td>$tT</td><td>$uT</td><td>$fT</td><td>$bar</td><td>$tp</td><td>$fp</td><td>$td</td></tr>"
        }
    } else { @('<tr><td colspan="10"><em>No data</em></td></tr>') }

    #── Section 3 – Volume rows ──────────────────────────────────────────────────

    $volRows = if ($vvList) {
        @($vvList) | ForEach-Object {
            $r    = $_
            $sz   = try { [double]$r.sizeMiB     } catch { 0 }
            $usrU = try { $r.userSpace            } catch { $null }
            $used = try { [double]$usrU.usedMiB   } catch { 0 }
            $nm   = try { [string]$r.name         } catch { '-' }
            $szG  = ConvertTo-GiB $sz;  $usdG = ConvertTo-GiB $used
            $pct  = Get-Pct $used $sz
            $ucpg = try { [string]$r.userCPG          } catch { '-' }
            $scpg = try { [string]$r.snapCPG           } catch { '-' }
            $prov = try { [string]$r.provisioningType  } catch { '-' }
            $ct   = try { [string]$r.copyType          } catch { '-' }
            $wwn  = try { [string]$r.wwn               } catch { '-' }
            $st   = try { [string]$r.state             } catch { '-' }
            "<tr><td>$nm</td><td>$szG</td><td>$usdG</td><td>$pct%</td><td>$ucpg</td><td>$scpg</td><td>$prov</td><td>$ct</td><td style='font-size:.74em;'>$wwn</td><td>$st</td></tr>"
        }
    } else { @('<tr><td colspan="10"><em>No data</em></td></tr>') }

    $vvSetRows = if ($vvSetList) {
        @($vvSetList) | ForEach-Object {
            $r    = $_
            $nm   = try { [string]$r.name    } catch { '-' }
            $cm   = try { [string]$r.comment } catch { '-' }
            $m    = try { $r.setmembers      } catch { $null }
            $mStr = if ($m -is [array]) { $m -join ', ' } elseif ($null -ne $m) { [string]$m } else { '-' }
            "<tr><td>$nm</td><td>$cm</td><td>$mStr</td></tr>"
        }
    } else { @('<tr><td colspan="3"><em>No data</em></td></tr>') }

    #── Section 4 – Host rows ────────────────────────────────────────────────────

    $hostRows = if ($hostList) {
        @($hostList) | ForEach-Object {
            $r     = $_
            $fc    = try { $r.FCPaths    } catch { $null }
            $iscsi = try { $r.iSCSIPaths } catch { $null }
            $wwns  = try { (@($fc)    | ForEach-Object { [string]$_.wwn  }) -join '<br>' } catch { '-' }
            $iqns  = try { (@($iscsi) | ForEach-Object { [string]$_.name }) -join '<br>' } catch { '-' }
            $nm  = try { [string]$r.name    } catch { '-' }
            $id  = try { [string]$r.id      } catch { '-' }
            $per = try { [string]$r.persona } catch { '-' }
            $os  = try { [string]$r.os      } catch { '-' }
            $dm  = try { [string]$r.domain  } catch { '-' }
            "<tr><td>$nm</td><td>$id</td><td>$per</td><td>$os</td><td>$dm</td><td style='font-size:.74em;'>$wwns</td><td style='font-size:.74em;'>$iqns</td></tr>"
        }
    } else { @('<tr><td colspan="7"><em>No data</em></td></tr>') }

    $hsetRows = if ($hostSets) {
        @($hostSets) | ForEach-Object {
            $r    = $_
            $nm   = try { [string]$r.name    } catch { '-' }
            $cm   = try { [string]$r.comment } catch { '-' }
            $m    = try { $r.setmembers      } catch { $null }
            $mStr = if ($m -is [array]) { $m -join ', ' } elseif ($null -ne $m) { [string]$m } else { '-' }
            "<tr><td>$nm</td><td>$cm</td><td>$mStr</td></tr>"
        }
    } else { @('<tr><td colspan="3"><em>No data</em></td></tr>') }

    $vlunRows = if ($vlunList) {
        @($vlunList) | ForEach-Object {
            $r      = $_
            $posStr = try {
                $pos = $r.portPos
                if ($null -eq $pos) { '-' }
                else { '{0}:{1}:{2}' -f $pos.node, $pos.slot, $pos.cardPort }
            } catch { '-' }
            $vn = try { [string]$r.volumeName } catch { '-' }
            $hn = try { [string]$r.hostname   } catch { '-' }
            $ln = try { [string]$r.lun        } catch { '-' }
            $tp = try { [string]$r.type       } catch { '-' }
            "<tr><td>$vn</td><td>$hn</td><td>$ln</td><td>$posStr</td><td>$tp</td></tr>"
        }
    } else { @('<tr><td colspan="5"><em>No data</em></td></tr>') }



    # Port chart data
    # Build flattened datasets from nested API objects
    $portFlat  = Flatten-StatRows    $apiPortStat
    $vlunFlat  = Flatten-StatRows    $apiVlunStat
    $vvSpFlat  = Flatten-VvSpaceRows $apiVvSpace
    $cpgSpFlat = Flatten-CpgSpaceRows $apiCpgSpace

    # Pre-build all HTML table bodies BEFORE the heredoc (backtick escaping doesn't work inside @" "@)
    function Flat-ToTbody ($data, [string[]]$props) {
        if (-not $data -or @($data).Count -eq 0) { return '<tr><td colspan="15"><em>No data</em></td></tr>' }
        $rows = foreach ($r in @($data)) {
            $cells = foreach ($p in $props) { "<td>$(try{$r.$p}catch{'-'})</td>" }
            "<tr>$($cells -join '')</tr>"
        }
        $rows -join ''
    }

    $tbPortFlat  = Flat-ToTbody $portFlat  @('Time','Read_IOPS','Write_IOPS','Total_IOPS','Rd_KBs','Wr_KBs','Tot_KBs','Svc_Rd_ms','Svc_Wr_ms','QLen','BusyPct')
    $tbVlunFlat  = Flat-ToTbody $vlunFlat  @('Time','Read_IOPS','Write_IOPS','Total_IOPS','Rd_KBs','Wr_KBs','Svc_Rd_ms','Svc_Wr_ms','QLen','BusyPct')
    $tbVvSpFlat  = Flat-ToTbody $vvSpFlat  @('Time','Usr_Used_GiB','Usr_Free_GiB','Snp_Used_GiB','Adm_Used_GiB','Total_Used_GiB','VSize_GiB','Compaction')
    $tbCpgSpFlat = Flat-ToTbody $cpgSpFlat @('Time','Used_Usr_GiB','Used_Snp_GiB','Used_Adm_GiB','Used_Tot_GiB','Free_Tot_GiB','Total_GiB','Compaction')


    $chartPortLabels   = To-Json-Labels $portFlat 'Time'
    $chartPortRdIOPS   = To-Json-Array  $portFlat 'Read_IOPS'
    $chartPortWrIOPS   = To-Json-Array  $portFlat 'Write_IOPS'
    $chartPortRdKBs    = To-Json-Array  $portFlat 'Rd_KBs'
    $chartPortWrKBs    = To-Json-Array  $portFlat 'Wr_KBs'
    $chartPortLatRd    = To-Json-Array  $portFlat 'Svc_Rd_ms'
    $chartPortLatWr    = To-Json-Array  $portFlat 'Svc_Wr_ms'
    $chartPortBusy     = To-Json-Array  $portFlat 'BusyPct'

    # VLUN chart data
    $chartVlunLabels   = To-Json-Labels $vlunFlat 'Time'
    $chartVlunRdIOPS   = To-Json-Array  $vlunFlat 'Read_IOPS'
    $chartVlunWrIOPS   = To-Json-Array  $vlunFlat 'Write_IOPS'
    $chartVlunLatRd    = To-Json-Array  $vlunFlat 'Svc_Rd_ms'
    $chartVlunLatWr    = To-Json-Array  $vlunFlat 'Svc_Wr_ms'

    # VV Space chart data
    $chartVvLabels     = To-Json-Labels $vvSpFlat 'Time'
    $chartVvUsed       = To-Json-Array  $vvSpFlat 'Total_Used_GiB'
    $chartVvFree       = To-Json-Array  $vvSpFlat 'Usr_Free_GiB'

    # CPG Space chart data
    $chartCpgLabels    = To-Json-Labels $cpgSpFlat 'Time'
    $chartCpgUsed      = To-Json-Array  $cpgSpFlat 'Used_Tot_GiB'
    $chartCpgFree      = To-Json-Array  $cpgSpFlat 'Free_Tot_GiB'

    # Disk health rows
    $diskRows2 = if ($diskInfo) {
        @($diskInfo) | ForEach-Object {
            $r = $_
            $id  = try{[string]$r.Id}catch{'-'}
            $cp  = try{[string]$r.CagePos}catch{'-'}
            $tp  = try{[string]$r.Type}catch{'-'}
            $st  = try{[string]$r.State}catch{'-'}
            $dst = try{[string]$r.Detailed_State}catch{'-'}
            $sed = try{[string]$r.SedState}catch{'-'}
            $cls = if($st -eq 'normal'){''}else{" style='background:#ffe8e8;'"}
            "<tr$cls><td>$id</td><td>$cp</td><td>$tp</td><td>$st</td><td>$dst</td><td>$sed</td></tr>"
        }
    } else { @('<tr><td colspan="6"><em>No data</em></td></tr>') }

    # Pre-convert disk rows to string for heredoc use
    $tbDiskHealth = (To-HtmlTable $diskRows2)


    #── Assemble HTML ────────────────────────────────────────────────────────────
    # Build SR CLI table bodies before the heredoc
    $srPortRows = if ($srPort) {
        $arr   = @($srPort) | Select-Object -First 288
        $props = @('Date','Time','IO/s_Rd','IO/s_Wr','IO/s_Tot','KBytes/s_Rd','KBytes/s_Wr','KBytes/s_Tot','Svct/ms_Rd','Svct/ms_Wr','Svct/ms_Tot','QLen','AvgBusy%')
        $hdr   = ($props | ForEach-Object { "<th>$_</th>" }) -join ''
        $drows = foreach ($r in $arr) {
            $cells = foreach ($p in $props) {
                $v = try { [string]($r.PSObject.Properties[$p].Value) } catch { '-' }
                "<td>$v</td>"
            }
            "<tr>$($cells -join '')</tr>"
        }
        "<thead><tr>$hdr</tr></thead><tbody>$($drows -join '')</tbody>"
    } else { '<thead><tr><th>Status</th></tr></thead><tbody><tr><td><em>No data – requires SSH/CLI</em></td></tr></tbody>' }

    $srCPURows = if ($srCPU) {
        $arr   = @($srCPU) | Select-Object -First 50
        $props = $arr[0].PSObject.Properties.Name | Select-Object -First 12
        $hdr   = ($props | ForEach-Object { "<th>$_</th>" }) -join ''
        $drows = foreach ($r in $arr) {
            $cells = foreach ($p in $props) {
                $v = try { [string]($r.PSObject.Properties[$p].Value) } catch { '-' }
                "<td>$v</td>"
            }
            "<tr>$($cells -join '')</tr>"
        }
        "<thead><tr>$hdr</tr></thead><tbody>$($drows -join '')</tbody>"
    } else { '<thead><tr><th>Status</th></tr></thead><tbody><tr><td><em>No data – requires SSH/CLI</em></td></tr></tbody>' }

    # Pre-build ALL table bodies as strings before the heredoc
    # (backtick-escaped vars inside $() in @" "@ pass the literal string, not the value)
    $tbNodeRows  = To-HtmlTable $nodeRows
    $tbCageRows  = To-HtmlTable $cageRows
    $tbDiskCap   = To-HtmlTable $diskRows
    $tbPortRows  = To-HtmlTable $portRows
    $tbAlertRows = To-HtmlTable $alertRows
    $tbCpgRows   = To-HtmlTable $cpgRows
    $tbVolRows   = To-HtmlTable $volRows
    $tbVvSetRows = To-HtmlTable $vvSetRows
    $tbHostRows  = To-HtmlTable $hostRows
    $tbHsetRows  = To-HtmlTable $hsetRows
    $tbVlunRows  = To-HtmlTable $vlunRows

    $reportDate = Get-Date -Format 'dddd, MMMM dd yyyy  HH:mm:ss'
    $patchList  = sprop $sysInfo 'Patches'

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>HPE Storage Report – $arrayName</title>
<style>
  :root { --g:#01A982;--dark:#1A1A1A;--mid:#2D2D2D;--bd:#ddd;--acc:#096B45;--bg:#EBEBEB; }
  *{box-sizing:border-box;margin:0;padding:0}
  body{font-family:'Segoe UI',Arial,sans-serif;background:var(--bg);color:var(--dark)}
  header{background:var(--dark);color:#fff;padding:20px 32px;display:flex;align-items:center;gap:18px}
  .logo{font-size:2rem;font-weight:800;color:var(--g);letter-spacing:2px;flex-shrink:0}
  .meta h1{font-size:1.15rem;font-weight:700}.meta p{font-size:.78rem;opacity:.65;margin-top:2px}
  .sumbar{background:var(--g);color:#fff;padding:9px 32px;display:flex;gap:28px;flex-wrap:wrap}
  .sumbar span{font-size:.82rem}.sumbar span strong{display:block;font-size:1.1rem;font-weight:700}
  nav{background:var(--mid);padding:0 32px;display:flex;flex-wrap:wrap}
  nav a{color:#bbb;text-decoration:none;padding:8px 13px;font-size:.8rem;display:inline-block}
  nav a:hover{background:var(--g);color:#fff}
  main{padding:24px 32px;max-width:1700px}
  section{margin-bottom:32px}
  h2{font-size:.95rem;font-weight:700;color:var(--acc);border-left:4px solid var(--g);padding-left:9px;margin-bottom:12px}
  h3{font-size:.82rem;font-weight:600;color:#555;margin:16px 0 6px}
  table{width:100%;border-collapse:collapse;font-size:.78rem;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.1);margin-bottom:5px}
  th{background:var(--dark);color:#fff;padding:6px 8px;text-align:left;white-space:nowrap;cursor:pointer;position:relative;padding-right:18px}
  th::after{content:' ⇅';font-size:.6rem;opacity:.3;position:absolute;right:3px;top:50%;transform:translateY(-50%)}
  th.asc::after{content:' ↑';opacity:1}
  th.desc::after{content:' ↓';opacity:1}
  th:hover{background:#444}
  td{padding:5px 8px;border-bottom:1px solid var(--bd);vertical-align:top}
  tr:nth-child(even) td{background:#f7f7f7}
  tr:hover td{background:#e6f5ef}
  .kpis{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:18px}
  .kpi{background:#fff;border-radius:5px;padding:14px 18px;min-width:130px;box-shadow:0 1px 3px rgba(0,0,0,.1);border-top:3px solid var(--g)}
  .kpi .l{font-size:.68rem;color:#999;text-transform:uppercase;letter-spacing:.4px}
  .kpi .v{font-size:1.4rem;font-weight:700;margin-top:2px}
  .kpi .v.s{font-size:.88rem}.kpi .u{font-size:.68rem;color:#bbb;margin-top:1px}
  .note{font-size:.74rem;color:#999;margin-bottom:6px;font-style:italic}
  .chart-grid{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-bottom:20px}
  .chart-box{background:#fff;border-radius:6px;padding:14px;box-shadow:0 1px 3px rgba(0,0,0,.1)}
  .chart-box h4{font-size:.8rem;color:#555;margin-bottom:8px;font-weight:600}
  canvas{max-height:220px}
  @media(max-width:900px){.chart-grid{grid-template-columns:1fr}}
  footer{background:var(--dark);color:#555;text-align:center;padding:12px;font-size:.7rem;margin-top:24px}
</style>
</head>
<body>
<header>
  <div class="logo">HPE</div>
  <div class="meta">
    <h1>Storage Comprehensive Report — $arrayName</h1>
    <p>Model: $arrayModel | Firmware: $arrayFW | Serial: $arraySerial | $StorageIP</p>
    <p>Patches: $patchList | Generated: $reportDate</p>
  </div>
</header>
<div class="sumbar">
  <span><strong>$totalTiB TiB</strong>Raw Capacity</span>
  <span><strong>$allocTiB TiB</strong>Allocated</span>
  <span><strong>$freeTiB TiB</strong>Free</span>
  <span><strong>$usedPct%</strong>Used $usageBar</span>
  <span><strong>$nVols</strong>Volumes</span>
  <span><strong>$nHosts</strong>Hosts</span>
  <span><strong>$nCPGs</strong>CPGs</span>
  <span><strong>$nDisks</strong>Disks</span>
  <span><strong>$nVluns</strong>VLUNs</span>
  <span><strong>$nAlerts</strong>Alerts</span>
</div>
<nav>
  <a href="#hw">1. Hardware</a><a href="#cap">2. Capacity</a>
  <a href="#vol">3. Volumes</a><a href="#host">4. Hosts</a><a href="#perf">5. Performance</a>
</nav>
<main>

<!-- ══ 1. HARDWARE ══ -->
<section id="hw">
<h2>1 · System &amp; Hardware Overview</h2>
<div class="kpis">
  <div class="kpi"><div class="l">Array</div><div class="v s">$arrayName</div></div>
  <div class="kpi"><div class="l">Model</div><div class="v s">$arrayModel</div></div>
  <div class="kpi"><div class="l">Firmware</div><div class="v s">$arrayFW</div></div>
  <div class="kpi"><div class="l">Serial</div><div class="v s">$arraySerial</div></div>
  <div class="kpi"><div class="l">Disks</div><div class="v">$nDisks</div></div>
  <div class="kpi"><div class="l">Alerts</div><div class="v">$nAlerts</div></div>
</div>
<h3>Controller Nodes</h3>
<table style="font-size:.75rem;"><thead><tr><th colspan="8">Node Properties</th></tr></thead>
<tbody>$tbNodeRows</tbody></table>
<h3>Drive Cages</h3>
<table style="font-size:.75rem;"><thead><tr><th colspan="8">Cage Properties</th></tr></thead>
<tbody>$tbCageRows</tbody></table>
<h3>Physical Disks</h3>
<table><thead><tr><th>ID</th><th>Cage:Pos</th><th>Type</th><th>State</th><th>Detailed State</th><th>SED State</th></tr></thead>
<tbody>$tbDiskHealth</tbody></table>
<h3>Ports</h3>
<table><thead><tr><th>Position</th><th>Type</th><th>Protocol</th><th>Link State</th><th>Mode</th><th>WWN</th></tr></thead>
<tbody>$tbPortRows</tbody></table>
<h3>Active Alerts</h3>
<table style="font-size:.75rem;"><thead><tr><th colspan="8">Alert Properties</th></tr></thead>
<tbody>$tbAlertRows</tbody></table>
</section>

<!-- ══ 2. CAPACITY ══ -->
<section id="cap">
<h2>2 · Capacity Summary</h2>
<div class="kpis">
  <div class="kpi"><div class="l">Total Raw</div><div class="v">$totalTiB</div><div class="u">TiB</div></div>
  <div class="kpi"><div class="l">Allocated</div><div class="v">$allocTiB</div><div class="u">TiB</div></div>
  <div class="kpi"><div class="l">Free</div><div class="v">$freeTiB</div><div class="u">TiB</div></div>
  <div class="kpi"><div class="l">Utilization</div><div class="v">$usedPct%</div><div class="u">$usageBar</div></div>
  <div class="kpi"><div class="l">CPGs</div><div class="v">$nCPGs</div></div>
</div>
<h3>Common Provisioning Groups (CPGs)</h3>
<table><thead><tr><th>Name</th><th>RAID</th><th>Disk Type</th><th>Total (TiB)</th><th>Used (TiB)</th><th>Free (TiB)</th><th>Utilization</th><th>TPVV</th><th>FPVV</th><th>TDVV</th></tr></thead>
<tbody>$tbCpgRows</tbody></table>
</section>

<!-- ══ 3. VOLUMES ══ -->
<section id="vol">
<h2>3 · Volume &amp; VV-Set Report</h2>
<div class="kpis">
  <div class="kpi"><div class="l">Volumes</div><div class="v">$nVols</div></div>
  <div class="kpi"><div class="l">VV Sets</div><div class="v">$nVvsets</div></div>
</div>
<h3>Volumes</h3>
<table><thead><tr><th>Name</th><th>Size GiB</th><th>Used GiB</th><th>Fill%</th><th>User CPG</th><th>Snap CPG</th><th>Provisioning</th><th>Copy Type</th><th>WWN</th><th>State</th></tr></thead>
<tbody>$tbVolRows</tbody></table>
<h3>VV Sets</h3>
<table><thead><tr><th>Set Name</th><th>Comment</th><th>Members</th></tr></thead>
<tbody>$tbVvSetRows</tbody></table>
</section>

<!-- ══ 4. HOSTS ══ -->
<section id="host">
<h2>4 · Host &amp; Host-Set Report</h2>
<div class="kpis">
  <div class="kpi"><div class="l">Hosts</div><div class="v">$nHosts</div></div>
  <div class="kpi"><div class="l">Host Sets</div><div class="v">$nHsets</div></div>
  <div class="kpi"><div class="l">VLUNs</div><div class="v">$nVluns</div></div>
</div>
<h3>Hosts</h3>
<table><thead><tr><th>Name</th><th>ID</th><th>Persona</th><th>OS</th><th>Domain</th><th>FC WWNs</th><th>iSCSI IQNs</th></tr></thead>
<tbody>$tbHostRows</tbody></table>
<h3>Host Sets</h3>
<table><thead><tr><th>Set Name</th><th>Comment</th><th>Members</th></tr></thead>
<tbody>$tbHsetRows</tbody></table>
<h3>VLUN Mappings</h3>
<table><thead><tr><th>Volume</th><th>Host</th><th>LUN</th><th>Port</th><th>Type</th></tr></thead>
<tbody>$tbVlunRows</tbody></table>
</section>

<!-- ══ 5. PERFORMANCE ══ -->
<section id="perf">
<h2>5 · Performance Report <small style="font-weight:400;color:#999;">(API VersusTime + CLI SR · last $PerfSampleMinutes min · $($script:_freq) resolution)</small></h2>
<p class="note">Charts use API VersusTime data. CLI tables require Posh-SSH. Click any column header to sort · click section title to collapse.</p>

<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
/* ── Charts ── */
.chart-grid{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-bottom:16px}
.chart-box{background:#fff;border-radius:6px;padding:14px;box-shadow:0 1px 3px rgba(0,0,0,.1)}
.chart-box h4{font-size:.8rem;color:#555;margin-bottom:8px;font-weight:600}
canvas{max-height:220px}
@media(max-width:900px){.chart-grid{grid-template-columns:1fr}}

/* ── Collapsible panels ── */
.perf-panel{margin-bottom:20px;border:1px solid #ddd;border-radius:6px;overflow:hidden;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.08)}
.perf-panel-hdr{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;background:#2D2D2D;color:#fff;cursor:pointer;user-select:none}
.perf-panel-hdr:hover{background:#3a3a3a}
.perf-panel-hdr .ptitle{font-size:.85rem;font-weight:600}
.perf-panel-hdr .pbadge{font-size:.72rem;opacity:.65;margin-left:8px;font-weight:400}
.perf-panel-hdr .parrow{font-size:.9rem;transition:transform .25s}
.perf-panel-hdr.collapsed .parrow{transform:rotate(-90deg)}
.perf-panel-body{padding:14px}
.perf-panel-body.hidden{display:none}

/* ── Sortable tables ── */
.st th{cursor:pointer;white-space:nowrap;padding-right:20px;position:relative}
.st th::after{content:' ⇅';font-size:.65rem;opacity:.4;position:absolute;right:4px}
.st th.asc::after{content:' ↑';opacity:1}
.st th.desc::after{content:' ↓';opacity:1}
.st th:hover{background:#444}
</style>

<!-- ─── Port I/O ─────────────────────────────────────────────────────────── -->
<div class="perf-panel">
<div class="perf-panel-hdr" onclick="togglePanel(this)">
  <span><span class="ptitle">Port I/O Over Time</span><span class="pbadge">API VersusTime · Read / Write IOPS &amp; Throughput</span></span>
  <span class="parrow">▼</span>
</div>
<div class="perf-panel-body">
<div class="chart-grid">
  <div class="chart-box"><h4>Port IOPS</h4><canvas id="cPortIOPS"></canvas></div>
  <div class="chart-box"><h4>Throughput KB/s</h4><canvas id="cPortKBs"></canvas></div>
  <div class="chart-box"><h4>Latency ms</h4><canvas id="cPortLat"></canvas></div>
  <div class="chart-box"><h4>Busy %</h4><canvas id="cPortBusy"></canvas></div>
</div>
<table class="st" id="tPortFlat"><thead><tr>
  <th>Time</th><th>Rd IOPS</th><th>Wr IOPS</th><th>Tot IOPS</th>
  <th>Rd KB/s</th><th>Wr KB/s</th><th>Tot KB/s</th>
  <th>Rd ms</th><th>Wr ms</th><th>QLen</th><th>Busy%</th>
</tr></thead><tbody>$tbPortFlat</tbody></table>
</div></div>

<!-- ─── VLUN I/O ──────────────────────────────────────────────────────────── -->
<div class="perf-panel">
<div class="perf-panel-hdr" onclick="togglePanel(this)">
  <span><span class="ptitle">VLUN I/O Over Time</span><span class="pbadge">API VersusTime · top consumers</span></span>
  <span class="parrow">▼</span>
</div>
<div class="perf-panel-body">
<div class="chart-grid">
  <div class="chart-box"><h4>VLUN IOPS</h4><canvas id="cVlunIOPS"></canvas></div>
  <div class="chart-box"><h4>VLUN Latency ms</h4><canvas id="cVlunLat"></canvas></div>
</div>
<table class="st" id="tVlunFlat"><thead><tr>
  <th>Time</th><th>Rd IOPS</th><th>Wr IOPS</th><th>Tot IOPS</th>
  <th>Rd KB/s</th><th>Wr KB/s</th><th>Rd ms</th><th>Wr ms</th><th>QLen</th><th>Busy%</th>
</tr></thead><tbody>$tbVlunFlat</tbody></table>
</div></div>

<!-- ─── VV Space ──────────────────────────────────────────────────────────── -->
<div class="perf-panel">
<div class="perf-panel-hdr" onclick="togglePanel(this)">
  <span><span class="ptitle">VV Space Over Time</span><span class="pbadge">API · Daily</span></span>
  <span class="parrow">▼</span>
</div>
<div class="perf-panel-body">
<div class="chart-grid">
  <div class="chart-box"><h4>VV Used vs Free GiB</h4><canvas id="cVvSpace"></canvas></div>
</div>
<table class="st" id="tVvSpFlat"><thead><tr>
  <th>Time</th><th>Usr Used GiB</th><th>Usr Free GiB</th><th>Snp Used GiB</th>
  <th>Adm Used GiB</th><th>Total Used GiB</th><th>VSize GiB</th><th>Compaction</th>
</tr></thead><tbody>$tbVvSpFlat</tbody></table>
</div></div>

<!-- ─── CPG Space ─────────────────────────────────────────────────────────── -->
<div class="perf-panel">
<div class="perf-panel-hdr" onclick="togglePanel(this)">
  <span><span class="ptitle">CPG Space Over Time</span><span class="pbadge">API VersusTime</span></span>
  <span class="parrow">▼</span>
</div>
<div class="perf-panel-body">
<div class="chart-grid">
  <div class="chart-box"><h4>CPG Used vs Free GiB</h4><canvas id="cCpgSpace"></canvas></div>
</div>
<table class="st" id="tCpgSpFlat"><thead><tr>
  <th>Time</th><th>Usr Used GiB</th><th>Snp Used GiB</th><th>Adm Used GiB</th>
  <th>Total Used GiB</th><th>Free GiB</th><th>Total GiB</th><th>Compaction</th>
</tr></thead><tbody>$tbCpgSpFlat</tbody></table>
</div></div>

<!-- ─── SR Port ───────────────────────────────────────────────────────────── -->
<div class="perf-panel">
<div class="perf-panel-hdr" onclick="togglePanel(this)">
  <span><span class="ptitle">Port Statistics</span><span class="pbadge">CLI · System Reporter</span></span>
  <span class="parrow">▼</span>
</div>
<div class="perf-panel-body">
<table class="st" id="tSrPort">$srPortRows</table>
</div></div>

<!-- ─── SR CPU ────────────────────────────────────────────────────────────── -->
<div class="perf-panel">
<div class="perf-panel-hdr" onclick="togglePanel(this)">
  <span><span class="ptitle">CPU Utilisation</span><span class="pbadge">CLI · System Reporter</span></span>
  <span class="parrow">▼</span>
</div>
<div class="perf-panel-body">
<table class="st" id="tSrCPU">$srCPURows</table>
</div></div>

<script>
// ── Collapse / Expand ──────────────────────────────────────────────────────
function togglePanel(hdr) {
    hdr.classList.toggle('collapsed');
    const body = hdr.nextElementSibling;
    body.classList.toggle('hidden');
}

// ── Sortable tables ────────────────────────────────────────────────────────
(function () {
    function parseCell(td) {
        const v = td.textContent.trim();
        const n = parseFloat(v.replace(/[^0-9.\-]/g, ''));
        return isNaN(n) ? v.toLowerCase() : n;
    }

    function sortTable(th) {
        const table = th.closest('table');
        const tbody = table.querySelector('tbody');
        if (!tbody) return;
        const ths   = Array.from(th.parentElement.children);
        const col   = ths.indexOf(th);
        const asc   = !th.classList.contains('asc');

        // Reset all headers in this table
        ths.forEach(t => { t.classList.remove('asc','desc'); });
        th.classList.add(asc ? 'asc' : 'desc');

        const rows = Array.from(tbody.querySelectorAll('tr'));
        rows.sort((a, b) => {
            const av = parseCell(a.cells[col]);
            const bv = parseCell(b.cells[col]);
            if (av < bv) return asc ? -1 :  1;
            if (av > bv) return asc ?  1 : -1;
            return 0;
        });
        rows.forEach(r => tbody.appendChild(r));
    }

    // Attach click handlers to all .st table headers after DOM ready
    document.addEventListener('DOMContentLoaded', function () {
        // Make ALL tables with a thead sortable (not just .st class)
        document.querySelectorAll('table thead th').forEach(th => {
            // Skip single-column header spans (like "Node Properties")
            const row = th.parentElement;
            if (row && row.cells.length > 1) {
                th.style.cursor = 'pointer';
                th.title = 'Click to sort';
                th.addEventListener('click', () => sortTable(th));
            }
        });
    });
})();
</script>

<script>
const _o={responsive:true,maintainAspectRatio:true,plugins:{legend:{position:'top',labels:{boxWidth:12,font:{size:11}}}},scales:{x:{ticks:{maxTicksLimit:12,font:{size:10}}},y:{ticks:{font:{size:10}}}}};
function mkC(id,labels,datasets){const el=document.getElementById(id);if(!el)return;new Chart(el,{type:'line',data:{labels,datasets},options:_o});}
function ds(label,data,color,fill=false){return{label,data,borderColor:color,backgroundColor:fill?color+'33':'transparent',borderWidth:2,pointRadius:2,tension:0.3,fill};}
const G='#01A982',B='#1a6bcc',R='#e74c3c',O='#e67e22',P='#8e44ad';
mkC('cPortIOPS', $chartPortLabels,[ds('Read IOPS',$chartPortRdIOPS,G),ds('Write IOPS',$chartPortWrIOPS,B)]);
mkC('cPortKBs',  $chartPortLabels,[ds('Read KB/s',$chartPortRdKBs,G),ds('Write KB/s',$chartPortWrKBs,B)]);
mkC('cPortLat',  $chartPortLabels,[ds('Read ms',$chartPortLatRd,O),ds('Write ms',$chartPortLatWr,R)]);
mkC('cPortBusy', $chartPortLabels,[ds('Busy%',$chartPortBusy,P,true)]);
mkC('cVlunIOPS', $chartVlunLabels,[ds('Read IOPS',$chartVlunRdIOPS,G),ds('Write IOPS',$chartVlunWrIOPS,B)]);
mkC('cVlunLat',  $chartVlunLabels,[ds('Read ms',$chartVlunLatRd,O),ds('Write ms',$chartVlunLatWr,R)]);
mkC('cVvSpace',  $chartVvLabels,  [ds('Used GiB',$chartVvUsed,B,true),ds('Free GiB',$chartVvFree,G,true)]);
mkC('cCpgSpace', $chartCpgLabels, [ds('Used GiB',$chartCpgUsed,R,true),ds('Free GiB',$chartCpgFree,G,true)]);
</script>
</section>

</main>
<footer>HPE Storage Report · $reportDate · HPEStoragePowerShellToolkit v4.0</footer>
</body>
</html>
"@

    $html | Out-File -FilePath $htmlFile -Encoding UTF8
    Write-Host "  HTML: $htmlFile" -ForegroundColor Green
}

#endregion

#region ── Disconnect ────────────────────────────────────────────────────────────

try { Disconnect-HPESAN } catch { }
Write-Host "`n  Disconnected." -ForegroundColor DarkGray

#endregion

Write-Section 'Complete'
if ($OutputFormat -in 'HTML','Both') { Write-Host "  HTML  : $htmlFile"   -ForegroundColor Green }
if ($OutputFormat -in 'CSV','Both')  { Write-Host "  CSV   : $csvPrefix*" -ForegroundColor Green }
