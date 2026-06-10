# =============================================================================
# OrgPC Health & Performance Monitor
# Covers: M365 / Edge / NAV / Kaspersky / OneDrive workload scenario
# Generates: Live performance snapshot + Weekly crash/resource failure report
# Run As: Administrator
# Usage:
#   Full report     : .\OrgPC_HealthReport.ps1
#   Crash only      : .\OrgPC_HealthReport.ps1 -Mode CrashOnly
#   Performance only: .\OrgPC_HealthReport.ps1 -Mode PerfOnly
#   Silent/fleet    : .\OrgPC_HealthReport.ps1 -Silent
# =============================================================================

param(
    [ValidateSet("Full","CrashOnly","PerfOnly")]
    [string]$Mode = "Full",
    [switch]$Silent,
    [string]$OutputFolder = "C:\PerfLogs"
)

# ── Requires elevation ──────────────────────────────────────────────────────
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Warning "Please re-run this script as Administrator."
    exit 1
}

# ── Setup ───────────────────────────────────────────────────────────────────
$ErrorActionPreference = "SilentlyContinue"
$PCName   = $env:COMPUTERNAME
$User     = $env:USERNAME
$DateTime = Get-Date -Format "yyyy-MM-dd_HH-mm"
$ReportDate = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
$WeekAgo  = (Get-Date).AddDays(-7)

if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null }

$ReportFile = "$OutputFolder\${PCName}_HealthReport_${DateTime}.html"
$CSVFile    = "$OutputFolder\${PCName}_PerfSnapshot_${DateTime}.csv"

# ── Thresholds ───────────────────────────────────────────────────────────────
$T_CPU_Warn     = 70   # % CPU warning
$T_CPU_Crit     = 90   # % CPU critical
$T_RAM_Warn_GB  = 2    # Available RAM warning (GB)
$T_RAM_Crit_GB  = 1    # Available RAM critical (GB)
$T_DiskQ_Warn   = 1    # Disk queue length warning
$T_DiskQ_Crit   = 2    # Disk queue length critical
$T_PageFault    = 1000 # Page faults/sec warning

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1 — SYSTEM INFO
# ─────────────────────────────────────────────────────────────────────────────
function Get-SystemInfo {
    $os  = Get-CimInstance Win32_OperatingSystem
    $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
    $cs  = Get-CimInstance Win32_ComputerSystem
    $bios= Get-CimInstance Win32_BIOS

    $ramGB       = [math]::Round($cs.TotalPhysicalMemory / 1GB, 2)
    $availRamGB  = [math]::Round($os.FreePhysicalMemory / 1MB, 2)
    $usedRamGB   = [math]::Round($ramGB - $availRamGB, 2)
    $ramUsedPct  = [math]::Round(($usedRamGB / $ramGB) * 100, 1)
    $uptime      = (Get-Date) - $os.LastBootUpTime
    $uptimeStr   = "{0}d {1}h {2}m" -f $uptime.Days, $uptime.Hours, $uptime.Minutes

    # Disks
    $disks = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" | ForEach-Object {
        $freeGB  = [math]::Round($_.FreeSpace / 1GB, 2)
        $totalGB = [math]::Round($_.Size / 1GB, 2)
        $usedPct = if ($totalGB -gt 0) { [math]::Round((($totalGB - $freeGB) / $totalGB) * 100, 1) } else { 0 }
        [PSCustomObject]@{
            Drive   = $_.DeviceID
            TotalGB = $totalGB
            FreeGB  = $freeGB
            UsedPct = $usedPct
        }
    }

    return [PSCustomObject]@{
        PCName       = $PCName
        User         = $User
        OS           = $os.Caption
        OSBuild      = $os.BuildNumber
        CPU          = $cpu.Name
        CPUCores     = $cpu.NumberOfCores
        CPUThreads   = $cpu.NumberOfLogicalProcessors
        RAMTotal     = $ramGB
        RAMAvailGB   = $availRamGB
        RAMUsedGB    = $usedRamGB
        RAMUsedPct   = $ramUsedPct
        Uptime       = $uptimeStr
        LastBoot     = $os.LastBootUpTime
        Manufacturer = $cs.Manufacturer
        Model        = $cs.Model
        BIOSVersion  = $bios.SMBIOSBIOSVersion
        Disks        = $disks
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 2 — LIVE PERFORMANCE SNAPSHOT (30-second sample)
# ─────────────────────────────────────────────────────────────────────────────
function Get-PerfSnapshot {
    if (-not $Silent) { Write-Host "`n[*] Collecting performance data (30 seconds)..." -ForegroundColor Cyan }

    $counters = @(
        '\Processor(_Total)\% Processor Time',
        '\Memory\Available MBytes',
        '\Memory\Pages/sec',
        '\PhysicalDisk(_Total)\Current Disk Queue Length',
        '\PhysicalDisk(_Total)\Disk Read Bytes/sec',
        '\PhysicalDisk(_Total)\Disk Write Bytes/sec',
        '\System\Processor Queue Length',
        '\Network Interface(*)\Bytes Total/sec'
    )

    $samples = Get-Counter -Counter $counters -SampleInterval 3 -MaxSamples 10 -ErrorAction SilentlyContinue

    $cpuSamples   = @()
    $ramSamples   = @()
    $diskQSamples = @()
    $pageSamples  = @()
    $diskRSamples = @()
    $diskWSamples = @()

    foreach ($s in $samples.CounterSamples) {
        switch -Wildcard ($s.Path) {
            "*processor time*"       { $cpuSamples   += $s.CookedValue }
            "*available mbytes*"     { $ramSamples   += $s.CookedValue }
            "*disk queue*"           { $diskQSamples += $s.CookedValue }
            "*pages/sec*"            { $pageSamples  += $s.CookedValue }
            "*disk read bytes*"      { $diskRSamples += $s.CookedValue }
            "*disk write bytes*"     { $diskWSamples += $s.CookedValue }
        }
    }

    $avgCPU   = if ($cpuSamples)   { [math]::Round(($cpuSamples   | Measure-Object -Average).Average, 1) } else { 0 }
    $avgRAMMB = if ($ramSamples)   { [math]::Round(($ramSamples   | Measure-Object -Average).Average, 0) } else { 0 }
    $avgDiskQ = if ($diskQSamples) { [math]::Round(($diskQSamples | Measure-Object -Average).Average, 2) } else { 0 }
    $avgPage  = if ($pageSamples)  { [math]::Round(($pageSamples  | Measure-Object -Average).Average, 0) } else { 0 }
    $avgDiskR = if ($diskRSamples) { [math]::Round((($diskRSamples | Measure-Object -Average).Average) / 1MB, 2) } else { 0 }
    $avgDiskW = if ($diskWSamples) { [math]::Round((($diskWSamples | Measure-Object -Average).Average) / 1MB, 2) } else { 0 }
    $avgRAMGB = [math]::Round($avgRAMMB / 1024, 2)

    # Status flags
    $cpuStatus  = if ($avgCPU -ge $T_CPU_Crit)    { "CRITICAL" } elseif ($avgCPU -ge $T_CPU_Warn)   { "WARNING" } else { "OK" }
    $ramStatus  = if ($avgRAMGB -le $T_RAM_Crit_GB){ "CRITICAL" } elseif ($avgRAMGB -le $T_RAM_Warn_GB) { "WARNING" } else { "OK" }
    $diskStatus = if ($avgDiskQ -ge $T_DiskQ_Crit) { "CRITICAL" } elseif ($avgDiskQ -ge $T_DiskQ_Warn) { "WARNING" } else { "OK" }
    $pageStatus = if ($avgPage  -ge $T_PageFault)  { "WARNING"  } else { "OK" }

    return [PSCustomObject]@{
        AvgCPUPct      = $avgCPU
        AvgRAMAvailGB  = $avgRAMGB
        AvgDiskQueue   = $avgDiskQ
        AvgPageFaultSec= $avgPage
        DiskReadMBs    = $avgDiskR
        DiskWriteMBs   = $avgDiskW
        CPUStatus      = $cpuStatus
        RAMStatus      = $ramStatus
        DiskStatus     = $diskStatus
        PageStatus     = $pageStatus
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 3 — OFFICE WORKLOAD PROCESS CHECK
# ─────────────────────────────────────────────────────────────────────────────
function Get-WorkloadProcesses {
    $targets = @(
        @{ Name="Outlook";    Process="OUTLOOK"       },
        @{ Name="Edge";       Process="msedge"        },
        @{ Name="NAV/BC";     Process="Microsoft.Dynamics.Nav.Client"; Alt="BusinessCentral" },
        @{ Name="OneDrive";   Process="OneDrive"      },
        @{ Name="Kaspersky";  Process="avp"           },
        @{ Name="Word";       Process="WINWORD"       },
        @{ Name="Excel";      Process="EXCEL"         },
        @{ Name="Teams";      Process="ms-teams"      }
    )

    $results = foreach ($t in $targets) {
        $procs = Get-Process -Name $t.Process -ErrorAction SilentlyContinue
        if (-not $procs -and $t.Alt) {
            $procs = Get-Process -Name $t.Alt -ErrorAction SilentlyContinue
        }
        if ($procs) {
            $totalCPU = [math]::Round(($procs | Measure-Object CPU -Sum).Sum, 1)
            $totalRAM = [math]::Round(($procs | Measure-Object WorkingSet -Sum).Sum / 1MB, 0)
            $count    = $procs.Count
            [PSCustomObject]@{
                App      = $t.Name
                Running  = $true
                Instances= $count
                CPU_s    = $totalCPU
                RAM_MB   = $totalRAM
                Status   = "Running"
            }
        } else {
            [PSCustomObject]@{
                App      = $t.Name
                Running  = $false
                Instances= 0
                CPU_s    = 0
                RAM_MB   = 0
                Status   = "Not Running"
            }
        }
    }

    # Edge tab count estimate
    $edgeProcs = Get-Process -Name "msedge" -ErrorAction SilentlyContinue
    $edgeTabCount = if ($edgeProcs) { ($edgeProcs | Where-Object { $_.MainWindowTitle -ne "" }).Count } else { 0 }

    return @{ Processes = $results; EdgeTabs = $edgeTabCount }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 4 — WEEKLY CRASH & RESOURCE FAILURE EVENTS
# ─────────────────────────────────────────────────────────────────────────────
function Get-WeeklyCrashReport {
    if (-not $Silent) { Write-Host "[*] Scanning Event Logs for last 7 days..." -ForegroundColor Cyan }

    $events = @()

    # System crashes / unexpected shutdowns
    $critSystem = Get-WinEvent -FilterHashtable @{
        LogName   = 'System'
        Level     = 1,2   # Critical + Error
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $critSystem) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "System Error/Critical"
            Source   = $e.ProviderName
            EventID  = $e.Id
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    # Application crashes
    $appCrash = Get-WinEvent -FilterHashtable @{
        LogName   = 'Application'
        Level     = 1,2
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $appCrash) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "Application Error"
            Source   = $e.ProviderName
            EventID  = $e.Id
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    # Low memory warnings (Event ID 2004)
    $memWarn = Get-WinEvent -FilterHashtable @{
        LogName   = 'System'
        Id        = 2004
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $memWarn) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "LOW MEMORY WARNING"
            Source   = "Resource-Exhaustion-Detector"
            EventID  = 2004
            Message  = "Windows detected low memory. Processes terminated or throttled."
        }
    }

    # Kernel power / unexpected shutdown (Event ID 41)
    $kernelPower = Get-WinEvent -FilterHashtable @{
        LogName   = 'System'
        ProviderName = 'Microsoft-Windows-Kernel-Power'
        Id        = 41
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $kernelPower) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "UNEXPECTED SHUTDOWN (Kernel-Power 41)"
            Source   = "Kernel-Power"
            EventID  = 41
            Message  = "System rebooted without clean shutdown — possible crash/freeze/power loss."
        }
    }

    # BSOD / bugcheck (Event ID 1001)
    $bsod = Get-WinEvent -FilterHashtable @{
        LogName   = 'System'
        Id        = 1001
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $bsod) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "BLUE SCREEN / BUGCHECK"
            Source   = "BugCheck"
            EventID  = 1001
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    # Disk errors (Event ID 7, 11, 15)
    $diskErr = Get-WinEvent -FilterHashtable @{
        LogName   = 'System'
        ProviderName = 'disk'
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $diskErr) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "DISK ERROR"
            Source   = "disk"
            EventID  = $e.Id
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    # Out of memory app kills (Event ID 1000 Application Hang)
    $appHang = Get-WinEvent -FilterHashtable @{
        LogName   = 'Application'
        Id        = 1002
        StartTime = $WeekAgo
    } -ErrorAction SilentlyContinue

    foreach ($e in $appHang) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "APPLICATION HANG"
            Source   = $e.ProviderName
            EventID  = 1002
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    $sorted = $events | Sort-Object Time -Descending

    # Summary counts
    $summary = [PSCustomObject]@{
        TotalEvents        = $sorted.Count
        BSODs              = ($sorted | Where-Object { $_.EventID -eq 1001 }).Count
        UnexpectedShutdowns= ($sorted | Where-Object { $_.EventID -eq 41 }).Count
        LowMemoryWarnings  = ($sorted | Where-Object { $_.EventID -eq 2004 }).Count
        AppHangs           = ($sorted | Where-Object { $_.EventID -eq 1002 }).Count
        DiskErrors         = ($sorted | Where-Object { $_.Category -eq "DISK ERROR" }).Count
        AppCrashes         = ($sorted | Where-Object { $_.Category -eq "Application Error" }).Count
        SystemErrors       = ($sorted | Where-Object { $_.Category -eq "System Error/Critical" }).Count
    }

    return @{ Events = $sorted; Summary = $summary }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 5 — OVERALL HEALTH VERDICT
# ─────────────────────────────────────────────────────────────────────────────
function Get-HealthVerdict($perf, $crash, $sysInfo) {
    $issues = @()

    if ($perf.CPUStatus  -eq "CRITICAL") { $issues += "CPU critically overloaded ($($perf.AvgCPUPct)%)" }
    if ($perf.CPUStatus  -eq "WARNING")  { $issues += "CPU under high load ($($perf.AvgCPUPct)%)" }
    if ($perf.RAMStatus  -eq "CRITICAL") { $issues += "RAM critically low ($($perf.AvgRAMAvailGB) GB free)" }
    if ($perf.RAMStatus  -eq "WARNING")  { $issues += "RAM low ($($perf.AvgRAMAvailGB) GB free)" }
    if ($perf.DiskStatus -eq "CRITICAL") { $issues += "Disk queue critically high ($($perf.AvgDiskQueue))" }
    if ($perf.DiskStatus -eq "WARNING")  { $issues += "Disk queue elevated ($($perf.AvgDiskQueue))" }
    if ($sysInfo.RAMTotal -lt 16)        { $issues += "Total RAM below 16GB ($($sysInfo.RAMTotal) GB) — insufficient for workload" }
    if ($crash.Summary.BSODs -gt 0)              { $issues += "$($crash.Summary.BSODs) BSOD(s) in last 7 days" }
    if ($crash.Summary.UnexpectedShutdowns -gt 0) { $issues += "$($crash.Summary.UnexpectedShutdowns) unexpected shutdown(s) in last 7 days" }
    if ($crash.Summary.LowMemoryWarnings -gt 0)   { $issues += "$($crash.Summary.LowMemoryWarnings) low memory warning(s) in last 7 days" }
    if ($crash.Summary.AppHangs -gt 0)            { $issues += "$($crash.Summary.AppHangs) application hang(s) in last 7 days" }

    if ($issues.Count -eq 0) { return @{ Verdict = "PASS"; Color = "#27ae60"; Issues = @() } }
    elseif ($issues | Where-Object { $_ -match "CRITICAL|BSOD|unexpected" }) {
        return @{ Verdict = "FAIL"; Color = "#e74c3c"; Issues = $issues }
    } else {
        return @{ Verdict = "NEEDS ATTENTION"; Color = "#e67e22"; Issues = $issues }
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 6 — HTML REPORT GENERATOR
# ─────────────────────────────────────────────────────────────────────────────
function New-HTMLReport($sysInfo, $perf, $workload, $crash, $verdict) {

    function StatusBadge($status) {
        $color = switch ($status) {
            "OK"       { "#27ae60" }
            "WARNING"  { "#e67e22" }
            "CRITICAL" { "#e74c3c" }
            "PASS"     { "#27ae60" }
            "FAIL"     { "#e74c3c" }
            "NEEDS ATTENTION" { "#e67e22" }
            "Running"  { "#27ae60" }
            "Not Running" { "#95a5a6" }
            default    { "#7f8c8d" }
        }
        return "<span style='background:$color;color:white;padding:3px 10px;border-radius:12px;font-size:12px;font-weight:bold'>$status</span>"
    }

    function MetricRow($label, $value, $status, $threshold) {
        $badge = StatusBadge $status
        return "<tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$label</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$value</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$badge</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>$threshold</td></tr>"
    }

    # Disk rows
    $diskRows = ""
    foreach ($d in $sysInfo.Disks) {
        $dColor = if ($d.UsedPct -ge 90) { "#e74c3c" } elseif ($d.UsedPct -ge 75) { "#e67e22" } else { "#27ae60" }
        $diskRows += "<tr>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($d.Drive)</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($d.TotalGB) GB</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($d.FreeGB) GB</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>
                <div style='background:#ecf0f1;border-radius:4px;height:16px;width:120px;display:inline-block;vertical-align:middle'>
                    <div style='background:$dColor;width:$($d.UsedPct)%;height:100%;border-radius:4px'></div>
                </div>
                <span style='margin-left:6px'>$($d.UsedPct)%</span>
            </td></tr>"
    }

    # Process rows
    $procRows = ""
    foreach ($p in $workload.Processes) {
        $badge = StatusBadge $p.Status
        $ramStr = if ($p.Running) { "$($p.RAM_MB) MB" } else { "—" }
        $cpuStr = if ($p.Running) { "$($p.CPU_s)s" } else { "—" }
        $instStr= if ($p.Running) { $p.Instances } else { "—" }
        $procRows += "<tr>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($p.App)</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$badge</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$instStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$cpuStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$ramStr</td></tr>"
    }

    # Crash rows
    $crashRows = ""
    $maxRows = [Math]::Min(50, $crash.Events.Count)
    for ($i = 0; $i -lt $maxRows; $i++) {
        $e = $crash.Events[$i]
        $catColor = switch -Wildcard ($e.Category) {
            "*BSOD*"     { "#e74c3c" }
            "*SHUTDOWN*" { "#e74c3c" }
            "*LOW MEMORY*" { "#e67e22" }
            "*HANG*"     { "#e67e22" }
            "*DISK*"     { "#e67e22" }
            default      { "#7f8c8d" }
        }
        $shortMsg = if ($e.Message.Length -gt 120) { $e.Message.Substring(0,120) + "..." } else { $e.Message }
        $crashRows += "<tr>
            <td style='padding:6px 10px;border-bottom:1px solid #ecf0f1;font-size:12px'>$($e.Time.ToString('yyyy-MM-dd HH:mm'))</td>
            <td style='padding:6px 10px;border-bottom:1px solid #ecf0f1'><span style='background:$catColor;color:white;padding:2px 8px;border-radius:10px;font-size:11px'>$($e.Category)</span></td>
            <td style='padding:6px 10px;border-bottom:1px solid #ecf0f1;font-size:12px'>$($e.Source)</td>
            <td style='padding:6px 10px;border-bottom:1px solid #ecf0f1;font-size:11px;color:#555'>$shortMsg</td></tr>"
    }
    if ($crash.Events.Count -eq 0) {
        $crashRows = "<tr><td colspan='4' style='padding:20px;text-align:center;color:#27ae60;font-weight:bold'>✓ No crash or resource-failure events found in the last 7 days</td></tr>"
    }

    # Verdict issues
    $issueHTML = ""
    foreach ($iss in $verdict.Issues) {
        $issueHTML += "<li style='margin:4px 0'>$iss</li>"
    }
    if ($issueHTML -eq "") { $issueHTML = "<li style='color:#27ae60'>No issues detected</li>" }

    # Summary cards
    $summaryCards = @(
        @{ Label="BSODs";               Value=$crash.Summary.BSODs;               Color=if($crash.Summary.BSODs -gt 0){"#e74c3c"}else{"#27ae60"} },
        @{ Label="Unexpected Shutdowns"; Value=$crash.Summary.UnexpectedShutdowns; Color=if($crash.Summary.UnexpectedShutdowns -gt 0){"#e74c3c"}else{"#27ae60"} },
        @{ Label="Low Memory Warnings"; Value=$crash.Summary.LowMemoryWarnings;   Color=if($crash.Summary.LowMemoryWarnings -gt 0){"#e67e22"}else{"#27ae60"} },
        @{ Label="App Hangs";           Value=$crash.Summary.AppHangs;            Color=if($crash.Summary.AppHangs -gt 0){"#e67e22"}else{"#27ae60"} },
        @{ Label="Disk Errors";         Value=$crash.Summary.DiskErrors;          Color=if($crash.Summary.DiskErrors -gt 0){"#e67e22"}else{"#27ae60"} },
        @{ Label="App Crashes";         Value=$crash.Summary.AppCrashes;          Color=if($crash.Summary.AppCrashes -gt 5){"#e67e22"}else{"#27ae60"} }
    )
    $cardHTML = ""
    foreach ($c in $summaryCards) {
        $cardHTML += "<div style='background:white;border-radius:10px;padding:16px 24px;text-align:center;box-shadow:0 2px 8px rgba(0,0,0,0.08);min-width:130px'>
            <div style='font-size:32px;font-weight:bold;color:$($c.Color)'>$($c.Value)</div>
            <div style='font-size:12px;color:#7f8c8d;margin-top:4px'>$($c.Label)</div>
        </div>"
    }

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>PC Health Report — $PCName</title>
<style>
  body { font-family: Segoe UI, Arial, sans-serif; background:#f4f6f9; margin:0; padding:24px; color:#2c3e50; }
  .container { max-width:1100px; margin:0 auto; }
  .header { background:linear-gradient(135deg,#1a237e,#283593); color:white; border-radius:12px; padding:28px 32px; margin-bottom:24px; }
  .header h1 { margin:0 0 6px 0; font-size:24px; }
  .header p  { margin:0; opacity:0.85; font-size:14px; }
  .verdict-box { border-radius:12px; padding:20px 28px; margin-bottom:24px; color:white; }
  .section { background:white; border-radius:12px; padding:24px; margin-bottom:20px; box-shadow:0 2px 8px rgba(0,0,0,0.06); }
  .section h2 { margin:0 0 16px 0; font-size:17px; color:#1a237e; border-bottom:2px solid #e8eaf6; padding-bottom:10px; }
  table { width:100%; border-collapse:collapse; }
  th { text-align:left; padding:10px 12px; background:#f8f9fa; color:#555; font-size:13px; font-weight:600; }
  .grid-2 { display:grid; grid-template-columns:1fr 1fr; gap:20px; }
  .info-item { margin-bottom:10px; }
  .info-label { font-size:12px; color:#7f8c8d; }
  .info-value { font-size:14px; font-weight:600; }
  .cards { display:flex; flex-wrap:wrap; gap:16px; margin-top:8px; }
  footer { text-align:center; color:#aaa; font-size:12px; margin-top:32px; }
</style>
</head>
<body>
<div class="container">

  <div class="header">
    <h1>🖥️ PC Health &amp; Performance Report</h1>
    <p>Computer: <strong>$PCName</strong> &nbsp;|&nbsp; User: <strong>$User</strong> &nbsp;|&nbsp; Generated: <strong>$ReportDate</strong></p>
  </div>

  <!-- VERDICT -->
  <div class="verdict-box" style="background:$($verdict.Color)">
    <h2 style="margin:0 0 8px 0;color:white;font-size:20px">Overall Health: $($verdict.Verdict)</h2>
    <ul style="margin:8px 0 0 0;padding-left:20px">$issueHTML</ul>
  </div>

  <!-- SYSTEM INFO -->
  <div class="section">
    <h2>🖥️ System Information</h2>
    <div class="grid-2">
      <div>
        <div class="info-item"><div class="info-label">Computer Name</div><div class="info-value">$($sysInfo.PCName)</div></div>
        <div class="info-item"><div class="info-label">Manufacturer / Model</div><div class="info-value">$($sysInfo.Manufacturer) $($sysInfo.Model)</div></div>
        <div class="info-item"><div class="info-label">Operating System</div><div class="info-value">$($sysInfo.OS) (Build $($sysInfo.OSBuild))</div></div>
        <div class="info-item"><div class="info-label">Last Boot</div><div class="info-value">$($sysInfo.LastBoot) &nbsp; <span style='color:#7f8c8d;font-weight:normal'>(Uptime: $($sysInfo.Uptime))</span></div></div>
      </div>
      <div>
        <div class="info-item"><div class="info-label">CPU</div><div class="info-value">$($sysInfo.CPU)</div></div>
        <div class="info-item"><div class="info-label">Cores / Threads</div><div class="info-value">$($sysInfo.CPUCores) cores / $($sysInfo.CPUThreads) threads</div></div>
        <div class="info-item"><div class="info-label">Total RAM</div><div class="info-value">$($sysInfo.RAMTotal) GB &nbsp; <span style='color:#7f8c8d;font-weight:normal'>(Used: $($sysInfo.RAMUsedGB) GB / $($sysInfo.RAMUsedPct)%)</span></div></div>
        <div class="info-item"><div class="info-label">BIOS Version</div><div class="info-value">$($sysInfo.BIOSVersion)</div></div>
      </div>
    </div>
  </div>

  <!-- STORAGE -->
  <div class="section">
    <h2>💾 Storage</h2>
    <table>
      <tr><th>Drive</th><th>Total</th><th>Free</th><th>Usage</th></tr>
      $diskRows
    </table>
  </div>

  <!-- LIVE PERFORMANCE -->
  <div class="section">
    <h2>📊 Live Performance Snapshot (30-second average)</h2>
    <table>
      <tr><th>Metric</th><th>Value</th><th>Status</th><th>Threshold</th></tr>
      $(MetricRow "CPU Usage" "$($perf.AvgCPUPct)%" $perf.CPUStatus "Warn ≥ $T_CPU_Warn% / Critical ≥ $T_CPU_Crit%")
      $(MetricRow "Available RAM" "$($perf.AvgRAMAvailGB) GB" $perf.RAMStatus "Warn ≤ $T_RAM_Warn_GB GB / Critical ≤ $T_RAM_Crit_GB GB")
      $(MetricRow "Disk Queue Length" $perf.AvgDiskQueue $perf.DiskStatus "Warn ≥ $T_DiskQ_Warn / Critical ≥ $T_DiskQ_Crit")
      $(MetricRow "Page Faults/sec" $perf.AvgPageFaultSec $perf.PageStatus "Warn ≥ $T_PageFault")
      $(MetricRow "Disk Read" "$($perf.DiskReadMBs) MB/s" "OK" "Informational")
      $(MetricRow "Disk Write" "$($perf.DiskWriteMBs) MB/s" "OK" "Informational")
    </table>
  </div>

  <!-- OFFICE WORKLOAD PROCESSES -->
  <div class="section">
    <h2>💼 Office Workload Processes</h2>
    <p style="color:#7f8c8d;font-size:13px;margin-top:-8px">Edge estimated open windows: <strong>$($workload.EdgeTabs)</strong></p>
    <table>
      <tr><th>Application</th><th>Status</th><th>Instances</th><th>CPU Time (s)</th><th>RAM Usage</th></tr>
      $procRows
    </table>
  </div>

  <!-- WEEKLY CRASH SUMMARY CARDS -->
  <div class="section">
    <h2>🚨 Weekly Crash &amp; Resource Failure Summary (Last 7 Days)</h2>
    <div class="cards">$cardHTML</div>
  </div>

  <!-- CRASH EVENT LOG -->
  <div class="section">
    <h2>📋 Crash &amp; Failure Event Log (Last 7 Days — up to 50 shown)</h2>
    <table>
      <tr><th>Time</th><th>Category</th><th>Source</th><th>Description</th></tr>
      $crashRows
    </table>
  </div>

  <footer>Generated by OrgPC Health Monitor &nbsp;|&nbsp; $PCName &nbsp;|&nbsp; $ReportDate</footer>
</div>
</body>
</html>
"@

    return $html
}

# ─────────────────────────────────────────────────────────────────────────────
# MAIN EXECUTION
# ─────────────────────────────────────────────────────────────────────────────
if (-not $Silent) {
    Write-Host "`n============================================" -ForegroundColor Blue
    Write-Host "  OrgPC Health Monitor — $PCName" -ForegroundColor White
    Write-Host "============================================`n" -ForegroundColor Blue
}

# Collect data
$sysInfo  = Get-SystemInfo

$perf = if ($Mode -ne "CrashOnly") {
    Get-PerfSnapshot
} else {
    [PSCustomObject]@{
        AvgCPUPct=0; AvgRAMAvailGB=99; AvgDiskQueue=0; AvgPageFaultSec=0
        DiskReadMBs=0; DiskWriteMBs=0
        CPUStatus="OK"; RAMStatus="OK"; DiskStatus="OK"; PageStatus="OK"
    }
}

$workloadData = if ($Mode -ne "CrashOnly") { Get-WorkloadProcesses } else { @{ Processes=@(); EdgeTabs=0 } }
$crashData    = if ($Mode -ne "PerfOnly")  { Get-WeeklyCrashReport } else { @{ Events=@(); Summary=[PSCustomObject]@{TotalEvents=0;BSODs=0;UnexpectedShutdowns=0;LowMemoryWarnings=0;AppHangs=0;DiskErrors=0;AppCrashes=0;SystemErrors=0} } }
$verdict      = Get-HealthVerdict $perf $crashData $sysInfo

# Save CSV snapshot
if ($Mode -ne "CrashOnly") {
    [PSCustomObject]@{
        PCName          = $PCName
        DateTime        = $ReportDate
        CPU_Pct         = $perf.AvgCPUPct
        CPU_Status      = $perf.CPUStatus
        RAM_Avail_GB    = $perf.AvgRAMAvailGB
        RAM_Total_GB    = $sysInfo.RAMTotal
        RAM_Status      = $perf.RAMStatus
        DiskQueue       = $perf.AvgDiskQueue
        Disk_Status     = $perf.DiskStatus
        PageFaults_sec  = $perf.AvgPageFaultSec
        DiskRead_MBs    = $perf.DiskReadMBs
        DiskWrite_MBs   = $perf.DiskWriteMBs
        Verdict         = $verdict.Verdict
        BSODs_7d        = $crashData.Summary.BSODs
        Shutdowns_7d    = $crashData.Summary.UnexpectedShutdowns
        LowMem_7d       = $crashData.Summary.LowMemoryWarnings
        AppHangs_7d     = $crashData.Summary.AppHangs
        DiskErrors_7d   = $crashData.Summary.DiskErrors
    } | Export-Csv -Path $CSVFile -NoTypeInformation -Force
}

# Generate HTML report
$html = New-HTMLReport $sysInfo $perf $workloadData $crashData $verdict
$html | Out-File -FilePath $ReportFile -Encoding UTF8 -Force

# Console summary
if (-not $Silent) {
    Write-Host "`n RESULT SUMMARY" -ForegroundColor White
    Write-Host "─────────────────────────────────────" -ForegroundColor DarkGray
    Write-Host " Verdict   : $($verdict.Verdict)" -ForegroundColor $(if ($verdict.Verdict -eq "PASS") {"Green"} elseif ($verdict.Verdict -eq "FAIL") {"Red"} else {"Yellow"})
    Write-Host " CPU       : $($perf.AvgCPUPct)%  [$($perf.CPUStatus)]"
    Write-Host " RAM Free  : $($perf.AvgRAMAvailGB) GB  [$($perf.RAMStatus)]"
    Write-Host " Disk Queue: $($perf.AvgDiskQueue)  [$($perf.DiskStatus)]"
    Write-Host " BSODs (7d): $($crashData.Summary.BSODs)"
    Write-Host " Shutdowns : $($crashData.Summary.UnexpectedShutdowns)"
    Write-Host " Low Mem   : $($crashData.Summary.LowMemoryWarnings)"
    Write-Host " App Hangs : $($crashData.Summary.AppHangs)"
    Write-Host "─────────────────────────────────────" -ForegroundColor DarkGray
    Write-Host "`n HTML Report : $ReportFile" -ForegroundColor Cyan
    if ($Mode -ne "CrashOnly") {
    Write-Host " CSV Snapshot: $CSVFile" -ForegroundColor Cyan }
    Write-Host ""

    # Auto-open report
    Start-Process $ReportFile
}

Write-Output $ReportFile
