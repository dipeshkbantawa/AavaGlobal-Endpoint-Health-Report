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
    [string]$OutputFolder = "\\10.10.15.10\Public\Esskay_Device_Health_Report",
    [string]$NASUser     = "Administrator",
    [string]$NASPassword = "YourPasswordHere"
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
$WeekAgo  = (Get-Date).AddDays(-30)

if (-not (Test-Path $OutputFolder)) {
    # Attempt to map NAS with stored credentials
    $SecurePass = ConvertTo-SecureString $NASPassword -AsPlainText -Force
    $Cred       = New-Object System.Management.Automation.PSCredential($NASUser, $SecurePass)
    try {
        New-PSDrive -Name "EsskayNAS" -PSProvider FileSystem -Root $OutputFolder -Credential $Cred -Persist -ErrorAction Stop | Out-Null
        if (-not $Silent) { Write-Host "[*] Connected to NAS: $OutputFolder" -ForegroundColor Green }
    } catch {
        Write-Warning "Could not connect to NAS at $OutputFolder. Error: $_"
        Write-Warning "Falling back to local folder: C:\PerfLogs"
        $OutputFolder = "C:\PerfLogs"
    }
}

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
        @{ Name="Outlook (Classic)"; Process="OUTLOOK";      Alt=$null },
        @{ Name="Outlook (New)";     Process="olk";           Alt="Microsoft.Outlook" },
        @{ Name="Edge";              Process="msedge";        Alt=$null },
        @{ Name="Chrome";            Process="chrome";        Alt=$null },
        @{ Name="NAV/BC";            Process="Microsoft.Dynamics.Nav.Client"; Alt="BusinessCentral" },
        @{ Name="OneDrive";          Process="OneDrive";      Alt=$null },
        @{ Name="Kaspersky";         Process="avp";           Alt=$null },
        @{ Name="Word";              Process="WINWORD";       Alt=$null },
        @{ Name="Excel";             Process="EXCEL";         Alt=$null },
        @{ Name="Teams";             Process="ms-teams";      Alt=$null },
        @{ Name="Adobe Acrobat";     Process="Acrobat";       Alt="AcroRd32" },
        @{ Name="FACT ERP";          Process="FACTERPNG";     Alt="FACT" }
    )

    # Build a WMI CPU% map per process name (snapshot, two samples 1s apart)
    $wmiProcs1 = Get-CimInstance Win32_PerfRawData_PerfProc_Process -ErrorAction SilentlyContinue |
                 Select-Object Name, PercentProcessorTime, Timestamp_Sys100NS
    Start-Sleep -Milliseconds 1000
    $wmiProcs2 = Get-CimInstance Win32_PerfRawData_PerfProc_Process -ErrorAction SilentlyContinue |
                 Select-Object Name, PercentProcessorTime, Timestamp_Sys100NS

    $cpuPctMap = @{}
    foreach ($p2 in $wmiProcs2) {
        $p1 = $wmiProcs1 | Where-Object { $_.Name -eq $p2.Name } | Select-Object -First 1
        if ($p1 -and ($p2.Timestamp_Sys100NS - $p1.Timestamp_Sys100NS) -gt 0) {
            $delta     = $p2.PercentProcessorTime - $p1.PercentProcessorTime
            $timeDelta = $p2.Timestamp_Sys100NS   - $p1.Timestamp_Sys100NS
            $pct = [math]::Round(($delta / $timeDelta) * 100, 1)
            $baseName = ($p2.Name -replace '#\d+$','').ToLower()
            if (-not $cpuPctMap.ContainsKey($baseName)) { $cpuPctMap[$baseName] = 0 }
            $cpuPctMap[$baseName] += $pct
        }
    }

    $results = foreach ($t in $targets) {
        $procs = Get-Process -Name $t.Process -ErrorAction SilentlyContinue
        if (-not $procs -and $t.Alt) {
            $procs = Get-Process -Name $t.Alt -ErrorAction SilentlyContinue
        }
        if ($procs) {
            $totalRAM = [math]::Round(($procs | Measure-Object WorkingSet -Sum).Sum / 1MB, 0)
            $count    = $procs.Count

            # CPU % from WMI map — sum all matching process name variants
            $procKeyBase = $t.Process.ToLower()
            $cpuPct = [math]::Round(($cpuPctMap.GetEnumerator() |
                Where-Object { $_.Key -match "^$([regex]::Escape($procKeyBase))" } |
                Measure-Object Value -Sum).Sum, 1)
            if ($cpuPct -lt 0) { $cpuPct = 0 }

            # Outlook version detail
            $statusLabel = "Running"
            if ($t.Name -eq "Outlook (Classic)") {
                $exePath = ($procs | Select-Object -First 1).Path
                $version = if ($exePath -and (Test-Path $exePath)) {
                    (Get-Item $exePath -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
                } else { "Unknown" }
                $statusLabel = "Running — v$version"
            }
            if ($t.Name -eq "Outlook (New)") {
                $statusLabel = "Running — New Outlook"
            }
            if ($t.Name -eq "Adobe Acrobat") {
                $exePath = ($procs | Select-Object -First 1).Path
                $version = if ($exePath -and (Test-Path $exePath)) {
                    (Get-Item $exePath -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
                } else { "Unknown" }
                # Distinguish Reader vs Pro
                $prodName = if ($exePath -and (Test-Path $exePath)) {
                    (Get-Item $exePath -ErrorAction SilentlyContinue).VersionInfo.ProductName
                } else { "Acrobat" }
                $edition = if ($prodName -match "Reader") { "Reader" } else { "Pro" }
                $statusLabel = "Running — $edition v$version"
            }
            if ($t.Name -eq "FACT ERP") {
                $statusLabel = "Running — FACT ERP"
            }

            [PSCustomObject]@{
                App      = $t.Name
                Running  = $true
                Instances= $count
                CPU_Pct  = $cpuPct
                RAM_MB   = $totalRAM
                Status   = $statusLabel
            }
        } else {
            [PSCustomObject]@{
                App      = $t.Name
                Running  = $false
                Instances= 0
                CPU_Pct  = 0
                RAM_MB   = 0
                Status   = "Not Running"
            }
        }
    }

    # Edge tab count estimate
    $edgeProcs = Get-Process -Name "msedge" -ErrorAction SilentlyContinue
    $edgeTabCount = if ($edgeProcs) { ($edgeProcs | Where-Object { $_.MainWindowTitle -ne "" }).Count } else { 0 }

    # Chrome tab count estimate
    $chromeProcs = Get-Process -Name "chrome" -ErrorAction SilentlyContinue
    $chromeTabCount = if ($chromeProcs) { ($chromeProcs | Where-Object { $_.MainWindowTitle -ne "" }).Count } else { 0 }

    return @{ Processes = $results; EdgeTabs = $edgeTabCount; ChromeTabs = $chromeTabCount }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 4 — MONTHLY CRASH & RESOURCE FAILURE EVENTS (Last 30 Days)
# ─────────────────────────────────────────────────────────────────────────────
function Get-WeeklyCrashReport {
    if (-not $Silent) { Write-Host "[*] Scanning Event Logs for last 30 days..." -ForegroundColor Cyan }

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
# SECTION 5 — OVERALL HEALTH VERDICT + 2-YEAR FITNESS ASSESSMENT
# ─────────────────────────────────────────────────────────────────────────────
function Get-HealthVerdict($perf, $crash, $sysInfo) {
    $issues       = @()
    $ramIssues    = @()
    $crashIssues  = @()
    $perfIssues   = @()
    $fitnessScore = 100   # start at 100, deduct per problem

    # ── Performance issues ──
    if ($perf.CPUStatus  -eq "CRITICAL") { $perfIssues  += "CPU critically overloaded ($($perf.AvgCPUPct)%)";         $fitnessScore -= 20 }
    if ($perf.CPUStatus  -eq "WARNING")  { $perfIssues  += "CPU under high load ($($perf.AvgCPUPct)%)";               $fitnessScore -= 10 }
    if ($perf.DiskStatus -eq "CRITICAL") { $perfIssues  += "Disk queue critically high ($($perf.AvgDiskQueue))";      $fitnessScore -= 20 }
    if ($perf.DiskStatus -eq "WARNING")  { $perfIssues  += "Disk queue elevated ($($perf.AvgDiskQueue))";             $fitnessScore -= 10 }

    # ── RAM issues ──
    if ($perf.RAMStatus  -eq "CRITICAL") { $ramIssues   += "Available RAM critically low ($($perf.AvgRAMAvailGB) GB free during workload)"; $fitnessScore -= 25 }
    if ($perf.RAMStatus  -eq "WARNING")  { $ramIssues   += "Available RAM low ($($perf.AvgRAMAvailGB) GB free during workload)";            $fitnessScore -= 15 }
    if ($sysInfo.RAMTotal -lt 8)         { $ramIssues   += "Only $($sysInfo.RAMTotal) GB total RAM — critically insufficient for workload";  $fitnessScore -= 30 }
    elseif ($sysInfo.RAMTotal -lt 15.5)  { $ramIssues   += "$($sysInfo.RAMTotal) GB total RAM — below recommended 16 GB for this workload"; $fitnessScore -= 15 }

    # ── Crash/stability issues — hardware-relevant only ──
    # BSODs and disk errors affect HW sustainability; app crashes and power outages do NOT
    if ($crash.Summary.BSODs -gt 0)               { $crashIssues += "$($crash.Summary.BSODs) system crash(es) in last 30 days";       $fitnessScore -= ($crash.Summary.BSODs * 15) }
    if ($crash.Summary.LowMemoryWarnings -gt 0)    { $crashIssues += "$($crash.Summary.LowMemoryWarnings) low memory warning(s) in last 30 days"; $fitnessScore -= ($crash.Summary.LowMemoryWarnings * 5) }
    if ($crash.Summary.AppHangs -gt 0)             { $crashIssues += "$($crash.Summary.AppHangs) application hang(s) due to resource exhaustion in last 30 days"; $fitnessScore -= ($crash.Summary.AppHangs * 3) }
    if ($crash.Summary.DiskErrors -gt 0)           { $crashIssues += "$($crash.Summary.DiskErrors) disk error(s) in last 30 days";     $fitnessScore -= ($crash.Summary.DiskErrors * 8) }
    # Power outages and app crashes are informational only — not scored against device hardware

    $fitnessScore = [Math]::Max(0, $fitnessScore)
    $issues = $perfIssues + $ramIssues + $crashIssues

    # ── 2-Year fitness rating ──
    $twoYearRating = if ($fitnessScore -ge 85) {
        @{ Label="✅ FIT FOR 2 YEARS";       Color="#27ae60"; Detail="Device performs well under current workload. No major upgrades needed for the next 2 years." }
    } elseif ($fitnessScore -ge 65) {
        @{ Label="⚠️ MARGINAL — MONITOR";    Color="#e67e22"; Detail="Device can handle current workload but shows strain. RAM upgrade or SSD replacement recommended within 12 months to remain viable for 2 years." }
    } elseif ($fitnessScore -ge 40) {
        @{ Label="🔴 NEEDS UPGRADE SOON";    Color="#e67e22"; Detail="Device is struggling under current workload. Upgrade RAM and/or storage within 6 months. Not recommended for 2-year planning without intervention." }
    } else {
        @{ Label="❌ REPLACE — NOT VIABLE";  Color="#e74c3c"; Detail="Device cannot sustain current workload reliably. Frequent crashes or critically low resources indicate this device should be prioritised for replacement." }
    }

    # ── Top-level verdict — only hardware/resource issues trigger FAIL ──
    $verdict = if ($issues.Count -eq 0) { "PASS" }
               elseif ($fitnessScore -lt 50 -or ($crashIssues | Where-Object { $_ -match "system crash|disk error" })) { "FAIL" }
               else { "NEEDS ATTENTION" }

    # ── Hardware upgrade recommendation ──
    $hwRecs = @()
    if ($sysInfo.RAMTotal -lt 15.5)         { $hwRecs += "RAM: Upgrade to 16 GB minimum / 32 GB recommended" }
    elseif ($sysInfo.RAMTotal -lt 24)       { $hwRecs += "RAM: Upgrade from $($sysInfo.RAMTotal) GB to 32 GB recommended for sustained workload" }
    if ($perf.DiskStatus -ne "OK" -or $crash.Summary.DiskErrors -gt 0) {
        $hwRecs += "Storage: Replace HDD with SATA SSD (min 256 GB) → upgrade path: SATA SSD → NVMe SSD for best performance"
    }
    if ($perf.RAMStatus -eq "CRITICAL" -and $sysInfo.RAMTotal -ge 15.5) {
        $hwRecs += "RAM: Available RAM critically low under workload — upgrade to 32 GB even though 16 GB installed"
    }

    $color = switch ($verdict) { "PASS" { "#27ae60" } "FAIL" { "#e74c3c" } default { "#e67e22" } }

    return @{
        Verdict        = $verdict
        Color          = $color
        Issues         = $issues
        PerfIssues     = $perfIssues
        RAMIssues      = $ramIssues
        CrashIssues    = $crashIssues
        FitnessScore   = $fitnessScore
        TwoYearRating  = $twoYearRating
        HWRecommendations = $hwRecs
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 6 — HTML REPORT GENERATOR
# ─────────────────────────────────────────────────────────────────────────────
function New-HTMLReport($sysInfo, $perf, $workload, $crash, $verdict) {

    function StatusBadge($status) {
        $color = if     ($status -match "^Running")    { "#27ae60" }
                 elseif ($status -eq "WARNING")        { "#e67e22" }
                 elseif ($status -eq "CRITICAL")       { "#e74c3c" }
                 elseif ($status -eq "PASS")           { "#27ae60" }
                 elseif ($status -eq "FAIL")           { "#e74c3c" }
                 elseif ($status -eq "NEEDS ATTENTION"){ "#e67e22" }
                 elseif ($status -eq "Not Running")    { "#95a5a6" }
                 else                                  { "#7f8c8d" }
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

    # Process rows — CPU as % with mini bar + grand totals
    $procRows    = ""
    $totalCPUAll = 0
    $totalRAMAll = 0
    foreach ($p in $workload.Processes) {
        $badge   = StatusBadge $p.Status
        $ramStr  = if ($p.Running) { "$($p.RAM_MB) MB" } else { "—" }
        $instStr = if ($p.Running) { $p.Instances }      else { "—" }

        if ($p.Running) {
            $totalCPUAll += $p.CPU_Pct
            $totalRAMAll += $p.RAM_MB
            $cpuBarW  = [Math]::Min($p.CPU_Pct, 100)
            $cpuColor = if ($p.CPU_Pct -ge 40) { "#e74c3c" } elseif ($p.CPU_Pct -ge 20) { "#e67e22" } else { "#27ae60" }
            $cpuStr   = "<div style='display:flex;align-items:center;gap:6px'>
                <div style='background:#ecf0f1;border-radius:4px;height:12px;width:80px;flex-shrink:0'>
                  <div style='background:$cpuColor;width:$($cpuBarW)%;height:100%;border-radius:4px'></div>
                </div>
                <span style='font-size:12px'>$($p.CPU_Pct)%</span></div>"
        } else {
            $cpuStr = "—"
        }

        $procRows += "<tr>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($p.App)</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$badge</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;text-align:center'>$instStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$cpuStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$ramStr</td></tr>"
    }

    # Grand total row
    $gtCPUCap  = [Math]::Min($totalCPUAll, 100)
    $gtCPUColor= if ($totalCPUAll -ge 80) { "#e74c3c" } elseif ($totalCPUAll -ge 50) { "#e67e22" } else { "#27ae60" }
    $gtRAMColor= if ($totalRAMAll -ge ($sysInfo.RAMTotal * 1024 * 0.85)) { "#e74c3c" } elseif ($totalRAMAll -ge ($sysInfo.RAMTotal * 1024 * 0.65)) { "#e67e22" } else { "#27ae60" }
    $gtRAMPct  = if ($sysInfo.RAMTotal -gt 0) { [math]::Round(($totalRAMAll / ($sysInfo.RAMTotal * 1024)) * 100, 1) } else { 0 }
    $procRows  += "<tr style='background:#f0f4ff;font-weight:bold'>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9' colspan='2'>📊 GRAND TOTAL — All Monitored Apps</td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9;text-align:center'>—</td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9'>
            <div style='display:flex;align-items:center;gap:6px'>
                <div style='background:#ecf0f1;border-radius:4px;height:14px;width:80px;flex-shrink:0'>
                  <div style='background:$gtCPUColor;width:$($gtCPUCap)%;height:100%;border-radius:4px'></div>
                </div>
                <span style='color:$gtCPUColor'>$($totalCPUAll)% utilized</span>
            </div>
        </td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9;color:$gtRAMColor'>
            $($totalRAMAll) MB &nbsp;<span style='font-weight:normal;font-size:12px'>($gtRAMPct% of $($sysInfo.RAMTotal) GB total)</span>
        </td></tr>"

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
        $crashRows = "<tr><td colspan='4' style='padding:20px;text-align:center;color:#27ae60;font-weight:bold'>✓ No crash or resource-failure events found in the last 30 days</td></tr>"
    }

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
    $(if ($verdict.PerfIssues.Count -gt 0) {
        "<p style='margin:6px 0 2px 0;color:white;font-weight:bold;font-size:13px'>⚡ Performance:</p><ul style='margin:2px 0 6px 0;padding-left:20px'>" +
        ($verdict.PerfIssues | ForEach-Object { "<li style='margin:2px 0'>$_</li>" }) -join "" +
        "</ul>"
    })
    $(if ($verdict.RAMIssues.Count -gt 0) {
        "<p style='margin:6px 0 2px 0;color:white;font-weight:bold;font-size:13px'>🧠 Memory:</p><ul style='margin:2px 0 6px 0;padding-left:20px'>" +
        ($verdict.RAMIssues | ForEach-Object { "<li style='margin:2px 0'>$_</li>" }) -join "" +
        "</ul>"
    })
    $(if ($verdict.CrashIssues.Count -gt 0) {
        "<p style='margin:6px 0 2px 0;color:white;font-weight:bold;font-size:13px'>🚨 Stability (last 30 days):</p><ul style='margin:2px 0 6px 0;padding-left:20px'>" +
        ($verdict.CrashIssues | ForEach-Object { "<li style='margin:2px 0'>$_</li>" }) -join "" +
        "</ul>"
    })
    $(if ($verdict.Issues.Count -eq 0) { "<ul style='margin:8px 0 0 0;padding-left:20px'><li style='color:white'>No issues detected</li></ul>" })
  </div>

  <!-- 2-YEAR FITNESS -->
  <div style="background:white;border-radius:12px;padding:20px 28px;margin-bottom:24px;box-shadow:0 2px 8px rgba(0,0,0,0.06);border-left:6px solid $($verdict.TwoYearRating.Color)">
    <div style="display:flex;align-items:center;gap:16px;flex-wrap:wrap">
      <div>
        <div style="font-size:13px;color:#7f8c8d;margin-bottom:4px">2-YEAR HEAVY WORKLOAD FITNESS</div>
        <div style="font-size:20px;font-weight:bold;color:$($verdict.TwoYearRating.Color)">$($verdict.TwoYearRating.Label)</div>
        <div style="font-size:13px;color:#555;margin-top:6px;max-width:700px">$($verdict.TwoYearRating.Detail)</div>
      </div>
      <div style="margin-left:auto;text-align:center;min-width:90px">
        <div style="font-size:38px;font-weight:bold;color:$($verdict.TwoYearRating.Color)">$($verdict.FitnessScore)</div>
        <div style="font-size:11px;color:#7f8c8d">FITNESS SCORE / 100</div>
        <div style="background:#ecf0f1;border-radius:6px;height:8px;margin-top:6px">
          <div style="background:$($verdict.TwoYearRating.Color);width:$($verdict.FitnessScore)%;height:100%;border-radius:6px"></div>
        </div>
      </div>
    </div>
  </div>

  <!-- HARDWARE UPGRADE RECOMMENDATIONS -->
  $(if ($verdict.HWRecommendations.Count -gt 0) {
    $hwItems = ($verdict.HWRecommendations | ForEach-Object {
        $icon = if ($_ -match "RAM") { "🧠" } elseif ($_ -match "Storage|SSD|NVMe|HDD") { "💾" } else { "🔧" }
        "<div style='display:flex;gap:10px;padding:10px 0;border-bottom:1px solid #ecf0f1'>
           <span style='font-size:18px'>$icon</span>
           <span style='font-size:13px;color:#2c3e50;line-height:1.5'>$_</span>
         </div>"
    }) -join ""
    "<div style='background:white;border-radius:12px;padding:20px 28px;margin-bottom:24px;box-shadow:0 2px 8px rgba(0,0,0,0.06);border-left:6px solid #e67e22'>
       <h3 style='margin:0 0 12px 0;font-size:15px;color:#e67e22'>🔧 Hardware Upgrade Recommendations</h3>
       $hwItems
       <div style='margin-top:12px;font-size:11px;color:#7f8c8d'>Upgrade priority: RAM first → SATA SSD → NVMe SSD for best cost-performance outcome</div>
     </div>"
  } else {
    "<div style='background:white;border-radius:12px;padding:16px 28px;margin-bottom:24px;box-shadow:0 2px 8px rgba(0,0,0,0.06);border-left:6px solid #27ae60'>
       <span style='color:#27ae60;font-weight:bold'>✅ No hardware upgrades required</span>
       <span style='color:#7f8c8d;font-size:13px;margin-left:8px'>Device meets hardware requirements for current workload</span>
     </div>"
  })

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
    <p style="color:#7f8c8d;font-size:13px;margin-top:-8px">Edge estimated open windows: <strong>$($workload.EdgeTabs)</strong> &nbsp;|&nbsp; Chrome estimated open windows: <strong>$($workload.ChromeTabs)</strong></p>
    <table>
      <tr><th>Application</th><th>Status</th><th>Instances</th><th>CPU %</th><th>RAM Usage</th></tr>
      $procRows
    </table>
  </div>

  <!-- WEEKLY CRASH SUMMARY CARDS -->
  <div class="section">
    <h2>🚨 Monthly Crash &amp; Resource Failure Summary (Last 30 Days)</h2>
    <div class="cards">$cardHTML</div>
  </div>

  <!-- CRASH EVENT LOG -->
  <div class="section">
    <h2>📋 Crash &amp; Failure Event Log (Last 30 Days — up to 50 shown)</h2>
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

$workloadData = if ($Mode -ne "CrashOnly") { Get-WorkloadProcesses } else { @{ Processes=@(); EdgeTabs=0; ChromeTabs=0 } }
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
        BSODs_30d        = $crashData.Summary.BSODs
        Shutdowns_30d    = $crashData.Summary.UnexpectedShutdowns
        LowMem_30d       = $crashData.Summary.LowMemoryWarnings
        AppHangs_30d     = $crashData.Summary.AppHangs
        DiskErrors_30d   = $crashData.Summary.DiskErrors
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
