# =============================================================================
# OrgPC Health & Performance Monitor
# Covers: M365 / Edge / FACTENG / Kaspersky / OneDrive workload scenario
# Generates: Live performance snapshot (30 min) + Monthly crash/resource report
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
    [string]$OutputFolder = "\\10.10.15.10\Software\Device Health Checkup (83_84)\Device Health Checkup of NDPL",
    [string]$NASUser     = "admin",
    [string]$NASPassword = "admin"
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
$T_CPU_Warn     = 70
$T_CPU_Crit     = 90
$T_RAM_Warn_GB  = 2
$T_RAM_Crit_GB  = 1
$T_DiskQ_Warn   = 1
$T_DiskQ_Crit   = 2
$T_PageFault    = 1000

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 0A — DEVICE TYPE DETECTION (Laptop vs Desktop)
# 3-layer strategy: Nomenclature → WMI Battery → Chassis Type
# Nomenclature: LAP-XXXX-XX = Laptop | PC-XXXX-XX = Desktop (not enforced)
# ─────────────────────────────────────────────────────────────────────────────
function Get-DeviceType {
    $deviceName = $env:COMPUTERNAME

    # ── Layer 1: Org nomenclature (fast, reliable when followed) ──
    # Pattern: LAP-<alphanum>-<site> or PC-<alphanum>-<site>
    # Examples: LAP-ABCD-HO, PC-DBFJ-BO
    if ($deviceName -match '^LAP[-_]') {
        return [PSCustomObject]@{
            IsLaptop        = $true
            DeviceType      = "LAPTOP"
            DetectionMethod = "Nomenclature (LAP- prefix)"
            ChassisType     = $null
        }
    }
    if ($deviceName -match '^PC[-_]') {
        return [PSCustomObject]@{
            IsLaptop        = $false
            DeviceType      = "DESKTOP"
            DetectionMethod = "Nomenclature (PC- prefix)"
            ChassisType     = $null
        }
    }

    # ── Layer 2: WMI Battery presence (works on most modern laptops) ──
    # Note: some UPS-attached desktops may return a battery here — Layer 3 validates
    $wmiBattery = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue
    $hasBattery = ($wmiBattery -and $wmiBattery.Count -gt 0)

    # ── Layer 3: Chassis type (definitive hardware signal) ──
    # Chassis codes: 8=Portable, 9=Laptop, 10=Notebook, 11=Hand Held,
    #                14=Sub Notebook, 31=Convertible, 32=Detachable
    $laptopChassisCodes = @(8, 9, 10, 11, 14, 30, 31, 32)
    $chassisType = $null
    $chassisIsLaptop = $false
    try {
        $enclosure = Get-CimInstance Win32_SystemEnclosure -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($enclosure -and $enclosure.ChassisTypes) {
            $chassisType = $enclosure.ChassisTypes[0]
            $chassisIsLaptop = ($chassisType -in $laptopChassisCodes)
        }
    } catch {}

    # Resolve: chassis takes priority over WMI battery (catches UPS false-positives)
    if ($chassisType -ne $null) {
        $chassisLabel = switch ($chassisType) {
            8  { "Portable" }   9  { "Laptop" }    10 { "Notebook" }
            11 { "Hand Held" }  14 { "Sub Notebook" } 30 { "Tablet" }
            31 { "Convertible" } 32 { "Detachable" }
            3  { "Desktop" }    4  { "Low Profile Desktop" } 5 { "Pizza Box" }
            6  { "Mini Tower" } 7  { "Tower" }     default { "Type $chassisType" }
        }
        return [PSCustomObject]@{
            IsLaptop        = $chassisIsLaptop
            DeviceType      = if ($chassisIsLaptop) { "LAPTOP" } else { "DESKTOP" }
            DetectionMethod = "Chassis Type ($chassisLabel)"
            ChassisType     = $chassisType
        }
    }

    # ── Final fallback: trust WMI battery if chassis unavailable ──
    return [PSCustomObject]@{
        IsLaptop        = $hasBattery
        DeviceType      = if ($hasBattery) { "LAPTOP" } else { "DESKTOP" }
        DetectionMethod = if ($hasBattery) { "WMI Battery Detected" } else { "No Battery / WMI" }
        ChassisType     = $null
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1 — SYSTEM INFO
# ─────────────────────────────────────────────────────────────────────────────
function Get-SystemInfo($deviceTypeInfo) {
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
        PCName          = $PCName
        User            = $User
        OS              = $os.Caption
        OSBuild         = $os.BuildNumber
        CPU             = $cpu.Name
        CPUCores        = $cpu.NumberOfCores
        CPUThreads      = $cpu.NumberOfLogicalProcessors
        RAMTotal        = $ramGB
        RAMAvailGB      = $availRamGB
        RAMUsedGB       = $usedRamGB
        RAMUsedPct      = $ramUsedPct
        Uptime          = $uptimeStr
        LastBoot        = $os.LastBootUpTime
        Manufacturer    = $cs.Manufacturer
        Model           = $cs.Model
        BIOSVersion     = $bios.SMBIOSBIOSVersion
        Disks           = $disks
        # Device type fields
        DeviceType      = $deviceTypeInfo.DeviceType
        IsLaptop        = $deviceTypeInfo.IsLaptop
        DetectionMethod = $deviceTypeInfo.DetectionMethod
        ChassisType     = $deviceTypeInfo.ChassisType
    }
}


# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1B — SMART DRIVE HEALTH
# ─────────────────────────────────────────────────────────────────────────────
function Get-SMARTData {
    $smartResults = @()
    
    try {
        $drives = Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue
        
        foreach ($drive in $drives) {
            $model    = $drive.Model -replace '\s+', ' '
            $serial   = $drive.SerialNumber
            $sizeGB   = [math]::Round($drive.Size / 1GB, 0)
            $mediaType = "Unknown"
            $health    = "Unknown"
            $healthColor = "#7f8c8d"
            $tempC     = $null
            $powerOnHrs = $null
            $reallocSectors = 0
            $pendingSectors  = 0
            $uncorrectable   = 0
            $wearLevel       = $null
            
            if ($model -match "NVMe|M\.2|PCIe") { $mediaType = "NVMe SSD" }
            elseif ($model -match "SSD|Solid State|Kingston|Samsung.*[78]\d0|Intel.*\d{3}p") { $mediaType = "SATA SSD" }
            else { $mediaType = "HDD" }

            try {
                $pd = Get-PhysicalDisk -ErrorAction SilentlyContinue | Where-Object {
                    $_.FriendlyName -like "*$($drive.Model.Substring(0, [math]::Min(10, $drive.Model.Length)))*"
                } | Select-Object -First 1
                
                if ($pd) {
                    $health = switch ($pd.HealthStatus) {
                        "Healthy"  { "Healthy" }
                        "Warning"  { "Warning" }
                        "Unhealthy"{ "Failed"  }
                        default    { $pd.HealthStatus }
                    }
                    if ($pd.MediaType -ne "Unspecified") { $mediaType = $pd.MediaType }
                    $healthColor = switch ($health) {
                        "Healthy" { "#27ae60" }
                        "Warning" { "#e67e22" }
                        "Failed"  { "#e74c3c" }
                        default   { "#7f8c8d" }
                    }
                }
            } catch {}

            try {
                $rel = Get-Disk -ErrorAction SilentlyContinue | 
                       Where-Object { $_.FriendlyName -like "*$($model.Substring(0,[math]::Min(8,$model.Length)))*" } |
                       Get-StorageReliabilityCounter -ErrorAction SilentlyContinue | Select-Object -First 1
                
                if ($rel) {
                    if ($rel.Temperature -gt 0)           { $tempC = $rel.Temperature }
                    if ($rel.PowerOnHours -gt 0)          { $powerOnHrs = $rel.PowerOnHours }
                    if ($rel.ReadErrorsUncorrected -gt 0) { $uncorrectable = $rel.ReadErrorsUncorrected }
                    if ($rel.Wear -gt 0)                  { $wearLevel = $rel.Wear }
                }
            } catch {}

            try {
                $smartData = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction SilentlyContinue
                if ($smartData) {
                    $smartEntry = $smartData | Where-Object { $_.InstanceName -like "*SCSI*$($serial.Substring(0,[math]::Min(8,$serial.Length)))*" } | Select-Object -First 1
                    if ($smartEntry -and $smartEntry.VendorSpecific) {
                        $vs = $smartEntry.VendorSpecific
                        for ($i = 2; $i -lt $vs.Length - 11; $i += 12) {
                            $attrId = $vs[$i]
                            $rawVal = $vs[$i+5]
                            switch ($attrId) {
                                5   { if ($rawVal -gt 0) { $reallocSectors = $rawVal } }
                                197 { if ($rawVal -gt 0) { $pendingSectors  = $rawVal } }
                                198 { if ($rawVal -gt 0) { $uncorrectable   = [math]::Max($uncorrectable, $rawVal) } }
                            }
                        }
                    }
                }
            } catch {}

            $failurePredicted = $false
            try {
                $fp = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction SilentlyContinue
                if ($fp) {
                    $fpEntry = $fp | Select-Object -First 1
                    if ($fpEntry.PredictFailure) { $failurePredicted = $true }
                }
            } catch {}

            if ($health -eq "Unknown") {
                $health = if ($failurePredicted -or $uncorrectable -gt 0 -or $reallocSectors -gt 10) { "Failed" }
                          elseif ($reallocSectors -gt 0 -or $pendingSectors -gt 0) { "Warning" }
                          else { "Healthy" }
                $healthColor = switch ($health) {
                    "Healthy" { "#27ae60" }
                    "Warning" { "#e67e22" }
                    "Failed"  { "#e74c3c" }
                    default   { "#7f8c8d" }
                }
            }

            $powerOnStr = if ($powerOnHrs) {
                $yrs  = [math]::Floor($powerOnHrs / 8760)
                $days = [math]::Floor(($powerOnHrs % 8760) / 24)
                if ($yrs -gt 0) { "${yrs}y ${days}d ($powerOnHrs hrs)" } else { "${days}d ($powerOnHrs hrs)" }
            } else { "—" }

            $wearStr = if ($null -ne $wearLevel) { "$wearLevel% worn" } else { "—" }
            $wearColor = if ($null -ne $wearLevel) {
                if ($wearLevel -ge 90) { "#e74c3c" } elseif ($wearLevel -ge 70) { "#e67e22" } else { "#27ae60" }
            } else { "#7f8c8d" }

            $smartResults += [PSCustomObject]@{
                Drive           = $drive.DeviceID
                Model           = $model
                Serial          = $serial
                SizeGB          = $sizeGB
                MediaType       = $mediaType
                Health          = $health
                HealthColor     = $healthColor
                TempC           = $tempC
                PowerOnHours    = $powerOnHrs
                PowerOnStr      = $powerOnStr
                ReallocSectors  = $reallocSectors
                PendingSectors  = $pendingSectors
                Uncorrectable   = $uncorrectable
                WearLevel       = $wearLevel
                WearStr         = $wearStr
                WearColor       = $wearColor
                FailurePredicted= $failurePredicted
            }
        }
    } catch {}
    
    return $smartResults
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1C — BATTERY HEALTH
# $isLaptop param: if $false → skip all checks, return N/A sentinel object
# Detection is driven by Get-DeviceType (3-layer), not just WMI battery presence
# ─────────────────────────────────────────────────────────────────────────────
function Get-BatteryHealth([bool]$isLaptop, [string]$detectionMethod) {

    # ── DESKTOP: return a single sentinel N/A object — no battery checks run ──
    if (-not $isLaptop) {
        return @([PSCustomObject]@{
            IsNA            = $true          # sentinel flag for HTML renderer
            Name            = "N/A"
            Chemistry       = "N/A"
            MfgDate         = "N/A"
            StatusText      = "N/A"
            ChargePct       = $null
            RuntimeStr      = "N/A"
            DesignCapMAh    = $null
            FullCapMAh      = $null
            CycleCount      = $null
            HealthPct       = $null
            HealthRating    = "Not Applicable — Desktop Device"
            HealthColor     = "#95a5a6"
            DetectionMethod = $detectionMethod
        })
    }

    # ── LAPTOP: full battery health collection ──
    $batteryInfo = @()
    
    try {
        $batteries = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue

        # Laptop confirmed but WMI finds no battery (dead/replaced/docked)
        if (-not $batteries -or $batteries.Count -eq 0) {
            return @([PSCustomObject]@{
                IsNA            = $false
                Name            = "Battery Not Detected"
                Chemistry       = "Unknown"
                MfgDate         = "Unknown"
                StatusText      = "Not Detected by WMI"
                ChargePct       = $null
                RuntimeStr      = "—"
                DesignCapMAh    = $null
                FullCapMAh      = $null
                CycleCount      = $null
                HealthPct       = $null
                HealthRating    = "Unknown — Run 'powercfg /batteryreport' manually"
                HealthColor     = "#e67e22"
                DetectionMethod = $detectionMethod
            })
        }
        
        foreach ($bat in $batteries) {
            $name         = $bat.Name -replace '\s+', ' '
            $statusCode   = $bat.BatteryStatus
            $estimatedPct = $bat.EstimatedChargeRemaining
            $runtime      = $bat.EstimatedRunTime

            $statusText = switch ($statusCode) {
                1  { "Discharging" }
                2  { "On AC Power (Full)" }
                3  { "Fully Charged" }
                4  { "Low" }
                5  { "Critical" }
                6  { "Charging" }
                7  { "Charging + High" }
                8  { "Charging + Low" }
                9  { "Charging + Critical" }
                10 { "Undefined" }
                11 { "Partially Charged" }
                default { "Unknown" }
            }

            $designCap  = $null
            $fullCap    = $null
            $cycleCnt   = $null
            $healthPct  = $null
            $chemistry  = "—"
            $mfgDate    = "—"

            try {
                $rptPath = "$env:TEMP\battery_report_$PID.xml"
                $null = & powercfg.exe /batteryreport /xml /output $rptPath 2>$null
                Start-Sleep -Milliseconds 1500
                
                if (Test-Path $rptPath) {
                    [xml]$xml = Get-Content $rptPath -ErrorAction SilentlyContinue
                    $batNode = $xml.BatteryReport.Batteries.Battery | Select-Object -First 1
                    if ($batNode) {
                        if ($batNode.DesignCapacity)      { $designCap  = [int]$batNode.DesignCapacity }
                        if ($batNode.FullChargeCapacity)  { $fullCap    = [int]$batNode.FullChargeCapacity }
                        if ($batNode.CycleCount)          { $cycleCnt   = [int]$batNode.CycleCount }
                        if ($batNode.Chemistry)           { $chemistry  = $batNode.Chemistry }
                        if ($batNode.ManufactureDate)     { $mfgDate    = $batNode.ManufactureDate }
                    }
                    Remove-Item $rptPath -Force -ErrorAction SilentlyContinue
                }
            } catch {}

            if ($null -eq $designCap -or $null -eq $fullCap) {
                try {
                    $batStatic = Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($batStatic -and $batStatic.DesignedCapacity -gt 0) { $designCap = $batStatic.DesignedCapacity }
                    
                    $batFull = Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($batFull -and $batFull.FullChargedCapacity -gt 0) { $fullCap = $batFull.FullChargedCapacity }
                    
                    $batCycle = Get-CimInstance -Namespace root\wmi -ClassName BatteryCycleCount -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($batCycle) { $cycleCnt = $batCycle.CycleCount }
                } catch {}
            }

            if ($designCap -and $fullCap -and $designCap -gt 0) {
                $healthPct = [math]::Round(($fullCap / $designCap) * 100, 1)
            }

            $healthRating = if ($null -ne $healthPct) {
                if ($healthPct -ge 80)     { "Good" }
                elseif ($healthPct -ge 60) { "Fair — Replace within 6-12 months" }
                elseif ($healthPct -ge 40) { "Poor — Replace soon" }
                else                       { "Critical — Replace immediately" }
            } else { "Unknown — Run powercfg /batteryreport manually" }

            $healthColor = if ($null -ne $healthPct) {
                if ($healthPct -ge 80) { "#27ae60" }
                elseif ($healthPct -ge 60) { "#e67e22" }
                else { "#e74c3c" }
            } else { "#7f8c8d" }

            $runtimeStr = if ($runtime -and $runtime -lt 65535) {
                "$([math]::Floor($runtime/60))h $($runtime % 60)m estimated remaining"
            } else { "—" }

            $batteryInfo += [PSCustomObject]@{
                IsNA            = $false
                Name            = $name
                Chemistry       = $chemistry
                MfgDate         = $mfgDate
                StatusText      = $statusText
                ChargePct       = $estimatedPct
                RuntimeStr      = $runtimeStr
                DesignCapMAh    = $designCap
                FullCapMAh      = $fullCap
                CycleCount      = $cycleCnt
                HealthPct       = $healthPct
                HealthRating    = $healthRating
                HealthColor     = $healthColor
                DetectionMethod = $detectionMethod
            }
        }
    } catch {}
    
    return $batteryInfo
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 2 — LIVE PERFORMANCE SNAPSHOT (10-minute sample)
# ─────────────────────────────────────────────────────────────────────────────
function Get-PerfSnapshot {
    if (-not $Silent) {
        Write-Host "`n[*] Collecting performance data for 10 minutes..." -ForegroundColor Cyan
        Write-Host "    Sampling every 3 seconds (200 samples). Please keep workload active." -ForegroundColor DarkCyan
    }

    $counters = @(
        '\Processor(_Total)\% Processor Time',
        '\Processor(_Total)\% Privileged Time',
        '\Processor(_Total)\% User Time',
        '\Processor(_Total)\Interrupts/sec',
        '\Memory\Available MBytes',
        '\Memory\Pages/sec',
        '\Memory\Page Faults/sec',
        '\Memory\Pool Nonpaged Bytes',
        '\Memory\Committed Bytes',
        '\Memory\% Committed Bytes In Use',
        '\PhysicalDisk(_Total)\Current Disk Queue Length',
        '\PhysicalDisk(_Total)\Disk Read Bytes/sec',
        '\PhysicalDisk(_Total)\Disk Write Bytes/sec',
        '\PhysicalDisk(_Total)\% Disk Time',
        '\PhysicalDisk(_Total)\Avg. Disk sec/Read',
        '\PhysicalDisk(_Total)\Avg. Disk sec/Write',
        '\System\Processor Queue Length',
        '\System\Context Switches/sec',
        '\Network Interface(*)\Bytes Total/sec',
        '\Network Interface(*)\Bytes Received/sec',
        '\Network Interface(*)\Bytes Sent/sec'
    )

    $SampleInterval = 3
    $MaxSamples     = 200
    $samples = Get-Counter -Counter $counters -SampleInterval $SampleInterval -MaxSamples $MaxSamples -ErrorAction SilentlyContinue

    $cpuSamples      = @(); $cpuPriv    = @(); $cpuUser   = @(); $cpuIntr   = @()
    $ramSamples      = @(); $pageSec    = @(); $pageFault = @(); $commitPct = @()
    $diskQSamples    = @(); $diskPctT   = @(); $diskRSamples = @(); $diskWSamples = @()
    $diskAvgR        = @(); $diskAvgW   = @()
    $netTotal        = @(); $netRx      = @(); $netTx     = @()
    $sysQLen         = @(); $ctxSwitch  = @()

    foreach ($s in $samples.CounterSamples) {
        switch -Wildcard ($s.Path) {
            "*% processor time*"         { $cpuSamples   += $s.CookedValue }
            "*% privileged time*"        { $cpuPriv      += $s.CookedValue }
            "*% user time*"              { $cpuUser      += $s.CookedValue }
            "*interrupts/sec*"           { $cpuIntr      += $s.CookedValue }
            "*available mbytes*"         { $ramSamples   += $s.CookedValue }
            "*pages/sec*"                { $pageSec      += $s.CookedValue }
            "*page faults/sec*"          { $pageFault    += $s.CookedValue }
            "*% committed bytes in use*" { $commitPct    += $s.CookedValue }
            "*disk queue length*"        { $diskQSamples += $s.CookedValue }
            "*% disk time*"              { $diskPctT     += $s.CookedValue }
            "*disk read bytes/sec*"      { $diskRSamples += $s.CookedValue }
            "*disk write bytes/sec*"     { $diskWSamples += $s.CookedValue }
            "*avg. disk sec/read*"       { $diskAvgR     += $s.CookedValue }
            "*avg. disk sec/write*"      { $diskAvgW     += $s.CookedValue }
            "*processor queue length*"   { $sysQLen      += $s.CookedValue }
            "*context switches/sec*"     { $ctxSwitch    += $s.CookedValue }
            "*bytes total/sec*"          { $netTotal     += $s.CookedValue }
            "*bytes received/sec*"       { $netRx        += $s.CookedValue }
            "*bytes sent/sec*"           { $netTx        += $s.CookedValue }
        }
    }

    function Avg($arr) { if ($arr.Count -gt 0) { [math]::Round(($arr | Measure-Object -Average).Average, 2) } else { 0 } }
    function Max($arr) { if ($arr.Count -gt 0) { [math]::Round(($arr | Measure-Object -Maximum).Maximum, 2) } else { 0 } }
    function Pct85($arr) {
        if ($arr.Count -eq 0) { return 0 }
        $sorted = $arr | Sort-Object
        $idx = [math]::Floor($sorted.Count * 0.85)
        [math]::Round($sorted[$idx], 2)
    }

    $avgCPU      = Avg $cpuSamples
    $maxCPU      = Max $cpuSamples
    $p85CPU      = Pct85 $cpuSamples
    $avgRAMMB    = Avg $ramSamples
    $minRAMMB    = if ($ramSamples.Count -gt 0) { [math]::Round(($ramSamples | Measure-Object -Minimum).Minimum, 0) } else { 0 }
    $avgDiskQ    = Avg $diskQSamples
    $maxDiskQ    = Max $diskQSamples
    $avgDiskPct  = Avg $diskPctT

    $_avgDiskR   = Avg $diskRSamples
    $_avgDiskW   = Avg $diskWSamples
    $_avgLatR    = Avg $diskAvgR
    $_avgLatW    = Avg $diskAvgW
    $_avgPage    = Avg $pageSec
    $_avgPageF   = Avg $pageFault
    $_avgCommPct = Avg $commitPct
    $_avgNetMB   = Avg $netTotal
    $_avgNetRx   = Avg $netRx
    $_avgNetTx   = Avg $netTx
    $_avgCtx     = Avg $ctxSwitch
    $_avgSysQ    = Avg $sysQLen

    $avgDiskR    = [math]::Round($_avgDiskR / 1MB, 2)
    $avgDiskW    = [math]::Round($_avgDiskW / 1MB, 2)
    $avgLatR     = [math]::Round($_avgLatR * 1000, 2)
    $avgLatW     = [math]::Round($_avgLatW * 1000, 2)
    $avgPage     = [math]::Round($_avgPage, 0)
    $avgPageF    = [math]::Round($_avgPageF, 0)
    $avgCommPct  = [math]::Round($_avgCommPct, 1)
    $avgNetMB    = [math]::Round($_avgNetMB / 1MB, 2)
    $avgNetRxMB  = [math]::Round($_avgNetRx / 1MB, 2)
    $avgNetTxMB  = [math]::Round($_avgNetTx / 1MB, 2)
    $avgCtx      = [math]::Round($_avgCtx, 0)
    $avgSysQ     = [math]::Round($_avgSysQ, 2)
    $avgRAMGB    = [math]::Round($avgRAMMB / 1024, 2)
    $minRAMGB    = [math]::Round($minRAMMB / 1024, 2)

    if (-not $Silent) { Write-Host "    [*] Collecting Resource Monitor data..." -ForegroundColor DarkCyan }

    $topCPU = Get-CimInstance Win32_PerfFormattedData_PerfProc_Process -ErrorAction SilentlyContinue |
              Where-Object { $_.Name -notmatch '^_Total$|^Idle$' } |
              Sort-Object PercentProcessorTime -Descending |
              Select-Object -First 10 Name, PercentProcessorTime, WorkingSetPrivate, IDProcess

    $topRAM = Get-Process -ErrorAction SilentlyContinue |
              Sort-Object WorkingSet -Descending |
              Select-Object -First 10 Name, Id,
                @{N='RAM_MB';E={[math]::Round($_.WorkingSet/1MB,1)}},
                @{N='Private_MB';E={[math]::Round($_.PrivateMemorySize64/1MB,1)}}

    $topDisk = Get-CimInstance Win32_PerfFormattedData_PerfProc_Process -ErrorAction SilentlyContinue |
               Where-Object { $_.Name -notmatch '^_Total$|^Idle$' } |
               Sort-Object IOReadBytesPerSec -Descending |
               Select-Object -First 10 Name,
                @{N='ReadKBs';E={[math]::Round($_.IOReadBytesPerSec/1KB,1)}},
                @{N='WriteKBs';E={[math]::Round($_.IOWriteBytesPerSec/1KB,1)}}

    $netConns = Get-NetTCPConnection -State Established -ErrorAction SilentlyContinue |
                Group-Object OwningProcess |
                Select-Object -First 10 @{N='PID';E={$_.Name}},
                    @{N='Connections';E={$_.Count}},
                    @{N='Process';E={
                        try { (Get-Process -Id $_.Name -ErrorAction SilentlyContinue).Name } catch { 'Unknown' }
                    }}

    $cpuStatus  = if ($avgCPU -ge $T_CPU_Crit)    { "CRITICAL" } elseif ($avgCPU -ge $T_CPU_Warn)      { "WARNING" } else { "OK" }
    $ramStatus  = if ($avgRAMGB -le $T_RAM_Crit_GB){ "CRITICAL" } elseif ($avgRAMGB -le $T_RAM_Warn_GB) { "WARNING" } else { "OK" }
    $diskStatus = if ($avgDiskQ -ge $T_DiskQ_Crit) { "CRITICAL" } elseif ($avgDiskQ -ge $T_DiskQ_Warn)  { "WARNING" } else { "OK" }
    $pageStatus = if ($avgPage  -ge $T_PageFault)  { "WARNING"  } else { "OK" }

    return [PSCustomObject]@{
        AvgCPUPct       = $avgCPU
        MaxCPUPct       = $maxCPU
        P85CPUPct       = $p85CPU
        AvgRAMAvailGB   = $avgRAMGB
        MinRAMAvailGB   = $minRAMGB
        AvgDiskQueue    = $avgDiskQ
        MaxDiskQueue    = $maxDiskQ
        AvgDiskPct      = $avgDiskPct
        AvgPageFaultSec = $avgPageF
        AvgPageSec      = $avgPage
        AvgCommitPct    = $avgCommPct
        DiskReadMBs     = $avgDiskR
        DiskWriteMBs    = $avgDiskW
        DiskLatReadMs   = $avgLatR
        DiskLatWriteMs  = $avgLatW
        NetTotalMBs     = $avgNetMB
        NetRxMBs        = $avgNetRxMB
        NetTxMBs        = $avgNetTxMB
        CtxSwitchesSec  = $avgCtx
        SysProcQueueLen = $avgSysQ
        SampleCount     = $MaxSamples
        SampleDuration  = "10 minutes"
        CPUStatus       = $cpuStatus
        RAMStatus       = $ramStatus
        DiskStatus      = $diskStatus
        PageStatus      = $pageStatus
        TopCPUProcs     = $topCPU
        TopRAMProcs     = $topRAM
        TopDiskProcs    = $topDisk
        NetConnections  = $netConns
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 3 — OFFICE WORKLOAD PROCESS CHECK
# ─────────────────────────────────────────────────────────────────────────────
function Get-WorkloadProcesses($appThresholds) {
    $targets = @(
        @{ Name="Outlook (Classic)"; Process="OUTLOOK";      Alt=$null },
        @{ Name="Outlook (New)";     Process="olk";           Alt="Microsoft.Outlook" },
        @{ Name="Edge";              Process="msedge";        Alt=$null },
        @{ Name="Chrome";            Process="chrome";        Alt=$null },
        @{ Name="FACTENG";           Process="FACTENG";       Alt="FACTERPNG" },
        @{ Name="NAV/ERP";           Process="nav";           Alt="dynamics" },
        @{ Name="OneDrive";          Process="OneDrive";      Alt=$null },
        @{ Name="Kaspersky";         Process="avp";           Alt=$null },
        @{ Name="Word";              Process="WINWORD";       Alt=$null },
        @{ Name="Excel";             Process="EXCEL";         Alt=$null },
        @{ Name="Teams";             Process="ms-teams";      Alt=$null },
        @{ Name="Adobe Acrobat";     Process="Acrobat";       Alt="AcroRd32" },
        @{ Name="FACT ERP";          Process="FACTERPNG";     Alt="FACT" }
    )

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
            $procKeyBase = $t.Process.ToLower()
            $cpuPct = [math]::Round(($cpuPctMap.GetEnumerator() |
                Where-Object { $_.Key -match "^$([regex]::Escape($procKeyBase))" } |
                Measure-Object Value -Sum).Sum, 1)
            if ($cpuPct -lt 0) { $cpuPct = 0 }

            $statusLabel = "Running"
            if ($t.Name -eq "Outlook (Classic)") {
                $exePath = ($procs | Select-Object -First 1).Path
                $version = if ($exePath -and (Test-Path $exePath)) {
                    (Get-Item $exePath -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
                } else { "Unknown" }
                $statusLabel = "Running — v$version"
            }
            if ($t.Name -eq "Outlook (New)") { $statusLabel = "Running — New Outlook" }
            if ($t.Name -eq "Adobe Acrobat") {
                $exePath = ($procs | Select-Object -First 1).Path
                $version = if ($exePath -and (Test-Path $exePath)) {
                    (Get-Item $exePath -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
                } else { "Unknown" }
                $prodName = if ($exePath -and (Test-Path $exePath)) {
                    (Get-Item $exePath -ErrorAction SilentlyContinue).VersionInfo.ProductName
                } else { "Acrobat" }
                $edition = if ($prodName -match "Reader") { "Reader" } else { "Pro" }
                $statusLabel = "Running — $edition v$version"
            }
            if ($t.Name -eq "FACT ERP") { $statusLabel = "Running — FACT ERP" }

            $thr       = if ($appThresholds -and $appThresholds.ContainsKey($t.Name)) { $appThresholds[$t.Name] } else { $null }
            $cpuThr    = if ($thr) { $thr.CPU_Pct } else { $null }
            $ramThr    = if ($thr) { $thr.RAM_MB  } else { $null }
            $cpuOver   = if ($cpuThr -and $cpuPct -gt $cpuThr)    { $true } else { $false }
            $ramOver   = if ($ramThr -and $totalRAM -gt $ramThr)   { $true } else { $false }
            $appStatus = if ($cpuOver -and $ramOver) { "HIGH CPU+RAM" } elseif ($cpuOver) { "HIGH CPU" } elseif ($ramOver) { "HIGH RAM" } else { "Within Threshold" }

            [PSCustomObject]@{
                App       = $t.Name
                Running   = $true
                Instances = $count
                CPU_Pct   = $cpuPct
                RAM_MB    = $totalRAM
                CPU_Thr   = $cpuThr
                RAM_Thr   = $ramThr
                CPU_Over  = $cpuOver
                RAM_Over  = $ramOver
                AppStatus = $appStatus
                Status    = $statusLabel
            }
        } else {
            [PSCustomObject]@{
                App       = $t.Name
                Running   = $false
                Instances = 0
                CPU_Pct   = 0
                RAM_MB    = 0
                CPU_Thr   = $null
                RAM_Thr   = $null
                CPU_Over  = $false
                RAM_Over  = $false
                AppStatus = "Not Running"
                Status    = "Not Running"
            }
        }
    }

    $edgeProcs    = Get-Process -Name "msedge" -ErrorAction SilentlyContinue
    $edgeTabCount = if ($edgeProcs) { ($edgeProcs | Where-Object { $_.MainWindowTitle -ne "" }).Count } else { 0 }
    $chromeProcs    = Get-Process -Name "chrome" -ErrorAction SilentlyContinue
    $chromeTabCount = if ($chromeProcs) { ($chromeProcs | Where-Object { $_.MainWindowTitle -ne "" }).Count } else { 0 }

    return @{ Processes = $results; EdgeTabs = $edgeTabCount; ChromeTabs = $chromeTabCount; LaunchLog = @() }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 4 — MONTHLY CRASH & RESOURCE FAILURE EVENTS (Last 30 Days)
# ─────────────────────────────────────────────────────────────────────────────
function Get-WeeklyCrashReport {
    if (-not $Silent) { Write-Host "[*] Scanning Event Logs for last 30 days..." -ForegroundColor Cyan }

    $events = @()

    $critSystem = Get-WinEvent -FilterHashtable @{ LogName='System'; Level=1,2; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
    foreach ($e in $critSystem) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "System Error/Critical"
            Source   = $e.ProviderName
            EventID  = $e.Id
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    $appCrash = Get-WinEvent -FilterHashtable @{ LogName='Application'; Level=1,2; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
    foreach ($e in $appCrash) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "Application Error"
            Source   = $e.ProviderName
            EventID  = $e.Id
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    $memWarn = Get-WinEvent -FilterHashtable @{ LogName='System'; Id=2004; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
    foreach ($e in $memWarn) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "LOW MEMORY WARNING"
            Source   = "Resource-Exhaustion-Detector"
            EventID  = 2004
            Message  = "Windows detected low memory. Processes terminated or throttled."
        }
    }

    $kernelPower = Get-WinEvent -FilterHashtable @{ LogName='System'; ProviderName='Microsoft-Windows-Kernel-Power'; Id=41; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
    foreach ($e in $kernelPower) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "UNEXPECTED SHUTDOWN (Kernel-Power 41)"
            Source   = "Kernel-Power"
            EventID  = 41
            Message  = "System rebooted without clean shutdown — possible crash/freeze/power loss."
        }
    }

    $bsod = Get-WinEvent -FilterHashtable @{ LogName='System'; Id=1001; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
    foreach ($e in $bsod) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "BLUE SCREEN / BUGCHECK"
            Source   = "BugCheck"
            EventID  = 1001
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    $diskErr = Get-WinEvent -FilterHashtable @{ LogName='System'; ProviderName='disk'; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
    foreach ($e in $diskErr) {
        $events += [PSCustomObject]@{
            Time     = $e.TimeCreated
            Category = "DISK ERROR"
            Source   = "disk"
            EventID  = $e.Id
            Message  = ($e.Message -replace '\s+', ' ').Substring(0, [Math]::Min(200, $e.Message.Length))
        }
    }

    $appHang = Get-WinEvent -FilterHashtable @{ LogName='Application'; Id=1002; StartTime=$WeekAgo } -ErrorAction SilentlyContinue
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
    $summary = [PSCustomObject]@{
        TotalEvents         = $sorted.Count
        BSODs               = ($sorted | Where-Object { $_.EventID -eq 1001 }).Count
        UnexpectedShutdowns = ($sorted | Where-Object { $_.EventID -eq 41 }).Count
        LowMemoryWarnings   = ($sorted | Where-Object { $_.EventID -eq 2004 }).Count
        AppHangs            = ($sorted | Where-Object { $_.EventID -eq 1002 }).Count
        DiskErrors          = ($sorted | Where-Object { $_.Category -eq "DISK ERROR" }).Count
        AppCrashes          = ($sorted | Where-Object { $_.Category -eq "Application Error" }).Count
        SystemErrors        = ($sorted | Where-Object { $_.Category -eq "System Error/Critical" }).Count
    }

    return @{ Events = $sorted; Summary = $summary }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 5 — OVERALL HEALTH VERDICT + 2-YEAR FITNESS ASSESSMENT
# ─────────────────────────────────────────────────────────────────────────────
function Get-HealthVerdict($perf, $crash, $sysInfo, $batteryData) {
    $issues       = @()
    $ramIssues    = @()
    $crashIssues  = @()
    $perfIssues   = @()
    $fitnessScore = 100

    if ($perf.CPUStatus  -eq "CRITICAL") { $perfIssues  += "CPU critically overloaded ($($perf.AvgCPUPct)%)";         $fitnessScore -= 20 }
    if ($perf.CPUStatus  -eq "WARNING")  { $perfIssues  += "CPU under high load ($($perf.AvgCPUPct)%)";               $fitnessScore -= 10 }
    if ($perf.DiskStatus -eq "CRITICAL") { $perfIssues  += "Disk queue critically high ($($perf.AvgDiskQueue))";      $fitnessScore -= 20 }
    if ($perf.DiskStatus -eq "WARNING")  { $perfIssues  += "Disk queue elevated ($($perf.AvgDiskQueue))";             $fitnessScore -= 10 }

    if ($perf.RAMStatus  -eq "CRITICAL") { $ramIssues   += "Available RAM critically low ($($perf.AvgRAMAvailGB) GB free during workload)"; $fitnessScore -= 25 }
    if ($perf.RAMStatus  -eq "WARNING")  { $ramIssues   += "Available RAM low ($($perf.AvgRAMAvailGB) GB free during workload)";            $fitnessScore -= 15 }
    if ($sysInfo.RAMTotal -lt 8)         { $ramIssues   += "Only $($sysInfo.RAMTotal) GB total RAM — critically insufficient for workload";  $fitnessScore -= 40 }
    elseif ($sysInfo.RAMTotal -lt 14.5)  { $ramIssues   += "$($sysInfo.RAMTotal) GB total RAM — below 16 GB minimum (physical ~15 GB device shows as $($sysInfo.RAMTotal) GB usable)"; $fitnessScore -= 15 }

    if ($crash.Summary.DiskErrors -ge 10)    { $crashIssues += "$($crash.Summary.DiskErrors) disk error(s) in 30 days — STORAGE FAILURE: Replace drive immediately"; $fitnessScore -= 20 }
    elseif ($crash.Summary.DiskErrors -ge 5) { $crashIssues += "$($crash.Summary.DiskErrors) disk error(s) in 30 days — Replace drive soon"; $fitnessScore -= 15 }
    elseif ($crash.Summary.DiskErrors -gt 0) { $crashIssues += "$($crash.Summary.DiskErrors) disk error(s) in 30 days — Monitor storage health"; $fitnessScore -= 10 }
    
    $storageType = "Unknown"
    $diskModel = ""
    try {
        $diskInfo = Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($diskInfo) {
            $diskModel = $diskInfo.Model -replace '\s+', ' '
            if ($diskModel -match "NVMe|M\.2|PCIe") {
                $storageType = if ($perf.DiskLatReadMs -and $perf.DiskLatReadMs -lt 0.5) { "NVMe" } else { "PCIe" }
            } elseif ($diskModel -match "SSD|Solid State|Kingston|Samsung 870|Intel 660p") {
                $storageType = "SATA SSD"
            } elseif ($perf.DiskLatReadMs -and $perf.DiskLatReadMs -gt 5) {
                $storageType = "HDD"
            } else {
                $storageType = "SSD"
            }
        } else {
            if ($perf.DiskLatReadMs -and $perf.DiskLatReadMs -gt 10) { $storageType = "HDD" }
            elseif ($perf.DiskLatReadMs -and $perf.DiskLatReadMs -lt 1) { $storageType = "NVMe" }
            else { $storageType = "SATA SSD" }
        }
    } catch { $storageType = "Unknown" }

    $fitnessScore = [Math]::Max(0, $fitnessScore)
    $issues = $perfIssues + $ramIssues + $crashIssues

    $twoYearRating = if ($fitnessScore -ge 85) {
        @{ Label="✅ GOOD FOR 2 YEARS";  Color="#27ae60"; Detail="Device performs well under current workload. No major upgrades needed for the next 2 years." }
    } elseif ($fitnessScore -ge 65) {
        @{ Label="⚠️ REVIEW NEEDED";     Color="#e67e22"; Detail="Device can handle current workload but shows strain. RAM upgrade or SSD replacement recommended within 12 months to remain viable for 2 years." }
    } elseif ($fitnessScore -ge 40) {
        @{ Label="🔴 UPGRADE SOON";      Color="#e67e22"; Detail="Device is struggling under current workload. Upgrade RAM and/or storage within 6 months. Not recommended for 2-year planning without intervention." }
    } else {
        @{ Label="❌ END OF LIFE";       Color="#e74c3c"; Detail="Device cannot sustain current workload reliably. Critically low resources — prioritise for replacement or major upgrade." }
    }

    $verdict = if ($fitnessScore -ge 85) { "PASS" }
               elseif ($fitnessScore -ge 65) { "NEEDS ATTENTION" }
               else { "FAIL" }

    $hwRecs = @()
    if ($sysInfo.RAMTotal -lt 14.5)      { $hwRecs += "🧠 RAM: Upgrade to 16 GB — below minimum threshold (current: $($sysInfo.RAMTotal) GB)" }
    elseif ($sysInfo.RAMTotal -lt 8)     { $hwRecs += "🧠 RAM: Critically insufficient — $($sysInfo.RAMTotal) GB detected, 16 GB required" }
    
    if ($crash.Summary.DiskErrors -gt 0) {
        if ($storageType -eq "HDD") {
            $hwRecs += "💾 STORAGE FAILURE: $($crash.Summary.DiskErrors) disk errors on HDD — Replace with SATA SSD (256GB min) immediately"
            $hwRecs += "💾 UPGRADE PATH: HDD → SATA SSD (current) → NVMe SSD (within 12 months)"
        } elseif ($storageType -eq "SATA SSD") {
            $hwRecs += "💾 STORAGE FAILURE: $($crash.Summary.DiskErrors) disk errors on SATA SSD — Replace with NVMe SSD (256GB min)"
        } elseif ($storageType -in @("NVMe", "PCIe")) {
            $hwRecs += "💾 STORAGE FAILURE: $($crash.Summary.DiskErrors) disk errors detected on $storageType — Replace drive immediately"
        } else {
            $hwRecs += "💾 STORAGE FAILURE: $($crash.Summary.DiskErrors) disk errors detected — Storage type: $storageType — Replace immediately"
        }
    } elseif ($perf.DiskStatus -eq "CRITICAL" -or ($perf.DiskLatReadMs -and $perf.DiskLatReadMs -gt 15)) {
        if ($storageType -eq "HDD") {
            $hwRecs += "💾 STORAGE SLOW: HDD latency is $($perf.DiskLatReadMs)ms (HDD threshold: >10ms)"
            $hwRecs += "💾 UPGRADE: HDD → SATA SSD (256GB) → NVMe SSD for optimal performance"
        } elseif ($storageType -eq "SATA SSD") {
            $hwRecs += "💾 STORAGE IMPROVING: SATA SSD latency is $($perf.DiskLatReadMs)ms (acceptable but aging)"
            $hwRecs += "💾 PLAN: Upgrade to NVMe SSD within 6-12 months for better performance"
        }
    }
    
    if ($perf.RAMStatus -eq "CRITICAL" -and $sysInfo.RAMTotal -ge 14.5) {
        $hwRecs += "⚠️ RAM: Available RAM critically low under load — consider workload optimisation"
    }

    # ── Battery recommendations (laptops only — skip N/A sentinel) ──
    foreach ($b in $batteryData) {
        if ($b.IsNA) { continue }   # desktop sentinel — skip
        if ($null -eq $b.HealthPct) { continue }
        if ($b.HealthPct -lt 40) {
            $hwRecs += "🔋 BATTERY CRITICAL: $($b.HealthPct)% health — Replace battery immediately"
            $fitnessScore -= 10
        } elseif ($b.HealthPct -lt 60) {
            $hwRecs += "🔋 BATTERY POOR: $($b.HealthPct)% health — Replace battery within 3 months"
            $fitnessScore -= 5
        } elseif ($b.HealthPct -lt 80) {
            $hwRecs += "🔋 BATTERY FAIR: $($b.HealthPct)% health — Plan battery replacement within 12 months"
        }
    }

    $color = switch ($verdict) { "PASS" { "#27ae60" } "FAIL" { "#e74c3c" } default { "#e67e22" } }

    return @{
        Verdict           = $verdict
        Color             = $color
        Issues            = $issues
        PerfIssues        = $perfIssues
        RAMIssues         = $ramIssues
        CrashIssues       = $crashIssues
        FitnessScore      = $fitnessScore
        TwoYearRating     = $twoYearRating
        HWRecommendations = $hwRecs
        StorageType       = $storageType
        DiskModel         = $diskModel
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 6 — HTML REPORT GENERATOR
# ─────────────────────────────────────────────────────────────────────────────
function New-HTMLReport($sysInfo, $perf, $workload, $crash, $verdict, $smartData, $batteryData) {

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

    # ── Device type badge for System Info ──
    $deviceTypeBadgeColor = if ($sysInfo.IsLaptop) { "#1565c0" } else { "#2e7d32" }
    $deviceTypeIcon       = if ($sysInfo.IsLaptop) { "💻" }      else { "🖥️" }
    $deviceTypeBadgeHTML  = "<span style='background:$deviceTypeBadgeColor;color:white;padding:3px 12px;border-radius:12px;font-size:12px;font-weight:bold'>$deviceTypeIcon $($sysInfo.DeviceType)</span> <span style='color:#95a5a6;font-size:11px'>detected via: $($sysInfo.DetectionMethod)</span>"

    # ── Disk rows ──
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

    # ── SMART rows ──
    $smartRows = ""
    foreach ($s in $smartData) {
        $tempStr    = if ($s.TempC)         { "$($s.TempC)°C $(if($s.TempC -gt 55){'⚠️ HOT'}elseif($s.TempC -gt 45){'Warm'}else{'OK'})" } else { "—" }
        $reallocStr = if ($s.ReallocSectors -gt 0) { "<span style='color:#e74c3c;font-weight:bold'>$($s.ReallocSectors) ⚠️</span>" } else { "<span style='color:#27ae60'>0 ✓</span>" }
        $pendingStr = if ($s.PendingSectors  -gt 0) { "<span style='color:#e74c3c;font-weight:bold'>$($s.PendingSectors) ⚠️</span>" } else { "<span style='color:#27ae60'>0 ✓</span>" }
        $uncorrStr  = if ($s.Uncorrectable   -gt 0) { "<span style='color:#e74c3c;font-weight:bold'>$($s.Uncorrectable) ⚠️</span>" } else { "<span style='color:#27ae60'>0 ✓</span>" }
        $wearCell   = if ($s.WearStr -ne "—") { "<span style='color:$($s.WearColor);font-weight:bold'>$($s.WearStr)</span>" } else { "—" }
        $failCell   = if ($s.FailurePredicted) { "<span style='color:#e74c3c;font-weight:800'>⚠️ YES — Replace ASAP</span>" } else { "<span style='color:#27ae60'>No</span>" }
        $smartRows += "<tr>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'><b>$($s.Model)</b><br><span style='color:#7f8c8d;font-size:11px'>$($s.Serial) &nbsp;·&nbsp; $($s.MediaType) &nbsp;·&nbsp; $($s.SizeGB) GB</span></td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold;color:$($s.HealthColor)'>$($s.Health)</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$failCell</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$tempStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($s.PowerOnStr)</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$reallocStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$pendingStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$uncorrStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$wearCell</td>
        </tr>"
    }
    if (-not $smartRows) {
        $smartRows = "<tr><td colspan='9' style='padding:12px;color:#7f8c8d;text-align:center'>SMART data not available — requires admin privileges or WMI access</td></tr>"
    }

    # ─────────────────────────────────────────────────────────────────────────
    # BATTERY SECTION — 3 rendering paths:
    #   [A] Desktop:  N/A panel with grey styling + detection explanation
    #   [B] Laptop, no battery detected: warning panel (WMI miss)
    #   [C] Laptop, battery found: full detail table
    # ─────────────────────────────────────────────────────────────────────────
    $batterySection = ""

    # Check if first entry is the desktop N/A sentinel
    $isDesktopNA = ($batteryData.Count -gt 0 -and $batteryData[0].IsNA -and $batteryData[0].Name -eq "N/A")

    if ($isDesktopNA) {
        # ── [A] Desktop: styled N/A panel ──
        $detMethod = $batteryData[0].DetectionMethod
        $batterySection = @"
  <!-- BATTERY HEALTH — DESKTOP N/A -->
  <div class="section">
    <h2>🔋 Battery Health</h2>
    <div style="display:flex;align-items:center;gap:16px;padding:18px 24px;background:#f8f9fa;border-radius:10px;border-left:6px solid #95a5a6">
      <div style="font-size:40px">🖥️</div>
      <div>
        <div style="font-size:16px;font-weight:bold;color:#555;margin-bottom:4px">
          N/A — Desktop Device
        </div>
        <div style="font-size:13px;color:#7f8c8d;margin-bottom:6px">
          Battery health check is not applicable for desktop computers.
        </div>
        <div style="font-size:12px;color:#95a5a6">
          Detection method: <em>$detMethod</em> &nbsp;|&nbsp;
          Device name: <strong>$PCName</strong>
        </div>
      </div>
      <div style="margin-left:auto">
        <span style="background:#95a5a6;color:white;padding:6px 18px;border-radius:20px;font-size:13px;font-weight:bold">NOT APPLICABLE</span>
      </div>
    </div>
  </div>
"@
    } else {
        # ── [B/C] Laptop path — build battery rows ──
        $batteryRows = ""
        foreach ($b in $batteryData) {
            if ($b.IsNA) { continue }

            # Handle "not detected by WMI" case [B]
            if ($b.Name -eq "Battery Not Detected") {
                $batteryRows += "<tr><td colspan='9' style='padding:16px;background:#fff8e1;color:#e67e22;text-align:center;font-weight:bold'>
                    ⚠️ Laptop confirmed but no battery detected by WMI — Battery may be disconnected, replaced, or driver missing.<br>
                    <span style='font-size:12px;font-weight:normal;color:#7f8c8d'>Run <code>powercfg /batteryreport</code> from an admin command prompt for detailed info.</span>
                </td></tr>"
                continue
            }

            # Full battery row [C]
            $hpct    = if ($null -ne $b.HealthPct)  { "$($b.HealthPct)%" } else { "—" }
            $des     = if ($b.DesignCapMAh)          { "$($b.DesignCapMAh) mWh" } else { "—" }
            $ful     = if ($b.FullCapMAh)            { "$($b.FullCapMAh) mWh" } else { "—" }
            $cyc     = if ($null -ne $b.CycleCount)  { $b.CycleCount } else { "—" }
            $chg     = if ($null -ne $b.ChargePct)   { "$($b.ChargePct)%" } else { "—" }
            $barW    = if ($null -ne $b.HealthPct)   { [math]::Min($b.HealthPct, 100) } else { 0 }

            $batteryRows += "<tr>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>
                  <b>$($b.Name)</b><br>
                  <span style='color:#7f8c8d;font-size:11px'>Chemistry: $($b.Chemistry) &nbsp;·&nbsp; Manufactured: $($b.MfgDate)</span>
                </td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'><span style='color:$($b.HealthColor);font-weight:bold'>$($b.StatusText)</span></td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>$chg</td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>
                    <div style='display:flex;align-items:center;gap:8px'>
                        <div style='background:#ecf0f1;border-radius:6px;height:14px;width:100px'>
                            <div style='background:$($b.HealthColor);width:$($barW)%;height:100%;border-radius:6px'></div>
                        </div>
                        <span style='color:$($b.HealthColor);font-weight:bold'>$hpct</span>
                    </div>
                </td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>$des</td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>$ful</td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>$cyc</td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1'>$($b.RuntimeStr)</td>
                <td style='padding:10px 12px;border-bottom:1px solid #ecf0f1;font-size:12px;color:$($b.HealthColor)'>$($b.HealthRating)</td>
            </tr>"
        }

        $batterySection = @"
  <!-- BATTERY HEALTH — LAPTOP -->
  <div class="section">
    <h2>🔋 Battery Health <span style='font-size:13px;background:#1565c0;color:white;padding:2px 12px;border-radius:12px;margin-left:8px;vertical-align:middle;font-weight:normal'>💻 LAPTOP</span></h2>
    <p style="color:#7f8c8d;font-size:13px;margin-top:-8px">
      Battery wear is normal — &gt;80% health = Good &nbsp;|&nbsp; 60-80% = Replace within 12 months &nbsp;|&nbsp; &lt;60% = Replace soon
    </p>
    <table>
      <tr>
        <th>Battery</th><th>Status</th><th>Current Charge</th>
        <th>Health (Wear %)</th><th>Design Capacity</th><th>Full Charge Capacity</th>
        <th>Cycle Count</th><th>Est. Runtime</th><th>Assessment</th>
      </tr>
      $batteryRows
    </table>
  </div>
"@
    }

    # ── Resource monitor rows ──
    $resmonCPURows = ""
    if ($perf.TopCPUProcs) {
        foreach ($p in $perf.TopCPUProcs) {
            $ramMB = [math]::Round($p.WorkingSetPrivate / 1MB, 1)
            $cpuC  = if ($p.PercentProcessorTime -ge 40) { "#e74c3c" } elseif ($p.PercentProcessorTime -ge 15) { "#e67e22" } else { "#27ae60" }
            $resmonCPURows += "<tr><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.Name)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d'>$($p.IDProcess)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold;color:$cpuC'>$($p.PercentProcessorTime)%</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$ramMB MB</td></tr>"
        }
    } else { $resmonCPURows = "<tr><td colspan='4' style='padding:10px;color:#7f8c8d'>No data collected</td></tr>" }

    $resmonRAMRows = ""
    if ($perf.TopRAMProcs) {
        foreach ($p in $perf.TopRAMProcs) {
            $rc = if ($p.RAM_MB -ge 500) { "#e74c3c" } elseif ($p.RAM_MB -ge 200) { "#e67e22" } else { "#27ae60" }
            $resmonRAMRows += "<tr><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.Name)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d'>$($p.Id)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold;color:$rc'>$($p.RAM_MB) MB</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.Private_MB) MB</td></tr>"
        }
    } else { $resmonRAMRows = "<tr><td colspan='4' style='padding:10px;color:#7f8c8d'>No data collected</td></tr>" }

    $resmonDiskRows = ""
    if ($perf.TopDiskProcs) {
        foreach ($p in $perf.TopDiskProcs) {
            $resmonDiskRows += "<tr><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.Name)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.ReadKBs)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.WriteKBs)</td></tr>"
        }
    } else { $resmonDiskRows = "<tr><td colspan='3' style='padding:10px;color:#7f8c8d'>No data collected</td></tr>" }

    $resmonNetRows = ""
    if ($perf.NetConnections) {
        foreach ($p in $perf.NetConnections) {
            $resmonNetRows += "<tr><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.Process)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d'>$($p.PID)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($p.Connections)</td></tr>"
        }
    } else { $resmonNetRows = "<tr><td colspan='3' style='padding:10px;color:#7f8c8d'>No data collected</td></tr>" }

    # ── Process / workload rows ──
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
            $cpuColor = if ($p.CPU_Over) { "#e74c3c" } elseif ($p.CPU_Pct -ge ($p.CPU_Thr * 0.75)) { "#e67e22" } else { "#27ae60" }
            $ramColor = if ($p.RAM_Over) { "#e74c3c" } elseif ($p.RAM_MB -ge ($p.RAM_Thr * 0.75)) { "#e67e22" } else { "#27ae60" }
            $cpuThrStr = if ($p.CPU_Thr) { "$($p.CPU_Thr)%" } else { "—" }
            $ramThrStr = if ($p.RAM_Thr) { "$($p.RAM_Thr) MB" } else { "—" }
            $cpuStr = "<div style='display:flex;align-items:center;gap:6px'><div style='background:#ecf0f1;border-radius:4px;height:12px;width:80px;flex-shrink:0'><div style='background:$cpuColor;width:$($cpuBarW)%;height:100%;border-radius:4px'></div></div><span style='font-size:12px;color:$cpuColor'>$($p.CPU_Pct)%</span></div>"
            $thrBadgeColor = switch ($p.AppStatus) { "HIGH CPU+RAM" { "#e74c3c" } "HIGH CPU" { "#e67e22" } "HIGH RAM" { "#e67e22" } default { "#27ae60" } }
            $thrBadge = "<span style='background:$thrBadgeColor;color:white;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:bold'>$($p.AppStatus)</span>"
        } else {
            $cpuStr    = "—"
            $cpuThrStr = "—"
            $ramThrStr = "—"
            $ramColor  = "inherit"
            $thrBadge  = "<span style='background:#95a5a6;color:white;padding:2px 8px;border-radius:10px;font-size:11px'>Not Running</span>"
        }

        $procRows += "<tr>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$($p.App)</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$badge</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;text-align:center'>$instStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$cpuStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-size:12px;color:#7f8c8d'>$cpuThrStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:$ramColor'>$ramStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-size:12px;color:#7f8c8d'>$ramThrStr</td>
            <td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>$thrBadge</td></tr>"
    }

    $gtCPUCap   = [Math]::Min($totalCPUAll, 100)
    $gtCPUColor = if ($totalCPUAll -ge 80) { "#e74c3c" } elseif ($totalCPUAll -ge 50) { "#e67e22" } else { "#27ae60" }
    $gtRAMColor = if ($totalRAMAll -ge ($sysInfo.RAMTotal * 1024 * 0.85)) { "#e74c3c" } elseif ($totalRAMAll -ge ($sysInfo.RAMTotal * 1024 * 0.65)) { "#e67e22" } else { "#27ae60" }
    $gtRAMPct   = if ($sysInfo.RAMTotal -gt 0) { [math]::Round(($totalRAMAll / ($sysInfo.RAMTotal * 1024)) * 100, 1) } else { 0 }
    $procRows  += "<tr style='background:#f0f4ff;font-weight:bold'>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9' colspan='3'>📊 GRAND TOTAL — All Monitored Apps</td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9'>
            <div style='display:flex;align-items:center;gap:6px'>
                <div style='background:#ecf0f1;border-radius:4px;height:14px;width:80px;flex-shrink:0'>
                  <div style='background:$gtCPUColor;width:$($gtCPUCap)%;height:100%;border-radius:4px'></div>
                </div>
                <span style='color:$gtCPUColor'>$($totalCPUAll)%</span>
            </div>
        </td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9;color:#7f8c8d;font-size:12px'>—</td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9;color:$gtRAMColor'>$($totalRAMAll) MB</td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9;color:#7f8c8d;font-size:12px'>$gtRAMPct% of $($sysInfo.RAMTotal) GB</td>
        <td style='padding:10px 12px;border-top:2px solid #c5cae9'></td></tr>"

    $launchRows = ""
    foreach ($l in $workload.LaunchLog) {
        $lColor = if ($l.Success) { "#27ae60" } else { "#e67e22" }
        $lIcon  = if ($l.Action -eq "Already Running") { "✅" } elseif ($l.Success) { "🚀" } else { "⚠️" }
        $launchRows += "<tr><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1'>$($l.App)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;color:$lColor'>$lIcon $($l.Action)</td><td style='padding:6px 12px;border-bottom:1px solid #ecf0f1;font-size:11px;color:#7f8c8d'>$($l.Path)</td></tr>"
    }
    if (-not $launchRows) { $launchRows = "<tr><td colspan='3' style='padding:10px;color:#7f8c8d'>Launch log not available (CrashOnly mode or skipped)</td></tr>" }

    $crashRows = ""
    $maxRows = [Math]::Min(50, $crash.Events.Count)
    for ($i = 0; $i -lt $maxRows; $i++) {
        $e = $crash.Events[$i]
        $catColor = switch -Wildcard ($e.Category) {
            "*BSOD*"       { "#e74c3c" }
            "*SHUTDOWN*"   { "#e74c3c" }
            "*LOW MEMORY*" { "#e67e22" }
            "*HANG*"       { "#e67e22" }
            "*DISK*"       { "#e67e22" }
            default        { "#7f8c8d" }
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

    # ── Verdict issue HTML ──
    $verdictPerfHTML  = ""
    $verdictRAMHTML   = ""
    $verdictCrashHTML = ""
    $verdictNoneHTML  = ""
    if ($verdict.PerfIssues.Count -gt 0) {
        $items = ($verdict.PerfIssues | ForEach-Object { "<li style='margin:2px 0'>$_</li>" }) -join ""
        $verdictPerfHTML = "<p style='margin:6px 0 2px 0;color:white;font-weight:bold;font-size:13px'>⚡ Performance:</p><ul style='margin:2px 0 6px 0;padding-left:20px'>$items</ul>"
    }
    if ($verdict.RAMIssues.Count -gt 0) {
        $items = ($verdict.RAMIssues | ForEach-Object { "<li style='margin:2px 0'>$_</li>" }) -join ""
        $verdictRAMHTML = "<p style='margin:6px 0 2px 0;color:white;font-weight:bold;font-size:13px'>🧠 Memory:</p><ul style='margin:2px 0 6px 0;padding-left:20px'>$items</ul>"
    }
    if ($verdict.CrashIssues.Count -gt 0) {
        $items = ($verdict.CrashIssues | ForEach-Object { "<li style='margin:2px 0'>$_</li>" }) -join ""
        $verdictCrashHTML = "<p style='margin:6px 0 2px 0;color:white;font-weight:bold;font-size:13px'>🚨 Stability (last 30 days):</p><ul style='margin:2px 0 6px 0;padding-left:20px'>$items</ul>"
    }
    if ($verdict.Issues.Count -eq 0) {
        $verdictNoneHTML = "<ul style='margin:8px 0 0 0;padding-left:20px'><li style='color:white'>No issues detected</li></ul>"
    }

    # ── HW recommendations HTML ──
    $hwRecsHTML = ""
    if ($verdict.HWRecommendations.Count -gt 0) {
        $hwItems = ""
        foreach ($rec in $verdict.HWRecommendations) {
            $icon = if ($rec -match "RAM") { "🧠" } elseif ($rec -match "Storage|SSD|NVMe|HDD") { "💾" } elseif ($rec -match "BATTERY|Battery") { "🔋" } else { "🔧" }
            $hwItems += "<div style='display:flex;gap:10px;padding:10px 0;border-bottom:1px solid #ecf0f1'><span style='font-size:18px'>$icon</span><span style='font-size:13px;color:#2c3e50;line-height:1.5'>$rec</span></div>"
        }
        $hwRecsHTML = "<div style='background:white;border-radius:12px;padding:20px 28px;margin-bottom:24px;box-shadow:0 2px 8px rgba(0,0,0,0.06);border-left:6px solid #e67e22'><h3 style='margin:0 0 12px 0;font-size:15px;color:#e67e22'>🔧 Hardware Upgrade Recommendations</h3>$hwItems<div style='margin-top:12px;font-size:11px;color:#7f8c8d'>Upgrade priority: RAM first → SATA SSD → NVMe SSD for best cost-performance outcome</div></div>"
    } else {
        $hwRecsHTML = "<div style='background:white;border-radius:12px;padding:16px 28px;margin-bottom:24px;box-shadow:0 2px 8px rgba(0,0,0,0.06);border-left:6px solid #27ae60'><span style='color:#27ae60;font-weight:bold'>✅ No hardware upgrades required</span><span style='color:#7f8c8d;font-size:13px;margin-left:8px'>Device meets hardware requirements for current workload</span></div>"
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
    $verdictPerfHTML
    $verdictRAMHTML
    $verdictCrashHTML
    $verdictNoneHTML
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
  $hwRecsHTML

  <!-- SYSTEM INFO — Device Type field added -->
  <div class="section">
    <h2>🖥️ System Information</h2>
    <div class="grid-2">
      <div>
        <div class="info-item"><div class="info-label">Computer Name</div><div class="info-value">$($sysInfo.PCName)</div></div>
        <div class="info-item">
          <div class="info-label">Device Type</div>
          <div class="info-value">$deviceTypeBadgeHTML</div>
        </div>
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

  <!-- SMART DRIVE HEALTH -->
  <div class="section">
    <h2>🩺 SMART Drive Health</h2>
    <p style="color:#7f8c8d;font-size:13px;margin-top:-8px">Reallocated/Pending/Uncorrectable sectors &gt; 0 indicate failing storage — replace drive immediately</p>
    <table>
      <tr><th>Drive Model / Serial</th><th>Health</th><th>Failure Predicted</th><th>Temperature</th><th>Power-On Time</th><th>Reallocated Sectors</th><th>Pending Sectors</th><th>Uncorrectable</th><th>SSD Wear Level</th></tr>
      $smartRows
    </table>
  </div>

  $batterySection

  <!-- LIVE PERFORMANCE -->
  <div class="section">
    <h2>📊 Live Performance Snapshot — 10-Minute Average (200 samples @ 3s)</h2>
    <table>
      <tr><th>Metric</th><th>Average</th><th>Peak / Extra</th><th>Status</th><th>Threshold</th></tr>
      $(MetricRow "CPU Usage (Avg)" "$($perf.AvgCPUPct)%" $perf.CPUStatus "Warn >= $T_CPU_Warn% / Critical >= $T_CPU_Crit%")
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>CPU Usage (Peak / 85th Pct)</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.MaxCPUPct)% / $($perf.P85CPUPct)%</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>85th pct = sustained load indicator</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      $(MetricRow "Available RAM" "$($perf.AvgRAMAvailGB) GB" $perf.RAMStatus "Warn <= $T_RAM_Warn_GB GB / Critical <= $T_RAM_Crit_GB GB")
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>RAM — Minimum Available</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.MinRAMAvailGB) GB</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>Lowest point during 30-min window</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Memory Commit %</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.AvgCommitPct)%</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>&gt;90% = paging pressure</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      $(MetricRow "Disk Queue Length (Avg)" $perf.AvgDiskQueue $perf.DiskStatus "Warn >= $T_DiskQ_Warn / Critical >= $T_DiskQ_Crit")
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Disk Queue (Peak)</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.MaxDiskQueue)</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>Worst-case disk contention</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Disk % Busy Time</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.AvgDiskPct)%</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>&gt;80% = storage bottleneck</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Disk Read / Write</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.DiskReadMBs) MB/s &nbsp;/&nbsp; $($perf.DiskWriteMBs) MB/s</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>Informational</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Disk Latency Read / Write</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.DiskLatReadMs) ms &nbsp;/&nbsp; $($perf.DiskLatWriteMs) ms</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>&gt;20ms = HDD; &lt;1ms = NVMe</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      $(MetricRow "Page Faults/sec" $perf.AvgPageFaultSec $perf.PageStatus "Warn >= $T_PageFault")
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Network (Total / Rx / Tx)</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.NetTotalMBs) MB/s</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>Down $($perf.NetRxMBs) MB/s &nbsp; Up $($perf.NetTxMBs) MB/s</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Context Switches/sec</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.CtxSwitchesSec)</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>&gt;20000 = CPU scheduling pressure</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
      <tr><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'>Processor Queue Length</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;font-weight:bold'>$($perf.SysProcQueueLen)</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1;color:#7f8c8d;font-size:12px'>&gt;2 per core = CPU bottleneck</td><td style='padding:8px 12px;border-bottom:1px solid #ecf0f1'></td></tr>
    </table>
  </div>

  <!-- RESOURCE MONITOR DATA -->
  <div class="section">
    <h2>🔍 Resource Monitor Detail (resmon equivalent)</h2>
    <h3 style="font-size:14px;margin:0 0 10px 0;color:#1a237e">⚡ Top CPU Consuming Processes</h3>
    <table style="margin-bottom:20px">
      <tr><th>Process</th><th>PID</th><th>CPU %</th><th>Private RAM (MB)</th></tr>
      $resmonCPURows
    </table>
    <h3 style="font-size:14px;margin:0 0 10px 0;color:#1a237e">🧠 Top RAM Consuming Processes</h3>
    <table style="margin-bottom:20px">
      <tr><th>Process</th><th>PID</th><th>Working Set (MB)</th><th>Private (MB)</th></tr>
      $resmonRAMRows
    </table>
    <h3 style="font-size:14px;margin:0 0 10px 0;color:#1a237e">💾 Top Disk I/O Processes</h3>
    <table style="margin-bottom:20px">
      <tr><th>Process</th><th>Read (KB/s)</th><th>Write (KB/s)</th></tr>
      $resmonDiskRows
    </table>
    <h3 style="font-size:14px;margin:0 0 10px 0;color:#1a237e">🌐 Network Connections by Process</h3>
    <table>
      <tr><th>Process</th><th>PID</th><th>Active TCP Connections</th></tr>
      $resmonNetRows
    </table>
  </div>

  <!-- OFFICE WORKLOAD PROCESSES -->
  <div class="section">
    <h2>💼 Office Workload Processes — with Hardware Thresholds</h2>
    <p style="color:#7f8c8d;font-size:13px;margin-top:-8px">Edge estimated open windows: <strong>$($workload.EdgeTabs)</strong> &nbsp;|&nbsp; Chrome estimated open windows: <strong>$($workload.ChromeTabs)</strong></p>
    <p style="color:#7f8c8d;font-size:12px">CPU/RAM thresholds are adaptive — calculated as % of this device's physical $($sysInfo.CPUCores)-core CPU and $($sysInfo.RAMTotal) GB RAM</p>
    <table>
      <tr><th>Application</th><th>Status</th><th>Instances</th><th>CPU %</th><th>CPU Threshold</th><th>RAM Used</th><th>RAM Threshold</th><th>Assessment</th></tr>
      $procRows
    </table>
  </div>

  <!-- WORKLOAD LAUNCH LOG -->
  <div class="section">
    <h2>🚀 Workload Launch Log</h2>
    <p style="color:#7f8c8d;font-size:13px;margin-top:-8px">Apps that were already running are measured as-is. Apps not found open were launched automatically before the 10-minute measurement began.</p>
    <table>
      <tr><th>Application</th><th>Action Taken</th><th>Executable Path</th></tr>
      $launchRows
    </table>
  </div>

  <!-- MONTHLY CRASH SUMMARY -->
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
# SECTION 0B — WORKLOAD LAUNCHER & PRE-TEST APP CHECK
# ─────────────────────────────────────────────────────────────────────────────
$RequiredApps = [ordered]@{
    "Outlook (Classic)" = @{ Process = "OUTLOOK";  Alt = "olk"       }
    "Edge"              = @{ Process = "msedge";   Alt = $null       }
    "Chrome"            = @{ Process = "chrome";   Alt = $null       }
    "FACTENG"           = @{ Process = "FACTENG";  Alt = "FACTERPNG" }
    "Word"              = @{ Process = "WINWORD";  Alt = $null       }
    "Excel"             = @{ Process = "EXCEL";    Alt = $null       }
}

function Find-AppExecutable($appName) {
    $regRoots = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths"
    )
    $exeNames = @{
        "Outlook (Classic)" = @("OUTLOOK.EXE","outlook.exe")
        "Edge"              = @("msedge.exe","msedge")
        "Chrome"            = @("chrome.exe","chrome")
        "FACTENG"           = @("FACTENG.exe","FACTERPNG.exe","FACT.exe")
        "Word"              = @("WINWORD.EXE","winword.exe")
        "Excel"             = @("EXCEL.EXE","excel.exe")
    }
    if ($exeNames.ContainsKey($appName)) {
        foreach ($root in $regRoots) {
            foreach ($exe in $exeNames[$appName]) {
                $key = "$root\$exe"
                if (Test-Path $key) {
                    $val = (Get-ItemProperty $key -ErrorAction SilentlyContinue).'(default)'
                    if ($val -and (Test-Path $val)) { return $val }
                }
            }
        }
    }

    if ($exeNames.ContainsKey($appName)) {
        foreach ($exe in $exeNames[$appName]) {
            $found = Get-Command $exe -ErrorAction SilentlyContinue
            if ($found) { return $found.Source }
        }
    }

    $searchPaths = @{
        "Outlook (Classic)" = @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\OUTLOOK.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\OUTLOOK.EXE",
            "$env:ProgramFiles\Microsoft Office\Office16\OUTLOOK.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\Office16\OUTLOOK.EXE",
            "$env:LOCALAPPDATA\Microsoft\WindowsApps\OUTLOOK.EXE"
        )
        "Edge" = @(
            "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
            "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
            "$env:LOCALAPPDATA\Microsoft\Edge\Application\msedge.exe"
        )
        "Chrome" = @(
            "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
            "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
            "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe"
        )
        "FACTENG" = @(
            "C:\FACTENG\FACTENG.exe","C:\FACT\FACTENG.exe",
            "C:\Program Files\FACTENG\FACTENG.exe",
            "C:\FACTERPNG\FACTERPNG.exe","C:\FACT\FACTERPNG.exe",
            "D:\FACTENG\FACTENG.exe","D:\FACT\FACTENG.exe"
        )
        "Word" = @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\WINWORD.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\WINWORD.EXE",
            "$env:ProgramFiles\Microsoft Office\Office16\WINWORD.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\Office16\WINWORD.EXE"
        )
        "Excel" = @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\EXCEL.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\EXCEL.EXE",
            "$env:ProgramFiles\Microsoft Office\Office16\EXCEL.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\Office16\EXCEL.EXE"
        )
    }
    if ($searchPaths.ContainsKey($appName)) {
        foreach ($path in $searchPaths[$appName]) {
            if (Test-Path $path) { return $path }
        }
    }

    if ($appName -in @("Outlook (Classic)","Word","Excel")) {
        $exeFile = @{ "Outlook (Classic)"="OUTLOOK.EXE"; "Word"="WINWORD.EXE"; "Excel"="EXCEL.EXE" }[$appName]
        $dirs = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }
        foreach ($dir in $dirs) {
            $hit = Get-ChildItem -Path $dir -Filter $exeFile -Recurse -ErrorAction SilentlyContinue -Depth 6 | Select-Object -First 1
            if ($hit) { return $hit.FullName }
        }
    }

    if ($appName -eq "FACTENG") {
        $drives = (Get-PSDrive -PSProvider FileSystem | Where-Object { $_.Root -match '^[A-Z]:\\'}).Root
        foreach ($drive in $drives) {
            foreach ($exe in @("FACTENG.exe","FACTERPNG.exe")) {
                $hit = Get-ChildItem -Path $drive -Filter $exe -Recurse -ErrorAction SilentlyContinue -Depth 5 | Select-Object -First 1
                if ($hit) { return $hit.FullName }
            }
        }
    }

    return $null
}

function Start-WorkloadApps {
    param([switch]$Silent)

    if (-not $Silent) {
        Write-Host "`n============================================" -ForegroundColor Blue
        Write-Host "  WORKLOAD LAUNCHER — Pre-Test App Check" -ForegroundColor White
        Write-Host "============================================" -ForegroundColor Blue
        Write-Host "  Discovering app locations..." -ForegroundColor DarkCyan
    }

    $launchLog   = @()
    $anyLaunched = $false

    foreach ($appName in $RequiredApps.Keys) {
        $procName = $RequiredApps[$appName].Process
        $altName  = $RequiredApps[$appName].Alt

        $running = Get-Process -Name $procName -ErrorAction SilentlyContinue
        if (-not $running -and $altName) { $running = Get-Process -Name $altName -ErrorAction SilentlyContinue }

        if ($running) {
            if (-not $Silent) { Write-Host "  OK $appName — already running ($($running.Count) instance(s))" -ForegroundColor Green }
            $launchLog += [PSCustomObject]@{ App=$appName; Action="Already Running"; Path="—"; Success=$true }
            continue
        }

        if (-not $Silent) { Write-Host "  >> $appName — not running, searching..." -ForegroundColor DarkCyan }
        $exePath = Find-AppExecutable $appName

        if ($exePath) {
            try {
                Start-Process -FilePath $exePath -ErrorAction Stop
                $anyLaunched = $true
                if (-not $Silent) { Write-Host "  LAUNCHED $appName — $exePath" -ForegroundColor Cyan }
                $launchLog += [PSCustomObject]@{ App=$appName; Action="Launched"; Path=$exePath; Success=$true }
            } catch {
                if (-not $Silent) { Write-Host "  FAILED $appName — $exePath : $($_.Exception.Message)" -ForegroundColor Red }
                $launchLog += [PSCustomObject]@{ App=$appName; Action="Launch Failed: $($_.Exception.Message)"; Path=$exePath; Success=$false }
            }
        } else {
            if (-not $Silent) { Write-Host "  NOT FOUND $appName — executable not found on this device" -ForegroundColor Yellow }
            $launchLog += [PSCustomObject]@{ App=$appName; Action="Not Installed / Not Found"; Path="—"; Success=$false }
        }
    }

    if ($anyLaunched) {
        if (-not $Silent) {
            Write-Host "`n  Waiting 60 seconds for launched apps to load..." -ForegroundColor DarkCyan
            $i = 60
            while ($i -gt 0) {
                Write-Host "     $i seconds remaining...   " -NoNewline -ForegroundColor DarkGray
                Write-Host "`r" -NoNewline
                Start-Sleep -Seconds 5
                $i -= 5
            }
            Write-Host "  Ready — starting 10-minute measurement" -ForegroundColor Green
        } else { Start-Sleep -Seconds 60 }
    } else {
        if (-not $Silent) { Write-Host "`n  All apps already running — starting measurement immediately" -ForegroundColor Green }
    }

    return $launchLog
}

function Get-AppThresholds($sysInfo) {
    $cores  = $sysInfo.CPUCores
    $ramGB  = $sysInfo.RAMTotal
    return @{
        "Outlook (Classic)" = @{ CPU_Pct = [math]::Round(15 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.12) }
        "Outlook (New)"     = @{ CPU_Pct = [math]::Round(12 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.10) }
        "Edge"              = @{ CPU_Pct = [math]::Round(25 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.20) }
        "Chrome"            = @{ CPU_Pct = [math]::Round(25 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.20) }
        "FACTENG"           = @{ CPU_Pct = [math]::Round(20 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.15) }
        "FACT ERP"          = @{ CPU_Pct = [math]::Round(20 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.15) }
        "OneDrive"          = @{ CPU_Pct = [math]::Round(10 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.06) }
        "Kaspersky"         = @{ CPU_Pct = [math]::Round(15 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.08) }
        "Word"              = @{ CPU_Pct = [math]::Round(10 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.08) }
        "Excel"             = @{ CPU_Pct = [math]::Round(15 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.10) }
        "Teams"             = @{ CPU_Pct = [math]::Round(20 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.12) }
        "Adobe Acrobat"     = @{ CPU_Pct = [math]::Round(10 / $cores, 1); RAM_MB = [math]::Round($ramGB * 1024 * 0.08) }
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# MAIN EXECUTION
# ─────────────────────────────────────────────────────────────────────────────
if (-not $Silent) {
    Write-Host "`n============================================" -ForegroundColor Blue
    Write-Host "  OrgPC Health Monitor — $PCName" -ForegroundColor White
    Write-Host "============================================`n" -ForegroundColor Blue
}

# ── Step 0: Device type detection (runs before everything else) ──
# This drives: battery section, sysInfo Device Type field, battery health skip
$deviceTypeInfo = Get-DeviceType
if (-not $Silent) {
    $dtIcon = if ($deviceTypeInfo.IsLaptop) { "LAPTOP" } else { "DESKTOP" }
    Write-Host "[*] Device Type: $dtIcon (detected via: $($deviceTypeInfo.DetectionMethod))" -ForegroundColor Cyan
}

# Collect system info (needs deviceTypeInfo for Device Type field)
$sysInfo      = Get-SystemInfo -deviceTypeInfo $deviceTypeInfo
$smartData    = Get-SMARTData

# ── Battery: pass IsLaptop from detection — no longer relies on battery count ──
$batteryData  = Get-BatteryHealth -isLaptop $deviceTypeInfo.IsLaptop -detectionMethod $deviceTypeInfo.DetectionMethod

# Step 1 — Launch required apps (skip in CrashOnly mode)
$launchLog     = @()
$appThresholds = Get-AppThresholds $sysInfo
if ($Mode -ne "CrashOnly") {
    $launchLog = Start-WorkloadApps -Silent:$Silent
}

$perf = if ($Mode -ne "CrashOnly") {
    Get-PerfSnapshot
} else {
    [PSCustomObject]@{
        AvgCPUPct=0; MaxCPUPct=0; P85CPUPct=0
        AvgRAMAvailGB=99; MinRAMAvailGB=99; AvgCommitPct=0
        AvgDiskQueue=0; MaxDiskQueue=0; AvgDiskPct=0
        AvgPageFaultSec=0; AvgPageSec=0
        DiskReadMBs=0; DiskWriteMBs=0; DiskLatReadMs=0; DiskLatWriteMs=0
        NetTotalMBs=0; NetRxMBs=0; NetTxMBs=0
        CtxSwitchesSec=0; SysProcQueueLen=0
        SampleDuration="N/A"
        CPUStatus="OK"; RAMStatus="OK"; DiskStatus="OK"; PageStatus="OK"
        TopCPUProcs=$null; TopRAMProcs=$null; TopDiskProcs=$null; NetConnections=$null
    }
}

$workloadData = if ($Mode -ne "CrashOnly") {
    $wd = Get-WorkloadProcesses $appThresholds
    $wd.LaunchLog = $launchLog
    $wd
} else { @{ Processes=@(); EdgeTabs=0; ChromeTabs=0; LaunchLog=@() } }

$crashData = if ($Mode -ne "PerfOnly") { Get-WeeklyCrashReport } else {
    @{ Events=@(); Summary=[PSCustomObject]@{
        TotalEvents=0; BSODs=0; UnexpectedShutdowns=0; LowMemoryWarnings=0
        AppHangs=0; DiskErrors=0; AppCrashes=0; SystemErrors=0 } }
}

$verdict = Get-HealthVerdict $perf $crashData $sysInfo $batteryData

# Save CSV snapshot
if ($Mode -ne "CrashOnly") {
    [PSCustomObject]@{
        PCName           = $PCName
        DateTime         = $ReportDate
        DeviceType       = $deviceTypeInfo.DeviceType
        DetectionMethod  = $deviceTypeInfo.DetectionMethod
        CPU_Avg_Pct      = $perf.AvgCPUPct
        CPU_Peak_Pct     = $perf.MaxCPUPct
        CPU_P85_Pct      = $perf.P85CPUPct
        CPU_Status       = $perf.CPUStatus
        RAM_Avail_GB     = $perf.AvgRAMAvailGB
        RAM_Min_GB       = $perf.MinRAMAvailGB
        RAM_Total_GB     = $sysInfo.RAMTotal
        RAM_Status       = $perf.RAMStatus
        DiskQueue_Avg    = $perf.AvgDiskQueue
        DiskQueue_Peak   = $perf.MaxDiskQueue
        DiskBusy_Pct     = $perf.AvgDiskPct
        Disk_Status      = $perf.DiskStatus
        DiskLat_Read_ms  = $perf.DiskLatReadMs
        DiskLat_Write_ms = $perf.DiskLatWriteMs
        DiskRead_MBs     = $perf.DiskReadMBs
        DiskWrite_MBs    = $perf.DiskWriteMBs
        PageFaults_sec   = $perf.AvgPageFaultSec
        Net_Total_MBs    = $perf.NetTotalMBs
        Commit_Pct       = $perf.AvgCommitPct
        Sample_Duration  = $perf.SampleDuration
        Battery_IsLaptop = $deviceTypeInfo.IsLaptop
        Battery_Health   = if ($deviceTypeInfo.IsLaptop -and $batteryData[0] -and -not $batteryData[0].IsNA) { $batteryData[0].HealthPct } else { "N/A" }
        Battery_Cycles   = if ($deviceTypeInfo.IsLaptop -and $batteryData[0] -and -not $batteryData[0].IsNA) { $batteryData[0].CycleCount } else { "N/A" }
        Verdict          = $verdict.Verdict
        BSODs_30d        = $crashData.Summary.BSODs
        Shutdowns_30d    = $crashData.Summary.UnexpectedShutdowns
        LowMem_30d       = $crashData.Summary.LowMemoryWarnings
        AppHangs_30d     = $crashData.Summary.AppHangs
        DiskErrors_30d   = $crashData.Summary.DiskErrors
    } | Export-Csv -Path $CSVFile -NoTypeInformation -Force
}

# Generate HTML report
$html = New-HTMLReport $sysInfo $perf $workloadData $crashData $verdict $smartData $batteryData
$html | Out-File -FilePath $ReportFile -Encoding UTF8 -Force

# Console summary
if (-not $Silent) {
    Write-Host "`n RESULT SUMMARY" -ForegroundColor White
    Write-Host "-------------------------------------" -ForegroundColor DarkGray
    Write-Host " Device    : $($deviceTypeInfo.DeviceType)  [$($deviceTypeInfo.DetectionMethod)]" -ForegroundColor Cyan
    Write-Host " Verdict   : $($verdict.Verdict)" -ForegroundColor $(if ($verdict.Verdict -eq "PASS") {"Green"} elseif ($verdict.Verdict -eq "FAIL") {"Red"} else {"Yellow"})
    Write-Host " CPU Avg   : $($perf.AvgCPUPct)%  Peak: $($perf.MaxCPUPct)%  [$($perf.CPUStatus)]"
    Write-Host " RAM Free  : $($perf.AvgRAMAvailGB) GB  Min: $($perf.MinRAMAvailGB) GB  [$($perf.RAMStatus)]"
    Write-Host " Disk Queue: $($perf.AvgDiskQueue) avg / $($perf.MaxDiskQueue) peak  [$($perf.DiskStatus)]"
    Write-Host " Disk Lat  : R $($perf.DiskLatReadMs)ms / W $($perf.DiskLatWriteMs)ms"
    Write-Host " BSODs(30d): $($crashData.Summary.BSODs)"
    Write-Host " Shutdowns : $($crashData.Summary.UnexpectedShutdowns)"
    Write-Host " Low Mem   : $($crashData.Summary.LowMemoryWarnings)"
    Write-Host " App Hangs : $($crashData.Summary.AppHangs)"
    if ($deviceTypeInfo.IsLaptop) {
        $bh = if ($batteryData[0] -and -not $batteryData[0].IsNA -and $null -ne $batteryData[0].HealthPct) { "$($batteryData[0].HealthPct)% — $($batteryData[0].HealthRating)" } else { "Not detected" }
        Write-Host " Battery   : $bh" -ForegroundColor $(if ($batteryData[0].HealthPct -ge 80) {"Green"} elseif ($batteryData[0].HealthPct -ge 60) {"Yellow"} else {"Red"})
    } else {
        Write-Host " Battery   : N/A (Desktop)" -ForegroundColor DarkGray
    }
    Write-Host "-------------------------------------" -ForegroundColor DarkGray
    Write-Host "`n HTML Report : $ReportFile" -ForegroundColor Cyan
    if ($Mode -ne "CrashOnly") { Write-Host " CSV Snapshot: $CSVFile" -ForegroundColor Cyan }
    Write-Host ""
    Start-Process $ReportFile
}

Write-Output $ReportFile
