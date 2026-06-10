# OrgPC Health & Performance Monitor — PowerShell Script

A PowerShell script that generates a comprehensive HTML health report for Windows endpoint devices.
Designed for M365 / Edge / FACTENG / Kaspersky / OneDrive workload environments.

## Features

- **Live performance snapshot** — 30-minute CPU, RAM, disk queue, network sampling
- **Per-app workload monitoring** — Outlook, Edge, Chrome, Teams, OneDrive, Kaspersky, FACTENG/NAV
  with per-app CPU/RAM thresholds and status classification
- **App executable detection** — version info and installed/not-installed status per app
- **SMART drive health** — failure prediction, reallocated/pending sectors, drive temperature
- **Battery health** — capacity %, cycle count, charge status (laptops only)
- **Device type detection** — 3-layer: name prefix → WMI battery → chassis type validation
- **Monthly crash/stability events** — BSODs, disk errors, app hangs, low memory warnings (30 days)
- **Hardware fitness score** — 0-100 score based on hardware signals only (RAM, disk, SMART)
- **2-year viability rating** — FIT FOR 2 YEARS / MARGINAL / UPGRADE NEEDED / REPLACE
- **Hardware upgrade recommendations** — RAM, storage upgrade path per device
- **NAS share mapping** — credentials as script parameters

## Run Modes

```powershell
# Full report (default)
.\OrgPC_HealthReport.ps1

# Crash events only
.\OrgPC_HealthReport.ps1 -Mode CrashOnly

# Performance only
.\OrgPC_HealthReport.ps1 -Mode PerfOnly

# Silent / fleet deployment
.\OrgPC_HealthReport.ps1 -Silent

# Custom NAS credentials
.\OrgPC_HealthReport.ps1 -NASUser "myuser" -NASPassword "mypass"
```

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+
- Run as Administrator
- CIM/WMI access (standard on all Windows machines)
- StorageReliabilityCounter available on Windows 8.1+ / Server 2012 R2+

## Output

Generates a self-contained HTML report file:
`OrgPC_HealthReport_YYYY-MM-DD_HH-mm.html`

## Version History

| Version | Key Addition |
|---|---|
| v1 | Base script — weekly report, system info, per-app monitoring |
| v2 | Monthly window, 2-year fitness score |
| v3 | RAM threshold fix for 16 GB devices |
| v4 | Crash penalties in fitness score, hardware recommendations |
| v5 | 30-minute sampling, network counters, FACTENG workload |
| v6 | NAS credentials as parameters |
| v7 | HTML output refinements |
| v8 | Resource Monitor per-process CPU/RAM table |
| v9 | Per-app workload thresholds (Get-WorkloadProcesses) |
| v10 | App executable detection, version info |
| v11 | Fitness scoring overhaul — hardware vs software separation |
| v12 | SMART drive health + battery health sections |
| v13 | Device type detection (laptop vs desktop), BIOS, uptime |
