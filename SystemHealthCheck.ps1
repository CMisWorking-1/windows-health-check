# ==========================================
# Windows System Health Check - Version 2.0
# Generates a standalone HTML IT report
# ==========================================

Write-Host "Collecting system diagnostics..." -ForegroundColor Cyan

# 1. SYSTEM OVERVIEW
$os = Get-CimInstance Win32_OperatingSystem
$freeRamGB = [math]::Round(
    $os.FreePhysicalMemory / 1MB, 2
)
$totalRamGB = [math]::Round(
    $os.TotalVisibleMemorySize / 1MB, 2
)
$uptime = (Get-Date) - $os.LastBootUpTime
$uptimeText = "$($uptime.Days)d " +
    "$($uptime.Hours)h " +
    "$($uptime.Minutes)m"

$systemInfo = [PSCustomObject]@{
    "Computer Name" = $os.CSName
    "OS Version"    = $os.Caption
    "Last Reboot"   = $os.LastBootUpTime
    "System Uptime" = $uptimeText
    "RAM Available" = "$freeRamGB GB / $totalRamGB GB"
}

# 2. DISK HEALTH
$disks = Get-Volume |
    Where-Object DriveLetter -ne $null |
    Sort-Object DriveLetter |
    Select-Object DriveLetter,
        HealthStatus,
        @{
            Name = "Free (GB)"
            Expression = {
                [math]::Round($_.SizeRemaining / 1GB, 2)
            }
        },
        @{
            Name = "Total (GB)"
            Expression = {
                [math]::Round($_.Size / 1GB, 2)
            }
        },
        @{
            Name = "Free (%)"
            Expression = {
                if ($_.Size -gt 0) {
                    [math]::Round(
                        ($_.SizeRemaining / $_.Size) * 100, 1
                    )
                } else { 0 }
            }
        }

# 3. TOP 5 CPU PROCESSES
$topProcesses = Get-Process |
    Sort-Object CPU -Descending |
    Select-Object -First 5 ProcessName,
        Id,
        @{
            Name = "CPU (Sec)"
            Expression = {
                [math]::Round($_.CPU, 2)
            }
        }

# 4. NETWORK & DNS CHECK
$net = Test-NetConnection google.com -WarningAction SilentlyContinue

$latency = if ($net.PingSucceeded) {
    "$($net.PingReplyDetails.RoundtripTime) ms"
} else {
    "N/A"
}

$networkInfo = [PSCustomObject]@{
    "Target"        = "$($net.ComputerName) ($($net.RemoteAddress))"
    "Interface"     = $net.InterfaceAlias
    "Ping Success"  = $net.PingSucceeded
    "Latency (RTT)" = $latency
}

# 5. RECENT SYSTEM ERRORS
$errors = Get-WinEvent -FilterHashtable @{
    LogName = 'System'
    Level   = 2
} -MaxEvents 5 -ErrorAction SilentlyContinue |
    Select-Object TimeCreated,
        Id,
        ProviderName,
        Message

# 6. CONVERT DATA TO HTML TABLES
$sysHtml = $systemInfo |
    ConvertTo-Html -Fragment -As List |
    Out-String

$diskHtml = $disks |
    ConvertTo-Html -Fragment |
    Out-String

$procHtml = $topProcesses |
    ConvertTo-Html -Fragment |
    Out-String

$netHtml = $networkInfo |
    ConvertTo-Html -Fragment -As List |
    Out-String

if ($errors) {
    $errHtml = $errors |
        ConvertTo-Html -Fragment |
        Out-String
} else {
    $errHtml = "<p class='ok'>No recent system errors found.</p>"
}

# 7. BUILD FULL HTML REPORT
$reportDate = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>System Health Report - $($os.CSName)</title>
  <style>
    body {
      font-family: 'Segoe UI', Arial, sans-serif;
      background: #f4f6f9;
      color: #1f2937;
      margin: 0;
      padding: 24px;
    }
    .container {
      max-width: 960px;
      margin: 0 auto;
    }
    header {
      background: #0f172a;
      color: #ffffff;
      padding: 20px 24px;
      border-radius: 10px;
      margin-bottom: 20px;
    }
    header h1 {
      margin: 0 0 6px 0;
      font-size: 22px;
    }
    header p {
      margin: 0;
      color: #cbd5e1;
      font-size: 13px;
    }
    .card {
      background: #ffffff;
      border-radius: 10px;
      padding: 18px 20px;
      margin-bottom: 18px;
      box-shadow: 0 2px 6px rgba(0, 0, 0, 0.06);
    }
    h2 {
      margin: 0 0 12px 0;
      font-size: 16px;
      color: #0f172a;
      border-bottom: 2px solid #e2e8f0;
      padding-bottom: 6px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
    }
    th, td {
      text-align: left;
      padding: 8px 10px;
      border-bottom: 1px solid #e2e8f0;
      vertical-align: top;
      word-break: break-word;
    }
    th {
      background: #f8fafc;
      color: #334155;
      font-weight: 600;
    }
    td:first-child {
      font-weight: 600;
    }
    tr:nth-child(even) {
      background: #fafbfc;
    }
    .ok {
  color: #15803d;
  font-weight: 600;
}
.errors td:nth-child(2) {
  white-space: nowrap;
}
  </style>
</head>
<body>
  <div class="container">
    <header>
      <h1>Windows System Health Report</h1>
      <p>Host: $($os.CSName) | Generated: $reportDate</p>
    </header>

    <div class="card">
      <h2>System Overview</h2>
      $sysHtml
    </div>

    <div class="card">
      <h2>Disk Health</h2>
      $diskHtml
    </div>

    <div class="card">
      <h2>Top 5 CPU Processes</h2>
      $procHtml
    </div>

    <div class="card">
      <h2>Network &amp; DNS Check</h2>
      $netHtml
    </div>

    <div class="card errors">
      <h2>Recent System Errors (Last 5)</h2>
      $errHtml
    </div>
  </div>
</body>
</html>
"@

# 8. SAVE AND OPEN REPORT
$outputDir = if ($PSScriptRoot) {
    $PSScriptRoot
} else {
    (Get-Location).Path
}

$fileDate = Get-Date -Format "yyyy-MM-dd_HH-mm"
$fileName = "HealthReport_$($os.CSName)_$fileDate.html"
$reportPath = Join-Path $outputDir $fileName

$html | Out-File -FilePath $reportPath -Encoding UTF8

Write-Host "Report saved to: $reportPath" -ForegroundColor Green
Start-Process $reportPath