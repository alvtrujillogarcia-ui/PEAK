# update_dashboard.ps1
# Run this each day after saving your Excel file.
# Usage: Right-click → "Run with PowerShell"
#        Or from terminal: .\update_dashboard.ps1
#        Custom Excel path: .\update_dashboard.ps1 -xlsx "C:\path\to\file.xlsx"

param(
    [string]$xlsx = "Book3.xlsx",
    [string]$out  = "data.js"
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (![System.IO.Path]::IsPathRooted($xlsx)) { $xlsx = Join-Path $scriptDir $xlsx }
if (![System.IO.Path]::IsPathRooted($out))  { $out  = Join-Path $scriptDir $out  }

if (!(Test-Path $xlsx)) { Write-Error "File not found: $xlsx"; exit 1 }

$today    = Get-Date
$todayStr = $today.ToString("dd MMM yyyy")

Write-Host "Reading $xlsx ..."

$excel = New-Object -ComObject Excel.Application
$excel.Visible       = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($xlsx)
$ws = $wb.Sheets.Item("Sheet1")
$lastRow = $ws.UsedRange.Rows.Count

$records = @()

for ($r = 3; $r -le $lastRow; $r++) {
    $id = $ws.Cells.Item($r, 1).Value2
    if ($null -eq $id) { continue }

    $ricefw     = $ws.Cells.Item($r, 4).Text
    $title      = $ws.Cells.Item($r, 5).Text
    $assignee   = $ws.Cells.Item($r, 6).Text
    $state      = $ws.Cells.Item($r, 7).Text
    $targetText = $ws.Cells.Item($r, 11).Text

    if ($assignee -match "^(.*?)\s*<") { $assignee = $matches[1].Trim() }
    if (!$assignee) { $assignee = "Unassigned" }
    if (!$state)    { $state = "New" }

    $targetDate = $null
    $isOverdue  = $false
    if ($targetText -match "(\d{2})/(\d{2})/(\d{4})") {
        $d = [int]$matches[1]; $m = [int]$matches[2]; $y = [int]$matches[3]
        if ($y -le 2030) {
            $dt = Get-Date -Year $y -Month $m -Day $d
            $targetDate = $dt.ToString("yyyy-MM-dd")
            if ($state -ne "Complete" -and $dt -lt $today) { $isOverdue = $true }
        }
    }
    $isComplete = ($state -eq "Complete")

    $titleJ    = $title    -replace '\\','\\' -replace '"','\"'
    $assigneeJ = $assignee -replace '\\','\\' -replace '"','\"'
    $ricefwJ   = $ricefw   -replace '\\','\\' -replace '"','\"'
    $stateJ    = $state    -replace '\\','\\' -replace '"','\"'

    $tdStr = if ($targetDate) { '"' + $targetDate + '"' } else { 'null' }
    $ovStr = if ($isOverdue)  { 'true' } else { 'false' }
    $coStr = if ($isComplete) { 'true' } else { 'false' }

    $records += "{`"id`":$([int]$id),`"title`":`"$titleJ`",`"state`":`"$stateJ`",`"assignee`":`"$assigneeJ`",`"ricefw`":`"$ricefwJ`",`"target_date`":$tdStr,`"is_overdue`":$ovStr,`"is_complete`":$coStr}"
}

$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ws) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

$jsonRecords = $records -join ","
$js = "window.DASHBOARD_DATA = {`"updated`":`"$todayStr`",`"records`":[$jsonRecords]};`n"
[System.IO.File]::WriteAllText($out, $js, [System.Text.Encoding]::UTF8)
Write-Host "OK  Written $($records.Count) records → $out  (as of $todayStr)"
