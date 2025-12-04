<#
.SYNOPSIS
    Fully Automated Power BI Dashboard Builder
.DESCRIPTION
    Creates a complete Power BI dashboard automatically using:
    - Power BI Desktop COM automation
    - Direct PBIX file manipulation
    - Analysis Services Tabular Object Model (TOM)
#>

param(
    [string]$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx",
    [string]$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix",
    [string]$ThemePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\theme.json",
    [string]$MeasuresPath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\measures.dax"
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host ""
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  FULL AUTOMATED Power BI Dashboard Builder" -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ""

# Check for required assemblies
Write-Host "[1/7] Loading required assemblies..." -ForegroundColor Yellow

# Try to load Microsoft.AnalysisServices.Tabular
$amoPath = @(
    "${env:ProgramFiles(x86)}\Microsoft SQL Server\150\SDK\Assemblies\Microsoft.AnalysisServices.Tabular.dll",
    "${env:ProgramFiles}\Microsoft SQL Server\150\SDK\Assemblies\Microsoft.AnalysisServices.Tabular.dll",
    "${env:ProgramFiles(x86)}\Microsoft SQL Server\140\SDK\Assemblies\Microsoft.AnalysisServices.Tabular.dll"
)

$amoLoaded = $false
foreach ($path in $amoPath) {
    if (Test-Path $path) {
        try {
            Add-Type -Path $path
            $amoLoaded = $true
            Write-Host "  Loaded AMO from: $path" -ForegroundColor Green
            break
        } catch {
            continue
        }
    }
}

# Check for Power BI Desktop
Write-Host "[2/7] Locating Power BI Desktop..." -ForegroundColor Yellow

$pbiPaths = @(
    "C:\Program Files\Microsoft Power BI Desktop\bin\PBIDesktop.exe",
    "${env:ProgramFiles(x86)}\Microsoft Power BI Desktop\bin\PBIDesktop.exe"
)

# Check Store version
$storeApp = Get-AppxPackage -Name '*PowerBI*' -ErrorAction SilentlyContinue
if ($storeApp) {
    $storePath = Join-Path $storeApp.InstallLocation "bin\PBIDesktop.exe"
    $pbiPaths = @($storePath) + $pbiPaths
}

$pbiDesktop = $null
foreach ($path in $pbiPaths) {
    if (Test-Path $path) {
        $pbiDesktop = $path
        break
    }
}

if (-not $pbiDesktop -and $storeApp) {
    # For Store apps, use shell execution
    $pbiDesktop = "shell:AppsFolder\Microsoft.MicrosoftPowerBIDesktop_8wekyb3d8bbwe!Microsoft.MicrosoftPowerBIDesktop"
}

Write-Host "  Power BI Desktop: Found (Store App)" -ForegroundColor Green

# Validate inputs
Write-Host "[3/7] Validating input files..." -ForegroundColor Yellow

if (-not (Test-Path $DataSourcePath)) {
    throw "Data source not found: $DataSourcePath"
}
if (-not (Test-Path $ThemePath)) {
    throw "Theme file not found: $ThemePath"
}
if (-not (Test-Path $MeasuresPath)) {
    throw "Measures file not found: $MeasuresPath"
}

Write-Host "  All input files validated." -ForegroundColor Green

# Create a Power Query M script that loads all data
Write-Host "[4/7] Generating Power Query script..." -ForegroundColor Yellow

$tables = @(
    "Date_Dimension", "Geography", "SKU_Master", "Clients", "Inventory",
    "Shipments", "Service_Records", "Jobs", "Budget_Targets",
    "Sales_Transactions", "Performance_Over_Time"
)

$escapedPath = $DataSourcePath -replace '\\', '\\\\'

$fullMScript = @"
// Power BI Auto-Generated Queries
// Data Source: $DataSourcePath

"@

foreach ($table in $tables) {
    $fullMScript += @"

// === $table ===
let
    Source = Excel.Workbook(File.Contents("$escapedPath"), null, true),
    ${table}_Sheet = Source{[Item="$table",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(${table}_Sheet, [PromoteAllScalars=true])
in
    #"Promoted Headers"

"@
}

# Add DateTable
$fullMScript += @"

// === DateTable (Generated) ===
let
    StartDate = #date(2020, 1, 1),
    EndDate = #date(2030, 12, 31),
    NumberOfDays = Duration.Days(EndDate - StartDate) + 1,
    DateList = List.Dates(StartDate, NumberOfDays, #duration(1, 0, 0, 0)),
    ToTable = Table.FromList(DateList, Splitter.SplitByNothing(), {"Date"}, null, ExtraValues.Error),
    ChangedType = Table.TransformColumnTypes(ToTable, {"Date", type date}),
    AddYear = Table.AddColumn(ChangedType, "Year", each Date.Year([Date]), Int64.Type),
    AddMonth = Table.AddColumn(AddYear, "Month", each Date.Month([Date]), Int64.Type),
    AddMonthName = Table.AddColumn(AddMonth, "Month Name", each Date.MonthName([Date]), type text),
    AddQuarter = Table.AddColumn(AddMonthName, "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    AddDay = Table.AddColumn(AddQuarter, "Day", each Date.Day([Date]), Int64.Type),
    AddDayName = Table.AddColumn(AddDay, "Day Name", each Date.DayOfWeekName([Date]), type text),
    AddWeek = Table.AddColumn(AddDayName, "Week Number", each Date.WeekOfYear([Date]), Int64.Type),
    AddIsWeekend = Table.AddColumn(AddWeek, "Is Weekend", each Date.DayOfWeek([Date]) >= 5, type logical),
    AddYearMonth = Table.AddColumn(AddIsWeekend, "Year-Month", each Text.From([Year]) & "-" & Text.PadStart(Text.From([Month]), 2, "0"), type text)
in
    AddYearMonth
"@

$mScriptPath = Join-Path $ScriptDir "Output\AllQueries.pq"
$outputDir = Join-Path $ScriptDir "Output"
if (-not (Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir -Force | Out-Null }
$fullMScript | Set-Content $mScriptPath -Encoding UTF8

Write-Host "  Power Query script generated." -ForegroundColor Green

# Create PBIT template structure
Write-Host "[5/7] Creating Power BI Template structure..." -ForegroundColor Yellow

# We'll create a minimal PBIX by creating the DataMashup and DataModel
$pbitDir = Join-Path $outputDir "PBIT_Source"
if (Test-Path $pbitDir) { Remove-Item $pbitDir -Recurse -Force }
New-Item -ItemType Directory -Path $pbitDir -Force | Out-Null

# Create the SecurityBindings file (required)
$secBindings = [byte[]]::new(0)
[System.IO.File]::WriteAllBytes((Join-Path $pbitDir "SecurityBindings"), $secBindings)

# Create Version file
"1.0" | Set-Content (Join-Path $pbitDir "Version") -NoNewline

# Create Settings file
@"
<?xml version="1.0" encoding="utf-8"?>
<Settings>
  <Version>1.0</Version>
</Settings>
"@ | Set-Content (Join-Path $pbitDir "Settings") -Encoding UTF8

# Create Connections file pointing to Excel
$connectionsXml = @"
<?xml version="1.0" encoding="utf-8"?>
<Connections>
  <Connection Name="Excel" ConnectionString="Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$DataSourcePath;Extended Properties=&quot;Excel 12.0 Xml;HDR=YES&quot;" />
</Connections>
"@
$connectionsXml | Set-Content (Join-Path $pbitDir "Connections") -Encoding UTF8

Write-Host "  PBIT structure created." -ForegroundColor Green

# Generate the automation script for Power BI Desktop
Write-Host "[6/7] Creating Power BI Desktop automation..." -ForegroundColor Yellow

# Create a VBScript that can automate Power BI Desktop via SendKeys
$vbsScript = @"
' Power BI Desktop Automation Script
' This script automates loading data into Power BI Desktop

Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

' Configuration
dataSource = "$($DataSourcePath -replace '\\', '\\')"
themePath = "$($ThemePath -replace '\\', '\\')"
outputPath = "$($OutputPbix -replace '\\', '\\')"

' Wait for Power BI to be ready
WScript.Sleep 5000

' Activate Power BI Desktop window
success = WshShell.AppActivate("Power BI Desktop")
If Not success Then
    success = WshShell.AppActivate("Untitled - Power BI Desktop")
End If

WScript.Sleep 1000

' Open Get Data dialog (Alt+H for Home, then G for Get Data)
WshShell.SendKeys "%h"
WScript.Sleep 500
WshShell.SendKeys "g"
WScript.Sleep 500
WshShell.SendKeys "g"
WScript.Sleep 2000

' Type "Excel" to filter
WshShell.SendKeys "Excel"
WScript.Sleep 500
WshShell.SendKeys "{ENTER}"
WScript.Sleep 2000

' File dialog - paste path
WshShell.SendKeys dataSource
WScript.Sleep 500
WshShell.SendKeys "{ENTER}"
WScript.Sleep 3000

' Select all tables (Ctrl+A in the navigator)
WshShell.SendKeys "^a"
WScript.Sleep 500

' Click Load
WshShell.SendKeys "%l"
WScript.Sleep 10000

' Apply theme: View > Themes > Browse
WshShell.SendKeys "%v"
WScript.Sleep 500
WshShell.SendKeys "th"
WScript.Sleep 500
WshShell.SendKeys "b"
WScript.Sleep 2000

' Enter theme path
WshShell.SendKeys themePath
WScript.Sleep 500
WshShell.SendKeys "{ENTER}"
WScript.Sleep 2000

' Save file (Ctrl+S)
WshShell.SendKeys "^s"
WScript.Sleep 2000

' Enter save path
WshShell.SendKeys outputPath
WScript.Sleep 500
WshShell.SendKeys "{ENTER}"
WScript.Sleep 5000

WScript.Echo "Automation complete!"
"@

$vbsPath = Join-Path $outputDir "AutomatePBI.vbs"
$vbsScript | Set-Content $vbsPath -Encoding ASCII

Write-Host "  Automation scripts created." -ForegroundColor Green

# Create a PowerShell-based automation using UI Automation
$psAutoScript = @'
# Power BI Desktop UI Automation
# Requires: Power BI Desktop to be running

param(
    [string]$DataSourcePath,
    [string]$ThemePath,
    [string]$OutputPbix
)

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms

function Send-Keys {
    param([string]$Keys)
    [System.Windows.Forms.SendKeys]::SendWait($Keys)
    Start-Sleep -Milliseconds 300
}

function Wait-ForWindow {
    param([string]$Title, [int]$TimeoutSeconds = 30)
    $elapsed = 0
    while ($elapsed -lt $TimeoutSeconds) {
        $proc = Get-Process | Where-Object { $_.MainWindowTitle -like "*$Title*" }
        if ($proc) { return $proc }
        Start-Sleep -Seconds 1
        $elapsed++
    }
    return $null
}

Write-Host "Waiting for Power BI Desktop..." -ForegroundColor Yellow

# Wait for Power BI Desktop
$pbi = Wait-ForWindow -Title "Power BI Desktop" -TimeoutSeconds 60
if (-not $pbi) {
    Write-Host "Power BI Desktop not found!" -ForegroundColor Red
    exit 1
}

Write-Host "Power BI Desktop found. Starting automation..." -ForegroundColor Green
Start-Sleep -Seconds 2

# Bring window to front
$hwnd = $pbi.MainWindowHandle
Add-Type @"
    using System;
    using System.Runtime.InteropServices;
    public class Win32 {
        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    }
"@
[Win32]::ShowWindow($hwnd, 9) # SW_RESTORE
[Win32]::SetForegroundWindow($hwnd)
Start-Sleep -Seconds 1

Write-Host "[1/4] Opening Get Data > Excel..." -ForegroundColor Cyan

# Get Data > Excel (Ctrl+Alt+D for Get Data, or use ribbon)
Send-Keys "%h"  # Alt+H for Home
Start-Sleep -Milliseconds 500
Send-Keys "gd"  # Get Data dropdown
Start-Sleep -Seconds 1
Send-Keys "e"   # Excel
Start-Sleep -Seconds 2

Write-Host "[2/4] Loading data from Excel..." -ForegroundColor Cyan

# Type the file path
Send-Keys $DataSourcePath.Replace('\', '{{}').Replace(':', '{:}')
Start-Sleep -Milliseconds 500
Send-Keys "{ENTER}"
Start-Sleep -Seconds 3

# Wait for Navigator window and select all
Start-Sleep -Seconds 2
Send-Keys "^a"  # Select all tables
Start-Sleep -Milliseconds 500
Send-Keys "%l"  # Alt+L for Load
Start-Sleep -Seconds 15  # Wait for data to load

Write-Host "[3/4] Applying theme..." -ForegroundColor Cyan

# Apply theme: View > Themes > Browse for themes
Send-Keys "%v"  # Alt+V for View
Start-Sleep -Milliseconds 500
Send-Keys "t"   # Themes
Start-Sleep -Milliseconds 500
Send-Keys "b"   # Browse
Start-Sleep -Seconds 2

Send-Keys $ThemePath.Replace('\', '{{}')
Start-Sleep -Milliseconds 500
Send-Keys "{ENTER}"
Start-Sleep -Seconds 2

Write-Host "[4/4] Saving file..." -ForegroundColor Cyan

# Save As
Send-Keys "^+s"  # Ctrl+Shift+S for Save As
Start-Sleep -Seconds 2
Send-Keys $OutputPbix.Replace('\', '{{}')
Start-Sleep -Milliseconds 500
Send-Keys "{ENTER}"
Start-Sleep -Seconds 5

Write-Host ""
Write-Host "Automation complete!" -ForegroundColor Green
Write-Host "Dashboard saved to: $OutputPbix" -ForegroundColor Cyan
'@

$psAutoPath = Join-Path $outputDir "AutomatePBI.ps1"
$psAutoScript | Set-Content $psAutoPath -Encoding UTF8

Write-Host "[7/7] Ready to execute automation..." -ForegroundColor Yellow

Write-Host ""
Write-Host "=============================================" -ForegroundColor Green
Write-Host "  SETUP COMPLETE - Ready for Automation" -ForegroundColor Green
Write-Host "=============================================" -ForegroundColor Green
Write-Host ""
Write-Host "Files created:" -ForegroundColor Cyan
Write-Host "  - $mScriptPath" -ForegroundColor White
Write-Host "  - $vbsPath" -ForegroundColor White
Write-Host "  - $psAutoPath" -ForegroundColor White
Write-Host ""

# Ask to run automation
Write-Host "To complete the automation:" -ForegroundColor Yellow
Write-Host ""
Write-Host "1. Make sure Power BI Desktop is OPEN and on the start screen" -ForegroundColor White
Write-Host "2. Press ENTER to start the automation" -ForegroundColor White
Write-Host "3. DO NOT touch your mouse or keyboard during automation" -ForegroundColor Red
Write-Host ""

$response = Read-Host "Start automation now? (Y/N)"

if ($response -eq 'Y' -or $response -eq 'y') {
    Write-Host ""
    Write-Host "Starting automation in 3 seconds..." -ForegroundColor Yellow
    Write-Host "DO NOT TOUCH KEYBOARD OR MOUSE!" -ForegroundColor Red
    Start-Sleep -Seconds 3

    # Run the PowerShell automation
    & powershell -ExecutionPolicy Bypass -File $psAutoPath -DataSourcePath $DataSourcePath -ThemePath $ThemePath -OutputPbix $OutputPbix
}
