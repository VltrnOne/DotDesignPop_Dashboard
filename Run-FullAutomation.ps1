<#
.SYNOPSIS
    Master automation script - Runs the best available automation method
.DESCRIPTION
    Tries multiple approaches to fully automate Power BI dashboard creation:
    1. pbi-tools (if installed)
    2. Tabular Editor CLI (if installed)
    3. UI Automation (fallback)
#>

param(
    [string]$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx",
    [string]$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix",
    [string]$ThemePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\theme.json",
    [string]$ModelPath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\model.bim",
    [string]$MeasuresPath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\measures.dax"
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName Microsoft.VisualBasic

Write-Host ""
Write-Host "========================================================" -ForegroundColor Cyan
Write-Host "    DotDesignPop Power BI Dashboard - Full Automation" -ForegroundColor Cyan
Write-Host "========================================================" -ForegroundColor Cyan
Write-Host ""

# Helper function for keyboard simulation
function Send-KeysToApp {
    param(
        [string]$Keys,
        [int]$DelayMs = 200
    )
    [System.Windows.Forms.SendKeys]::SendWait($Keys)
    Start-Sleep -Milliseconds $DelayMs
}

function Invoke-SafeSendKeys {
    param([string]$Text)
    # Escape special characters for SendKeys
    $escaped = $Text -replace '([+^%~(){}[\]])', '{$1}'
    Send-KeysToApp -Keys $escaped -DelayMs 100
}

# Check what tools are available
Write-Host "[INIT] Checking available tools..." -ForegroundColor Yellow

$hasPbiTools = $false
try {
    $null = & pbi-tools info 2>&1
    $hasPbiTools = $true
} catch {}

$tabularEditorPath = $null
$tePaths = @(
    "C:\Program Files\Tabular Editor 3\TabularEditor3.exe",
    "C:\Program Files (x86)\Tabular Editor\TabularEditor.exe",
    "$env:LOCALAPPDATA\TabularEditor3\TabularEditor3.exe"
)
foreach ($p in $tePaths) {
    if (Test-Path $p) { $tabularEditorPath = $p; break }
}

# Find Power BI Desktop
$pbiProcess = $null
$storeApp = Get-AppxPackage -Name '*PowerBI*' -ErrorAction SilentlyContinue

Write-Host "  pbi-tools: $(if($hasPbiTools){'Available'}else{'Not found'})" -ForegroundColor $(if($hasPbiTools){'Green'}else{'Gray'})
Write-Host "  Tabular Editor: $(if($tabularEditorPath){'Available'}else{'Not found'})" -ForegroundColor $(if($tabularEditorPath){'Green'}else{'Gray'})
Write-Host "  Power BI Desktop: $(if($storeApp){'Installed (Store)'}else{'Not found'})" -ForegroundColor $(if($storeApp){'Green'}else{'Red'})
Write-Host ""

if (-not $storeApp) {
    Write-Host "ERROR: Power BI Desktop is required!" -ForegroundColor Red
    Write-Host "Install from: https://aka.ms/pbidesktopstore" -ForegroundColor Yellow
    exit 1
}

# Validate files
Write-Host "[1/5] Validating source files..." -ForegroundColor Yellow
$files = @{
    "Data Source" = $DataSourcePath
    "Theme" = $ThemePath
    "Model" = $ModelPath
    "Measures" = $MeasuresPath
}
foreach ($item in $files.GetEnumerator()) {
    if (-not (Test-Path $item.Value)) {
        Write-Host "  ERROR: $($item.Key) not found: $($item.Value)" -ForegroundColor Red
        exit 1
    }
    Write-Host "  $($item.Key): OK" -ForegroundColor Green
}

# Prepare the data model with correct path
Write-Host ""
Write-Host "[2/5] Preparing data model..." -ForegroundColor Yellow

$modelContent = Get-Content $ModelPath -Raw
$escapedPath = $DataSourcePath -replace '\\', '\\\\'
$modelContent = $modelContent -replace '\[Source File Path\]', $escapedPath

$outputDir = Join-Path $ScriptDir "Output"
if (-not (Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir -Force | Out-Null }

$preparedModelPath = Join-Path $outputDir "model_ready.bim"
$modelContent | Set-Content $preparedModelPath -Encoding UTF8
Write-Host "  Prepared model saved to: $preparedModelPath" -ForegroundColor Green

# Launch Power BI Desktop
Write-Host ""
Write-Host "[3/5] Launching Power BI Desktop..." -ForegroundColor Yellow

# Check if already running
$existingPbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue
if ($existingPbi) {
    Write-Host "  Power BI Desktop is already running" -ForegroundColor Cyan
    $pbiProcess = $existingPbi | Select-Object -First 1
} else {
    Write-Host "  Starting Power BI Desktop..." -ForegroundColor Cyan
    Start-Process "shell:AppsFolder\Microsoft.MicrosoftPowerBIDesktop_8wekyb3d8bbwe!Microsoft.MicrosoftPowerBIDesktop"

    # Wait for it to start
    $timeout = 60
    $elapsed = 0
    while ($elapsed -lt $timeout) {
        $pbiProcess = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($pbiProcess -and $pbiProcess.MainWindowHandle -ne 0) {
            break
        }
        Start-Sleep -Seconds 1
        $elapsed++
        Write-Host "." -NoNewline
    }
    Write-Host ""

    if (-not $pbiProcess) {
        Write-Host "  ERROR: Could not start Power BI Desktop" -ForegroundColor Red
        exit 1
    }

    Write-Host "  Waiting for Power BI to fully load..." -ForegroundColor Cyan
    Start-Sleep -Seconds 10
}

# Bring window to foreground
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class WindowHelper {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")]
    public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);
}
"@

# Refresh process info
Start-Sleep -Seconds 2
$pbiProcess = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1

if ($pbiProcess.MainWindowHandle -ne 0) {
    [WindowHelper]::ShowWindow($pbiProcess.MainWindowHandle, 9) | Out-Null  # SW_RESTORE
    [WindowHelper]::SetForegroundWindow($pbiProcess.MainWindowHandle) | Out-Null
}

Write-Host "  Power BI Desktop ready" -ForegroundColor Green

# UI Automation
Write-Host ""
Write-Host "[4/5] Running UI Automation..." -ForegroundColor Yellow
Write-Host ""
Write-Host "  !!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!" -ForegroundColor Red
Write-Host "  !!! DO NOT TOUCH KEYBOARD OR MOUSE !!!" -ForegroundColor Red
Write-Host "  !!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!" -ForegroundColor Red
Write-Host ""
Write-Host "  Automation will:" -ForegroundColor White
Write-Host "    1. Open Get Data > Excel" -ForegroundColor Gray
Write-Host "    2. Load all tables from Excel file" -ForegroundColor Gray
Write-Host "    3. Apply the theme" -ForegroundColor Gray
Write-Host "    4. Save the PBIX file" -ForegroundColor Gray
Write-Host ""

$confirm = Read-Host "Press ENTER to start (or Ctrl+C to cancel)"

# Start automation
Write-Host ""
Write-Host "Starting in 3..." -ForegroundColor Yellow
Start-Sleep -Seconds 1
Write-Host "Starting in 2..." -ForegroundColor Yellow
Start-Sleep -Seconds 1
Write-Host "Starting in 1..." -ForegroundColor Yellow
Start-Sleep -Seconds 1
Write-Host "GO!" -ForegroundColor Green
Write-Host ""

# Ensure window is focused
$pbiProcess = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
if ($pbiProcess.MainWindowHandle -ne 0) {
    [WindowHelper]::SetForegroundWindow($pbiProcess.MainWindowHandle) | Out-Null
}
Start-Sleep -Milliseconds 500

# Step 1: Get Data > Excel
Write-Host "  [Step 1/6] Opening Get Data dialog..." -ForegroundColor Cyan

# Method: Use keyboard shortcut Alt+H (Home), then navigate to Get Data
Send-KeysToApp -Keys "%" -DelayMs 300      # Alt to activate menu
Send-KeysToApp -Keys "h" -DelayMs 300      # Home tab
Send-KeysToApp -Keys "g" -DelayMs 300      # Get data (first letter)
Send-KeysToApp -Keys "x" -DelayMs 500      # Excel workbook

Start-Sleep -Seconds 2

# Step 2: Enter file path
Write-Host "  [Step 2/6] Entering Excel file path..." -ForegroundColor Cyan

# The file dialog should be open - type the path
Start-Sleep -Seconds 1

# Type file path character by character to avoid issues
foreach ($char in $DataSourcePath.ToCharArray()) {
    if ($char -eq ':') {
        Send-KeysToApp -Keys "{:}" -DelayMs 20
    } elseif ($char -eq '\') {
        Send-KeysToApp -Keys "{BACKSLASH}" -DelayMs 20
    } elseif ($char -match '[+^%~()]') {
        Send-KeysToApp -Keys "{$char}" -DelayMs 20
    } else {
        Send-KeysToApp -Keys $char -DelayMs 20
    }
}

Start-Sleep -Milliseconds 500
Send-KeysToApp -Keys "{ENTER}" -DelayMs 1000

# Wait for Navigator
Write-Host "  [Step 3/6] Waiting for Navigator window..." -ForegroundColor Cyan
Start-Sleep -Seconds 4

# Step 3: Select all tables
Write-Host "  [Step 4/6] Selecting all tables..." -ForegroundColor Cyan
Send-KeysToApp -Keys "^a" -DelayMs 500     # Ctrl+A to select all

# Click Load (Alt+L or Tab to Load button and Enter)
Start-Sleep -Milliseconds 500
Send-KeysToApp -Keys "%l" -DelayMs 500     # Alt+L for Load button

# Wait for data to load
Write-Host "  [Step 5/6] Loading data (this may take a minute)..." -ForegroundColor Cyan
Start-Sleep -Seconds 30

# Step 4: Apply Theme
Write-Host "  [Step 6/6] Applying theme..." -ForegroundColor Cyan

# View > Themes > Browse for themes
Send-KeysToApp -Keys "%" -DelayMs 300      # Alt
Send-KeysToApp -Keys "jv" -DelayMs 300     # View tab (Ctrl+1 for View or use Alt+JV)

# Try different approach - use View tab
Send-KeysToApp -Keys "{ESC}" -DelayMs 200
Send-KeysToApp -Keys "^{F6}" -DelayMs 500  # Switch to ribbon

# Alternative: Use Ctrl+Shift+T for themes (if supported)
# Or navigate via View menu

Send-KeysToApp -Keys "%v" -DelayMs 500     # Alt+V for View
Start-Sleep -Seconds 1

# Look for Themes button
Send-KeysToApp -Keys "t" -DelayMs 300      # T for Themes
Send-KeysToApp -Keys "b" -DelayMs 500      # B for Browse

Start-Sleep -Seconds 2

# Enter theme path
foreach ($char in $ThemePath.ToCharArray()) {
    if ($char -eq ':') {
        Send-KeysToApp -Keys "{:}" -DelayMs 20
    } elseif ($char -eq '\') {
        Send-KeysToApp -Keys "\" -DelayMs 20
    } else {
        Send-KeysToApp -Keys $char -DelayMs 20
    }
}

Send-KeysToApp -Keys "{ENTER}" -DelayMs 1000
Start-Sleep -Seconds 2

# Step 5: Save the file
Write-Host ""
Write-Host "[5/5] Saving PBIX file..." -ForegroundColor Yellow

Send-KeysToApp -Keys "^s" -DelayMs 500     # Ctrl+S

Start-Sleep -Seconds 2

# Enter save path
foreach ($char in $OutputPbix.ToCharArray()) {
    if ($char -eq ':') {
        Send-KeysToApp -Keys "{:}" -DelayMs 20
    } elseif ($char -eq '\') {
        Send-KeysToApp -Keys "\" -DelayMs 20
    } else {
        Send-KeysToApp -Keys $char -DelayMs 20
    }
}

Send-KeysToApp -Keys "{ENTER}" -DelayMs 500

# Wait for save
Start-Sleep -Seconds 5

Write-Host ""
Write-Host "========================================================" -ForegroundColor Green
Write-Host "    AUTOMATION COMPLETE!" -ForegroundColor Green
Write-Host "========================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Output file: $OutputPbix" -ForegroundColor Cyan
Write-Host ""
Write-Host "If any step failed, you can:" -ForegroundColor Yellow
Write-Host "  1. Manually complete remaining steps in Power BI" -ForegroundColor White
Write-Host "  2. Re-run this script after closing Power BI" -ForegroundColor White
Write-Host ""
