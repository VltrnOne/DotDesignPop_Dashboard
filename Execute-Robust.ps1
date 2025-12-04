# Power BI UI Automation - Robust Version
# Uses direct keyboard shortcuts and more wait times

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName Microsoft.VisualBasic

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class User32 {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
}
"@

$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$ThemePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\theme.json"
$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"

function Focus-PowerBI {
    $pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($pbi -and $pbi.MainWindowHandle -ne 0) {
        [User32]::ShowWindow($pbi.MainWindowHandle, 9) | Out-Null
        [User32]::SetForegroundWindow($pbi.MainWindowHandle) | Out-Null
        Start-Sleep -Milliseconds 500
        return $true
    }
    return $false
}

function Send-KeySafe {
    param([string]$Keys, [int]$Delay = 400)
    try {
        [System.Windows.Forms.SendKeys]::SendWait($Keys)
    } catch {
        Write-Host "Key send failed: $Keys" -ForegroundColor Yellow
    }
    Start-Sleep -Milliseconds $Delay
}

function Wait-AndFocus {
    param([int]$Seconds = 2)
    Start-Sleep -Seconds $Seconds
    Focus-PowerBI | Out-Null
}

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Power BI Automation - Robust Version" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "DO NOT TOUCH KEYBOARD OR MOUSE!" -ForegroundColor Red
Write-Host ""
Write-Host "Starting in 3 seconds..." -ForegroundColor Yellow
Start-Sleep -Seconds 3

# Verify Power BI is running
if (-not (Focus-PowerBI)) {
    Write-Host "ERROR: Power BI Desktop not running!" -ForegroundColor Red
    exit 1
}

Write-Host "[1/7] Focusing Power BI Desktop..." -ForegroundColor Yellow
Wait-AndFocus -Seconds 2

# Clear any open dialogs first
Send-KeySafe -Keys "{ESC}" -Delay 300
Send-KeySafe -Keys "{ESC}" -Delay 300

Write-Host "[2/7] Opening Get Data dialog (Ctrl+Alt+D)..." -ForegroundColor Yellow
Focus-PowerBI | Out-Null

# Use the Get Data keyboard shortcut
Send-KeySafe -Keys "^%d" -Delay 1000

Wait-AndFocus -Seconds 3

Write-Host "[3/7] Searching for Excel..." -ForegroundColor Yellow

# In the Get Data dialog, type to search
Send-KeySafe -Keys "Excel" -Delay 500
Start-Sleep -Seconds 1

# Press Enter to select Excel, then Connect
Send-KeySafe -Keys "{ENTER}" -Delay 500
Start-Sleep -Seconds 1
Send-KeySafe -Keys "{ENTER}" -Delay 500

Wait-AndFocus -Seconds 3

Write-Host "[4/7] Entering file path..." -ForegroundColor Yellow

# File dialog should be open - paste the path
Set-Clipboard -Value $DataSourcePath
Send-KeySafe -Keys "^v" -Delay 500
Send-KeySafe -Keys "{ENTER}" -Delay 500

Wait-AndFocus -Seconds 6

Write-Host "[5/7] Selecting all tables..." -ForegroundColor Yellow

# In Navigator, use checkbox to select all
# First, try to find "Select multiple items" checkbox or just Ctrl+A
Start-Sleep -Seconds 2

# Tab to the table list and select all
Send-KeySafe -Keys "{TAB}" -Delay 300
Send-KeySafe -Keys "{TAB}" -Delay 300
Send-KeySafe -Keys "^a" -Delay 500

Write-Host "       Clicking Load button..." -ForegroundColor Gray

# Tab to Load button and press Enter, or use Alt+L
Send-KeySafe -Keys "%l" -Delay 500

Write-Host "[6/7] Loading data (waiting 45 seconds)..." -ForegroundColor Yellow
Write-Host "       This may take a while for 11 tables..." -ForegroundColor Gray

# Wait for data to load
Start-Sleep -Seconds 45

Write-Host "[7/7] Saving file..." -ForegroundColor Yellow
Focus-PowerBI | Out-Null
Start-Sleep -Seconds 1

# Save with Ctrl+Shift+S (Save As)
Send-KeySafe -Keys "^+s" -Delay 500

Start-Sleep -Seconds 2

# Paste save path
Set-Clipboard -Value $OutputPbix
Send-KeySafe -Keys "^v" -Delay 500
Send-KeySafe -Keys "{ENTER}" -Delay 500

# Wait for save to complete
Start-Sleep -Seconds 10

# Check if saved
$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
$title = $pbi.MainWindowTitle

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  AUTOMATION FINISHED" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Window Title: $title" -ForegroundColor Cyan

if ($title -like "*DotDesignPop*") {
    Write-Host "SUCCESS: File appears to be saved!" -ForegroundColor Green
} else {
    Write-Host "NOTE: File may need manual save" -ForegroundColor Yellow
    Write-Host "      Check Power BI Desktop window" -ForegroundColor Yellow
}
Write-Host ""
