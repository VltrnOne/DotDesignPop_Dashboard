# Power BI Automation - Starting from blank report screen
# "Add data to your report" screen

Add-Type -AssemblyName System.Windows.Forms

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class Win32 {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@

$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"

function Send-Key {
    param([string]$Keys, [int]$Delay = 400)
    [System.Windows.Forms.SendKeys]::SendWait($Keys)
    Start-Sleep -Milliseconds $Delay
}

function Focus-PBI {
    $pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($pbi.MainWindowHandle -ne 0) {
        [Win32]::ShowWindow($pbi.MainWindowHandle, 9) | Out-Null
        [Win32]::SetForegroundWindow($pbi.MainWindowHandle) | Out-Null
        Start-Sleep -Milliseconds 500
    }
}

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Power BI - Load Excel Data" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "DO NOT TOUCH KEYBOARD OR MOUSE!" -ForegroundColor Red
Write-Host ""
Write-Host "Starting in 3 seconds..." -ForegroundColor Yellow
Start-Sleep -Seconds 3

Focus-PBI

Write-Host "[1/5] Clicking 'Excel workbook' on the Get Data panel..." -ForegroundColor Yellow

# On the "Add data to your report" screen, there should be quick options
# Let's use the Home ribbon > Get Data > Excel
# First, make sure we're in the ribbon area

Send-Key -Keys "{ESC}" -Delay 200
Focus-PBI

# Method 1: Click directly on Excel option if visible on home screen
# Or use File menu > Get Data
Send-Key -Keys "%f" -Delay 500  # Alt+F for File

Start-Sleep -Seconds 1

# In File menu, look for "Get data" or import
Send-Key -Keys "g" -Delay 300   # G for Get data
Start-Sleep -Seconds 2

Write-Host "[2/5] Selecting Excel from data sources..." -ForegroundColor Yellow

# Type Excel to filter and select
Send-Key -Keys "Excel" -Delay 500
Start-Sleep -Seconds 1
Send-Key -Keys "{ENTER}" -Delay 500
Start-Sleep -Seconds 1
Send-Key -Keys "{ENTER}" -Delay 500  # Connect button

Start-Sleep -Seconds 3

Write-Host "[3/5] Entering file path..." -ForegroundColor Yellow

# File browser should be open
Set-Clipboard -Value $DataSourcePath
Send-Key -Keys "^v" -Delay 500
Send-Key -Keys "{ENTER}" -Delay 500

Write-Host "       Waiting for Navigator to load..." -ForegroundColor Gray
Start-Sleep -Seconds 8

Write-Host "[4/5] Selecting all tables and loading..." -ForegroundColor Yellow

# In Navigator window
# Tab to tree view, select all with Ctrl+A
Send-Key -Keys "{TAB}" -Delay 200
Send-Key -Keys "{TAB}" -Delay 200
Send-Key -Keys "{TAB}" -Delay 200
Send-Key -Keys "^a" -Delay 500  # Select all

Start-Sleep -Seconds 1

# Click Load - try Tab to button then Enter
Send-Key -Keys "{TAB}" -Delay 200
Send-Key -Keys "{TAB}" -Delay 200
Send-Key -Keys "{ENTER}" -Delay 500

Write-Host "       Loading data (waiting 60 seconds)..." -ForegroundColor Gray
Start-Sleep -Seconds 60

Write-Host "[5/5] Saving PBIX file..." -ForegroundColor Yellow

Focus-PBI
Start-Sleep -Seconds 2

# Ctrl+S to save
Send-Key -Keys "^s" -Delay 500

Start-Sleep -Seconds 2

# Enter filename
Set-Clipboard -Value $OutputPbix
Send-Key -Keys "^v" -Delay 500
Send-Key -Keys "{ENTER}" -Delay 500

Start-Sleep -Seconds 10

# Check result
$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  AUTOMATION COMPLETE" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Current window: $($pbi.MainWindowTitle)" -ForegroundColor Cyan
Write-Host ""

# Check if file exists
if (Test-Path $OutputPbix) {
    $file = Get-Item $OutputPbix
    Write-Host "SUCCESS! File saved:" -ForegroundColor Green
    Write-Host "  Path: $OutputPbix" -ForegroundColor White
    Write-Host "  Size: $([math]::Round($file.Length/1MB, 2)) MB" -ForegroundColor White
} else {
    Write-Host "File not found at expected location." -ForegroundColor Yellow
    Write-Host "Please check Power BI Desktop and save manually if needed." -ForegroundColor Yellow
}
