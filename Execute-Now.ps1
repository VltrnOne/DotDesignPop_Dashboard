# Power BI UI Automation - Execute Now
# DO NOT TOUCH KEYBOARD OR MOUSE DURING EXECUTION!

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName Microsoft.VisualBasic

function Send-Keys {
    param([string]$Keys, [int]$Delay = 300)
    [System.Windows.Forms.SendKeys]::SendWait($Keys)
    Start-Sleep -Milliseconds $Delay
}

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class WinAPI {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@

$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$ThemePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\theme.json"
$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Power BI Automation Starting..." -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "DO NOT TOUCH KEYBOARD OR MOUSE!" -ForegroundColor Red
Write-Host ""

# Get PBI process
$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $pbi) {
    Write-Host "ERROR: Power BI Desktop not running!" -ForegroundColor Red
    exit 1
}

# Focus window
[WinAPI]::ShowWindow($pbi.MainWindowHandle, 9) | Out-Null
[WinAPI]::SetForegroundWindow($pbi.MainWindowHandle) | Out-Null
Start-Sleep -Seconds 2

Write-Host "[1/6] Opening Get Data > Excel..." -ForegroundColor Yellow

# Use Alt key to show ribbon shortcuts, then Home > Get Data > Excel
Send-Keys -Keys "%" -Delay 500
Send-Keys -Keys "h" -Delay 300
Send-Keys -Keys "g" -Delay 300
Send-Keys -Keys "x" -Delay 500

Start-Sleep -Seconds 3

Write-Host "[2/6] Entering Excel file path..." -ForegroundColor Yellow

# Use clipboard to paste path (most reliable)
Set-Clipboard -Value $DataSourcePath
Start-Sleep -Milliseconds 500
Send-Keys -Keys "^v" -Delay 500
Send-Keys -Keys "{ENTER}" -Delay 500

Start-Sleep -Seconds 5

Write-Host "[3/6] Waiting for Navigator..." -ForegroundColor Yellow
Start-Sleep -Seconds 3

Write-Host "[4/6] Selecting all tables and loading..." -ForegroundColor Yellow

# Select all tables
Send-Keys -Keys "^a" -Delay 500

# Click Load
Send-Keys -Keys "%l" -Delay 500

Write-Host "       Loading data (please wait ~30 seconds)..." -ForegroundColor Gray
Start-Sleep -Seconds 35

Write-Host "[5/6] Applying theme..." -ForegroundColor Yellow

# Re-focus window
$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
[WinAPI]::SetForegroundWindow($pbi.MainWindowHandle) | Out-Null
Start-Sleep -Seconds 1

# View tab > Themes > Browse
Send-Keys -Keys "%" -Delay 500
Send-Keys -Keys "jv" -Delay 500
Start-Sleep -Seconds 1

Send-Keys -Keys "th" -Delay 300
Send-Keys -Keys "b" -Delay 500

Start-Sleep -Seconds 2

# Paste theme path
Set-Clipboard -Value $ThemePath
Send-Keys -Keys "^v" -Delay 500
Send-Keys -Keys "{ENTER}" -Delay 500

Start-Sleep -Seconds 3

Write-Host "[6/6] Saving PBIX file..." -ForegroundColor Yellow

# Save
Send-Keys -Keys "^s" -Delay 500

Start-Sleep -Seconds 2

# Paste output path
Set-Clipboard -Value $OutputPbix
Send-Keys -Keys "^v" -Delay 500
Send-Keys -Keys "{ENTER}" -Delay 500

Start-Sleep -Seconds 8

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "  AUTOMATION COMPLETE!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host ""
Write-Host "Output: $OutputPbix" -ForegroundColor Cyan
Write-Host ""
