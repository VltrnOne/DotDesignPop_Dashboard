# Power BI Automation - Fixed Window Activation
$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"

Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class Win {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@

$wshell = New-Object -ComObject WScript.Shell

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Power BI Automation" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "DO NOT TOUCH KEYBOARD OR MOUSE!" -ForegroundColor Red
Write-Host ""

# Get PBI process and focus using Win32 API
$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $pbi) {
    Write-Host "ERROR: Power BI Desktop not running!" -ForegroundColor Red
    exit 1
}

Write-Host "Found: $($pbi.MainWindowTitle)" -ForegroundColor Green
Write-Host "Starting in 3 seconds..." -ForegroundColor Yellow
Start-Sleep -Seconds 3

# Force focus using Win32 API
[Win]::ShowWindow($pbi.MainWindowHandle, 9) | Out-Null
[Win]::SetForegroundWindow($pbi.MainWindowHandle) | Out-Null
Start-Sleep -Seconds 1

# Also try WScript activation
$wshell.AppActivate($pbi.Id) | Out-Null
Start-Sleep -Seconds 1

Write-Host "[1/5] Opening File menu..." -ForegroundColor Yellow
$wshell.SendKeys("%f")
Start-Sleep -Milliseconds 800

Write-Host "       Clicking Get data..." -ForegroundColor Gray
$wshell.SendKeys("g")
Start-Sleep -Seconds 2

Write-Host "[2/5] Searching for Excel..." -ForegroundColor Yellow
$wshell.SendKeys("Excel workbook")
Start-Sleep -Seconds 1
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 1
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 3

Write-Host "[3/5] Pasting file path..." -ForegroundColor Yellow
[System.Windows.Forms.Clipboard]::SetText($DataSourcePath)
Start-Sleep -Milliseconds 300
$wshell.SendKeys("^v")
Start-Sleep -Milliseconds 500
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 8

Write-Host "[4/5] Selecting all tables and loading..." -ForegroundColor Yellow
# In Navigator, select all and load
$wshell.SendKeys("^a")
Start-Sleep -Seconds 1
$wshell.SendKeys("%l")
Start-Sleep -Seconds 2

Write-Host "       Loading data (waiting 60 seconds)..." -ForegroundColor Gray
Start-Sleep -Seconds 60

Write-Host "[5/5] Saving PBIX file..." -ForegroundColor Yellow

# Refocus
$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
[Win]::SetForegroundWindow($pbi.MainWindowHandle) | Out-Null
$wshell.AppActivate($pbi.Id) | Out-Null
Start-Sleep -Seconds 1

$wshell.SendKeys("^s")
Start-Sleep -Seconds 2

[System.Windows.Forms.Clipboard]::SetText($OutputPbix)
$wshell.SendKeys("^v")
Start-Sleep -Milliseconds 500
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 10

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  AUTOMATION COMPLETE" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green
Write-Host ""

if (Test-Path $OutputPbix) {
    $f = Get-Item $OutputPbix
    Write-Host "SUCCESS! File created:" -ForegroundColor Green
    Write-Host "  $OutputPbix" -ForegroundColor Cyan
    Write-Host "  Size: $([math]::Round($f.Length/1KB)) KB" -ForegroundColor Cyan
} else {
    Write-Host "File not saved. Check Power BI Desktop." -ForegroundColor Yellow
}
