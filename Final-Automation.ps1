# Final Power BI Automation
# Uses WScript.Shell which works better with Store apps

$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"

# Create WScript.Shell COM object (more reliable for Store apps)
$wshell = New-Object -ComObject WScript.Shell

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Power BI Final Automation" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "DO NOT TOUCH KEYBOARD OR MOUSE!" -ForegroundColor Red
Write-Host ""
Write-Host "Starting in 5 seconds..." -ForegroundColor Yellow
Start-Sleep -Seconds 5

# Activate Power BI window
$activated = $wshell.AppActivate("Power BI Desktop")
if (-not $activated) {
    $activated = $wshell.AppActivate("Untitled - Power BI")
}

if (-not $activated) {
    Write-Host "Could not activate Power BI Desktop!" -ForegroundColor Red
    Write-Host "Please click on the Power BI window to focus it," -ForegroundColor Yellow
    Write-Host "then press Enter to continue..." -ForegroundColor Yellow
    Read-Host
}

Start-Sleep -Seconds 2

Write-Host "[1/5] Opening Get Data..." -ForegroundColor Yellow

# Use Ctrl+G which is a common shortcut, or Alt+F then G
$wshell.SendKeys("%f")  # Alt+F for File menu
Start-Sleep -Seconds 1

$wshell.SendKeys("g")   # G for Get data
Start-Sleep -Seconds 2

Write-Host "[2/5] Selecting Excel..." -ForegroundColor Yellow

# Type to filter for Excel
$wshell.SendKeys("Excel")
Start-Sleep -Seconds 1
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 1
$wshell.SendKeys("{ENTER}")  # Connect
Start-Sleep -Seconds 3

Write-Host "[3/5] Entering file path..." -ForegroundColor Yellow

# Use clipboard
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Clipboard]::SetText($DataSourcePath)
Start-Sleep -Milliseconds 500

$wshell.SendKeys("^v")  # Ctrl+V
Start-Sleep -Milliseconds 500
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 8

Write-Host "[4/5] Selecting tables and loading..." -ForegroundColor Yellow

# Select all in Navigator
$wshell.SendKeys("^a")
Start-Sleep -Seconds 1

# Load
$wshell.SendKeys("%l")  # Alt+L
Start-Sleep -Seconds 60

Write-Host "[5/5] Saving..." -ForegroundColor Yellow

$wshell.AppActivate("Power BI") | Out-Null
Start-Sleep -Seconds 2

$wshell.SendKeys("^s")
Start-Sleep -Seconds 2

[System.Windows.Forms.Clipboard]::SetText($OutputPbix)
$wshell.SendKeys("^v")
Start-Sleep -Milliseconds 500
$wshell.SendKeys("{ENTER}")
Start-Sleep -Seconds 10

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  DONE!" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green

if (Test-Path $OutputPbix) {
    Write-Host "SUCCESS: $OutputPbix" -ForegroundColor Green
} else {
    Write-Host "Check Power BI Desktop manually" -ForegroundColor Yellow
}
