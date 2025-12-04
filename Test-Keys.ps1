# Test if SendKeys works
Add-Type -AssemblyName System.Windows.Forms
$wshell = New-Object -ComObject WScript.Shell

Write-Host ""
Write-Host "CLICK ON POWER BI DESKTOP WINDOW NOW!" -ForegroundColor Red
Write-Host "You have 5 seconds to click on it..." -ForegroundColor Yellow
Write-Host ""

for ($i = 5; $i -gt 0; $i--) {
    Write-Host "$i..." -NoNewline
    Start-Sleep -Seconds 1
}
Write-Host ""

Write-Host "Sending Alt+F to open File menu..." -ForegroundColor Cyan
$wshell.SendKeys("%f")
Start-Sleep -Seconds 2

Write-Host ""
Write-Host "Did the File menu open in Power BI? (Y/N)" -ForegroundColor Yellow
