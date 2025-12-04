# Power BI Desktop Automation Script
# Run this script to import the dashboard into Power BI Desktop

$dataSource = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$themePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\theme.json"
$measuresPath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\measures.dax"

Write-Host "=== Power BI Import Instructions ===" -ForegroundColor Cyan
Write-Host ""
Write-Host "1. Open Power BI Desktop" -ForegroundColor Yellow
Write-Host ""
Write-Host "2. Load Data:" -ForegroundColor Yellow
Write-Host "   - Go to Home > Get Data > Excel" -ForegroundColor White
Write-Host "   - Navigate to: $dataSource" -ForegroundColor White
Write-Host "   - Select ALL 11 tables and click Load" -ForegroundColor White
Write-Host ""
Write-Host "3. Apply Theme:" -ForegroundColor Yellow
Write-Host "   - Go to View > Themes > Browse for themes" -ForegroundColor White
Write-Host "   - Select: $themePath" -ForegroundColor White
Write-Host ""
Write-Host "4. Add Measures:" -ForegroundColor Yellow
Write-Host "   - Open $measuresPath in a text editor" -ForegroundColor White
Write-Host "   - Copy each measure into Power BI (Modeling > New Measure)" -ForegroundColor White
Write-Host ""
Write-Host "5. Build Relationships:" -ForegroundColor Yellow
Write-Host "   - Go to Model View" -ForegroundColor White
Write-Host "   - Verify auto-detected relationships" -ForegroundColor White
Write-Host "   - Add any missing relationships per data_model.json" -ForegroundColor White
Write-Host ""

# Check if Tabular Editor is installed
$tePathV2 = "C:\Program Files (x86)\Tabular Editor\TabularEditor.exe"
$tePathV3 = "C:\Program Files\Tabular Editor 3\TabularEditor3.exe"

if (Test-Path $tePathV3) {
    Write-Host "Tabular Editor 3 detected! You can use advanced automation." -ForegroundColor Green
    Write-Host "Run: & '$tePathV3' 'C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\Output\DotDesignPop_Dashboard\definition\model\model.bim'" -ForegroundColor Cyan
} elseif (Test-Path $tePathV2) {
    Write-Host "Tabular Editor 2 detected! You can use advanced automation." -ForegroundColor Green
    Write-Host "Run: & '$tePathV2' 'C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\Output\DotDesignPop_Dashboard\definition\model\model.bim'" -ForegroundColor Cyan
} else {
    Write-Host "TIP: Install Tabular Editor for advanced model editing:" -ForegroundColor Yellow
    Write-Host "     https://github.com/TabularEditor/TabularEditor/releases" -ForegroundColor White
}
