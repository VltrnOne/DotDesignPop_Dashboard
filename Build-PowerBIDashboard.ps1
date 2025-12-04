<#
.SYNOPSIS
    Automated Power BI Dashboard Builder for DotDesignPop
.DESCRIPTION
    This script automates the creation of a Power BI dashboard by:
    1. Updating the model.bim with the correct data source path
    2. Using Tabular Editor CLI to process the model
    3. Generating a Power BI project folder structure
.NOTES
    Prerequisites:
    - Tabular Editor 2 CLI (free) or Tabular Editor 3
    - Power BI Desktop installed
#>

param(
    [Parameter(Mandatory=$false)]
    [string]$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx",

    [Parameter(Mandatory=$false)]
    [string]$OutputPath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\Output",

    [Parameter(Mandatory=$false)]
    [string]$ProjectName = "DotDesignPop_Dashboard"
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Power BI Dashboard Automation Builder" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Validate data source exists
if (-not (Test-Path $DataSourcePath)) {
    Write-Host "ERROR: Data source not found at: $DataSourcePath" -ForegroundColor Red
    exit 1
}

Write-Host "[1/5] Validating input files..." -ForegroundColor Yellow

# Check for required files
$requiredFiles = @(
    "$ScriptDir\model.bim",
    "$ScriptDir\theme.json",
    "$ScriptDir\measures.dax",
    "$ScriptDir\report_layout.json"
)

foreach ($file in $requiredFiles) {
    if (-not (Test-Path $file)) {
        Write-Host "ERROR: Required file not found: $file" -ForegroundColor Red
        exit 1
    }
}
Write-Host "  All required files found." -ForegroundColor Green

# Create output directory
Write-Host "[2/5] Creating output directory..." -ForegroundColor Yellow
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}

# Create Power BI Project folder structure (PBIP format)
$pbipPath = Join-Path $OutputPath $ProjectName
$definitionPath = Join-Path $pbipPath "definition"
$reportPath = Join-Path $definitionPath "report"
$modelPath = Join-Path $definitionPath "model"

New-Item -ItemType Directory -Path $pbipPath -Force | Out-Null
New-Item -ItemType Directory -Path $definitionPath -Force | Out-Null
New-Item -ItemType Directory -Path $reportPath -Force | Out-Null
New-Item -ItemType Directory -Path $modelPath -Force | Out-Null

Write-Host "  Created PBIP folder structure at: $pbipPath" -ForegroundColor Green

# Update model.bim with correct data source path
Write-Host "[3/5] Updating data model with source path..." -ForegroundColor Yellow

$modelContent = Get-Content "$ScriptDir\model.bim" -Raw
$escapedPath = $DataSourcePath -replace '\\', '\\\\'
$modelContent = $modelContent -replace '\[Source File Path\]', $escapedPath

# Save updated model
$updatedModelPath = Join-Path $modelPath "model.bim"
$modelContent | Set-Content $updatedModelPath -Encoding UTF8
Write-Host "  Model updated with data source: $DataSourcePath" -ForegroundColor Green

# Copy theme
Write-Host "[4/5] Copying theme and configuration files..." -ForegroundColor Yellow
Copy-Item "$ScriptDir\theme.json" -Destination (Join-Path $reportPath "theme.json") -Force

# Create report.json for Power BI
$reportJson = @{
    version = "1.0"
    themeFile = "theme.json"
} | ConvertTo-Json -Depth 10
$reportJson | Set-Content (Join-Path $reportPath "report.json") -Encoding UTF8

# Create .pbip file
$pbipContent = @{
    version = "1.0"
    artifacts = @(
        @{
            report = @{
                path = "definition/report"
            }
        }
    )
} | ConvertTo-Json -Depth 10
$pbipContent | Set-Content (Join-Path $pbipPath "$ProjectName.pbip") -Encoding UTF8

# Create database.json for the model
$databaseJson = @{
    name = $ProjectName
    compatibilityLevel = 1567
} | ConvertTo-Json
$databaseJson | Set-Content (Join-Path $modelPath "database.json") -Encoding UTF8

Write-Host "  Theme and configuration files copied." -ForegroundColor Green

# Generate import script for Power BI Desktop
Write-Host "[5/5] Generating Power BI Desktop automation script..." -ForegroundColor Yellow

$pbiAutoScript = @"
# Power BI Desktop Automation Script
# Run this script to import the dashboard into Power BI Desktop

`$dataSource = "$DataSourcePath"
`$themePath = "$ScriptDir\theme.json"
`$measuresPath = "$ScriptDir\measures.dax"

Write-Host "=== Power BI Import Instructions ===" -ForegroundColor Cyan
Write-Host ""
Write-Host "1. Open Power BI Desktop" -ForegroundColor Yellow
Write-Host ""
Write-Host "2. Load Data:" -ForegroundColor Yellow
Write-Host "   - Go to Home > Get Data > Excel" -ForegroundColor White
Write-Host "   - Navigate to: `$dataSource" -ForegroundColor White
Write-Host "   - Select ALL 11 tables and click Load" -ForegroundColor White
Write-Host ""
Write-Host "3. Apply Theme:" -ForegroundColor Yellow
Write-Host "   - Go to View > Themes > Browse for themes" -ForegroundColor White
Write-Host "   - Select: `$themePath" -ForegroundColor White
Write-Host ""
Write-Host "4. Add Measures:" -ForegroundColor Yellow
Write-Host "   - Open `$measuresPath in a text editor" -ForegroundColor White
Write-Host "   - Copy each measure into Power BI (Modeling > New Measure)" -ForegroundColor White
Write-Host ""
Write-Host "5. Build Relationships:" -ForegroundColor Yellow
Write-Host "   - Go to Model View" -ForegroundColor White
Write-Host "   - Verify auto-detected relationships" -ForegroundColor White
Write-Host "   - Add any missing relationships per data_model.json" -ForegroundColor White
Write-Host ""

# Check if Tabular Editor is installed
`$tePathV2 = "C:\Program Files (x86)\Tabular Editor\TabularEditor.exe"
`$tePathV3 = "C:\Program Files\Tabular Editor 3\TabularEditor3.exe"

if (Test-Path `$tePathV3) {
    Write-Host "Tabular Editor 3 detected! You can use advanced automation." -ForegroundColor Green
    Write-Host "Run: & '`$tePathV3' '$updatedModelPath'" -ForegroundColor Cyan
} elseif (Test-Path `$tePathV2) {
    Write-Host "Tabular Editor 2 detected! You can use advanced automation." -ForegroundColor Green
    Write-Host "Run: & '`$tePathV2' '$updatedModelPath'" -ForegroundColor Cyan
} else {
    Write-Host "TIP: Install Tabular Editor for advanced model editing:" -ForegroundColor Yellow
    Write-Host "     https://github.com/TabularEditor/TabularEditor/releases" -ForegroundColor White
}
"@

$pbiAutoScript | Set-Content (Join-Path $OutputPath "Import-ToPowerBI.ps1") -Encoding UTF8

Write-Host "  Automation script generated." -ForegroundColor Green

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "BUILD COMPLETE!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host ""
Write-Host "Output Location: $pbipPath" -ForegroundColor Cyan
Write-Host ""
Write-Host "Next Steps:" -ForegroundColor Yellow
Write-Host "  Option 1 (Recommended): Open Power BI Desktop and run:" -ForegroundColor White
Write-Host "    .\Output\Import-ToPowerBI.ps1" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Option 2 (If Tabular Editor installed):" -ForegroundColor White
Write-Host "    Open the model.bim file directly in Tabular Editor" -ForegroundColor Cyan
Write-Host "    Path: $updatedModelPath" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Option 3 (PBIP format - Power BI Desktop June 2023+):" -ForegroundColor White
Write-Host "    Open the .pbip file directly in Power BI Desktop" -ForegroundColor Cyan
Write-Host "    Path: $pbipPath\$ProjectName.pbip" -ForegroundColor Cyan
Write-Host ""
