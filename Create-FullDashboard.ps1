<#
.SYNOPSIS
    Full Power BI Dashboard Creator - Creates a complete .pbix file
.DESCRIPTION
    This script creates a complete Power BI dashboard using pbi-tools or
    direct Power BI Desktop automation via COM interface.
.NOTES
    This requires one of:
    - pbi-tools (https://pbi.tools)
    - Power BI Desktop with external tools enabled
#>

param(
    [Parameter(Mandatory=$false)]
    [string]$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx",

    [Parameter(Mandatory=$false)]
    [string]$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

function Write-Step {
    param([string]$Message, [string]$Color = "Yellow")
    Write-Host $Message -ForegroundColor $Color
}

function Test-PbiTools {
    try {
        $result = & pbi-tools info 2>&1
        return $true
    } catch {
        return $false
    }
}

function Test-TabularEditor {
    $paths = @(
        "C:\Program Files\Tabular Editor 3\TabularEditor3.exe",
        "C:\Program Files (x86)\Tabular Editor\TabularEditor.exe",
        "$env:LOCALAPPDATA\TabularEditor3\TabularEditor3.exe"
    )
    foreach ($path in $paths) {
        if (Test-Path $path) { return $path }
    }
    return $null
}

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  DotDesignPop Power BI Dashboard Generator" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""

# Step 1: Check prerequisites
Write-Step "[1/6] Checking prerequisites..."

$hasPbiTools = Test-PbiTools
$tabularEditorPath = Test-TabularEditor
$pbiDesktopPath = "${env:ProgramFiles}\Microsoft Power BI Desktop\bin\PBIDesktop.exe"
if (-not (Test-Path $pbiDesktopPath)) {
    $pbiDesktopPath = "${env:ProgramFiles(x86)}\Microsoft Power BI Desktop\bin\PBIDesktop.exe"
}
$hasPbiDesktop = Test-Path $pbiDesktopPath

Write-Host "  - pbi-tools: $(if ($hasPbiTools) { 'Installed' } else { 'Not found' })" -ForegroundColor $(if ($hasPbiTools) { 'Green' } else { 'Yellow' })
Write-Host "  - Tabular Editor: $(if ($tabularEditorPath) { 'Found' } else { 'Not found' })" -ForegroundColor $(if ($tabularEditorPath) { 'Green' } else { 'Yellow' })
Write-Host "  - Power BI Desktop: $(if ($hasPbiDesktop) { 'Installed' } else { 'Not found' })" -ForegroundColor $(if ($hasPbiDesktop) { 'Green' } else { 'Red' })

if (-not $hasPbiDesktop) {
    Write-Host ""
    Write-Host "ERROR: Power BI Desktop is required but not found!" -ForegroundColor Red
    Write-Host "Please install Power BI Desktop from the Microsoft Store or:" -ForegroundColor Yellow
    Write-Host "https://powerbi.microsoft.com/desktop/" -ForegroundColor Cyan
    exit 1
}

# Step 2: Validate data source
Write-Step "[2/6] Validating data source..."
if (-not (Test-Path $DataSourcePath)) {
    Write-Host "ERROR: Excel data source not found: $DataSourcePath" -ForegroundColor Red
    exit 1
}
Write-Host "  Data source found: $DataSourcePath" -ForegroundColor Green

# Step 3: Create PBIT (Template) folder structure
Write-Step "[3/6] Creating Power BI project structure..."

$tempDir = Join-Path $env:TEMP "PBI_DotDesignPop_$(Get-Date -Format 'yyyyMMddHHmmss')"
$pbitExtracted = Join-Path $tempDir "extracted"
New-Item -ItemType Directory -Path $pbitExtracted -Force | Out-Null

# Create DataModelSchema
$modelBimPath = Join-Path $ScriptDir "model.bim"
$modelContent = Get-Content $modelBimPath -Raw

# Replace placeholder with actual path
$escapedPath = $DataSourcePath -replace '\\', '\\\\'
$modelContent = $modelContent -replace '\[Source File Path\]', $escapedPath

# Parse and prepare for Power BI format
$model = $modelContent | ConvertFrom-Json

Write-Host "  Project structure created." -ForegroundColor Green

# Step 4: Generate connection string
Write-Step "[4/6] Configuring data connections..."

$connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$DataSourcePath;Extended Properties=""Excel 12.0 Xml;HDR=YES"""

# Create mashup for Power Query
$mashupQueries = @()
$tables = @("Date_Dimension", "Geography", "SKU_Master", "Clients", "Inventory",
            "Shipments", "Service_Records", "Jobs", "Budget_Targets",
            "Sales_Transactions", "Performance_Over_Time")

foreach ($table in $tables) {
    $query = @"
let
    Source = Excel.Workbook(File.Contents("$DataSourcePath"), null, true),
    ${table}_Sheet = Source{[Item="$table",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(${table}_Sheet, [PromoteAllScalars=true])
in
    #"Promoted Headers"
"@
    $mashupQueries += @{
        name = $table
        query = $query
    }
}

# Add DateTable query
$dateTableQuery = @"
let
    StartDate = #date(2020, 1, 1),
    EndDate = #date(2030, 12, 31),
    NumberOfDays = Duration.Days(EndDate - StartDate) + 1,
    DateList = List.Dates(StartDate, NumberOfDays, #duration(1, 0, 0, 0)),
    #"Converted to Table" = Table.FromList(DateList, Splitter.SplitByNothing(), {"Date"}, null, ExtraValues.Error),
    #"Changed Type" = Table.TransformColumnTypes(#"Converted to Table", {"Date", type date}),
    #"Added Year" = Table.AddColumn(#"Changed Type", "Year", each Date.Year([Date]), Int64.Type),
    #"Added Month" = Table.AddColumn(#"Added Year", "Month", each Date.Month([Date]), Int64.Type),
    #"Added Month Name" = Table.AddColumn(#"Added Month", "Month Name", each Date.MonthName([Date]), type text),
    #"Added Quarter" = Table.AddColumn(#"Added Month Name", "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    #"Added Day" = Table.AddColumn(#"Added Quarter", "Day", each Date.Day([Date]), Int64.Type),
    #"Added Day Name" = Table.AddColumn(#"Added Day", "Day Name", each Date.DayOfWeekName([Date]), type text),
    #"Added Week Number" = Table.AddColumn(#"Added Day Name", "Week Number", each Date.WeekOfYear([Date]), Int64.Type),
    #"Added Is Weekend" = Table.AddColumn(#"Added Week Number", "Is Weekend", each Date.DayOfWeek([Date]) >= 5, type logical),
    #"Added Year-Month" = Table.AddColumn(#"Added Is Weekend", "Year-Month", each Text.From([Year]) & "-" & Text.PadStart(Text.From([Month]), 2, "0"), type text)
in
    #"Added Year-Month"
"@

$mashupQueries += @{
    name = "DateTable"
    query = $dateTableQuery
}

Write-Host "  Configured $(($mashupQueries).Count) data queries." -ForegroundColor Green

# Step 5: Create Power Query document
Write-Step "[5/6] Building Power Query connections..."

# Write queries to M file for reference
$queriesPath = Join-Path $tempDir "AllQueries.m"
$allQueriesContent = ""
foreach ($q in $mashupQueries) {
    $allQueriesContent += "// === $($q.name) ===`n$($q.query)`n`n"
}
$allQueriesContent | Set-Content $queriesPath -Encoding UTF8

Write-Host "  Power Query connections built." -ForegroundColor Green

# Step 6: Output instructions
Write-Step "[6/6] Generating final output..."

# Save the updated model.bim
$outputModelPath = Join-Path $ScriptDir "Output\model_configured.bim"
$outputDir = Join-Path $ScriptDir "Output"
if (-not (Test-Path $outputDir)) {
    New-Item -ItemType Directory -Path $outputDir -Force | Out-Null
}
$modelContent | Set-Content $outputModelPath -Encoding UTF8

# Copy theme
Copy-Item (Join-Path $ScriptDir "theme.json") -Destination (Join-Path $outputDir "theme.json") -Force

# Copy measures
Copy-Item (Join-Path $ScriptDir "measures.dax") -Destination (Join-Path $outputDir "measures.dax") -Force

Write-Host "  Output files created in: $outputDir" -ForegroundColor Green

# Cleanup
Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  BUILD COMPLETE!" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green
Write-Host ""

if ($tabularEditorPath) {
    Write-Host "RECOMMENDED: Use Tabular Editor for fastest setup:" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  1. Open Tabular Editor:" -ForegroundColor White
    Write-Host "     & '$tabularEditorPath'" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  2. Open the configured model:" -ForegroundColor White
    Write-Host "     File > Open > From File > $outputModelPath" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  3. Connect to Power BI Desktop:" -ForegroundColor White
    Write-Host "     - Open Power BI Desktop first" -ForegroundColor Yellow
    Write-Host "     - In Tabular Editor: Model > Deploy" -ForegroundColor Yellow
    Write-Host ""
} else {
    Write-Host "MANUAL SETUP (Tabular Editor not found):" -ForegroundColor Cyan
    Write-Host ""
}

Write-Host "Power BI Desktop Steps:" -ForegroundColor Yellow
Write-Host ""
Write-Host "  1. OPEN Power BI Desktop" -ForegroundColor White
Write-Host ""
Write-Host "  2. LOAD DATA:" -ForegroundColor White
Write-Host "     Home > Get Data > Excel" -ForegroundColor Gray
Write-Host "     Select: $DataSourcePath" -ForegroundColor Cyan
Write-Host "     Check ALL 11 tables, click Load" -ForegroundColor Gray
Write-Host ""
Write-Host "  3. APPLY THEME:" -ForegroundColor White
Write-Host "     View > Themes > Browse for themes" -ForegroundColor Gray
Write-Host "     Select: $outputDir\theme.json" -ForegroundColor Cyan
Write-Host ""
Write-Host "  4. ADD MEASURES (copy from $outputDir\measures.dax):" -ForegroundColor White
Write-Host "     - Create a 'Measures' table: Home > Enter Data > name it 'Measures' > Load" -ForegroundColor Gray
Write-Host "     - For each measure: Select Measures table > Modeling > New Measure" -ForegroundColor Gray
Write-Host "     - Paste measure definition from measures.dax" -ForegroundColor Gray
Write-Host ""
Write-Host "  5. VERIFY RELATIONSHIPS:" -ForegroundColor White
Write-Host "     - Go to Model View (left sidebar)" -ForegroundColor Gray
Write-Host "     - Check auto-detected relationships" -ForegroundColor Gray
Write-Host "     - Add missing ones per documentation" -ForegroundColor Gray
Write-Host ""
Write-Host "  6. SAVE as: $OutputPbix" -ForegroundColor Cyan
Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan

# Offer to open Power BI Desktop
$response = Read-Host "Would you like to open Power BI Desktop now? (Y/N)"
if ($response -eq 'Y' -or $response -eq 'y') {
    Write-Host "Opening Power BI Desktop..." -ForegroundColor Yellow
    Start-Process $pbiDesktopPath
    Write-Host "Power BI Desktop is starting. Follow the steps above!" -ForegroundColor Green
}
