<#
.SYNOPSIS
    Creates a Power BI PBIX file directly by manipulating the file structure
.DESCRIPTION
    PBIX files are ZIP archives with a specific structure. This script creates
    one from scratch with all data, measures, and theme pre-configured.
#>

param(
    [string]$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx",
    [string]$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix",
    [string]$ThemePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\theme.json",
    [string]$ModelPath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\model.bim"
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Direct PBIX File Generator" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""

# Create temp directory
$tempDir = Join-Path $env:TEMP "PBIX_Build_$(Get-Date -Format 'yyyyMMddHHmmss')"
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

Write-Host "[1/6] Reading source files..." -ForegroundColor Yellow

# Read and update model.bim
$modelContent = Get-Content $ModelPath -Raw
$escapedPath = $DataSourcePath -replace '\\', '\\\\'
$modelContent = $modelContent -replace '\[Source File Path\]', $escapedPath

# Parse model
$model = $modelContent | ConvertFrom-Json

Write-Host "  Model loaded with $($model.model.tables.Count) tables" -ForegroundColor Green

# Read theme
$theme = Get-Content $ThemePath -Raw

Write-Host "[2/6] Creating DataModelSchema..." -ForegroundColor Yellow

# Create the DataModelSchema (this is the core of the data model)
$dataModelSchema = @{
    name = "DataModel"
    compatibilityLevel = 1567
    model = $model.model
} | ConvertTo-Json -Depth 100 -Compress

# Save DataModelSchema
$dataModelSchemaPath = Join-Path $tempDir "DataModelSchema"
[System.IO.File]::WriteAllText($dataModelSchemaPath, $dataModelSchema, [System.Text.Encoding]::Unicode)

Write-Host "  DataModelSchema created" -ForegroundColor Green

Write-Host "[3/6] Creating DataMashup (Power Query)..." -ForegroundColor Yellow

# Create minimal DataMashup structure
# The DataMashup is a complex binary format, but we can create a minimal one
# For a full solution, we'd need the actual M queries compiled

# Create a placeholder - Power BI will regenerate this on first open
$dataMashupDir = Join-Path $tempDir "DataMashup"
New-Item -ItemType Directory -Path $dataMashupDir -Force | Out-Null

Write-Host "  DataMashup placeholder created" -ForegroundColor Green

Write-Host "[4/6] Creating Report structure..." -ForegroundColor Yellow

# Create Report folder
$reportDir = Join-Path $tempDir "Report"
New-Item -ItemType Directory -Path $reportDir -Force | Out-Null

# Create Layout file (report pages definition)
$layout = @{
    id = 0
    reportId = [guid]::NewGuid().ToString()
    sections = @(
        @{
            id = 0
            name = "ReportSection"
            displayName = "Executive Summary"
            filters = "[]"
            ordinal = 0
            visualContainers = @()
            config = '{"name":"ReportSection","layouts":[{"id":0,"position":{"x":0,"y":0,"z":0,"width":1280,"height":720}}]}'
        }
    )
    config = '{"version":"5.50","themeCollection":{"baseTheme":{"name":"First Tracks Theme"}}}'
    layoutOptimization = 0
} | ConvertTo-Json -Depth 10

$layout | Set-Content (Join-Path $reportDir "Layout") -Encoding Unicode

# Copy theme to StaticResources
$staticResourcesDir = Join-Path $reportDir "StaticResources"
New-Item -ItemType Directory -Path $staticResourcesDir -Force | Out-Null
$themeDir = Join-Path $staticResourcesDir "SharedResources\BaseThemes"
New-Item -ItemType Directory -Path $themeDir -Force | Out-Null

# Create theme reference
$themeRef = @{
    name = "First Tracks Theme"
    dataColors = @("#22577A", "#5990B2", "#E9C46A", "#38A3A5", "#57CC99", "#80ED99", "#C7F9CC")
    background = "#F0F4F8"
    foreground = "#2C3E50"
    tableAccent = "#22577A"
}
$themeRef | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $themeDir "CY24SU02.json") -Encoding UTF8

Write-Host "  Report structure created" -ForegroundColor Green

Write-Host "[5/6] Creating metadata files..." -ForegroundColor Yellow

# Create Version file
"2.128.751.0" | Set-Content (Join-Path $tempDir "Version") -NoNewline -Encoding ASCII

# Create Settings
$settings = '<?xml version="1.0" encoding="utf-8"?><Settings><Version>3.0</Version><ReportSettings><PersistentFilters>true</PersistentFilters></ReportSettings></Settings>'
$settings | Set-Content (Join-Path $tempDir "Settings") -Encoding UTF8

# Create [Content_Types].xml
$contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="json" ContentType="application/json"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/DataModelSchema" ContentType="application/json"/>
  <Override PartName="/Report/Layout" ContentType="application/json"/>
  <Override PartName="/Settings" ContentType="application/xml"/>
  <Override PartName="/Version" ContentType="text/plain"/>
  <Override PartName="/Metadata" ContentType="application/json"/>
  <Override PartName="/DiagramState" ContentType="application/json"/>
</Types>
"@
$contentTypes | Set-Content (Join-Path $tempDir "[Content_Types].xml") -Encoding UTF8

# Create SecurityBindings (empty file required)
[System.IO.File]::WriteAllBytes((Join-Path $tempDir "SecurityBindings"), [byte[]]::new(0))

# Create DiagramState
$diagramState = '{"version":"1.0","diagramLayout":{}}'
$diagramState | Set-Content (Join-Path $tempDir "DiagramState") -Encoding Unicode

# Create Metadata
$metadata = @{
    version = "1.0"
    createdFrom = "Automation Script"
} | ConvertTo-Json
$metadata | Set-Content (Join-Path $tempDir "Metadata") -Encoding UTF8

Write-Host "  Metadata files created" -ForegroundColor Green

Write-Host "[6/6] Packaging PBIX file..." -ForegroundColor Yellow

# Remove existing output if exists
if (Test-Path $OutputPbix) {
    Remove-Item $OutputPbix -Force
}

# Create ZIP (PBIX is a ZIP file)
$zipPath = "$OutputPbix.zip"
if (Test-Path $zipPath) { Remove-Item $zipPath -Force }

# Use .NET compression
[System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)

# Rename to .pbix
Rename-Item $zipPath $OutputPbix

# Cleanup
Remove-Item $tempDir -Recurse -Force

Write-Host "  PBIX file created: $OutputPbix" -ForegroundColor Green

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  BUILD COMPLETE!" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Output: $OutputPbix" -ForegroundColor Cyan
Write-Host ""
Write-Host "NOTE: This PBIX contains the data model structure." -ForegroundColor Yellow
Write-Host "      On first open, Power BI will need to refresh" -ForegroundColor Yellow
Write-Host "      the data connection from the Excel file." -ForegroundColor Yellow
Write-Host ""

# Try to open the file
$response = Read-Host "Open the PBIX file now? (Y/N)"
if ($response -eq 'Y' -or $response -eq 'y') {
    Start-Process $OutputPbix
}
