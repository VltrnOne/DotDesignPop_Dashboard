# Add DAX Measures to Power BI via Clipboard Automation
#
# INSTRUCTIONS:
# 1. In Power BI, select the "Measures" table in Fields pane
# 2. Run this script
# 3. Click on Power BI when prompted
# 4. The script will add each measure automatically

Add-Type -AssemblyName System.Windows.Forms
$wshell = New-Object -ComObject WScript.Shell

# Key measures to add (most important ones for a functional dashboard)
$measures = @(
    # Revenue & Financial
    'Total Revenue = SUM(''Performance_Over_Time''[Revenue])',
    'Total Net Price = SUM(''Sales_Transactions''[Net_Price])',
    'Total Unit Price = SUM(''Sales_Transactions''[Unit_Price])',
    'Total Unit Cost = SUM(''Sales_Transactions''[Unit_Cost])',
    'Total Discount = SUM(''Sales_Transactions''[Discount])',
    'Avg Net Price = AVERAGE(''Sales_Transactions''[Net_Price])',
    'Profit Margin Percent % = AVERAGE(''Sales_Transactions''[Profit_Margin_Percent])',

    # Shipping
    'Total Shipping Cost = SUM(''Shipments''[Shipping_Cost])',
    'Total Shipments Records = COUNTROWS(''Shipments'')',
    'Avg Delivery Rating = AVERAGE(''Shipments''[Delivery_Rating])',
    'Count of Carrier = DISTINCTCOUNT(''Shipments''[Carrier])',
    'Count of Delivery Status = DISTINCTCOUNT(''Shipments''[Delivery_Status])',

    # Service
    'Total Service Records Records = COUNTROWS(''Service_Records'')',
    'Total Labor Cost = SUM(''Service_Records''[Labor_Cost])',
    'Total Parts Cost = SUM(''Service_Records''[Parts_Cost])',
    'Total Total Cost = SUM(''Service_Records''[Total_Cost])',
    'Customer Satisfaction % = AVERAGE(''Service_Records''[Customer_Satisfaction])',
    'Count of Service Status = DISTINCTCOUNT(''Service_Records''[Service_Status])',
    'Count of Issue Type = DISTINCTCOUNT(''Service_Records''[Issue_Type])',

    # Jobs
    'Total Job Value = SUM(''Jobs''[Job_Value])',
    'Total Jobs Records = COUNTROWS(''Jobs'')',
    'Count of Job Status = DISTINCTCOUNT(''Jobs''[Job_Status])',

    # Inventory
    'Total Inventory Records = COUNTROWS(''Inventory'')',
    'Count of Status = DISTINCTCOUNT(''Inventory''[Status])',
    'Count of Condition = DISTINCTCOUNT(''Inventory''[Condition])',

    # Clients
    'Total Clients Records = COUNTROWS(''Clients'')',
    'Count of Client Type = DISTINCTCOUNT(''Clients''[Client_Type])',
    'Count of Vip Status = DISTINCTCOUNT(''Clients''[VIP_Status])',

    # SKU/Products
    'Total Sku Master Records = COUNTROWS(''SKU_Master'')',
    'Count of Category = DISTINCTCOUNT(''SKU_Master''[Category])',
    'Margin Percent % = AVERAGE(''SKU_Master''[Margin_Percent])',

    # Geography
    'Count of Region = DISTINCTCOUNT(''Geography''[Region])',
    'Count of State = DISTINCTCOUNT(''Geography''[State])',
    'Total Geography Records = COUNTROWS(''Geography'')',

    # Budget
    'Total Target Revenue = SUM(''Budget_Targets''[Target_Revenue])',
    'Total Budget Shipping Cost = SUM(''Budget_Targets''[Budget_Shipping_Cost])',
    'Total Budget Service Cost = SUM(''Budget_Targets''[Budget_Service_Cost])',

    # Performance
    'Service Completion Rate % = AVERAGE(''Performance_Over_Time''[Service_Completion_Rate])',
    'Average Delivery Days % = AVERAGE(''Performance_Over_Time''[Average_Delivery_Days])'
)

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  DAX Measures Auto-Add Script" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "This will add $($measures.Count) measures to Power BI." -ForegroundColor White
Write-Host ""
Write-Host "BEFORE STARTING:" -ForegroundColor Yellow
Write-Host "  1. Make sure 'Measures' table is selected in Fields pane" -ForegroundColor White
Write-Host "  2. Click on Power BI Desktop window when countdown starts" -ForegroundColor White
Write-Host "  3. DO NOT touch keyboard/mouse during automation" -ForegroundColor Red
Write-Host ""

$confirm = Read-Host "Press ENTER to start (or Ctrl+C to cancel)"

Write-Host ""
Write-Host "CLICK ON POWER BI NOW!" -ForegroundColor Red
Write-Host ""

for ($i = 5; $i -gt 0; $i--) {
    Write-Host "$i..." -ForegroundColor Yellow
    Start-Sleep -Seconds 1
}

Write-Host ""
Write-Host "Starting..." -ForegroundColor Green
Write-Host ""

$success = 0
$failed = 0

foreach ($measure in $measures) {
    $name = ($measure -split ' = ')[0]
    Write-Host "Adding: $name" -ForegroundColor Cyan

    try {
        # Open new measure dialog (Alt+H, then M for Measure, or just Alt+M in some versions)
        $wshell.SendKeys("%h")  # Alt+H for Home
        Start-Sleep -Milliseconds 300
        $wshell.SendKeys("m")   # M for New Measure
        Start-Sleep -Milliseconds 800

        # Clear formula bar and paste measure
        $wshell.SendKeys("^a")  # Select all in formula bar
        Start-Sleep -Milliseconds 200

        [System.Windows.Forms.Clipboard]::SetText($measure)
        Start-Sleep -Milliseconds 100
        $wshell.SendKeys("^v")  # Paste
        Start-Sleep -Milliseconds 300

        $wshell.SendKeys("{ENTER}")  # Confirm
        Start-Sleep -Milliseconds 500

        $success++
    } catch {
        Write-Host "  Failed: $_" -ForegroundColor Red
        $failed++
    }
}

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  COMPLETE!" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Added: $success measures" -ForegroundColor Green
if ($failed -gt 0) {
    Write-Host "Failed: $failed measures" -ForegroundColor Red
}
Write-Host ""
Write-Host "Don't forget to save your file (Ctrl+S)!" -ForegroundColor Yellow
