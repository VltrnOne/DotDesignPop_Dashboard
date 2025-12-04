# Power BI Automation using Mouse Clicks
# More reliable for Store apps that don't receive SendKeys well

Add-Type -AssemblyName System.Windows.Forms

Add-Type @"
using System;
using System.Runtime.InteropServices;

public class MouseOps {
    [DllImport("user32.dll")]
    public static extern bool SetCursorPos(int X, int Y);

    [DllImport("user32.dll")]
    public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, int dwExtraInfo);

    public const uint MOUSEEVENTF_LEFTDOWN = 0x02;
    public const uint MOUSEEVENTF_LEFTUP = 0x04;
    public const uint MOUSEEVENTF_RIGHTDOWN = 0x08;
    public const uint MOUSEEVENTF_RIGHTUP = 0x10;

    public static void Click(int x, int y) {
        SetCursorPos(x, y);
        mouse_event(MOUSEEVENTF_LEFTDOWN | MOUSEEVENTF_LEFTUP, 0, 0, 0, 0);
    }

    public static void DoubleClick(int x, int y) {
        SetCursorPos(x, y);
        mouse_event(MOUSEEVENTF_LEFTDOWN | MOUSEEVENTF_LEFTUP, 0, 0, 0, 0);
        System.Threading.Thread.Sleep(100);
        mouse_event(MOUSEEVENTF_LEFTDOWN | MOUSEEVENTF_LEFTUP, 0, 0, 0, 0);
    }
}

public class Win32 {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    public struct RECT {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }
}
"@

$DataSourcePath = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
$OutputPbix = "C:\Users\vltrn\Documents\my-project\DotDesignPop_Dashboard\DotDesignPop_Dashboard.pbix"

function Get-PBIWindow {
    $pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($pbi -and $pbi.MainWindowHandle -ne 0) {
        $rect = New-Object Win32+RECT
        [Win32]::GetWindowRect($pbi.MainWindowHandle, [ref]$rect) | Out-Null
        return @{
            Process = $pbi
            Left = $rect.Left
            Top = $rect.Top
            Width = $rect.Right - $rect.Left
            Height = $rect.Bottom - $rect.Top
        }
    }
    return $null
}

function Click-At {
    param([int]$X, [int]$Y, [int]$Delay = 500)
    [MouseOps]::Click($X, $Y)
    Start-Sleep -Milliseconds $Delay
}

function Type-Text {
    param([string]$Text)
    # Use clipboard and Ctrl+V for reliable text entry
    Set-Clipboard -Value $Text
    Start-Sleep -Milliseconds 200
    [System.Windows.Forms.SendKeys]::SendWait("^v")
    Start-Sleep -Milliseconds 300
}

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Power BI Mouse Automation" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "DO NOT TOUCH MOUSE OR KEYBOARD!" -ForegroundColor Red
Write-Host ""

$win = Get-PBIWindow
if (-not $win) {
    Write-Host "ERROR: Power BI Desktop not found!" -ForegroundColor Red
    exit 1
}

# Maximize and focus
[Win32]::ShowWindow($win.Process.MainWindowHandle, 3) | Out-Null  # SW_MAXIMIZE
[Win32]::SetForegroundWindow($win.Process.MainWindowHandle) | Out-Null
Start-Sleep -Seconds 2

# Get updated window position
$win = Get-PBIWindow

Write-Host "Window: $($win.Left),$($win.Top) - $($win.Width)x$($win.Height)" -ForegroundColor Gray
Write-Host ""
Write-Host "Starting in 3 seconds..." -ForegroundColor Yellow
Start-Sleep -Seconds 3

# On the "Add data to your report" screen, there's usually:
# - A prominent "Excel" button/tile
# - Or we need to click Home > Get Data

# First approach: Click on "Excel workbook" tile if visible
# These are typically in the center of the screen

$centerX = $win.Left + ($win.Width / 2)
$centerY = $win.Top + ($win.Height / 2)

Write-Host "[1/6] Looking for Excel option..." -ForegroundColor Yellow

# On the welcome screen, Excel tile is usually around center-left area
# Try clicking on the "Excel workbook" text/icon area
# Typical position: about 1/3 from left, middle vertically

$excelTileX = $win.Left + [int]($win.Width * 0.25)
$excelTileY = $win.Top + [int]($win.Height * 0.45)

Write-Host "       Clicking at: $excelTileX, $excelTileY" -ForegroundColor Gray
Click-At -X $excelTileX -Y $excelTileY -Delay 1000

Start-Sleep -Seconds 2

# If that didn't work, try the Home ribbon > Get Data
# Home tab is typically at top, Get Data button is on the left of the ribbon

Write-Host "[2/6] Trying Home > Get Data..." -ForegroundColor Yellow

$homeTabX = $win.Left + 80
$homeTabY = $win.Top + 50
Click-At -X $homeTabX -Y $homeTabY -Delay 500

$getDataX = $win.Left + 100
$getDataY = $win.Top + 100
Click-At -X $getDataX -Y $getDataY -Delay 1000

Start-Sleep -Seconds 2

# Look for Excel in the dropdown or dialog
Write-Host "[3/6] Selecting Excel..." -ForegroundColor Yellow

# If a dropdown appeared, Excel is usually near top
$excelOptionX = $win.Left + 150
$excelOptionY = $win.Top + 200
Click-At -X $excelOptionX -Y $excelOptionY -Delay 1000

Start-Sleep -Seconds 3

Write-Host "[4/6] Entering file path..." -ForegroundColor Yellow

# A file dialog should open - type the path
Type-Text -Text $DataSourcePath
Start-Sleep -Milliseconds 500

# Press Enter
[System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
Start-Sleep -Seconds 5

Write-Host "[5/6] Loading data from Navigator..." -ForegroundColor Yellow

# In Navigator, click "Select All" checkbox or select tables
# Then click Load button

# Select all - usually there's a checkbox at top
$selectAllX = $win.Left + 50
$selectAllY = $win.Top + 180
Click-At -X $selectAllX -Y $selectAllY -Delay 500

# Or try Ctrl+A
[System.Windows.Forms.SendKeys]::SendWait("^a")
Start-Sleep -Seconds 1

# Click Load button - usually bottom right of Navigator
$loadBtnX = $win.Left + [int]($win.Width * 0.85)
$loadBtnY = $win.Top + [int]($win.Height * 0.9)
Click-At -X $loadBtnX -Y $loadBtnY -Delay 500

Write-Host "       Waiting for data to load (60 seconds)..." -ForegroundColor Gray
Start-Sleep -Seconds 60

Write-Host "[6/6] Saving file..." -ForegroundColor Yellow

# Ctrl+S to save
[System.Windows.Forms.SendKeys]::SendWait("^s")
Start-Sleep -Seconds 2

# Enter filename
Type-Text -Text $OutputPbix
[System.Windows.Forms.SendKeys]::SendWait("{ENTER}")

Start-Sleep -Seconds 10

Write-Host ""
Write-Host "================================================" -ForegroundColor Green
Write-Host "  AUTOMATION FINISHED" -ForegroundColor Green
Write-Host "================================================" -ForegroundColor Green

$pbi = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
Write-Host "Window: $($pbi.MainWindowTitle)" -ForegroundColor Cyan

if (Test-Path $OutputPbix) {
    Write-Host "File saved successfully!" -ForegroundColor Green
} else {
    Write-Host "Please check Power BI Desktop manually" -ForegroundColor Yellow
}
