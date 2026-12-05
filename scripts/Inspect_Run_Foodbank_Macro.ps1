[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms
$repo = Split-Path -Parent $PSScriptRoot
$sourceName = "En - Holiday Foodbank Campaign.xlsx"
$macroName = "Foodbank_Donation_Counter.xlsm"
$sourcePath = Join-Path $repo $sourceName
$macroPath = Join-Path $repo $macroName
$logPath = Join-Path $repo "Excel_Macro_Run_Log.txt"

function Write-Log {
    param([string] $Message)
    $line = "{0:u} {1}" -f (Get-Date), $Message
    $line | Tee-Object -FilePath $logPath -Append
}

if (-not (Test-Path -LiteralPath $sourcePath)) {
    Write-Log "FAIL: Campaign workbook not found: $sourcePath"
    throw "Campaign workbook not found"
}
if (-not (Test-Path -LiteralPath $macroPath)) {
    Write-Log "FAIL: Macro workbook not found: $macroPath"
    throw "Macro workbook not found"
}

$excel = $null
try {
    $excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    Write-Log "Using an existing Excel process."
} catch {
    $excel = New-Object -ComObject Excel.Application
    Write-Log "Started a new Excel process."
}

$sourceBook = $null
$macroBook = $null
try {
    $excel.Visible = $true
    $excel.DisplayAlerts = $false

    for ($i = 1; $i -le $excel.Workbooks.Count; $i++) {
        if ($excel.Workbooks.Item($i).Name -ieq $sourceName) {
            if ($null -ne $sourceBook) {
                throw "More than one open workbook is named '$sourceName'. Close the duplicate and try again."
            }
            $sourceBook = $excel.Workbooks.Item($i)
        }
        if ($excel.Workbooks.Item($i).Name -ieq $macroName) {
            if ($null -ne $macroBook) {
                throw "More than one open workbook is named '$macroName'. Close the duplicate and try again."
            }
            $macroBook = $excel.Workbooks.Item($i)
        }
    }

    if ($null -eq $sourceBook) {
        $sourceBook = $excel.Workbooks.Open($sourcePath)
        Write-Log "Opened campaign workbook: $sourcePath"
    } else {
        Write-Log "Using already-open campaign workbook: $sourceName"
    }
    if ($sourceBook.ReadOnly) {
        throw "Campaign workbook is read-only. Remove read-only protection before running the macro."
    }

    if ($null -eq $macroBook) {
        $macroBook = $excel.Workbooks.Open($macroPath)
        Write-Log "Opened macro workbook: $macroPath"
    } else {
        Write-Log "Using already-open macro workbook: $macroName"
    }

    $macroBook.Activate()
    $excel.Run("$macroName!UpdateCashierDonationCounts")

    $dashboard = $macroBook.Worksheets.Item("Dashboard")
    $status = [string] $dashboard.Range("C12").Value2
    if ([string]::IsNullOrWhiteSpace($status)) {
        throw "The macro returned no status in Dashboard!C12."
    }
    if ($status.StartsWith("ERROR:", [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Macro failed: $status"
    }

    $summary = $sourceBook.Worksheets.Item("Cashier Donation Summary")
    $grandTotalRow = 0
    for ($row = 1; $row -le $summary.UsedRange.Rows.Count; $row++) {
        if ([string] $summary.Cells.Item($row, 1).Value2 -ieq "Grand Total") {
            $grandTotalRow = $row
            break
        }
    }
    $count = if ($grandTotalRow -gt 0) { [string] $summary.Cells.Item($grandTotalRow, 2).Value2 } else { "not found" }
    $dollars = if ($grandTotalRow -gt 0) { [string] $summary.Cells.Item($grandTotalRow, 3).Value2 } else { "not found" }

    Write-Log "PASS: $status"
    Write-Log "Summary grand total: donations=$count, dollars=$dollars"
    Write-Log "Campaign workbook left open and unsaved. Save it manually when ready."
    [void] [System.Windows.Forms.MessageBox]::Show(
        "Macro completed successfully.`r`nStatus: $status`r`nGrand total: $count donations, $dollars`r`n`r`nThe campaign workbook remains open. Save it manually.",
        "Foodbank donation counter",
        "OK",
        "Information"
    )
} catch {
    $message = $_.Exception.Message
    Write-Log "FAIL: $message"
    if ($null -ne $message) {
        [void] [System.Windows.Forms.MessageBox]::Show(
            $message,
            "Foodbank donation counter",
            "OK",
            "Error"
        )
    }
    exit 1
} finally {
    [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
