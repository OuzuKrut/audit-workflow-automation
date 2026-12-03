param([Parameter(Mandatory=$true)][string]$WorkbookPath)
$ErrorActionPreference = 'Stop'
$excel = $null; $book = $null; $sheet = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Open((Resolve-Path -LiteralPath $WorkbookPath).Path)
    $sheet = $book.Worksheets.Item(1); $sheet.Activate()
    $excel.ActiveWindow.DisplayGridlines = $false
    $lastDataRow = $sheet.Cells($sheet.Rows.Count, 1).End(-4162).Row
    $totalRow = $lastDataRow + 1
    $commaFormat = '#.##0,00;-#.##0,00'
    if ($lastDataRow -ge 2) {
        $sheet.Range("I2:L$lastDataRow").NumberFormatLocal = $commaFormat
        $sheet.Range("E2:E$lastDataRow").NumberFormat = 'dd.mm.yyyy'
        $sheet.Range("I2:L$lastDataRow").Font.Name = 'Times New Roman'
        $sheet.Range("I2:L$lastDataRow").Font.Size = 11
        $sheet.Range("I2:L$lastDataRow").Font.Bold = $false
    }
    $sheet.Range("I${totalRow}:K${totalRow}").NumberFormatLocal = $commaFormat
    $sheet.Range("I${totalRow}:K${totalRow}").Font.Name = 'Times New Roman'
    $sheet.Range("I${totalRow}:K${totalRow}").Font.Size = 11
    $sheet.Range("I${totalRow}:K${totalRow}").Font.Bold = $true
    $sheet.UsedRange.Columns.AutoFit() | Out-Null
    $formatOK = ($sheet.Range("I${totalRow}:K${totalRow}").NumberFormatLocal -eq $commaFormat)
    if ($lastDataRow -ge 2) { $formatOK = $formatOK -and ($sheet.Range("I2:L$lastDataRow").NumberFormatLocal -eq $commaFormat) }
    $dateOK = ($lastDataRow -lt 2) -or ($sheet.Range("E2:E$lastDataRow").NumberFormat -eq 'dd.mm.yyyy')
    $book.Save()
    $result = [ordered]@{ ExcelCOM = $true; AutoFit = $true; GridlinesDisabled = (-not $excel.ActiveWindow.DisplayGridlines); FinancialFormatCorrect = $formatOK; DateFormatCorrect = $dateOK }
    $result | ConvertTo-Json -Compress
}
finally {
    if ($book -ne $null) { $book.Close($true) | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($book) | Out-Null }
    if ($sheet -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) | Out-Null }
    if ($excel -ne $null) { $excel.Quit() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
}
