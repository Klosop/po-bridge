param(
    [Parameter(Mandatory = $true)]
    [string]$Path
)

$excel = $null
$workbook = $null

try {
    $resolved = Resolve-Path -LiteralPath $Path
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($resolved, $null, $true)
    $worksheet = $workbook.Worksheets.Item(1)
    $used = $worksheet.UsedRange

    $rows = @()
    for ($rowIndex = 1; $rowIndex -le $used.Rows.Count; $rowIndex++) {
        $row = @()
        for ($colIndex = 1; $colIndex -le $used.Columns.Count; $colIndex++) {
            $row += [string]$worksheet.Cells.Item($rowIndex, $colIndex).Text
        }
        $rows += ,$row
    }

    [pscustomobject]@{
        sheet = [string]$worksheet.Name
        rows = $rows
    } | ConvertTo-Json -Depth 6 -Compress
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($false) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }
    if ($excel -ne $null) {
        $excel.Quit() | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
