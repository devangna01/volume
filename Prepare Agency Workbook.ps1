# Prepare formula-bearing agency exports using Microsoft Excel's own deletion and calculation engine.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$dialog = New-Object System.Windows.Forms.OpenFileDialog
$dialog.Filter = 'Agency workbooks (*.xls;*.xlsx)|*.xls;*.xlsx'
if ($dialog.ShowDialog() -ne 'OK') { return }
$source = $dialog.FileName
$save = New-Object System.Windows.Forms.SaveFileDialog
$save.Filter = 'Excel workbook (*.xlsx)|*.xlsx'
$save.FileName = 'Prepared Agency.xlsx'
if ($save.ShowDialog() -ne 'OK') { return }
if ([IO.Path]::GetFullPath($save.FileName) -eq [IO.Path]::GetFullPath($source)) {throw 'Choose a different output filename.'}
$excel = $null
$book = $null
$output = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($source,0,$true)
    $expected = @{2='Credit CUSIP';4='Facility CUSIP';5='Debt Type';8='Trade Date';22='Global Commitment';24='Clear Par Closer';38='Agent SDC Status';39='Agent SDC By';40='Agent SDC Action Date'}
    $agencySheets = @(foreach ($ws in $book.Worksheets) {
        $valid = $true
        foreach ($col in $expected.Keys) {
            if (([string]$ws.Cells.Item(2,[int]$col).Text).Trim() -ne $expected[$col]) { $valid = $false; break }
        }
        if ($valid -and ([string]$ws.Cells.Item(2,28).Text) -like 'Proposed Close Date*') {$ws}
    })
    if ($agencySheets.Count -ne 1) {throw 'Expected one agency report with the original headers in row 2.'}
    $sheet = $agencySheets[0]
    foreach ($address in 'AN:AN','AB:AL','X:X','V:V','H:H','E:E','D:D','B:B') {
        $null = $sheet.Range($address).EntireColumn.Delete()
    }
    $excel.CalculateFullRebuild()
    $range = $sheet.UsedRange
    $output = $excel.Workbooks.Add(-4167)
    $dest = $output.Worksheets.Item(1)
    $dest.Name = 'Agency settlements'
    $dest.Range($range.Address()).Value2 = $range.Value2
    $output.SaveAs($save.FileName,51)
    [void][Windows.Forms.MessageBox]::Show('Prepared workbook saved. Select it in Agency settlements.')
} finally {
    if ($output) {$output.Close($false)}
    if ($book) {$book.Close($false)}
    if ($excel) {$excel.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
}
