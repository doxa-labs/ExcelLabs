<#
.SYNOPSIS
  Opens .xlsx files in the installed Microsoft Excel and reports whether Excel had to repair them.
.EXAMPLE
  ./tools/Test-InExcel.ps1 -Path "Excel.Labs.NET10Demo/bin/Release/net10.0/Files/*.xlsx" -Cells "A1,O1,B4"
#>
param(
    [Parameter(Mandatory = $true)][string[]]$Path,
    [string]$Cells = 'A1',
    [int]$Sheet = 1
)

$ErrorActionPreference = 'Stop'
$files = $Path | ForEach-Object { Get-ChildItem -Path $_ } | Select-Object -ExpandProperty FullName
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$failed = 0

try {
    foreach ($file in $files) {
        try {
            # With DisplayAlerts off, a file that needs repair raises an error instead of opening
            $wb = $excel.Workbooks.Open($file, 0, $true)
            $ws = $wb.Worksheets.Item($Sheet)
            $values = ($Cells -split ',') | ForEach-Object { "$_=" + $ws.Range($_).Text }
            Write-Output ("OK      {0}  [{1}] {2}" -f (Split-Path $file -Leaf), $ws.Name, ($values -join ' '))
            $wb.Close($false)
        }
        catch {
            $failed++
            Write-Output ("REPAIR  {0}  {1}" -f (Split-Path $file -Leaf), $_.Exception.Message)
        }
    }
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

exit $failed
