param([string]$FitRoot, [string]$OutputRoot, [string]$PreviewRoot, [string[]]$Keys)

$ErrorActionPreference = 'Stop'
$run = Split-Path -Parent $PSScriptRoot
if (!$FitRoot) { $FitRoot = "$run/work/fit" }
if (!$OutputRoot) { $OutputRoot = "$run/final" }
if (!$PreviewRoot) { $PreviewRoot = "$run/preview" }
$hints = Get-Content "$run/validation/source-artwork-and-color.json" -Raw | ConvertFrom-Json -AsHashtable
if (!$Keys) { $Keys = @($hints.Keys) }
foreach ($folder in @('before','filled','final')) {
    New-Item -ItemType Directory -Path "$PreviewRoot/$folder" -Force | Out-Null
}
New-Item -ItemType Directory -Path $OutputRoot -Force | Out-Null
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.ScreenUpdating = $false
$excel.EnableEvents = $false
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3
try {
    "$(Get-Date -Format o) Excel $($excel.Version) $($excel.ActivePrinter)"
    foreach ($key in $Keys) {
        foreach ($version in @('before','filled','optimized')) {
            $previewFolder = if ($version -eq 'optimized') { 'final' } else { $version }
            $source = "$FitRoot/$key/$version.xlsx"
            $pdf = "$PreviewRoot/$previewFolder/$key.pdf"
            $xlsx = "$OutputRoot/$key.xlsx"
            if ((Test-Path $pdf) -or ($version -eq 'optimized' -and (Test-Path $xlsx))) {
                throw "Output exists: $key $version"
            }
            $book = $excel.Workbooks.Open($source,0,$true)
            try {
                $sheet = $book.Worksheets.Item(1)
                foreach ($ref in $hints[$key].whole_red) {
                    $sheet.Range([string]$ref).Font.Color = 192
                }
                foreach ($part in $hints[$key].mixed_red) {
                    $cell = $sheet.Range([string]$part.ref)
                    $cell.Font.Color = 0
                    $cell.Characters([int]$part.start,[int]$part.length).Font.Color = 192
                }
                foreach ($ref in $hints[$key].figures.Keys) {
                    $figure = $hints[$key].figures[$ref]
                    $frame = $sheet.Range("$($ref):$($figure.end)")
                    $scale = [Math]::Min(1, [Math]::Min(($frame.Width - 4)/$figure.width, ($frame.Height - 4)/$figure.height))
                    if ($scale -le 0) { throw "Image outside its cell: $key $ref" }
                    $width = [double]($figure.width*$scale)
                    $height = [double]($figure.height*$scale)
                    $left = [double]($frame.Left+($frame.Width-$width)/2)
                    $top = [double]($frame.Top+($frame.Height-$height)/2)
                    $shape = $sheet.Shapes.AddPicture((Join-Path $run $figure.path),0,-1,$left,$top,$width,$height)
                    $shape.Name = "PDF 第 $($figure.physical_page) 页原图"
                    $shape.AlternativeText = "钢桩方正度示意图，位置及图形来自标准 PDF 第 $($figure.physical_page) 页"
                    $shape.Placement = 1
                }
                if ($version -eq 'optimized') {
                    $book.SaveAs($xlsx,51)
                }
                $book.ExportAsFixedFormat(0,$pdf)
                "$key $version shapes=$($sheet.Shapes.Count) print=$($sheet.PageSetup.PrintArea)"
            } finally {
                $book.Close($false)
            }
        }
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
