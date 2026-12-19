param([ValidateSet('baseline','improved')]$stage)

$ErrorActionPreference='Stop'
$root=(Get-Location).Path
$data=Get-Content "$stage/model.json" -Raw -Encoding utf8 | ConvertFrom-Json -AsHashtable
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false
$excel.ScreenUpdating=$false
$excel.EnableEvents=$false
$excel.DisplayAlerts=$false
$excel.AutomationSecurity=3
try {
"$(Get-Date -Format o) Excel $($excel.Version) $($excel.ActivePrinter)"
foreach($key in $data.Keys){
 $path="$root\$stage\output\$key.xlsx"
 $book=$excel.Workbooks.Open("$root\$stage\base\$key.xlsx",0,$false)
 $ix=0
 foreach($part in $data[$key]){
  $ix++
  $ws=$book.Worksheets.Item($ix)
  $nx=$part.X.Count-1
  $ny=$part.Y.Count-1
  $range=$ws.Range($ws.Cells.Item(1,1),$ws.Cells.Item($ny,$nx))
  $sum=0
  for($j=1;$j -le $nx;$j++){
    $col=$ws.Columns.Item($j)
    $target=$part.X[$j]-$part.X[0]-$sum
    $col.ColumnWidth=[double]($col.ColumnWidth*$target/$col.Width)
    $sum+=$col.Width
  }
  $sumY=0
  for($j=1;$j -lt $part.Y.Count;$j++){
    $row=$ws.Rows.Item([int]$part.offset+$j)
    $row.RowHeight=[double]($part.Y[$j]-$part.Y[0]-$sumY)
    $sumY+=$row.Height
  }
  foreach($c in $part.layout){
   foreach($sub in $c.sub){
    $cell=$ws.Cells.Item([int]$c.j+1,[int]$c.i+1)
    $cell.Characters([int]$sub[0],[int]$sub[1]).Font.Subscript=$true
   }
  }
  $excel.PrintCommunication=$false
  $ps=$ws.PageSetup
  $ps.PaperSize=9
  $ps.Orientation=1
  $ps.PrintArea=$range.Address()
  $ps.CenterHorizontally=$true
  $ps.LeftMargin=60
  $ps.RightMargin=60
  $ps.TopMargin=72
  $ps.BottomMargin=60
  $ps.Zoom=$false
  $ps.FitToPagesWide=1
  $ps.FitToPagesTall=1
  $excel.PrintCommunication=$true
  $ps.Zoom=[int]$part.zoom
  foreach($br in $part.breaks){[void]$ws.HPageBreaks.Add($ws.Cells.Item([int]$br+1,1))}
  "$key $($range.Address()) $sum"
 $path="$root\$stage\output\$key.xlsx"
 }
 $book.SaveAs($path,51)
 $book.Close($false)
 $test=$excel.Workbooks.Open($path,0,$true)
 if($test.Worksheets.Count -ne $data[$key].Count){throw "sheet count $key"}
 $test.ExportAsFixedFormat(0,"$root\$stage\preview\$key.pdf")
 $ix=0
 foreach($part in $data[$key]){
  $ix++
  $ws=$test.Worksheets.Item($ix)
  $blank=$part.layout | Where-Object {!$_.s} | Sort-Object {($_.p-$_.i)*($_.q-$_.j)} -Descending | Select-Object -First 1
  if($null -ne $blank){
    $cell=$ws.Cells.Item([int]$blank.j+[int]$part.offset+1,[int]$blank.i+1)
    $cell.Value2='试填'
    if($cell.Value2 -ne '试填'){throw "edit failed $key"}
    "edit $key $ix $($cell.Address()) OK"
  }
 }
 $test.Close($false)
}
Get-Date -Format o
} finally {$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}


