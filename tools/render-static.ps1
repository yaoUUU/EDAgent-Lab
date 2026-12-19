param([Parameter(Mandatory)][string]$Root, [string]$Report)
$ErrorActionPreference='Stop'
if ($Report -and (Test-Path -LiteralPath $Report)) {throw "Exists $Report"}
$files=@(Get-ChildItem -LiteralPath $Root -File -Recurse -Filter '*.xlsx')
if(!$files.Count){throw 'No workbooks'}
$excel=New-Object -ComObject Excel.Application
$records=[System.Collections.Generic.List[object]]::new()
try{
 $excel.Visible=$false
 $excel.EnableEvents=$false
 $excel.DisplayAlerts=$false
 $excel.AutomationSecurity=3
 "$(Get-Date -Format o) Excel $($excel.Version) $($excel.ActivePrinter)"
 foreach($file in $files){
  $pdf=[IO.Path]::ChangeExtension($file.FullName,'pdf')
  if(Test-Path -LiteralPath $pdf){throw "Exists $pdf"}
  $book=$excel.Workbooks.Open($file.FullName,0,$true)
  try{
   $book.ExportAsFixedFormat(0,$pdf)
   $sheets=[System.Collections.Generic.List[object]]::new()
   foreach($s in $book.Worksheets){
    "$($file.Directory.Name) $($file.Name) $($s.Name) $($s.PageSetup.Zoom) $($s.PageSetup.PrintArea)"
    if ($Report) {$sheets.Add([ordered]@{name=$s.Name; zoom=$s.PageSetup.Zoom; area=$s.PageSetup.PrintArea})}
   }
   if ($Report) {
    $records.Add([ordered]@{xlsx=$file.FullName; pdf=$pdf; sheets=$sheets})
   }
  }finally{$book.Close($false)}
 }
 if ($Report) {
    $stream=[IO.File]::Open($Report,[IO.FileMode]::CreateNew)
    try {
      $writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false))
      try {
        $writer.WriteLine(([ordered]@{renderer='Excel COM'; version=$excel.Version; printer=$excel.ActivePrinter; files=$records} |
          ConvertTo-Json -Depth 8))
      } finally {$writer.Dispose()}
    } finally {$stream.Dispose()}
 }
 Get-Date -Format o
}finally{$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
