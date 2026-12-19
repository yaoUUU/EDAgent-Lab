param([string]$Only='*')
$ErrorActionPreference='Stop'
$root=(Get-Location).Path
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false
$excel.EnableEvents=$false
$excel.DisplayAlerts=$false
$excel.AutomationSecurity=3
try{
 Get-Date -Format o
 foreach($mode in 'original','optimized','before','filled'){
  foreach($file in Get-ChildItem "$mode/$Only.xlsx"){
   $b=$excel.Workbooks.Open($file.FullName,0,$true)
   try{
    $s=$b.Worksheets.Item(1)
    $b.ExportAsFixedFormat(0,"$root\preview\$mode-$($file.BaseName).pdf")
    "$mode $($file.BaseName) $($s.PageSetup.Zoom) $($s.PageSetup.PrintArea) $($s.UsedRange.Height)"
   }finally{$b.Close($false)}
  }
 }
 Get-Date -Format o
}finally{$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
