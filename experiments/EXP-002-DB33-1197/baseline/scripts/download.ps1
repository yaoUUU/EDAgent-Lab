$ErrorActionPreference='Stop'
$url='https://www.hzcinda.com/upload/at/file/20221027/1666834627476027SduM.pdf'
if(Test-Path source/1197.pdf){throw 'existing'}
curl.exe -fsSL --max-time 150 -D logs/headers.txt -o logs/download.tmp $url
if($LASTEXITCODE -or [Text.Encoding]::ASCII.GetString((Get-Content logs/download.tmp -AsByteStream -TotalCount 5)) -ne '%PDF-'){throw 'download failed'}
Move-Item logs/download.tmp source/1197.pdf
$url,(Get-Date -Format o),(Get-FileHash source/1197.pdf).Hash|Set-Content source/source.txt
