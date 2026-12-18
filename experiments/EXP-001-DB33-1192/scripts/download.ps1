param([switch]$Mirror)
$url='https://jst.zj.gov.cn/module/download/downfile.jsp?classid=0&filename=a16f86874d694a2bb402e428982b5252.pdf'
if($Mirror){$url='https://www.hzcinda.com/upload/at/file/20220510/1652145437126743mwm8.pdf'}
if(Test-Path source/DB33-T1192-2020.pdf){throw 'existing source'}
curl.exe -A "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0.0.0 Safari/537.36" -e https://jst.zj.gov.cn/ -fsSL --max-time 100 -D logs/headers.txt -o intermediate/download.tmp $url
if($LASTEXITCODE){throw 'download failed'}
if([Text.Encoding]::ASCII.GetString((Get-Content intermediate/download.tmp -AsByteStream -TotalCount 5)) -ne '%PDF-'){throw 'not PDF'}
Move-Item intermediate/download.tmp source/DB33-T1192-2020.pdf
$url,(Get-Date -Format o),(Get-FileHash source/*.pdf).Hash | Set-Content source/source.txt
