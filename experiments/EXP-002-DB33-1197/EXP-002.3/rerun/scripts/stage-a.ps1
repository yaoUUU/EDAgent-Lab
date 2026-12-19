param([Parameter(Mandatory)][string]$Python,
      [Parameter(Mandatory)][string]$NodeRoot)

$ErrorActionPreference = 'Stop'
$run = Split-Path -Parent $PSScriptRoot
$history = (Resolve-Path "$run/../../scripts").Path
$repoTools = (Resolve-Path "$run/../../../../tools").Path
$artifact = Join-Path ([IO.Path]::GetTempPath()) ("edagent-0023-" + [Guid]::NewGuid())
New-Item -ItemType Directory -Path $artifact | Out-Null
New-Item -ItemType Junction -Path "$artifact/node_modules" -Target "$NodeRoot/node_modules" | Out-Null
Copy-Item "$history/build.mjs" "$artifact/build.mjs"

function Invoke-Logged($exe, $log, $commandArgs) {
    & $exe @commandArgs 2>&1 | Tee-Object -FilePath "$run/logs/$log"
    $exit = $LASTEXITCODE
    "exit=$exit" | Add-Content "$run/logs/$log"
    return $exit
}

Push-Location "$run/work"
$priorPythonPath = $env:PYTHONPATH
$env:PYTHONPATH = $repoTools
try {
    $result = Invoke-Logged $Python 'catalog.txt' @('-B','-X','utf8',"$history/catalog.py")
    if ($result[-1]) { throw 'Catalog failed' }
    $current = Get-Content 'inventory/groups.json' -Raw | ConvertFrom-Json -AsHashtable
    $samples = Import-Csv "$run/samples/fixed.csv"
    foreach ($sample in $samples) {
        $group = @($current | Where-Object {$_.biz -and $_.k -eq $sample.表号})
        if ($group.Count -ne 1) { throw "Unexpected group count for $($sample.表号)" }
        $parts = @($group[0].parts | ForEach-Object { "$($_[0]):$($_[1])" }) -join ' '
        if ($parts -ne $sample.'原稿片段(物理页:零基序号)') { throw "Source fragments changed: $parts" }
    }
    foreach ($stage in @('baseline','improved')) {
        New-Item -Type Directory -Path $stage -Force | Out-Null
        $program = if ($stage -eq 'baseline') { 'model.py' } else { 'improve.py' }
        $result = Invoke-Logged $Python "$stage-model.txt" @('-B','-X','utf8',"$history/$program",$stage)
        if (!(Test-Path "$stage/model.json")) { throw "Missing $stage model" }
        $result = Invoke-Logged "$NodeRoot/bin/node.exe" "$stage-build.txt" @("$artifact/build.mjs",$stage)
        $modelPath = Resolve-Path "$stage/model.json"
        $model = Get-Content $modelPath -Raw | ConvertFrom-Json -AsHashtable
        if ($result[-1]) { throw "Workbook serialization failed at $stage" }
        & "$history/print.ps1" $stage *>&1 | Tee-Object -FilePath "$run/logs/print-$stage.txt"
        $dest = if ($stage -eq 'baseline') { "$run/baseline" } else { "$run/baseline/historical-adapter" }
        New-Item -ItemType Directory -Path $dest -Force | Out-Null
        Copy-Item "$stage/model.json","$stage/fail.json" $dest
        Copy-Item "$stage/output/*.xlsx" $dest
        $preview = "$run/preview/$stage"
        New-Item -ItemType Directory -Path $preview | Out-Null
        Copy-Item "$stage/preview/*.pdf" $preview
        Get-ChildItem -LiteralPath $dest -File | Get-FileHash | Select-Object Hash,Path |
          Export-Csv "$run/validation/$stage-seal.csv" -NoTypeInformation
    }
} finally {
    $env:PYTHONPATH = $priorPythonPath
    Pop-Location
    Remove-Item -LiteralPath "$artifact/node_modules"
    Remove-Item -LiteralPath "$artifact/build.mjs"
    Remove-Item -LiteralPath $artifact
}
