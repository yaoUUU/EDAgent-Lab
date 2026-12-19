param([Parameter(Mandatory)][string]$NodeRoot)

$ErrorActionPreference = 'Stop'
$run = Split-Path -Parent $PSScriptRoot
$history = (Resolve-Path "$run/../../scripts").Path
$scratch = Join-Path ([IO.Path]::GetTempPath()) ("edagent-0023-" + [Guid]::NewGuid())
New-Item -ItemType Directory -Path $scratch | Out-Null
New-Item -ItemType Junction -Path "$scratch/node_modules" -Target "$NodeRoot/node_modules" | Out-Null
Copy-Item "$history/build.mjs" "$scratch/build.mjs"
Push-Location "$run/work/b-native"
try {
    & "$NodeRoot/bin/node.exe" "$scratch/build.mjs" baseline
    if ($LASTEXITCODE) { throw "Artifact Tool build failed with exit code $LASTEXITCODE" }
    & "$history/print.ps1" baseline
} finally {
    Pop-Location
    Remove-Item -LiteralPath "$scratch/node_modules"
    Remove-Item -LiteralPath "$scratch/build.mjs"
    Remove-Item -LiteralPath $scratch
}
