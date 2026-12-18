$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    npm.cmd ci --ignore-scripts --no-audit --no-fund
    if ($LASTEXITCODE) { throw 'npm ci failed' }
    & "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /out:Schedule.exe Schedule.cs
    if ($LASTEXITCODE) { throw 'Launcher build failed' }
    node --check index.cjs
    if ($LASTEXITCODE) { throw 'Invalid plugin script' }
} finally { Pop-Location }

