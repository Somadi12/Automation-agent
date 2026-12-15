& {
    $ErrorActionPreference = 'Stop'
    $ProgressPreference = 'SilentlyContinue'
    $work = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
    New-Item -ItemType Directory -Path $work | Out-Null
    try {
        $archive = Join-Path $work 'app.zip'
        Invoke-WebRequest -UseBasicParsing 'https://codeload.github.com/Somadi12/Automation-agent/zip/refs/heads/main' -OutFile $archive
        Expand-Archive -LiteralPath $archive -DestinationPath $work
        & (Join-Path $work 'Automation-agent-main\run.cmd') @args
        if ($LASTEXITCODE -ne 0) { throw "Department Sync failed with code $LASTEXITCODE" }
    } finally {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
} @args
