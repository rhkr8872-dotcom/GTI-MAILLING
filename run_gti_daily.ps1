$ErrorActionPreference = "Stop"

$Python = "C:\Users\KCH\AppData\Local\Programs\Python\Python312\python.exe"
$Pipeline = "C:\Temp\7.run_gti_pipeline.py"
$LogDir = "C:\Temp\logs"

New-Item -ItemType Directory -Path $LogDir -Force | Out-Null

$RunTime = Get-Date -Format "yyyyMMdd_HHmmss"
$LogFile = Join-Path $LogDir "gti_pipeline_$RunTime.log"

Set-Location "C:\Temp"

try {
    "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] GTI SCHEDULE START" |
        Out-File $LogFile -Encoding utf8

    & $Python -u $Pipeline *>&1 |
        Tee-Object -FilePath $LogFile -Append

    $ExitCode = $LASTEXITCODE

    "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] GTI SCHEDULE END / EXIT=$ExitCode" |
        Out-File $LogFile -Encoding utf8 -Append

    exit $ExitCode
}
catch {
    "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] GTI SCHEDULE ERROR: $($_.Exception.Message)" |
        Out-File $LogFile -Encoding utf8 -Append

    exit 1
}