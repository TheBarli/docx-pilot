<#
.SYNOPSIS
    Start LibreOffice Writer with a UNO socket listener for live editing on Windows.
.EXAMPLE
    .\scripts\lo-live.ps1 documents\report.docx
#>
param(
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Files
)

$HostAddr = if ($env:LO_UNO_HOST) { $env:LO_UNO_HOST } else { "127.0.0.1" }
$Port = if ($env:LO_UNO_PORT) { $env:LO_UNO_PORT } else { "2002" }

$Soffice = (Get-Command soffice.exe -ErrorAction SilentlyContinue).Source
if (-not $Soffice) {
    $Candidate = "C:\Program Files\LibreOffice\program\soffice.exe"
    if (Test-Path $Candidate) { $Soffice = $Candidate }
}
if (-not $Soffice) {
    Write-Error "LibreOffice soffice.exe not found on PATH or in C:\Program Files\LibreOffice\program\"
    exit 1
}

$AcceptArg = "--accept=socket,host=$HostAddr,port=$Port;urp;StarOffice.ServiceManager"
$ArgsList = @($AcceptArg) + $Files
Start-Process -FilePath $Soffice -ArgumentList $ArgsList
