# Installs Office with one method on a fresh runner and records how long each
# phase took and how much was downloaded.
param(
    [Parameter(Mandatory)] [ValidateSet("choco", "odt-latest", "odt-pinned")] [string]$Method,
    [Parameter(Mandatory)] [int]$Rep,
    [Parameter(Mandatory)] [string]$OutFile
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

$c2rKey = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
if (Test-Path $c2rKey) { throw "Office is already installed on this runner." }

function Get-ReceivedBytes {
    (Get-NetAdapterStatistics | Measure-Object -Property ReceivedBytes -Sum).Sum
}

function Invoke-Setup([string]$Path, [string]$Arguments) {
    # WaitForExit, not Start-Process -Wait, which would also wait for child
    # processes. Chocolatey waits for the process alone too.
    $process = Start-Process -FilePath $Path -ArgumentList $Arguments -PassThru
    $null = $process.Handle # Needed for ExitCode to be available.
    $process.WaitForExit()
    if ($process.ExitCode -notin 0, 3010) { throw "$Path $Arguments exited with $($process.ExitCode)" }
}

# The configuration that action.yml generates with its default inputs.
$configPath = Join-Path $env:RUNNER_TEMP "odt-config.xml"
@"
<Configuration>
  <Add OfficeClientEdition="64" Channel="MonthlyEnterprise">
    <Product ID="O365ProPlusRetail">
      <Language ID="MatchOS" />
      <ExcludeApp ID="Groove" />
      <ExcludeApp ID="Lync" />
      <ExcludeApp ID="OneDrive" />
      <ExcludeApp ID="OneNote" />
      <ExcludeApp ID="Outlook" />
      <ExcludeApp ID="OutlookForWindows" />
      <ExcludeApp ID="Publisher" />
      <ExcludeApp ID="Teams" />
    </Product>
  </Add>
  <Display Level="None" AcceptEULA="TRUE" />
</Configuration>
"@ | Out-File -FilePath $configPath -Encoding utf8

$workDir = Join-Path $env:RUNNER_TEMP "odt"
New-Item -ItemType Directory -Path $workDir | Out-Null

# Seconds since the start at which each phase began.
$marks = [ordered]@{}
$bytesBefore = Get-ReceivedBytes
$start = Get-Date

switch ($Method) {
    "choco" {
        choco install office365proplus -y --params "/ConfigPath:`"$configPath`"" | Tee-Object -Variable installOutput
        if ($LASTEXITCODE -ne 0) { throw "choco exited with $LASTEXITCODE" }
    }
    "odt-latest" {
        $setup = Join-Path $workDir "setup.exe"
        Invoke-WebRequest "https://officecdn.microsoft.com/pr/wsus/setup.exe" -OutFile $setup
        $signature = Get-AuthenticodeSignature $setup
        if ($signature.Status -ne "Valid" -or $signature.SignerCertificate.Subject -notmatch "O=Microsoft Corporation,") {
            throw "Unexpected signature: $($signature.Status), $($signature.SignerCertificate.Subject)"
        }
        $marks.configure = ((Get-Date) - $start).TotalSeconds
        Invoke-Setup $setup "/configure `"$configPath`""
    }
    "odt-pinned" {
        $package = Join-Path $workDir "odt.exe"
        Invoke-WebRequest "https://download.microsoft.com/download/2/7/A/27AF1BE6-DD20-4CB4-B154-EBAB8A7D4A7E/officedeploymenttool_17531-20046.exe" -OutFile $package
        if ((Get-FileHash $package -Algorithm SHA256).Hash -ne "0f9e6df376853154e05d81e2550183ed621ec97fc3f0c290666683a057086b92") {
            throw "Unexpected SHA-256 for the deployment tool."
        }
        Invoke-Setup $package "/extract:`"$workDir`" /quiet /norestart"
        $setup = Join-Path $workDir "setup.exe"
        $marks.configure = ((Get-Date) - $start).TotalSeconds
        Invoke-Setup $setup "/configure `"$configPath`""
    }
}

$total = ((Get-Date) - $start).TotalSeconds
$receivedMB = ((Get-ReceivedBytes) - $bytesBefore) / 1MB

if ($Method -eq "choco") {
    # Chocolatey timestamps its log, which gives the start of each setup.exe call.
    $log = Get-Content "$env:ProgramData\chocolatey\logs\chocolatey.log"
    foreach ($line in $log) {
        if ($line -match "^(\d{4}-\d\d-\d\d \d\d:\d\d:\d\d),(\d{3}) .*(Elevating permissions and running|Running) \[?.*setup\.exe.* /(download|configure) ") {
            $time = [datetime]::ParseExact("$($Matches[1]).$($Matches[2])", "yyyy-MM-dd HH:mm:ss.fff", $null)
            $phase = $Matches[4]
            if ($time -ge $start -and -not $marks.Contains($phase)) { $marks[$phase] = ($time - $start).TotalSeconds }
        }
    }
    Write-Host "---- Chocolatey log lines that mention setup.exe or an exit code ----"
    # The runner image was built with Chocolatey, so skip the older lines.
    $since = $start.ToString("yyyy-MM-dd HH:mm:ss")
    $log | Where-Object { $_ -match "^\d{4}-\d\d-\d\d " -and $_.Substring(0, 19) -ge $since -and $_ -match "setup\.exe|officedeploymenttool" } |
        ForEach-Object { Write-Host $_.Substring(0, [math]::Min(300, $_.Length)) }
    if (-not ($marks.Contains("download") -and $marks.Contains("configure"))) {
        Write-Host "::warning::Could not find the phases in the Chocolatey log."
    }
}

$result = [ordered]@{
    method      = $Method
    rep         = $Rep
    seconds     = [math]::Round($total, 1)
    marks       = $marks
    receivedMB  = [math]::Round($receivedMB)
    office      = (Get-ItemProperty $c2rKey).VersionToReport
    image       = $env:ImageVersion
    cpu         = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name
}
$result | ConvertTo-Json | Tee-Object -FilePath $OutFile
