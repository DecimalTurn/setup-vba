# Installs Microsoft 365 Apps with the Office Deployment Tool (ODT).
# The ODT and the default Office version are pinned in office-versions.json.
param(
    [string]$OfficeApps = "Excel,Word,PowerPoint,Access",
    [string]$Language = "",
    # Exact version, "latest", or empty for the pinned version.
    [string]$Version = "",
    # Empty for the pinned channel.
    [string]$Channel = "",
    [string]$VersionsFile = "$PSScriptRoot/office-versions.json"
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

function Get-ExcludedAppIds([string]$OfficeApps) {
    # All known Click-to-Run app IDs that ship with O365ProPlusRetail.
    $allAppIds = @(
        "Access", "Excel", "Groove", "Lync", "OneDrive", "OneNote",
        "Outlook", "OutlookForWindows", "PowerPoint", "Publisher", "Teams", "Word"
    )
    $requested = $OfficeApps -split "," | ForEach-Object { $_.Trim() }
    $wanted = @($allAppIds | Where-Object { $_ -in $requested })
    if ($wanted.Count -eq 0) {
        throw "No valid Office apps found in office-apps input. Valid IDs: $($allAppIds -join ', ')"
    }
    Write-Host "Installing Office apps: $($wanted -join ', ')"
    return $allAppIds | Where-Object { $_ -notin $wanted }
}

function Invoke-Executable([string]$Path, [string]$Arguments) {
    Write-Host "Running: $Path $Arguments"
    # WaitForExit rather than -Wait, which would also wait for child processes.
    $process = Start-Process -FilePath $Path -ArgumentList $Arguments -PassThru
    $null = $process.Handle # Without this, ExitCode can be empty.
    $process.WaitForExit()
    return $process.ExitCode
}

function Install-DeploymentTool($Pin, [string]$Directory) {
    $package = Join-Path $Directory "officedeploymenttool.exe"
    Write-Host "Downloading Office Deployment Tool $($Pin.version) from $($Pin.url)"
    Invoke-WebRequest -Uri $Pin.url -OutFile $package -MaximumRetryCount 3 -RetryIntervalSec 5

    $actualHash = (Get-FileHash -Path $package -Algorithm SHA256).Hash
    if ($actualHash -ne $Pin.sha256) {
        throw "SHA-256 mismatch for the Office Deployment Tool. Expected $($Pin.sha256), got $actualHash."
    }
    Write-Host "SHA-256 verified: $actualHash"

    $exitCode = Invoke-Executable $package "/extract:`"$Directory`" /quiet /norestart"
    $setup = Join-Path $Directory "setup.exe"
    if ($exitCode -ne 0 -or -not (Test-Path $setup)) {
        throw "Could not extract the Office Deployment Tool (exit code: $exitCode)."
    }
    return $setup
}

function Show-InstallLogs([datetime]$Since) {
    Get-ChildItem -Path $env:TEMP, "$env:windir\Temp" -Filter "$env:COMPUTERNAME-*.log" -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -ge $Since } |
        ForEach-Object {
            Write-Host "============ Last 200 lines of $($_.FullName) ============"
            Get-Content -Path $_.FullName -Tail 200 | Write-Host
        }
}

$pins = Get-Content -Path $VersionsFile -Raw | ConvertFrom-Json

# These values end up in the configuration XML.
$validChannels = @("BetaChannel", "Current", "CurrentPreview", "MonthlyEnterprise", "SemiAnnual", "SemiAnnualPreview")
if (-not $Channel) { $Channel = $pins.office.channel }
if ($Channel -notin $validChannels) {
    throw "Unsupported office-channel '$Channel'. Valid values: $($validChannels -join ', ')."
}
if (-not $Version) {
    # The pinned version only exists in the pinned channel.
    $Version = if ($Channel -eq $pins.office.channel) { $pins.office.version } else { "latest" }
}
if ($Version -ne "latest" -and $Version -notmatch '^16\.0\.\d+\.\d+$') {
    throw "Invalid office-version '$Version'. Use an exact version such as $($pins.office.version), or 'latest'."
}
if (-not $Language) { $Language = "MatchOS" }
if ($Language -notmatch '^[A-Za-z0-9-]+$') {
    throw "Invalid office-language '$Language'."
}

$excludeXml = (Get-ExcludedAppIds $OfficeApps | ForEach-Object { "      <ExcludeApp ID=`"$_`" />" }) -join "`n"
$versionAttribute = ""
$updatesXml = ""
if ($Version -ne "latest") {
    $versionAttribute = " Version=`"$Version`""
    # Otherwise Office could update itself away from the requested version.
    $updatesXml = "`n  <Updates Enabled=`"FALSE`" />"
}
$configXml = @"
<Configuration>
  <Add OfficeClientEdition="64" Channel="$Channel"$versionAttribute>
    <Product ID="O365ProPlusRetail">
      <Language ID="$Language" />
$excludeXml
    </Product>
  </Add>$updatesXml
  <Display Level="None" AcceptEULA="TRUE" />
</Configuration>
"@

$tempRoot = if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }
$workDir = Join-Path $tempRoot "setup-vba-$([guid]::NewGuid())"
New-Item -ItemType Directory -Path $workDir | Out-Null

try {
    $configPath = Join-Path $workDir "configuration.xml"
    $configXml | Out-File -FilePath $configPath -Encoding utf8
    Write-Host "---- configuration.xml ----"
    Write-Host $configXml
    Write-Host "---------------------------"

    $setup = Install-DeploymentTool $pins.deploymentTool $workDir

    $start = Get-Date
    $exitCode = Invoke-Executable $setup "/configure `"$configPath`""
    # 3010: success, restart required.
    if ($exitCode -notin 0, 3010) {
        Show-InstallLogs -Since $start
        throw "Office installation failed (ODT exit code: $exitCode). Check that version '$Version' exists in the $Channel channel and that Microsoft's CDN is reachable."
    }

    $installed = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration").VersionToReport
    Write-Host "Installed Office $installed"
    if ($Version -ne "latest" -and $installed -ne $Version) {
        Show-InstallLogs -Since $start
        throw "Expected Office $Version, but $installed is installed."
    }
}
finally {
    Remove-Item -Path $workDir -Recurse -Force -ErrorAction SilentlyContinue
}
