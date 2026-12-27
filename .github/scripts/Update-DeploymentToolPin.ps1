# Points office-versions.json at the Office Deployment Tool that Microsoft
# currently offers. Needs Windows, to check the Authenticode signature.
param([string]$VersionsFile = "$PSScriptRoot/../../scripts/office-versions.json")

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

$page = (Invoke-WebRequest "https://www.microsoft.com/en-us/download/details.aspx?id=49117" -MaximumRetryCount 3 -RetryIntervalSec 10).Content
$pattern = 'https://download\.microsoft\.com/download/[\w/-]+/officedeploymenttool_(\d+)-(\d+)\.exe'
$urls = @([regex]::Matches($page, $pattern).Value | Sort-Object -Unique)
if ($urls.Count -ne 1) {
    throw "Expected one Office Deployment Tool link on the download page, found $($urls.Count): $($urls -join ', ')"
}
$url = $urls[0]
$null = $url -match $pattern
$version = "16.0.$($Matches[1]).$($Matches[2])"

$file = Join-Path ([IO.Path]::GetTempPath()) "officedeploymenttool.exe"
Invoke-WebRequest $url -OutFile $file -MaximumRetryCount 3 -RetryIntervalSec 10
$signature = Get-AuthenticodeSignature $file
if ($signature.Status -ne "Valid" -or $signature.SignerCertificate.Subject -notmatch "O=Microsoft Corporation,") {
    throw "$url is not validly signed by Microsoft: $($signature.Status), $($signature.SignerCertificate.Subject)"
}
$sha256 = (Get-FileHash $file -Algorithm SHA256).Hash

$pins = Get-Content $VersionsFile -Raw | ConvertFrom-Json
Write-Host "Pinned:  $($pins.deploymentTool.version) $($pins.deploymentTool.sha256)"
Write-Host "Current: $version $sha256"
$pins.deploymentTool.version = $version
$pins.deploymentTool.url = $url
$pins.deploymentTool.sha256 = $sha256
($pins | ConvertTo-Json) -replace "`r`n", "`n" | Out-File $VersionsFile -Encoding utf8

"version=$version" | Out-File $env:GITHUB_OUTPUT -Append
