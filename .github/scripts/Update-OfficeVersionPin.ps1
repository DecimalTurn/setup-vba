# Points office-versions.json at the newest Office version in the pinned channel.
param([string]$VersionsFile = "$PSScriptRoot/../../scripts/office-versions.json")

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

$pins = Get-Content $VersionsFile -Raw | ConvertFrom-Json
$channelId = $pins.office.channel

$releases = Invoke-RestMethod "https://clients.config.office.net/releases/v1.0/OfficeReleases" -MaximumRetryCount 3 -RetryIntervalSec 10
$channel = @($releases | Where-Object channelId -eq $channelId)
if ($channel.Count -ne 1) { throw "Channel $channelId not found in the Office release list." }
$version = $channel[0].latestVersion
if ($version -notmatch '^16\.0\.\d+\.\d+$') { throw "Unexpected version '$version' for channel $channelId." }

# A listed version is of no use until the CDN serves it.
$release = $channel[0].officeVersions | Where-Object legacyVersion -eq $version | Select-Object -First 1
if (-not $release) { throw "No details for version $version in channel $channelId." }
$cdn = $release.cdnBaseUrl -replace '^http:', 'https:'
$null = Invoke-WebRequest "$cdn/Office/Data/v64_$version.cab" -Method Head -MaximumRetryCount 3 -RetryIntervalSec 10

Write-Host "Pinned:  $($pins.office.version)"
Write-Host "Current: $version"
$pins.office.version = $version
($pins | ConvertTo-Json) -replace "`r`n", "`n" | Out-File $VersionsFile -Encoding utf8

"version=$version" | Out-File $env:GITHUB_OUTPUT -Append
