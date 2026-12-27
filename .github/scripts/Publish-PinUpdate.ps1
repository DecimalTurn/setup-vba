# Opens (or refreshes) a pull request if office-versions.json has changed.
param(
    [Parameter(Mandatory)] [string]$Branch,
    [Parameter(Mandatory)] [string]$Title,
    [Parameter(Mandatory)] [string]$Body
)

$ErrorActionPreference = "Stop"
$PSNativeCommandUseErrorActionPreference = $true

$file = "scripts/office-versions.json"
if (-not (git status --porcelain -- $file)) {
    Write-Host "Already up to date."
    return
}

git config user.name "github-actions"
git config user.email "github-actions@github.com"
git switch -C $Branch
git add $file
git commit -m $Title
git push --force origin $Branch

$existing = gh pr list --head $Branch --state open --json number --jq ".[].number"
if ($existing) {
    gh pr edit $existing --title $Title --body $Body
}
else {
    gh pr create --base main --head $Branch --title $Title --body $Body
}

# Pull requests opened with GITHUB_TOKEN do not start workflows by themselves.
gh workflow run tests.yml --ref $Branch
gh workflow run test-french.yml --ref $Branch
