[![GitHub release](https://img.shields.io/github/v/release/DecimalTurn/setup-vba?style=flat-square)](https://github.com/DecimalTurn/setup-vba/releases)
[![GitHub license](https://img.shields.io/github/license/DecimalTurn/setup-vba?style=flat-square)](LICENSE)
[![GitHub branch status](https://img.shields.io/github/check-runs/DecimalTurn/setup-vba/main)](https://github.com/DecimalTurn/setup-vba/actions/workflows/tests.yml)

# setup-vba

GitHub Action to prepare a Windows runner for VBA automation.

Originally part of [VBA-Build](https://github.com/DecimalTurn/VBA-Build), this action was extracted as a reusable setup step for Office and VBA automation so `VBA-Build` can stay focused on build and test workflows.

It performs three setup tasks:
- Install Microsoft Office (optional, enabled by default)
- Configure VBA security (enable VBOM access and allow macro execution)
- Prepare selected Office apps (open/initialize and close them cleanly)

## Inputs

- `office-apps` (default: `Excel,Word,PowerPoint,Access`)
  - Comma-separated list of Office apps to prepare. **Only these apps are installed** — all others are excluded from the Office installation for shorter installation times.
  - Supported values: `Access`, `Excel`, `Outlook`, `PowerPoint`, `Publisher`, `Word`
- `install-office` (default: `true`)
  - Set to `false` if Office is already installed on the runner.
- `office-version` (default: the version pinned in [`scripts/office-versions.json`](scripts/office-versions.json))
  - Exact Office version to install, for example `16.0.20625.20262`, or `latest` for the newest version in `office-channel`.
  - The version must have been released in `office-channel`. See Microsoft's [update history](https://learn.microsoft.com/en-us/officeupdates/update-history-microsoft365-apps-by-date) for the versions in each channel.
  - Office's automatic updates are turned off unless this is `latest`.
- `office-channel` (default: `MonthlyEnterprise`)
  - Microsoft's [update channel](https://learn.microsoft.com/en-us/microsoft-365-apps/updates/overview-update-channels) to install from. Most workflows don't need to change it.
  - Set it when the `office-version` you want wasn't released in the default channel, or to test against another channel.
  - With any other channel than the default, the latest version is installed unless `office-version` is set.

    | Value | Updates |
    | --- | --- |
    | `MonthlyEnterprise` | New features once a month, on the second Tuesday |
    | `Current` | New features as soon as they are ready, usually monthly, with no fixed date |
    | `SemiAnnual` | Since July 2026, monthly like `MonthlyEnterprise` |
    | `CurrentPreview` | Preview of the next `Current` version |
    | `SemiAnnualPreview` | Preview of `SemiAnnual` |
    | `BetaChannel` | Earliest builds, not supported by Microsoft |

- `office-package` (deprecated)
  - Ignored. Office is no longer installed with Chocolatey.
- `office-language` (default: `""`)
  - Language/locale code of the Office installation when `install-office=true`. See Microsoft's [supported languages and culture codes](https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/overview-deploying-languages-microsoft-365-apps#languages-culture-codes-and-companion-proofing-languages) for the complete list.
  - When unset or left empty, Office matches the OS language which on GitHub-hosted Windows runners is `en-US` making it the default.
  - Examples include `en-US` (English, United States), `en-GB` (English, United Kingdom), `fr-FR` (French, France), `fr-CA` (French, Canada), `de-DE` (German), `es-ES` (Spanish, Spain), `ja-JP` (Japanese), `pt-BR` (Portuguese, Brazil), and `zh-CN` (Chinese, Simplified). Culture codes are case-insensitive, so lowercase values such as `fr-fr` also work.

## Pinned versions

By default, a given release of this action always installs the same thing. [`scripts/office-versions.json`](scripts/office-versions.json) pins:

- the [Office Deployment Tool](https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/overview-office-deployment-tool), Microsoft's installer, which is downloaded from Microsoft and only run if its SHA-256 matches;
- the Office version that it installs.

Two monthly workflows open a pull request when Microsoft releases a newer version of either one.

## Example usage


```yml
name: Build VBA

on:
  workflow_dispatch:
  push:
    branches:
      - main
    paths-ignore:
      - 'README.md'

  permissions:
    contents: read
    id-token: write
    attestations: write

  jobs:
    build:
      runs-on: windows-latest
      steps:
        - name: "Checkout"
          uses: actions/checkout@v5
        - name: "Setup VBA runtime"
          uses: DecimalTurn/setup-vba@1a34c76cc5d0e2ae3f1da2b008a4aa097da59f23 #v0.3.0
          with:
            office-apps: Excel,Word,PowerPoint,Access
        - name: "Build VBA-Enabled Documents"
          id: build_vba
          uses: DecimalTurn/VBA-Build@73d88e15e27d1e80aa402c60981175a491281d25 #v2.0.0
          with:
            source-dir: "./src"
          timeout-minutes: 20
        - name: "Upload Build Artifact"
          uses: actions/upload-artifact@v4
          id: "upload"
          with:
            name: "VBA-Enabled-Documents"
            path: "./src/out/*"
            if-no-files-found: warn
        - name: "Attestation"
          if: ${{ !github.event.repository.private }}
          uses: actions/attest-build-provenance@v2
          with:
            subject-name: "VBA-Enabled-Documents"
            subject-digest: sha256:${{ steps.upload.outputs.artifact-digest }}
```

---

> **💡 Offline / self-hosted runner?** If Office is already installed, set `install-office: false` to skip the Office install step.

> **📌 Specific Office version?** Set `office-version`, along with `office-channel` if that version wasn't released in the default channel:
> ```yaml
> - name: "Setup VBA runtime"
>   uses: DecimalTurn/setup-vba@v0
>   with:
>     office-version: 16.0.20430.20182
>     office-channel: Current
> ```

> **🇫🇷 French locale?** Use `office-language: fr-fr` (or `fr-ca` for Canadian French) to install Office in French:
> ```yaml
> - name: "Setup VBA runtime"
>   uses: DecimalTurn/setup-vba@v0
>   with:
>     office-language: fr-fr
> ```


