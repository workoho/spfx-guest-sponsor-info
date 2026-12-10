#!/usr/bin/env -S pwsh -NoLogo -NoProfile
# Copyright 2026 Workoho GmbH <https://workoho.com>
# Author: Julian Pawlowski <https://github.com/jpawlowski>
# Licensed under PolyForm Shield License 1.0.0 <https://polyformproject.org/licenses/shield/1.0.0>
#
# Run PSScriptAnalyzer for all PowerShell scripts under azure-function/infra/.
#
# Usage:
#   pwsh -NonInteractive -File scripts/lint-ps.ps1
#   pwsh -NonInteractive -File scripts/lint-ps.ps1 -InstallAnalyzer
#   npm run lint:ps
#
# -InstallAnalyzer installs the pinned PSScriptAnalyzer for the current user
# and exits without linting; CI runs it once before scripts/lint.sh.

param(
    [switch] $InstallAnalyzer
)

$ErrorActionPreference = 'Stop'

# PSScriptAnalyzer is a PowerShell module, so mise.toml cannot pin it. Rule
# results differ between versions. When this version is installed it is the
# one imported, as in CI; otherwise any newer one passes, as mise.toml's
# Bicep pin does locally.
$AnalyzerVersion = '1.25.0'

if ($InstallAnalyzer) {
    Install-PSResource -Name PSScriptAnalyzer -Version $AnalyzerVersion `
        -Repository PSGallery -TrustRepository -Scope CurrentUser
    exit 0
}

if (Get-Module -ListAvailable -FullyQualifiedName @{ ModuleName = 'PSScriptAnalyzer'; RequiredVersion = $AnalyzerVersion }) {
    Import-Module PSScriptAnalyzer -RequiredVersion $AnalyzerVersion
}
else {
    try {
        Import-Module PSScriptAnalyzer -MinimumVersion $AnalyzerVersion
    }
    catch {
        Write-Error "PSScriptAnalyzer $AnalyzerVersion or newer is not installed. Run: pwsh -File scripts/lint-ps.ps1 -InstallAnalyzer"
    }
}

# Always run from the repository root so the settings file path resolves correctly.
Set-Location (Join-Path $PSScriptRoot '..')

$results = Invoke-ScriptAnalyzer -Path 'azure-function/infra' -Recurse `
    -Settings 'PSScriptAnalyzerSettings.psd1'

if ($results) {
    $results | Format-Table RuleName, Severity, Line, ScriptName, Message -AutoSize
    exit 1
}
