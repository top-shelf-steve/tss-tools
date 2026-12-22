# This file is public. Keep anything private in profile.local.ps1, in the same folder.

if (Test-Path -LiteralPath 'C:\Glow') { Set-Location 'C:\Glow' }

Set-PSReadLineOption -PredictionSource HistoryAndPlugin -PredictionViewStyle ListView

if ((Get-Command oh-my-posh -ErrorAction Ignore) -and (Test-Path -LiteralPath "$PSScriptRoot\space.omp.json")) {
    oh-my-posh init pwsh --config "$PSScriptRoot\space.omp.json" | Invoke-Expression
}

# Shows what changed in the public copy of this file and asks before replacing the local one.
function Update-Profile {
    [CmdletBinding()]
    param(
        [string] $Uri = 'https://raw.githubusercontent.com/top-shelf-steve/tss-tools/main/powershell/Get-ProfileInfo.ps1'
    )

    $target = Join-Path $PSScriptRoot 'Microsoft.PowerShell_profile.ps1'
    $new = [string](Invoke-RestMethod -Uri $Uri -ErrorAction Stop)
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($new, [ref]$null, [ref]$errors)
    if ($errors -or $new -notmatch '(?m)^function Update-Profile\b') {
        Write-Error 'The downloaded file is not a valid copy of this profile. Nothing was changed.'
        return
    }

    $changes = Compare-Object @(Get-Content -LiteralPath $target) @($new.TrimEnd() -split '\r?\n')
    if (-not $changes) { Write-Host 'Your profile is already up to date.'; return }
    foreach ($change in $changes) {
        if ($change.SideIndicator -eq '=>') { Write-Host "+ $($change.InputObject)" -ForegroundColor Green }
        else { Write-Host "- $($change.InputObject)" -ForegroundColor Red }
    }
    if ((Read-Host 'Apply these changes? (y/N)') -ne 'y') { return }

    Copy-Item -LiteralPath $target -Destination "$target.backup-$(Get-Date -Format yyyyMMdd-HHmmss)"
    Set-Content -LiteralPath $target -Value $new.TrimEnd()
    Write-Host 'Updated. Open a new PowerShell window to use it.'
}

if (Test-Path -LiteralPath "$PSScriptRoot\profile.local.ps1") { . "$PSScriptRoot\profile.local.ps1" }