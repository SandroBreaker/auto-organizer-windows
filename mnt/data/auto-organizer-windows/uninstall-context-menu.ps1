[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ─── current project keys (HKCU) ─────────────────────────────────────────────

$MenuKeys = @(
    'HKCU:\Software\Classes\Directory\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\Directory\Background\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\DesktopBackground\Shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\Folder\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\Drive\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\AllFilesystemObjects\shell\AutoOrganizerWindows'
)

# ─── legacy keys from older project versions ─────────────────────────────────
# The previous project used key name "HD_Auto_Organizer" and may have been
# installed under HKCU or HKLM. Both scopes must be cleaned.

$LegacyNames = @('HD_Auto_Organizer', 'HDAutoOrganizer', 'hd-auto-organizer')

$LegacyScopes = @(
    'Software\Classes\Directory\shell',
    'Software\Classes\Directory\Background\shell',
    'Software\Classes\DesktopBackground\Shell',
    'Software\Classes\Folder\shell',
    'Software\Classes\Drive\shell',
    'Software\Classes\AllFilesystemObjects\shell'
)

$removedAny = $false

# ─── remove current HKCU keys ────────────────────────────────────────────────

foreach ($menuKey in $MenuKeys) {
    if (Test-Path -LiteralPath $menuKey) {
        Remove-Item -LiteralPath $menuKey -Recurse -Force
        Write-Output "Removido: $menuKey"
        $removedAny = $true
    }
}

# ─── remove legacy HKCU keys ─────────────────────────────────────────────────

foreach ($scope in $LegacyScopes) {
    foreach ($name in $LegacyNames) {
        $legacyKey = "HKCU:\$scope\$name"
        if (Test-Path -LiteralPath $legacyKey) {
            Remove-Item -LiteralPath $legacyKey -Recurse -Force
            Write-Output "Removido (legado HKCU): $legacyKey"
            $removedAny = $true
        }
    }
}

# ─── remove legacy HKLM keys (requires elevation) ────────────────────────────

$legacyHklmFound = @()

foreach ($scope in $LegacyScopes) {
    foreach ($name in $LegacyNames) {
        $legacyKey = "HKLM:\$scope\$name"
        if (Test-Path -LiteralPath $legacyKey) {
            $legacyHklmFound += $legacyKey
        }
    }
}

if ($legacyHklmFound.Count -gt 0) {
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator
    )

    if ($isAdmin) {
        foreach ($legacyKey in $legacyHklmFound) {
            Remove-Item -LiteralPath $legacyKey -Recurse -Force
            Write-Output "Removido (legado HKLM): $legacyKey"
            $removedAny = $true
        }
    }
    else {
        Write-Output ''
        Write-Output 'Chaves legadas encontradas em HKLM (requer elevacao):'
        foreach ($legacyKey in $legacyHklmFound) {
            Write-Output "  $legacyKey"
        }

        Write-Output ''
        Write-Output 'Tentando elevar para remover chaves HKLM...'

        $removeBlock = ($legacyHklmFound | ForEach-Object {
            "if (Test-Path -LiteralPath '$_') { Remove-Item -LiteralPath '$_' -Recurse -Force; Write-Output 'Removido (legado HKLM): $_' }"
        }) -join '; '

        try {
            Start-Process -FilePath 'powershell.exe' `
                -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', $removeBlock `
                -Verb RunAs -Wait
            Write-Output 'Chaves HKLM legadas removidas com sucesso.'
            $removedAny = $true
        }
        catch {
            Write-Warning 'Nao foi possivel elevar. Remova manualmente as chaves HKLM listadas acima executando este script como Administrador.'
        }
    }
}

# ─── summary ─────────────────────────────────────────────────────────────────

if ($removedAny) {
    Write-Output ''
    Write-Output 'Context menu removido com sucesso.'
}
else {
    Write-Output 'Nada para remover. O item nao estava instalado.'
}