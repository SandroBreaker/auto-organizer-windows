[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$LauncherPath = Join-Path $ProjectRoot 'launch-context.ps1'
$PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$MenuText = 'Organizar com HD Auto Organizer'

$AllPossibleKeys = @(
    'HKCU:\Software\Classes\Directory\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\Directory\Background\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\DesktopBackground\Shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\Folder\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\Drive\shell\AutoOrganizerWindows',
    'HKCU:\Software\Classes\AllFilesystemObjects\shell\AutoOrganizerWindows'
)

# ─── legacy key names from older project versions ────────────────────────────
$LegacyNames = @('HD_Auto_Organizer', 'HDAutoOrganizer', 'hd-auto-organizer')

$LegacyScopes = @(
    'Software\Classes\Directory\shell',
    'Software\Classes\Directory\Background\shell',
    'Software\Classes\DesktopBackground\Shell',
    'Software\Classes\Folder\shell',
    'Software\Classes\Drive\shell',
    'Software\Classes\AllFilesystemObjects\shell'
)

$Registrations = @(
    @{
        MenuKey               = 'HKCU:\Software\Classes\Directory\shell\AutoOrganizerWindows'
        TargetArg             = '%1'
        SetMultiSelectModel   = $true
        SetNoWorkingDirectory = $false
        SetPosition           = $true
        SetDefaultLabel       = $true
    },
    @{
        MenuKey               = 'HKCU:\Software\Classes\Directory\Background\shell\AutoOrganizerWindows'
        TargetArg             = '%V'
        SetMultiSelectModel   = $false
        SetNoWorkingDirectory = $true
        SetPosition           = $true
        SetDefaultLabel       = $true
    },
    @{
        MenuKey               = 'HKCU:\Software\Classes\DesktopBackground\Shell\AutoOrganizerWindows'
        TargetArg             = '%V'
        SetMultiSelectModel   = $false
        SetNoWorkingDirectory = $true
        SetPosition           = $true
        SetDefaultLabel       = $true
    }
)

if (-not (Test-Path -LiteralPath $ProjectRoot -PathType Container)) {
    throw "ProjectRoot nao encontrado: $ProjectRoot"
}

if (-not (Test-Path -LiteralPath $LauncherPath -PathType Leaf)) {
    throw "launch-context.ps1 nao encontrado: $LauncherPath"
}

if (-not (Test-Path -LiteralPath $PowerShellExe -PathType Leaf)) {
    throw "powershell.exe nao encontrado: $PowerShellExe"
}

function Remove-StaleContextMenuKeys {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Keys
    )

    foreach ($key in $Keys) {
        if (Test-Path -LiteralPath $key) {
            Remove-Item -LiteralPath $key -Recurse -Force
        }
    }
}

function Register-ContextMenuEntry {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MenuKey,

        [Parameter(Mandatory = $true)]
        [string]$TargetArg,

        [Parameter()]
        [bool]$SetMultiSelectModel = $false,

        [Parameter()]
        [bool]$SetNoWorkingDirectory = $false,

        [Parameter()]
        [bool]$SetPosition = $false,

        [Parameter()]
        [bool]$SetDefaultLabel = $false
    )

    $CommandKey = Join-Path $MenuKey 'command'
    $CommandValue = '"{0}" -NoProfile -ExecutionPolicy Bypass -NoExit -File "{1}" -TargetRoot "{2}"' -f $PowerShellExe, $LauncherPath, $TargetArg

    New-Item -Path $MenuKey -Force | Out-Null
    New-Item -Path $CommandKey -Force | Out-Null

    # (Default) value on the menu key for Explorer compatibility
    if ($SetDefaultLabel) {
        Set-Item -Path $MenuKey -Value $MenuText
    }

    New-ItemProperty -Path $MenuKey -Name 'MUIVerb' -Value $MenuText      -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $MenuKey -Name 'Icon'    -Value $PowerShellExe -PropertyType String -Force | Out-Null

    # MultiSelectModel only for item-selection contexts (Directory\shell, Folder\shell, etc.)
    # Must NOT be set on background entries — it suppresses display when no item is selected.
    if ($SetMultiSelectModel) {
        New-ItemProperty -Path $MenuKey -Name 'MultiSelectModel' -Value 'Single' -PropertyType String -Force | Out-Null
    }

    if ($SetPosition) {
        New-ItemProperty -Path $MenuKey -Name 'Position' -Value 'Top' -PropertyType String -Force | Out-Null
    }

    if ($SetNoWorkingDirectory) {
        New-ItemProperty -Path $MenuKey -Name 'NoWorkingDirectory' -Value '' -PropertyType String -Force | Out-Null
    }

    Set-Item -Path $CommandKey -Value $CommandValue
}

# ─── remove current stale keys ────────────────────────────────────────────────
Remove-StaleContextMenuKeys -Keys $AllPossibleKeys

# ─── remove legacy HKCU keys ─────────────────────────────────────────────────
$legacyHkcuKeys = @()
foreach ($scope in $LegacyScopes) {
    foreach ($name in $LegacyNames) {
        $legacyHkcuKeys += "HKCU:\$scope\$name"
    }
}
Remove-StaleContextMenuKeys -Keys $legacyHkcuKeys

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
        Remove-StaleContextMenuKeys -Keys $legacyHklmFound
    }
    else {
        Write-Output ''
        Write-Output 'Chaves legadas encontradas em HKLM (requer elevacao):'
        foreach ($lk in $legacyHklmFound) {
            Write-Output "  $lk"
        }
        Write-Output 'Tentando elevar para remover chaves HKLM legadas...'

        $removeBlock = ($legacyHklmFound | ForEach-Object {
            "if (Test-Path -LiteralPath '$_') { Remove-Item -LiteralPath '$_' -Recurse -Force; Write-Output 'Removido (legado HKLM): $_' }"
        }) -join '; '

        try {
            Start-Process -FilePath 'powershell.exe' `
                -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', $removeBlock `
                -Verb RunAs -Wait
            Write-Output 'Chaves HKLM legadas removidas com sucesso.'
        }
        catch {
            Write-Warning 'Nao foi possivel elevar. Execute este script como Administrador para remover as chaves HKLM legadas.'
        }
    }
}

foreach ($entry in $Registrations) {
    Register-ContextMenuEntry `
        -MenuKey               $entry.MenuKey `
        -TargetArg             $entry.TargetArg `
        -SetMultiSelectModel   $entry.SetMultiSelectModel `
        -SetNoWorkingDirectory $entry.SetNoWorkingDirectory `
        -SetPosition           $entry.SetPosition `
        -SetDefaultLabel       $entry.SetDefaultLabel
}

# ─── post-install validation ──────────────────────────────────────────────────

Write-Output ''
Write-Output 'Context menu instalado com sucesso.'
Write-Output ''

foreach ($entry in $Registrations) {
    $commandKey = Join-Path $entry.MenuKey 'command'
    $regItem    = Get-Item -LiteralPath $entry.MenuKey
    $cmdItem    = Get-Item -LiteralPath $commandKey
    $command    = $cmdItem.GetValue('')
    $defaultVal = $regItem.GetValue('')
    $nameList   = $regItem.GetValueNames()

    Write-Output ('=' * 60)
    Write-Output "Chave:    $($entry.MenuKey)"
    Write-Output "(Default) = $defaultVal"

    if ($nameList -contains 'MUIVerb') {
        Write-Output "MUIVerb   = $($regItem.GetValue('MUIVerb'))"
    }

    if ($nameList -contains 'Icon') {
        Write-Output "Icon      = $($regItem.GetValue('Icon'))"
    }

    if ($nameList -contains 'MultiSelectModel') {
        Write-Output "MultiSelectModel = $($regItem.GetValue('MultiSelectModel'))"
    }
    else {
        Write-Output 'MultiSelectModel = (nao definido - correto para background)'
    }

    if ($nameList -contains 'Position') {
        Write-Output "Position  = $($regItem.GetValue('Position'))"
    }

    if ($nameList -contains 'NoWorkingDirectory') {
        Write-Output 'NoWorkingDirectory = (definido)'
    }

    Write-Output "Comando:  $command"
    Write-Output ''
}