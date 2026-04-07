
[CmdletBinding()]
param(
    [string]$RunRoot    = '',
    [string]$OutputPath = '',
    [switch]$NoBrowser
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Resolve script dir — $PSScriptRoot is empty inside param() when called via -File
$ScriptDir = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    $PSScriptRoot
} elseif (-not [string]::IsNullOrWhiteSpace($MyInvocation.MyCommand.Path)) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
} else {
    (Get-Location).Path
}

if ([string]::IsNullOrWhiteSpace($RunRoot))    { $RunRoot    = Join-Path $ScriptDir '_shared\runs' }
if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = Join-Path $ScriptDir '_shared\dashboard.html' }

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml
Add-Type -AssemblyName System.Windows.Forms

$sep = ('=' * 60)
Write-Host ''
Write-Host $sep -ForegroundColor DarkCyan
Write-Host '  AUTO ORGANIZER  --  Dashboard BI (WPF)' -ForegroundColor White
Write-Host $sep -ForegroundColor DarkCyan
Write-Host ("  RunRoot: {0}" -f $RunRoot) -ForegroundColor DarkGray
Write-Host ''

function Get-SafeStr {
    param($v)
    if ($null -eq $v) { return '' }
    return [string]$v
}

function Get-SafeInt {
    param($v)
    if ($null -eq $v) { return 0 }
    try { return [int]$v } catch { return 0 }
}

function Get-OPV {
    param($Object, [string]$Name, $Default = '')
    if ($null -eq $Object) { return $Default }
    $prop = $Object.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    return $prop.Value
}

function Convert-ToPercent {
    param([double]$Numerator, [double]$Denominator)
    if ($Denominator -le 0) { return 0 }
    return [int][Math]::Round(($Numerator / $Denominator) * 100)
}

function Get-ModePrimaryLabel {
    param([string]$Mode)
    switch ($Mode) {
        'Preview'         { return 'Planejados' }
        'Execute'         { return 'Movidos' }
        'RollbackPlan'    { return 'Planejados rollback' }
        'RollbackExecute' { return 'Restaurados' }
        default           { return 'Itens' }
    }
}

function Get-ModePrimaryValue {
    param($Run)
    switch ($Run.Mode) {
        'Preview'         { return $Run.PreviewRows }
        'Execute'         { return $Run.Moved }
        'RollbackPlan'    { return $Run.RollbackRows }
        'RollbackExecute' { return $Run.RolledBack }
        default           { return 0 }
    }
}

function Get-RunCsvFile {
    param([string]$RunDir, [string]$Mode)
    switch ($Mode) {
        'Execute'         { return Join-Path $RunDir 'journal.csv' }
        'Preview'         { return Join-Path $RunDir 'preview.csv' }
        'RollbackPlan'    { return Join-Path $RunDir 'rollback-plan.csv' }
        'RollbackExecute' { return Join-Path $RunDir 'rollback-journal.csv' }
        default           { return $null }
    }
}

function Get-RunDirectories {
    param([string]$Root)

    if (-not (Test-Path -LiteralPath $Root -PathType Container)) {
        return @()
    }

    $dirs = Get-ChildItem -LiteralPath $Root -Directory -ErrorAction SilentlyContinue | Where-Object {
        $_.Name -match '^\d{8}_\d{6}_\d+_(Preview|Execute|RollbackPlan|RollbackExecute)$' -or
        $_.Name -in @('preview','execute_last','rollback_plan_last','rollback_execute_last')
    } | Sort-Object Name -Descending

    return @($dirs)
}

function Get-DiscoveryMetadata {
    param([System.IO.DirectoryInfo]$Dir)

    if ($Dir.Name -match '^\d{8}_\d{6}_\d+_(Preview|Execute|RollbackPlan|RollbackExecute)$') {
        return @{
            IsLegacy = $true
            ModeName = $Matches[1]
        }
    }

    switch ($Dir.Name) {
        'preview'               { return @{ IsLegacy = $false; ModeName = 'Preview' } }
        'execute_last'          { return @{ IsLegacy = $false; ModeName = 'Execute' } }
        'rollback_plan_last'    { return @{ IsLegacy = $false; ModeName = 'RollbackPlan' } }
        'rollback_execute_last' { return @{ IsLegacy = $false; ModeName = 'RollbackExecute' } }
        default                 { return @{ IsLegacy = $false; ModeName = '' } }
    }
}

function Load-DashboardData {
    param([string]$Root)

    $runs = New-Object System.Collections.Generic.List[pscustomobject]
    $items = @{}
    $runDirs = @(Get-RunDirectories -Root $Root)

    if (-not $runDirs.Count) {
        return [pscustomobject]@{
            Runs = $runs
            Items = $items
        }
    }

    $totalDirs = $runDirs.Count
    $index = 0

    foreach ($dir in $runDirs) {
        $index++
        Write-Host -NoNewline ("  Lendo runs... {0}/{1}  `r" -f $index, $totalDirs) -ForegroundColor DarkGray

        $summaryPath = Join-Path $dir.FullName 'summary.json'
        if (-not (Test-Path -LiteralPath $summaryPath -PathType Leaf)) { continue }

        $raw = Get-Content -LiteralPath $summaryPath -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }

        try {
            $summary = $raw | ConvertFrom-Json
        }
        catch {
            continue
        }

        $meta = Get-DiscoveryMetadata -Dir $dir

        $runId = Get-SafeStr (Get-OPV $summary 'RunId')
        if ([string]::IsNullOrWhiteSpace($runId)) {
            $runId = $dir.Name
        }

        $mode = Get-SafeStr (Get-OPV $summary 'Mode')
        if ([string]::IsNullOrWhiteSpace($mode)) {
            $mode = $meta.ModeName
        }

        $run = [pscustomobject]@{
            RunId            = $runId
            RunDir           = $dir.FullName
            Mode             = $mode
            StartedAt        = Get-SafeStr (Get-OPV $summary 'StartedAt')
            EndedAt          = Get-SafeStr (Get-OPV $summary 'EndedAt')
            DurationMs       = Get-SafeInt (Get-OPV $summary 'DurationMs' 0)
            TargetRoot       = Get-SafeStr (Get-OPV $summary 'TargetRoot')
            Found            = Get-SafeInt (Get-OPV $summary 'Found' 0)
            Mapped           = Get-SafeInt (Get-OPV $summary 'Mapped' 0)
            Unmapped         = Get-SafeInt (Get-OPV $summary 'Unmapped' 0)
            Moved            = Get-SafeInt (Get-OPV $summary 'Moved' 0)
            FolderMoves      = Get-SafeInt (Get-OPV $summary 'FolderMoves' 0)
            RolledBack       = Get-SafeInt (Get-OPV $summary 'RolledBack' 0)
            Skipped          = Get-SafeInt (Get-OPV $summary 'Skipped' 0)
            Errors           = Get-SafeInt (Get-OPV $summary 'Errors' 0)
            Warnings         = Get-SafeInt (Get-OPV $summary 'Warnings' 0)
            PreviewRows      = Get-SafeInt (Get-OPV $summary 'PreviewRows' 0)
            JournalRows      = Get-SafeInt (Get-OPV $summary 'JournalRows' 0)
            RollbackRows     = Get-SafeInt (Get-OPV $summary 'RollbackRows' 0)
            CollisionsTreated= Get-SafeInt (Get-OPV $summary 'CollisionsTreated' 0)
            EmptyDirsRemoved = Get-SafeInt (Get-OPV $summary 'EmptyDirsRemoved' 0)
            FatalError       = Get-SafeStr (Get-OPV $summary 'FatalError')
            DiscoveryName    = $dir.Name
        }
        $runs.Add($run)

        $csvFile = Get-RunCsvFile -RunDir $dir.FullName -Mode $mode
        $rowList = New-Object System.Collections.Generic.List[pscustomobject]

        if ($null -ne $csvFile -and (Test-Path -LiteralPath $csvFile -PathType Leaf)) {
            $csvRaw = Get-Content -LiteralPath $csvFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
            if (-not [string]::IsNullOrWhiteSpace($csvRaw)) {
                try {
                    foreach ($row in ($csvRaw | ConvertFrom-Csv)) {
                        $p = @($row.PSObject.Properties.Name)

                        $src = ''
                        foreach ($k in @('SourcePath')) {
                            if ($p -contains $k) { $src = Get-SafeStr $row.$k; break }
                        }

                        $dst = ''
                        foreach ($k in @('ActualDestinationPath','PlannedDestinationPath','RollbackTargetPath','RestoredPath','DestinationRulePath')) {
                            if ($p -contains $k -and -not [string]::IsNullOrWhiteSpace((Get-SafeStr $row.$k))) {
                                $dst = Get-SafeStr $row.$k
                                break
                            }
                        }

                        $status = ''
                        foreach ($k in @('Status')) {
                            if ($p -contains $k) { $status = Get-SafeStr $row.$k; break }
                        }

                        $name = ''
                        foreach ($k in @('FileName','Name')) {
                            if ($p -contains $k -and -not [string]::IsNullOrWhiteSpace((Get-SafeStr $row.$k))) {
                                $name = Get-SafeStr $row.$k
                                break
                            }
                        }

                        if ([string]::IsNullOrWhiteSpace($name) -and -not [string]::IsNullOrWhiteSpace($src)) {
                            $name = Split-Path -Leaf $src
                        }

                        $ext = ''
                        foreach ($k in @('Extension')) {
                            if ($p -contains $k -and -not [string]::IsNullOrWhiteSpace((Get-SafeStr $row.$k))) {
                                $ext = Get-SafeStr $row.$k
                                break
                            }
                        }

                        $rule = ''
                        foreach ($k in @('RuleName')) {
                            if ($p -contains $k) { $rule = Get-SafeStr $row.$k; break }
                        }

                        $note = ''
                        foreach ($k in @('Note')) {
                            if ($p -contains $k) { $note = Get-SafeStr $row.$k; break }
                        }

                        $itemType = ''
                        foreach ($k in @('ItemType')) {
                            if ($p -contains $k) { $itemType = Get-SafeStr $row.$k; break }
                        }

                        $action = ''
                        foreach ($k in @('Action','MoveStrategy')) {
                            if ($p -contains $k -and -not [string]::IsNullOrWhiteSpace((Get-SafeStr $row.$k))) {
                                $action = Get-SafeStr $row.$k
                                break
                            }
                        }

                        if ([string]::IsNullOrWhiteSpace($action)) {
                            switch ($mode) {
                                'Preview'         { $action = 'MOVE' }
                                'Execute'         { $action = 'MOVE_FILE' }
                                'RollbackPlan'    { $action = 'ROLLBACK_PLAN' }
                                'RollbackExecute' { $action = 'RESTORE' }
                                default           { $action = '-' }
                            }
                        }

                        $rowList.Add([pscustomobject]@{
                            RunId        = $runId
                            Mode         = $mode
                            Type         = if ([string]::IsNullOrWhiteSpace($itemType)) { 'FILE' } else { $itemType }
                            Status       = if ([string]::IsNullOrWhiteSpace($status)) { 'UNKNOWN' } else { $status }
                            FileName     = $name
                            Extension    = $ext
                            RuleName     = $rule
                            Action       = $action
                            SourcePath   = $src
                            Destination  = $dst
                            Note         = $note
                        })
                    }
                }
                catch {
                }
            }
        }

        $items[$runId] = $rowList
    }

    Write-Host ''
    return [pscustomobject]@{
        Runs  = $runs
        Items = $items
    }
}

function Get-ModeBadgeBrush {
    param([string]$Mode)
    switch ($Mode) {
        'Execute'         { return '#12351F' }
        'Preview'         { return '#11243E' }
        'RollbackPlan'    { return '#3A2A0C' }
        'RollbackExecute' { return '#2C183F' }
        default           { return '#1E293B' }
    }
}

function Get-ModeBadgeBorder {
    param([string]$Mode)
    switch ($Mode) {
        'Execute'         { return '#1F8F58' }
        'Preview'         { return '#3B82F6' }
        'RollbackPlan'    { return '#F59E0B' }
        'RollbackExecute' { return '#A855F7' }
        default           { return '#475569' }
    }
}

function Get-StatusTone {
    param([string]$Status)
    $s = (Get-SafeStr $Status).ToUpperInvariant()
    if ($s -match 'ERROR|FAILED|FATAL') {
        return 'Error'
    }
    if ($s -match 'WARN|SKIP|UNMAPPED|COLLISION') {
        return 'Warning'
    }
    if ($s -match 'ROLLBACK') {
        return 'Violet'
    }
    if ($s -match 'MOVED|PLANNED|SUCCESS|RESTORED|OK') {
        return 'Success'
    }
    return 'Muted'
}

function Get-ToneColors {
    param([string]$Tone)
    switch ($Tone) {
        'Success' { return @{ Bg = '#12351F'; Border = '#1F8F58'; Foreground = '#9AE6B4' } }
        'Warning' { return @{ Bg = '#3A2A0C'; Border = '#C98A1A'; Foreground = '#FCD34D' } }
        'Error'   { return @{ Bg = '#3A1114'; Border = '#DC2626'; Foreground = '#FCA5A5' } }
        'Violet'  { return @{ Bg = '#2C183F'; Border = '#A855F7'; Foreground = '#D8B4FE' } }
        default   { return @{ Bg = '#18283D'; Border = '#475569'; Foreground = '#CBD5E1' } }
    }
}

function Format-DateValue {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return '-' }
    try {
        return ([datetime]$Value).ToString('yyyy-MM-dd HH:mm:ss')
    }
    catch {
        return $Value
    }
}

function Format-Int {
    param([int]$Value)
    return $Value.ToString('N0', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Format-Duration {
    param([int]$DurationMs)
    if ($DurationMs -le 0) { return '-' }
    $ts = [TimeSpan]::FromMilliseconds($DurationMs)
    if ($ts.TotalSeconds -lt 60) {
        return ('{0:N1}s' -f $ts.TotalSeconds)
    }
    if ($ts.TotalMinutes -lt 60) {
        return ('{0:N1} min' -f $ts.TotalMinutes)
    }
    return ('{0:N1} h' -f $ts.TotalHours)
}

function Get-RunRows {
    param([string]$RunId, [hashtable]$ItemsMap)
    if ($ItemsMap.ContainsKey($RunId)) {
        return @($ItemsMap[$RunId])
    }
    return @()
}

function Get-RunMetrics {
    param($Run, [object[]]$Rows)

    $totalRows = @($Rows).Count
    $coverage = if ($Run.Found -gt 0) { Convert-ToPercent -Numerator $Run.Mapped -Denominator $Run.Found } else { 0 }
    $rowBase = if ($totalRows -gt 0) { $totalRows } elseif ($Run.Found -gt 0) { $Run.Found } else { 1 }
    $risk = Convert-ToPercent -Numerator ($Run.Warnings + $Run.Errors) -Denominator $rowBase

    $durationSec = 0.0
    if ($Run.DurationMs -gt 0) {
        $durationSec = [Math]::Round($Run.DurationMs / 1000.0, 2)
    }

    $primary = Get-ModePrimaryValue -Run $Run
    $speed = 0.0
    if ($durationSec -gt 0 -and $primary -gt 0) {
        $speed = [Math]::Round($primary / $durationSec, 1)
    }

    $statusGroups = @(
        $Rows |
        Group-Object Status |
        Sort-Object Count -Descending |
        ForEach-Object {
            [pscustomobject]@{
                Status = $_.Name
                Count  = $_.Count
                Pct    = Convert-ToPercent -Numerator $_.Count -Denominator ([Math]::Max($totalRows,1))
                Tone   = Get-StatusTone -Status $_.Name
            }
        }
    )

    $dominantStatus = ''
    $dominantCount = 0
    if ($statusGroups.Count -gt 0) {
        $dominantStatus = $statusGroups[0].Status
        $dominantCount  = $statusGroups[0].Count
    }

    $score = [Math]::Max(0, [Math]::Min(100, (100 - ($Run.Errors * 25) - ($Run.Warnings * 8) - ($Run.Unmapped * 4) + [Math]::Min($coverage, 30))))
    $healthTone = 'Success'
    $healthLabel = 'Estável'
    $healthDetail = 'Cobertura alta e sem sinais críticos.'
    if ($Run.Errors -gt 0) {
        $healthTone = 'Error'
        $healthLabel = 'Crítico'
        $healthDetail = 'Falhas críticas registradas nesta execução.'
    }
    elseif ($Run.Warnings -gt 0 -or $Run.Unmapped -gt 0) {
        $healthTone = 'Warning'
        $healthLabel = 'Atenção'
        $healthDetail = 'Há avisos operacionais ou itens sem regra.'
    }

    return [pscustomobject]@{
        TotalRows       = $totalRows
        Coverage        = $coverage
        Risk            = $risk
        DurationLabel   = Format-Duration -DurationMs $Run.DurationMs
        Speed           = $speed
        Primary         = $primary
        PrimaryLabel    = Get-ModePrimaryLabel -Mode $Run.Mode
        Score           = [int]$score
        HealthTone      = $healthTone
        HealthLabel     = $healthLabel
        HealthDetail    = $healthDetail
        DominantStatus  = $dominantStatus
        DominantCount   = $dominantCount
        StatusGroups    = $statusGroups
    }
}

function New-Badge {
    param(
        [string]$Text,
        [string]$Background = '#1F2937',
        [string]$BorderBrush = '#334155',
        [string]$Foreground = '#E6EEF8',
        [int]$PaddingH = 10,
        [int]$PaddingV = 6,
        [int]$CornerRadius = 10,
        [int]$FontSize = 11,
        [string]$FontWeight = 'SemiBold'
    )

    $border = New-Object System.Windows.Controls.Border
    $border.CornerRadius = New-Object System.Windows.CornerRadius($CornerRadius)
    $border.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($Background)
    $border.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString($BorderBrush)
    $border.BorderThickness = New-Object System.Windows.Thickness(1)
    $border.Padding = New-Object System.Windows.Thickness($PaddingH, $PaddingV, $PaddingH, $PaddingV)
    $tb = New-Object System.Windows.Controls.TextBlock
    $tb.Text = $Text
    $tb.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString($Foreground)
    $tb.FontSize = $FontSize
    $tb.FontWeight = $FontWeight
    $border.Child = $tb
    return $border
}

function New-StackText {
    param(
        [string]$Title,
        [string]$Value,
        [string]$Secondary = ''
    )
    $stack = New-Object System.Windows.Controls.StackPanel
    $stack.Margin = New-Object System.Windows.Thickness(0)
    $title = New-Object System.Windows.Controls.TextBlock
    $title.Text = $Title
    $title.Foreground = [System.Windows.Media.Brushes]::White
    $title.FontWeight = 'SemiBold'
    $title.FontSize = 13
    $stack.Children.Add($title) | Out-Null

    $valueTb = New-Object System.Windows.Controls.TextBlock
    $valueTb.Text = $Value
    $valueTb.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
    $valueTb.Margin = New-Object System.Windows.Thickness(0,6,0,0)
    $valueTb.TextWrapping = 'Wrap'
    $valueTb.FontSize = 12
    $stack.Children.Add($valueTb) | Out-Null

    if (-not [string]::IsNullOrWhiteSpace($Secondary)) {
        $sec = New-Object System.Windows.Controls.TextBlock
        $sec.Text = $Secondary
        $sec.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#6280A9')
        $sec.Margin = New-Object System.Windows.Thickness(0,2,0,0)
        $sec.TextWrapping = 'Wrap'
        $sec.FontSize = 11
        $stack.Children.Add($sec) | Out-Null
    }

    return $stack
}

$dashboard = Load-DashboardData -Root $RunRoot
$runs = @($dashboard.Runs)
$items = $dashboard.Items

$xaml = @"
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:primitives="clr-namespace:System.Windows.Controls.Primitives;assembly=PresentationFramework"
    Title="Auto Organizer — Intelligence Dashboard"
    Width="1600"
    Height="980"
    MinWidth="1320"
    MinHeight="860"
    WindowStartupLocation="CenterScreen"
    Background="#07111d"
    Foreground="#e6eefc">
    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
        </Grid.RowDefinitions>

        <Border Grid.Row="0" Background="#07111d" BorderBrush="#1f3250" BorderThickness="0,0,0,1" Padding="18,16">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>

                <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                    <Border Width="42" Height="42" CornerRadius="14" Background="#0B1627" BorderBrush="#1f3250" BorderThickness="1" Margin="0,0,14,0">
                        <Viewbox Stretch="Uniform">
                            <TextBlock Text="📊" VerticalAlignment="Center" HorizontalAlignment="Center"/>
                        </Viewbox>
                    </Border>
                    <StackPanel>
                        <TextBlock Text="BUSINESS INTELLIGENCE" Foreground="#8EA4C4" FontSize="11" FontFamily="Segoe UI" />
                        <TextBlock Text="Auto Organizer — Intelligence Dashboard" FontSize="18" FontWeight="Bold" Margin="0,3,0,0"/>
                        <TextBlock Text="Leitura executiva + diagnóstico operacional em uma única visão." Foreground="#8EA4C4" FontSize="13" Margin="0,4,0,0"/>
                    </StackPanel>
                </StackPanel>

                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                    <Border CornerRadius="999" Background="#0B1627" BorderBrush="#1f3250" BorderThickness="1" Padding="12,8" Margin="0,0,10,0">
                        <TextBlock Name="MetaGeneratedText" FontSize="12"/>
                    </Border>
                    <Border CornerRadius="999" Background="#0B1627" BorderBrush="#1f3250" BorderThickness="1" Padding="12,8" Margin="0,0,10,0">
                        <TextBlock Name="MetaRunsText" FontSize="12"/>
                    </Border>
                    <Border CornerRadius="999" Background="#0B1627" BorderBrush="#1f3250" BorderThickness="1" Padding="12,8">
                        <TextBlock Name="MetaRootText" FontSize="12" FontFamily="Consolas"/>
                    </Border>
                </StackPanel>
            </Grid>
        </Border>

        <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="320"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>

            <Border Grid.Column="0" Background="#0b1627" BorderBrush="#1f3250" BorderThickness="0,0,1,0">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>

                    <StackPanel Grid.Row="0" Margin="18">
                        <Grid Margin="0,0,0,14">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                            </Grid.ColumnDefinitions>
                            <TextBlock Text="Execuções disponíveis" FontSize="15" FontWeight="Bold" VerticalAlignment="Center"/>
                            <Border Grid.Column="1" Background="#10223C" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="999" Padding="10,6">
                                <TextBlock Name="RunCounterText" Foreground="#93C5FD" FontWeight="Bold"/>
                            </Border>
                        </Grid>

                        <TextBox Name="RunSearchBox" Height="38" Padding="12,8" Background="#07111d" BorderBrush="#1f3250" Foreground="#e6eefc" Margin="0,0,0,14"/>

                        <WrapPanel Name="ModeFilterPanel" Margin="0,0,0,8"/>
                    </StackPanel>

                    <ListBox Name="RunListBox"
                             Grid.Row="1"
                             Margin="14"
                             Background="Transparent"
                             BorderThickness="0"
                             Foreground="#e6eefc"
                             ScrollViewer.VerticalScrollBarVisibility="Auto"/>
                </Grid>
            </Border>

            <ScrollViewer Grid.Column="1" VerticalScrollBarVisibility="Auto" Background="#07111d">
                <StackPanel Name="MainStack" Margin="20">
                    <Border Name="EmptyStateCard" Background="#0b1627" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="24" Padding="30" HorizontalAlignment="Center" VerticalAlignment="Center" Margin="0,120,0,0">
                        <StackPanel Width="460">
                            <TextBlock Text="🧭" FontSize="30" HorizontalAlignment="Center"/>
                            <TextBlock Text="Nenhuma execução selecionada" FontSize="22" FontWeight="Bold" Margin="0,12,0,8" HorizontalAlignment="Center"/>
                            <TextBlock Text="Selecione uma run à esquerda para abrir o resumo executivo, os indicadores operacionais e o detalhamento tabular."
                                       TextAlignment="Center"
                                       Foreground="#8EA4C4"
                                       FontSize="14"
                                       TextWrapping="Wrap"/>
                        </StackPanel>
                    </Border>

                    <StackPanel Name="ContentPanel" Visibility="Collapsed">
                        <Grid Margin="0,0,0,18">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="280"/>
                            </Grid.ColumnDefinitions>

                            <Border Grid.Column="0" Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="22" Margin="0,0,18,0">
                                <StackPanel>
                                    <TextBlock Text="Resumo executivo" Foreground="#8EA4C4" FontSize="11"/>
                                    <WrapPanel Margin="0,10,0,0">
                                        <Border Name="HeroModeBadge" CornerRadius="999" Background="#10223C" BorderBrush="#3B82F6" BorderThickness="1" Padding="10,6" Margin="0,0,10,0">
                                            <TextBlock Name="HeroModeText" FontWeight="Bold" Foreground="#93C5FD"/>
                                        </Border>
                                        <TextBlock Name="HeroTitleText" FontSize="28" FontWeight="Bold" VerticalAlignment="Center"/>
                                        <Border Name="HeroSeverityBadge" CornerRadius="999" Background="#12351F" BorderBrush="#1F8F58" BorderThickness="1" Padding="10,6" Margin="10,0,0,0">
                                            <TextBlock Name="HeroSeverityText" FontWeight="Bold"/>
                                        </Border>
                                    </WrapPanel>

                                    <WrapPanel Margin="0,14,0,0">
                                        <Border Background="#07111d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="999" Padding="10,8" Margin="0,0,10,10"><TextBlock Name="HeroTargetText"/></Border>
                                        <Border Background="#07111d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="999" Padding="10,8" Margin="0,0,10,10"><TextBlock Name="HeroStartText"/></Border>
                                        <Border Background="#07111d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="999" Padding="10,8" Margin="0,0,10,10"><TextBlock Name="HeroEndText"/></Border>
                                    </WrapPanel>

                                    <UniformGrid Columns="3" Margin="0,18,0,0">
                                        <Border Background="#07111d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="14" Padding="14" Margin="0,0,12,0">
                                            <StackPanel>
                                                <TextBlock Text="Itens analisados" Foreground="#8EA4C4" FontSize="11"/>
                                                <TextBlock Name="HeroTotalText" FontSize="18" FontWeight="Bold" Margin="0,8,0,0"/>
                                            </StackPanel>
                                        </Border>
                                        <Border Background="#07111d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="14" Padding="14" Margin="0,0,12,0">
                                            <StackPanel>
                                                <TextBlock Text="Status dominante" Foreground="#8EA4C4" FontSize="11"/>
                                                <TextBlock Name="HeroDominantText" FontSize="18" FontWeight="Bold" Margin="0,8,0,0" TextWrapping="Wrap"/>
                                            </StackPanel>
                                        </Border>
                                        <Border Background="#07111d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="14" Padding="14">
                                            <StackPanel>
                                                <TextBlock Text="Throughput" Foreground="#8EA4C4" FontSize="11"/>
                                                <TextBlock Name="HeroThroughputText" FontSize="18" FontWeight="Bold" Margin="0,8,0,0"/>
                                            </StackPanel>
                                        </Border>
                                    </UniformGrid>
                                </StackPanel>
                            </Border>

                            <Border Grid.Column="1" Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="22">
                                <StackPanel>
                                    <TextBlock Text="Índice da execução" Foreground="#8EA4C4" FontSize="11"/>
                                    <TextBlock Name="HealthScoreText" FontSize="56" FontWeight="Bold" Margin="0,8,0,0"/>
                                    <TextBlock Name="HealthLabelText" FontSize="16" FontWeight="Bold"/>
                                    <TextBlock Name="HealthDetailText" Foreground="#8EA4C4" FontSize="13" TextWrapping="Wrap" Margin="0,6,0,16"/>
                                    <TextBlock Text="Eficiência operacional" Foreground="#8EA4C4" FontSize="12" Margin="0,0,0,8"/>
                                    <Border Background="#132238" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="999" Height="12">
                                        <Grid>
                                            <Border Name="HealthProgressBar" Background="#3B82F6" HorizontalAlignment="Left" CornerRadius="999" Width="0"/>
                                        </Grid>
                                    </Border>
                                </StackPanel>
                            </Border>
                        </Grid>

                        <Border Name="FatalBanner" Background="#33161A" BorderBrush="#7F1D1D" BorderThickness="1" CornerRadius="16" Padding="16" Margin="0,0,0,18" Visibility="Collapsed">
                            <TextBlock Name="FatalBannerText" Foreground="#FCA5A5" TextWrapping="Wrap"/>
                        </Border>

                        <UniformGrid Columns="6" Margin="0,0,0,18">
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="16" Margin="0,0,14,0">
                                <StackPanel>
                                    <TextBlock Name="KpiPrimaryLabelText" Text="Ação principal" Foreground="#8EA4C4" FontSize="12"/>
                                    <TextBlock Name="KpiPrimaryValueText" FontSize="28" FontWeight="Bold" Margin="0,12,0,8"/>
                                    <TextBlock Name="KpiPrimarySubText" Foreground="#8EA4C4" FontSize="12" TextWrapping="Wrap"/>
                                </StackPanel>
                            </Border>
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="16" Margin="0,0,14,0">
                                <StackPanel>
                                    <TextBlock Text="Cobertura" Foreground="#8EA4C4" FontSize="12"/>
                                    <TextBlock Name="KpiCoverageValueText" FontSize="28" FontWeight="Bold" Margin="0,12,0,8"/>
                                    <TextBlock Text="Itens com mapeamento identificado" Foreground="#8EA4C4" FontSize="12" TextWrapping="Wrap"/>
                                </StackPanel>
                            </Border>
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="16" Margin="0,0,14,0">
                                <StackPanel>
                                    <TextBlock Text="Risco operacional" Foreground="#8EA4C4" FontSize="12"/>
                                    <TextBlock Name="KpiRiskValueText" FontSize="28" FontWeight="Bold" Margin="0,12,0,8"/>
                                    <TextBlock Text="Proporção de alertas e erros no lote" Foreground="#8EA4C4" FontSize="12" TextWrapping="Wrap"/>
                                </StackPanel>
                            </Border>
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="16" Margin="0,0,14,0">
                                <StackPanel>
                                    <TextBlock Text="Erros críticos" Foreground="#8EA4C4" FontSize="12"/>
                                    <TextBlock Name="KpiErrorsValueText" FontSize="28" FontWeight="Bold" Margin="0,12,0,8"/>
                                    <TextBlock Text="Falhas que exigem revisão antes de seguir" Foreground="#8EA4C4" FontSize="12" TextWrapping="Wrap"/>
                                </StackPanel>
                            </Border>
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="16" Margin="0,0,14,0">
                                <StackPanel>
                                    <TextBlock Text="Avisos" Foreground="#8EA4C4" FontSize="12"/>
                                    <TextBlock Name="KpiWarningsValueText" FontSize="28" FontWeight="Bold" Margin="0,12,0,8"/>
                                    <TextBlock Text="Desvios sem falha fatal, mas com atrito operacional" Foreground="#8EA4C4" FontSize="12" TextWrapping="Wrap"/>
                                </StackPanel>
                            </Border>
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="16">
                                <StackPanel>
                                    <TextBlock Text="Duração" Foreground="#8EA4C4" FontSize="12"/>
                                    <TextBlock Name="KpiDurationValueText" FontSize="28" FontWeight="Bold" Margin="0,12,0,8"/>
                                    <TextBlock Name="KpiDurationSubText" Foreground="#8EA4C4" FontSize="12" TextWrapping="Wrap"/>
                                </StackPanel>
                            </Border>
                        </UniformGrid>

                        <UniformGrid Columns="2" Margin="0,0,0,18">
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="18" Margin="0,0,18,0">
                                <StackPanel>
                                    <TextBlock Text="Qualidade da execução" FontSize="16" FontWeight="Bold"/>
                                    <TextBlock Text="Leitura percentual dos principais indicadores para avaliar cobertura, produtividade e risco." Foreground="#8EA4C4" FontSize="13" Margin="0,6,0,16" TextWrapping="Wrap"/>
                                    <StackPanel Name="QualityPanel"/>
                                </StackPanel>
                            </Border>

                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="18">
                                <StackPanel>
                                    <TextBlock Text="Distribuição por status" FontSize="16" FontWeight="Bold"/>
                                    <TextBlock Text="Onde a run concentrou resultado, bloqueio ou necessidade de revisão." Foreground="#8EA4C4" FontSize="13" Margin="0,6,0,16" TextWrapping="Wrap"/>
                                    <StackPanel Name="StatusPanel"/>
                                </StackPanel>
                            </Border>
                        </UniformGrid>

                        <UniformGrid Columns="2" Margin="0,0,0,18">
                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="18" Margin="0,0,18,0">
                                <StackPanel>
                                    <TextBlock Text="Insights automáticos" FontSize="16" FontWeight="Bold"/>
                                    <TextBlock Text="Resumo orientado a decisão, sem exigir leitura bruta da tabela." Foreground="#8EA4C4" FontSize="13" Margin="0,6,0,16" TextWrapping="Wrap"/>
                                    <StackPanel Name="InsightsPanel"/>
                                </StackPanel>
                            </Border>

                            <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="18">
                                <StackPanel>
                                    <TextBlock Text="Ficha da run" FontSize="16" FontWeight="Bold"/>
                                    <TextBlock Text="Metadados da execução para auditoria, rastreio e validação contextual." Foreground="#8EA4C4" FontSize="13" Margin="0,6,0,16" TextWrapping="Wrap"/>
                                    <UniformGrid Columns="2" Name="SummaryGrid"/>
                                </StackPanel>
                            </Border>
                        </UniformGrid>

                        <Border Background="#0f1b2d" BorderBrush="#1f3250" BorderThickness="1" CornerRadius="18" Padding="0">
                            <Grid>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                </Grid.RowDefinitions>

                                <Border Grid.Row="0" BorderBrush="#1f3250" BorderThickness="0,0,0,1" Padding="18">
                                    <StackPanel>
                                        <DockPanel LastChildFill="True">
                                            <TextBox Name="TableSearchBox" Height="38" Padding="12,8" Background="#07111d" BorderBrush="#1f3250" Foreground="#e6eefc" DockPanel.Dock="Left"/>
                                            <WrapPanel Name="RowFilterPanel" HorizontalAlignment="Right" Margin="12,0,0,0"/>
                                        </DockPanel>
                                        <DockPanel Margin="0,12,0,0" LastChildFill="False">
                                            <TextBlock Name="TableCaptionText" Foreground="#8EA4C4" FontSize="12" VerticalAlignment="Center"/>
                                            <WrapPanel Name="LegendPanel" HorizontalAlignment="Right" DockPanel.Dock="Right"/>
                                        </DockPanel>
                                    </StackPanel>
                                </Border>

                                <DataGrid Name="RowsDataGrid"
                                          Grid.Row="1"
                                          AutoGenerateColumns="False"
                                          CanUserAddRows="False"
                                          CanUserDeleteRows="False"
                                          IsReadOnly="True"
                                          Background="#0f1b2d"
                                          BorderThickness="0"
                                          Foreground="#e6eefc"
                                          GridLinesVisibility="Horizontal"
                                          HeadersVisibility="Column"
                                          RowBackground="#0f1b2d"
                                          AlternatingRowBackground="#132238"
                                          HorizontalGridLinesBrush="#1f3250"
                                          VerticalGridLinesBrush="#1f3250"
                                          BorderBrush="#1f3250"
                                          RowHeaderWidth="0"
                                          Margin="0">
                                    <DataGrid.Resources>
                                        <Style TargetType="DataGridColumnHeader">
                                            <Setter Property="Background" Value="#0b1627"/>
                                            <Setter Property="Foreground" Value="#8EA4C4"/>
                                            <Setter Property="BorderBrush" Value="#1f3250"/>
                                            <Setter Property="BorderThickness" Value="0,0,0,1"/>
                                            <Setter Property="FontWeight" Value="SemiBold"/>
                                            <Setter Property="FontSize" Value="11"/>
                                            <Setter Property="Padding" Value="12,10"/>
                                        </Style>
                                        <Style TargetType="DataGridCell">
                                            <Setter Property="BorderBrush" Value="#1f3250"/>
                                            <Setter Property="BorderThickness" Value="0,0,0,1"/>
                                            <Setter Property="Padding" Value="10,8"/>
                                        </Style>
                                    </DataGrid.Resources>
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="TIPO" Binding="{Binding Type}" Width="90"/>
                                        <DataGridTextColumn Header="STATUS" Binding="{Binding Status}" Width="120"/>
                                        <DataGridTextColumn Header="ARQUIVO" Binding="{Binding FileName}" Width="240"/>
                                        <DataGridTextColumn Header="REGRA" Binding="{Binding RuleName}" Width="190"/>
                                        <DataGridTextColumn Header="MOVIMENTAÇÃO" Binding="{Binding Movement}" Width="*"/>
                                        <DataGridTextColumn Header="OBSERVAÇÃO" Binding="{Binding Note}" Width="280"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                            </Grid>
                        </Border>
                    </StackPanel>
                </StackPanel>
            </ScrollViewer>
        </Grid>
    </Grid>
</Window>
"@

$reader = New-Object System.Xml.XmlNodeReader ([xml]$xaml)
$window = [Windows.Markup.XamlReader]::Load($reader)

$ui = @{
    Window             = $window
    MetaGeneratedText  = $window.FindName('MetaGeneratedText')
    MetaRunsText       = $window.FindName('MetaRunsText')
    MetaRootText       = $window.FindName('MetaRootText')
    RunCounterText     = $window.FindName('RunCounterText')
    RunSearchBox       = $window.FindName('RunSearchBox')
    ModeFilterPanel    = $window.FindName('ModeFilterPanel')
    RunListBox         = $window.FindName('RunListBox')
    EmptyStateCard     = $window.FindName('EmptyStateCard')
    ContentPanel       = $window.FindName('ContentPanel')
    HeroModeBadge      = $window.FindName('HeroModeBadge')
    HeroModeText       = $window.FindName('HeroModeText')
    HeroTitleText      = $window.FindName('HeroTitleText')
    HeroSeverityBadge  = $window.FindName('HeroSeverityBadge')
    HeroSeverityText   = $window.FindName('HeroSeverityText')
    HeroTargetText     = $window.FindName('HeroTargetText')
    HeroStartText      = $window.FindName('HeroStartText')
    HeroEndText        = $window.FindName('HeroEndText')
    HeroTotalText      = $window.FindName('HeroTotalText')
    HeroDominantText   = $window.FindName('HeroDominantText')
    HeroThroughputText = $window.FindName('HeroThroughputText')
    HealthScoreText    = $window.FindName('HealthScoreText')
    HealthLabelText    = $window.FindName('HealthLabelText')
    HealthDetailText   = $window.FindName('HealthDetailText')
    HealthProgressBar  = $window.FindName('HealthProgressBar')
    FatalBanner        = $window.FindName('FatalBanner')
    FatalBannerText    = $window.FindName('FatalBannerText')
    KpiPrimaryLabelText= $window.FindName('KpiPrimaryLabelText')
    KpiPrimaryValueText= $window.FindName('KpiPrimaryValueText')
    KpiPrimarySubText  = $window.FindName('KpiPrimarySubText')
    KpiCoverageValueText = $window.FindName('KpiCoverageValueText')
    KpiRiskValueText   = $window.FindName('KpiRiskValueText')
    KpiErrorsValueText = $window.FindName('KpiErrorsValueText')
    KpiWarningsValueText = $window.FindName('KpiWarningsValueText')
    KpiDurationValueText = $window.FindName('KpiDurationValueText')
    KpiDurationSubText = $window.FindName('KpiDurationSubText')
    QualityPanel       = $window.FindName('QualityPanel')
    StatusPanel        = $window.FindName('StatusPanel')
    InsightsPanel      = $window.FindName('InsightsPanel')
    SummaryGrid        = $window.FindName('SummaryGrid')
    TableSearchBox     = $window.FindName('TableSearchBox')
    RowFilterPanel     = $window.FindName('RowFilterPanel')
    TableCaptionText   = $window.FindName('TableCaptionText')
    LegendPanel        = $window.FindName('LegendPanel')
    RowsDataGrid       = $window.FindName('RowsDataGrid')
}

$state = [ordered]@{
    Runs = $runs
    Items = $items
    CurrentRunId = $null
    RunModeFilter = 'all'
    RowFilter = 'all'
}

$ui.MetaGeneratedText.Text = 'Atualizado em ' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
$ui.MetaRunsText.Text = 'Runs ' + (Format-Int -Value $runs.Count)
$ui.MetaRootText.Text = 'Root ' + $RunRoot
$ui.TableSearchBox.Text = ''
$ui.RunSearchBox.Text = ''

function Set-PanelChildren {
    param(
        [System.Windows.Controls.Panel]$Panel,
        [object[]]$Children
    )
    $Panel.Children.Clear()
    foreach ($child in $Children) {
        $null = $Panel.Children.Add($child)
    }
}

function Set-ModeFilterButtons {
    $defs = @(
        @{ Id='all'; Text='Todos' },
        @{ Id='Execute'; Text='Execute' },
        @{ Id='Preview'; Text='Preview' },
        @{ Id='RollbackPlan'; Text='Rollback Plan' },
        @{ Id='RollbackExecute'; Text='Rollback Execute' }
    )

    $ui.ModeFilterPanel.Children.Clear()
    foreach ($def in $defs) {
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = $def.Text
        $btn.Tag = $def.Id
        $btn.Margin = New-Object System.Windows.Thickness(0,0,8,8)
        $btn.Padding = New-Object System.Windows.Thickness(12,8,12,8)
        $btn.BorderThickness = New-Object System.Windows.Thickness(1)
        $btn.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#e6eefc')
        $btn.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($(if ($state.RunModeFilter -eq $def.Id) { '#10223C' } else { '#07111d' }))
        $btn.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString($(if ($state.RunModeFilter -eq $def.Id) { '#3B82F6' } else { '#1f3250' }))
        $btn.Cursor = 'Hand'
        $btn.Add_Click({
            $state.RunModeFilter = [string]$this.Tag
            Set-ModeFilterButtons
            Render-RunSidebar
        })
        $null = $ui.ModeFilterPanel.Children.Add($btn)
    }
}

function Set-RowFilterButtons {
    $defs = @(
        @{ Id='all'; Text='Todos' },
        @{ Id='success'; Text='Sucesso' },
        @{ Id='warning'; Text='Avisos' },
        @{ Id='error'; Text='Erros' },
        @{ Id='unmapped'; Text='Sem regra' }
    )

    $ui.RowFilterPanel.Children.Clear()
    foreach ($def in $defs) {
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = $def.Text
        $btn.Tag = $def.Id
        $btn.Margin = New-Object System.Windows.Thickness(8,0,0,0)
        $btn.Padding = New-Object System.Windows.Thickness(12,8,12,8)
        $btn.BorderThickness = New-Object System.Windows.Thickness(1)
        $btn.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#e6eefc')
        $btn.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($(if ($state.RowFilter -eq $def.Id) { '#10223C' } else { '#07111d' }))
        $btn.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString($(if ($state.RowFilter -eq $def.Id) { '#3B82F6' } else { '#1f3250' }))
        $btn.Cursor = 'Hand'
        $btn.Add_Click({
            $state.RowFilter = [string]$this.Tag
            Set-RowFilterButtons
            Render-CurrentRun
        })
        $null = $ui.RowFilterPanel.Children.Add($btn)
    }
}

function Set-Legend {
    $ui.LegendPanel.Children.Clear()
    foreach ($text in @('Sucesso = verde','Atenção = amarelo','Erro = vermelho','Rollback = violeta')) {
        $badge = New-Badge -Text $text -Background '#07111d' -BorderBrush '#1f3250' -Foreground '#8EA4C4' -PaddingH 9 -PaddingV 6 -CornerRadius 999 -FontSize 11
        $badge.Margin = New-Object System.Windows.Thickness(8,0,0,0)
        $null = $ui.LegendPanel.Children.Add($badge)
    }
}

function Get-VisibleRuns {
    $q = (Get-SafeStr $ui.RunSearchBox.Text).Trim().ToLowerInvariant()
    return @(
        $state.Runs | Where-Object {
            ($state.RunModeFilter -eq 'all' -or $_.Mode -eq $state.RunModeFilter) -and
            (
                [string]::IsNullOrWhiteSpace($q) -or
                $_.RunId.ToLowerInvariant().Contains($q) -or
                $_.Mode.ToLowerInvariant().Contains($q) -or
                (Get-SafeStr $_.TargetRoot).ToLowerInvariant().Contains($q)
            )
        }
    )
}

function New-RunCard {
    param($Run)

    $rows = Get-RunRows -RunId $Run.RunId -ItemsMap $state.Items
    $metrics = Get-RunMetrics -Run $Run -Rows $rows

    $item = New-Object System.Windows.Controls.ListBoxItem
    $item.Tag = $Run.RunId
    $item.Padding = New-Object System.Windows.Thickness(0)
    $item.Margin = New-Object System.Windows.Thickness(0,0,0,12)
    $item.BorderThickness = New-Object System.Windows.Thickness(0)
    $item.Background = [System.Windows.Media.Brushes]::Transparent
    $item.HorizontalContentAlignment = 'Stretch'

    $container = New-Object System.Windows.Controls.Border
    $container.Padding = New-Object System.Windows.Thickness(14)
    $container.CornerRadius = New-Object System.Windows.CornerRadius(16)
    $container.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString($(if ($state.CurrentRunId -eq $Run.RunId) { '#60A5FA' } else { '#1f3250' }))
    $container.BorderThickness = New-Object System.Windows.Thickness(1)
    $container.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($(if ($state.CurrentRunId -eq $Run.RunId) { '#122644' } else { '#0f1b2d' }))

    $outer = New-Object System.Windows.Controls.StackPanel

    $top = New-Object System.Windows.Controls.Grid
    $top.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='*' })) | Out-Null
    $top.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='Auto' })) | Out-Null

    $left = New-Object System.Windows.Controls.StackPanel

    $badge = New-Badge -Text $Run.Mode -Background (Get-ModeBadgeBrush -Mode $Run.Mode) -BorderBrush (Get-ModeBadgeBorder -Mode $Run.Mode) -Foreground '#E6EEF8' -CornerRadius 999
    $badge.Margin = New-Object System.Windows.Thickness(0,0,0,8)
    $left.Children.Add($badge) | Out-Null

    $id = New-Object System.Windows.Controls.TextBlock
    $id.Text = $Run.RunId
    $id.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#6280A9')
    $id.FontFamily = 'Consolas'
    $id.FontSize = 11
    $left.Children.Add($id) | Out-Null

    $target = New-Object System.Windows.Controls.TextBlock
    $target.Text = if ([string]::IsNullOrWhiteSpace($Run.TargetRoot)) { '-' } else { $Run.TargetRoot }
    $target.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
    $target.FontSize = 12
    $target.Margin = New-Object System.Windows.Thickness(0,8,0,0)
    $target.TextTrimming = 'CharacterEllipsis'
    $left.Children.Add($target) | Out-Null

    $date = New-Object System.Windows.Controls.TextBlock
    $date.Text = Format-DateValue -Value $Run.StartedAt
    $date.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
    $date.FontSize = 12
    $date.Margin = New-Object System.Windows.Thickness(0,4,0,0)
    $left.Children.Add($date) | Out-Null

    [System.Windows.Controls.Grid]::SetColumn($left, 0)
    $top.Children.Add($left) | Out-Null

    $sevColors = Get-ToneColors -Tone $metrics.HealthTone
    $sev = New-Badge -Text $metrics.HealthLabel -Background $sevColors.Bg -BorderBrush $sevColors.Border -Foreground $sevColors.Foreground -CornerRadius 999
    [System.Windows.Controls.Grid]::SetColumn($sev, 1)
    $top.Children.Add($sev) | Out-Null
    $outer.Children.Add($top) | Out-Null

    $kpis = New-Object System.Windows.Controls.Primitives.UniformGrid
    $kpis.Columns = 3
    $kpis.Margin = New-Object System.Windows.Thickness(0,12,0,0)

    foreach ($tuple in @(
        @{ V = (Format-Int -Value $metrics.Primary); L = $metrics.PrimaryLabel },
        @{ V = (Format-Int -Value $Run.Warnings); L = 'Avisos' },
        @{ V = (Format-Int -Value $Run.Errors); L = 'Erros' }
    )) {
        $b = New-Object System.Windows.Controls.Border
        $b.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#07111d')
        $b.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1f3250')
        $b.BorderThickness = New-Object System.Windows.Thickness(1)
        $b.CornerRadius = New-Object System.Windows.CornerRadius(12)
        $b.Padding = New-Object System.Windows.Thickness(10)
        $b.Margin = New-Object System.Windows.Thickness(0,0,8,0)

        $s = New-Object System.Windows.Controls.StackPanel
        $v = New-Object System.Windows.Controls.TextBlock
        $v.Text = $tuple.V
        $v.FontSize = 15
        $v.FontWeight = 'Bold'
        $s.Children.Add($v) | Out-Null
        $l = New-Object System.Windows.Controls.TextBlock
        $l.Text = $tuple.L
        $l.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
        $l.FontSize = 10
        $l.Margin = New-Object System.Windows.Thickness(0,4,0,0)
        $s.Children.Add($l) | Out-Null
        $b.Child = $s
        $kpis.Children.Add($b) | Out-Null
    }

    $outer.Children.Add($kpis) | Out-Null
    $container.Child = $outer
    $item.Content = $container
    return $item
}

function Render-RunSidebar {
    $visibleRuns = @(Get-VisibleRuns)
    $ui.RunCounterText.Text = (Format-Int -Value $visibleRuns.Count)
    $ui.MetaRunsText.Text = 'Runs ' + (Format-Int -Value $state.Runs.Count)

    $ui.RunListBox.Items.Clear()
    foreach ($run in $visibleRuns) {
        $null = $ui.RunListBox.Items.Add((New-RunCard -Run $run))
    }

    if (-not $state.CurrentRunId -and $visibleRuns.Count -gt 0) {
        $state.CurrentRunId = $visibleRuns[0].RunId
    }
    elseif ($visibleRuns.Count -gt 0 -and -not ($visibleRuns | Where-Object { $_.RunId -eq $state.CurrentRunId })) {
        $state.CurrentRunId = $visibleRuns[0].RunId
    }
    elseif ($visibleRuns.Count -eq 0) {
        $state.CurrentRunId = $null
    }

    if ($state.CurrentRunId) {
        foreach ($item in $ui.RunListBox.Items) {
            if ($item.Tag -eq $state.CurrentRunId) {
                $ui.RunListBox.SelectedItem = $item
                break
            }
        }
    }

    Render-CurrentRun
}

function Get-FilteredRows {
    param([object[]]$Rows)

    $q = (Get-SafeStr $ui.TableSearchBox.Text).Trim().ToLowerInvariant()

    $filtered = @(
        $Rows | Where-Object {
            $row = $_
            $tone = Get-StatusTone -Status $row.Status
            $rowFilterOk = switch ($state.RowFilter) {
                'all'     { $true }
                'success' { $tone -eq 'Success' }
                'warning' { $tone -eq 'Warning' }
                'error'   { $tone -eq 'Error' }
                'unmapped' { ((Get-SafeStr $row.RuleName).ToUpperInvariant() -eq 'UNMAPPED') -or ((Get-SafeStr $row.Status).ToUpperInvariant() -eq 'UNMAPPED') }
                default   { $true }
            }

            $searchBlob = (
                (Get-SafeStr $row.Type) + ' ' +
                (Get-SafeStr $row.Status) + ' ' +
                (Get-SafeStr $row.FileName) + ' ' +
                (Get-SafeStr $row.RuleName) + ' ' +
                (Get-SafeStr $row.Action) + ' ' +
                (Get-SafeStr $row.SourcePath) + ' ' +
                (Get-SafeStr $row.Destination) + ' ' +
                (Get-SafeStr $row.Note)
            ).ToLowerInvariant()

            $textOk = [string]::IsNullOrWhiteSpace($q) -or $searchBlob.Contains($q)
            $rowFilterOk -and $textOk
        }
    )

    return $filtered
}

function Set-MetricsBar {
    param(
        [System.Windows.Controls.Panel]$Parent,
        [string]$Label,
        [int]$Percent,
        [string]$Tone = 'Success',
        [string]$Suffix = '%'
    )

    $colors = Get-ToneColors -Tone $Tone

    $row = New-Object System.Windows.Controls.Grid
    $row.Margin = New-Object System.Windows.Thickness(0,0,0,12)
    $row.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='180' })) | Out-Null
    $row.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='*' })) | Out-Null
    $row.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='Auto' })) | Out-Null

    $name = New-Object System.Windows.Controls.TextBlock
    $name.Text = $Label
    $name.FontSize = 13
    $name.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($name, 0)
    $row.Children.Add($name) | Out-Null

    $shell = New-Object System.Windows.Controls.Border
    $shell.Height = 14
    $shell.CornerRadius = New-Object System.Windows.CornerRadius(999)
    $shell.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#132238')
    $shell.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1f3250')
    $shell.BorderThickness = New-Object System.Windows.Thickness(1)
    $shell.Margin = New-Object System.Windows.Thickness(12,0,12,0)
    [System.Windows.Controls.Grid]::SetColumn($shell, 1)

    $progressGrid = New-Object System.Windows.Controls.Grid
    $fill = New-Object System.Windows.Controls.Border
    $fill.Width = [Math]::Max(0, [Math]::Min(100, $Percent)) * 3
    $fill.HorizontalAlignment = 'Left'
    $fill.CornerRadius = New-Object System.Windows.CornerRadius(999)
    $fill.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($colors.Border)
    $progressGrid.Children.Add($fill) | Out-Null
    $shell.Child = $progressGrid
    $row.Children.Add($shell) | Out-Null

    $pct = New-Object System.Windows.Controls.TextBlock
    $pct.Text = ("{0}{1}" -f $Percent, $Suffix)
    $pct.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
    $pct.FontWeight = 'Bold'
    $pct.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($pct, 2)
    $row.Children.Add($pct) | Out-Null

    $null = $Parent.Children.Add($row)
}

function Render-CurrentRun {
    if (-not $state.CurrentRunId) {
        $ui.EmptyStateCard.Visibility = 'Visible'
        $ui.ContentPanel.Visibility = 'Collapsed'
        $ui.RowsDataGrid.ItemsSource = $null
        $ui.TableCaptionText.Text = '0 itens'
        return
    }

    $run = $state.Runs | Where-Object { $_.RunId -eq $state.CurrentRunId } | Select-Object -First 1
    if ($null -eq $run) {
        $ui.EmptyStateCard.Visibility = 'Visible'
        $ui.ContentPanel.Visibility = 'Collapsed'
        return
    }

    $allRows = @(Get-RunRows -RunId $run.RunId -ItemsMap $state.Items)
    $metrics = Get-RunMetrics -Run $run -Rows $allRows
    $filteredRows = @(Get-FilteredRows -Rows $allRows)

    $ui.EmptyStateCard.Visibility = 'Collapsed'
    $ui.ContentPanel.Visibility = 'Visible'

    $ui.HeroModeText.Text = $run.Mode
    $ui.HeroTitleText.Text = $run.RunId
    $ui.HeroTargetText.Text = if ([string]::IsNullOrWhiteSpace($run.TargetRoot)) { '-' } else { $run.TargetRoot }
    $ui.HeroStartText.Text = 'Início · ' + (Format-DateValue -Value $run.StartedAt)
    $ui.HeroEndText.Text = 'Fim · ' + (Format-DateValue -Value $run.EndedAt)
    $ui.HeroTotalText.Text = Format-Int -Value $metrics.TotalRows
    $ui.HeroDominantText.Text = if ([string]::IsNullOrWhiteSpace($metrics.DominantStatus)) { 'Sem dominância' } else { ('{0} · {1}' -f $metrics.DominantStatus, (Format-Int -Value $metrics.DominantCount)) }
    $ui.HeroThroughputText.Text = if ($metrics.Speed -gt 0) { ('{0:N1} itens/s' -f $metrics.Speed) } else { '-' }

    $modeBg = Get-ModeBadgeBrush -Mode $run.Mode
    $modeBorder = Get-ModeBadgeBorder -Mode $run.Mode
    $ui.HeroModeBadge.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($modeBg)
    $ui.HeroModeBadge.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString($modeBorder)

    $healthColors = Get-ToneColors -Tone $metrics.HealthTone
    $ui.HeroSeverityBadge.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($healthColors.Bg)
    $ui.HeroSeverityBadge.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString($healthColors.Border)
    $ui.HeroSeverityText.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString($healthColors.Foreground)
    $ui.HeroSeverityText.Text = $metrics.HealthLabel

    $ui.HealthScoreText.Text = [string]$metrics.Score
    $ui.HealthLabelText.Text = $metrics.HealthLabel
    $ui.HealthDetailText.Text = $metrics.HealthDetail
    $ui.HealthProgressBar.Width = [Math]::Round(([Math]::Max(0,[Math]::Min(100,$metrics.Score)) * 2.2))
    $ui.HealthProgressBar.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString($healthColors.Border)

    if (-not [string]::IsNullOrWhiteSpace($run.FatalError)) {
        $ui.FatalBanner.Visibility = 'Visible'
        $ui.FatalBannerText.Text = "Falha fatal registrada.`n$($run.FatalError)"
    }
    else {
        $ui.FatalBanner.Visibility = 'Collapsed'
        $ui.FatalBannerText.Text = ''
    }

    $ui.KpiPrimaryLabelText.Text = $metrics.PrimaryLabel
    $ui.KpiPrimaryValueText.Text = Format-Int -Value $metrics.Primary
    $ui.KpiPrimarySubText.Text = if ($run.Mode -eq 'Preview') { 'Itens planejados para revisão antes do execute' } else { 'Volume principal da execução selecionada' }
    $ui.KpiCoverageValueText.Text = ("{0}%" -f $metrics.Coverage)
    $ui.KpiRiskValueText.Text = ("{0}%" -f $metrics.Risk)
    $ui.KpiErrorsValueText.Text = Format-Int -Value $run.Errors
    $ui.KpiWarningsValueText.Text = Format-Int -Value $run.Warnings
    $ui.KpiDurationValueText.Text = $metrics.DurationLabel
    $ui.KpiDurationSubText.Text = if ($metrics.Speed -gt 0) { ('Velocidade média: {0:N1} itens/s' -f $metrics.Speed) } else { 'Velocidade de processamento indisponível' }

    $ui.QualityPanel.Children.Clear()
    Set-MetricsBar -Parent $ui.QualityPanel -Label 'Cobertura' -Percent $metrics.Coverage -Tone 'Success'
    $successCount = @($allRows | Where-Object { (Get-StatusTone -Status $_.Status) -eq 'Success' }).Count
    $warningCount = @($allRows | Where-Object { (Get-StatusTone -Status $_.Status) -eq 'Warning' }).Count
    $errorCount = @($allRows | Where-Object { (Get-StatusTone -Status $_.Status) -eq 'Error' }).Count
    Set-MetricsBar -Parent $ui.QualityPanel -Label 'Sucesso operacional' -Percent (Convert-ToPercent -Numerator $successCount -Denominator ([Math]::Max($metrics.TotalRows,1))) -Tone 'Success'
    Set-MetricsBar -Parent $ui.QualityPanel -Label 'Avisos' -Percent (Convert-ToPercent -Numerator $warningCount -Denominator ([Math]::Max($metrics.TotalRows,1))) -Tone 'Warning'
    Set-MetricsBar -Parent $ui.QualityPanel -Label 'Erros' -Percent (Convert-ToPercent -Numerator $errorCount -Denominator ([Math]::Max($metrics.TotalRows,1))) -Tone 'Error'
    Set-MetricsBar -Parent $ui.QualityPanel -Label 'Risco' -Percent $metrics.Risk -Tone $(if ($metrics.Risk -ge 25) { 'Error' } elseif ($metrics.Risk -gt 0) { 'Warning' } else { 'Success' })

    $ui.StatusPanel.Children.Clear()
    if ($metrics.StatusGroups.Count -eq 0) {
        $emptyText = New-Object System.Windows.Controls.TextBlock
        $emptyText.Text = 'Sem linhas para esta run.'
        $emptyText.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
        $ui.StatusPanel.Children.Add($emptyText) | Out-Null
    }
    else {
        foreach ($group in $metrics.StatusGroups) {
            $colors = Get-ToneColors -Tone $group.Tone
            $card = New-Object System.Windows.Controls.Border
            $card.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#07111d')
            $card.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1f3250')
            $card.BorderThickness = New-Object System.Windows.Thickness(1)
            $card.CornerRadius = New-Object System.Windows.CornerRadius(14)
            $card.Padding = New-Object System.Windows.Thickness(14,12,14,12)
            $card.Margin = New-Object System.Windows.Thickness(0,0,0,10)

            $grid = New-Object System.Windows.Controls.Grid
            $grid.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='*' })) | Out-Null
            $grid.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='Auto' })) | Out-Null

            $left = New-Object System.Windows.Controls.StackPanel
            $title = New-Object System.Windows.Controls.TextBlock
            $title.Text = $group.Status
            $title.FontWeight = 'Bold'
            $left.Children.Add($title) | Out-Null
            $sub = New-Object System.Windows.Controls.TextBlock
            $sub.Text = ("{0}% das linhas da run" -f $group.Pct)
            $sub.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
            $sub.FontSize = 12
            $sub.Margin = New-Object System.Windows.Thickness(0,6,0,0)
            $left.Children.Add($sub) | Out-Null
            [System.Windows.Controls.Grid]::SetColumn($left, 0)
            $grid.Children.Add($left) | Out-Null

            $right = New-Badge -Text (Format-Int -Value $group.Count) -Background $colors.Bg -BorderBrush $colors.Border -Foreground $colors.Foreground -PaddingH 12 -PaddingV 8 -CornerRadius 999 -FontSize 18
            [System.Windows.Controls.Grid]::SetColumn($right, 1)
            $grid.Children.Add($right) | Out-Null

            $card.Child = $grid
            $ui.StatusPanel.Children.Add($card) | Out-Null
        }
    }

    $ui.InsightsPanel.Children.Clear()
    $insights = @()
    $insights += if ($metrics.Coverage -ge 95) { 'Cobertura quase total: as regras mapearam praticamente todo o lote.' } else { ('Cobertura parcial: {0}% do lote foi mapeado por regras.' -f $metrics.Coverage) }
    if ($run.CollisionsTreated -gt 0) { $insights += ('Colisões tratadas: {0}. Verifique nomes renumerados no journal.' -f $run.CollisionsTreated) }
    if ($run.EmptyDirsRemoved -gt 0) { $insights += ('Higiene pós-execução: {0} pasta(s) vazia(s) removida(s).' -f $run.EmptyDirsRemoved) }
    if ($run.Warnings -gt 0) { $insights += ('Há {0} aviso(s) operacionais que merecem revisão manual.' -f $run.Warnings) }
    if ($run.Errors -gt 0) { $insights += ('A execução registrou {0} erro(s) crítico(s).' -f $run.Errors) }
    if ($insights.Count -eq 0) { $insights += 'Sem sinais de atrito operacional relevantes nesta execução.' }

    foreach ($insight in $insights | Select-Object -First 4) {
        $card = New-Object System.Windows.Controls.Border
        $card.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#07111d')
        $card.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1f3250')
        $card.BorderThickness = New-Object System.Windows.Thickness(1)
        $card.CornerRadius = New-Object System.Windows.CornerRadius(16)
        $card.Padding = New-Object System.Windows.Thickness(14)
        $card.Margin = New-Object System.Windows.Thickness(0,0,0,12)
        $stack = New-Object System.Windows.Controls.StackPanel
        $eyebrow = New-Object System.Windows.Controls.TextBlock
        $eyebrow.Text = 'INSIGHT'
        $eyebrow.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#8EA4C4')
        $eyebrow.FontSize = 11
        $stack.Children.Add($eyebrow) | Out-Null
        $value = New-Object System.Windows.Controls.TextBlock
        $value.Text = $insight
        $value.TextWrapping = 'Wrap'
        $value.Margin = New-Object System.Windows.Thickness(0,10,0,0)
        $value.FontSize = 14
        $stack.Children.Add($value) | Out-Null
        $card.Child = $stack
        $ui.InsightsPanel.Children.Add($card) | Out-Null
    }

    $ui.SummaryGrid.Children.Clear()
    foreach ($entry in @(
        @{ K='Run ID'; V=$run.RunId },
        @{ K='Modo'; V=$run.Mode },
        @{ K='TargetRoot'; V=(if ([string]::IsNullOrWhiteSpace($run.TargetRoot)) { '-' } else { $run.TargetRoot }) },
        @{ K='Início'; V=(Format-DateValue -Value $run.StartedAt) },
        @{ K='Fim'; V=(Format-DateValue -Value $run.EndedAt) },
        @{ K='Duração'; V=(Format-Duration -DurationMs $run.DurationMs) },
        @{ K='Encontrados'; V=(Format-Int -Value $run.Found) },
        @{ K='Mapeados'; V=(Format-Int -Value $run.Mapped) },
        @{ K='Sem regra'; V=(Format-Int -Value $run.Unmapped) },
        @{ K='Movidos'; V=(Format-Int -Value $run.Moved) },
        @{ K='Rollback'; V=(Format-Int -Value $run.RolledBack) },
        @{ K='RunDir'; V=$run.DiscoveryName }
    )) {
        $card = New-Object System.Windows.Controls.Border
        $card.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#07111d')
        $card.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1f3250')
        $card.BorderThickness = New-Object System.Windows.Thickness(1)
        $card.CornerRadius = New-Object System.Windows.CornerRadius(14)
        $card.Padding = New-Object System.Windows.Thickness(14)
        $card.Margin = New-Object System.Windows.Thickness(0,0,12,12)
        $card.Child = (New-StackText -Title $entry.K -Value $entry.V)
        $ui.SummaryGrid.Children.Add($card) | Out-Null
    }

    $tableRows = foreach ($row in $filteredRows) {
        [pscustomobject]@{
            Type       = $row.Type
            Status     = $row.Status
            FileName   = if ([string]::IsNullOrWhiteSpace($row.Extension)) { $row.FileName } else { ('{0}  {1}' -f $row.FileName, $row.Extension) }
            RuleName   = if ([string]::IsNullOrWhiteSpace($row.Action)) { $row.RuleName } else { ('{0} · {1}' -f $row.RuleName, $row.Action) }
            Movement   = ('Origem: {0}   |   Destino: {1}' -f (Get-SafeStr $row.SourcePath), (Get-SafeStr $row.Destination))
            Note       = Get-SafeStr $row.Note
        }
    }

    $ui.RowsDataGrid.ItemsSource = $tableRows
    $ui.TableCaptionText.Text = ('{0} itens' -f (Format-Int -Value $filteredRows.Count))
}

$ui.RunSearchBox.Text = ''
$ui.TableSearchBox.Text = ''
$ui.RunSearchBox.ToolTip = 'Buscar por run, modo ou pasta...'
$ui.TableSearchBox.ToolTip = 'Buscar arquivo, regra, caminho, status ou observação...'

Set-ModeFilterButtons
Set-RowFilterButtons
Set-Legend

$ui.RunSearchBox.Add_TextChanged({ Render-RunSidebar })
$ui.TableSearchBox.Add_TextChanged({ Render-CurrentRun })

$ui.RunListBox.Add_SelectionChanged({
    if ($null -ne $ui.RunListBox.SelectedItem) {
        $selected = $ui.RunListBox.SelectedItem
        if ($null -ne $selected.Tag) {
            $state.CurrentRunId = [string]$selected.Tag
            Render-RunSidebar
        }
    }
})

Render-RunSidebar

$totalItems = 0
foreach ($key in $items.Keys) {
    $totalItems += @($items[$key]).Count
}

Write-Host ''
Write-Host ("  [OK] Dashboard WPF carregado com sucesso.") -ForegroundColor Green
Write-Host ("       Runs: {0}  |  Itens: {1}" -f $runs.Count, $totalItems) -ForegroundColor Cyan
Write-Host ("       Entrada: {0}" -f $RunRoot) -ForegroundColor DarkGray
Write-Host $sep -ForegroundColor DarkCyan
Write-Host ''

$null = $window.ShowDialog()
