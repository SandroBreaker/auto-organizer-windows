[CmdletBinding()]
param(
    [ValidateSet('Preview', 'Execute', 'RollbackPlan', 'RollbackExecute')]
    [string]$Mode = 'Preview',

    [string]$RulesPath = '',

    [string]$RunRoot = '',

    [string]$PlanPath,

    [string]$JournalPath,

    [string]$TargetRoot,

    [switch]$EmitJson,

    [switch]$AllowDangerousTarget,

    [string]$ConfirmationToken
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# $PSScriptRoot is empty inside param() when called via powershell.exe -File
$script:AppRoot = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    $PSScriptRoot
}
elseif (-not [string]::IsNullOrWhiteSpace($MyInvocation.MyCommand.Path)) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
}
else {
    (Get-Location).Path
}


function Show-PreviewDashboard {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvPath
    )

    if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
        throw 'Show-PreviewDashboard requer STA. Execute o engine via powershell.exe para abrir a interface WPF.'
    }

    try {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop | Out-Null
    }
    catch {
        throw "Falha ao carregar assemblies WPF. Detalhe: $($_.Exception.Message)"
    }

    $resolvedCsvPath = Resolve-AppPath -PathValue $CsvPath -BasePath $script:AppRoot
    if (-not (Test-Path -LiteralPath $resolvedCsvPath -PathType Leaf)) {
        throw "Preview CSV não encontrado para o dashboard: $resolvedCsvPath"
    }

    $rows = @(Import-Csv -LiteralPath $resolvedCsvPath -Encoding UTF8)

    $viewRows = @(
        foreach ($row in $rows) {
            $itemType = if ($row.PSObject.Properties['ItemType']) { [string]$row.ItemType } else { 'FILE' }
            if ([string]::IsNullOrWhiteSpace($itemType)) { $itemType = 'FILE' }

            $rawStatus = if ($row.PSObject.Properties['Status']) { [string]$row.Status } else { '' }
            $statusUpper = $rawStatus.Trim().ToUpperInvariant()

            $ruleName = if ($row.PSObject.Properties['RuleName']) { [string]$row.RuleName } else { '' }
            if ([string]::IsNullOrWhiteSpace($ruleName)) { $ruleName = 'Sem regra' }

            $action = if ($row.PSObject.Properties['Action']) { [string]$row.Action } else { '' }
            $moveStrategy = if ($row.PSObject.Properties['MoveStrategy']) { [string]$row.MoveStrategy } else { '' }
            $strategyValue = if (-not [string]::IsNullOrWhiteSpace($moveStrategy)) { $moveStrategy } elseif (-not [string]::IsNullOrWhiteSpace($action)) { $action } else { '-' }
            $strategyLabel = if (-not [string]::IsNullOrWhiteSpace($moveStrategy)) { 'Estratégia:' } else { 'Ação:' }

            $sourcePath = if ($row.PSObject.Properties['SourcePath']) { [string]$row.SourcePath } else { '' }
            $destinationPath = ''
            if ($row.PSObject.Properties['ActualDestinationPath'] -and -not [string]::IsNullOrWhiteSpace([string]$row.ActualDestinationPath)) {
                $destinationPath = [string]$row.ActualDestinationPath
            }
            elseif ($row.PSObject.Properties['PlannedDestinationPath']) {
                $destinationPath = [string]$row.PlannedDestinationPath
            }

            $fileName = if ($row.PSObject.Properties['FileName']) { [string]$row.FileName } else { '' }
            if ([string]::IsNullOrWhiteSpace($fileName) -and -not [string]::IsNullOrWhiteSpace($sourcePath)) {
                $fileName = [System.IO.Path]::GetFileName($sourcePath)
            }

            $extension = if ($row.PSObject.Properties['Extension']) { [string]$row.Extension } else { '' }
            if ([string]::IsNullOrWhiteSpace($extension) -and -not [string]::IsNullOrWhiteSpace($fileName)) {
                $extension = [System.IO.Path]::GetExtension($fileName)
            }

            $displayStatus = switch ($statusUpper) {
                'PLANNED' { 'Planejado' }
                'MOVED' { 'Movido' }
                'ROLLED_BACK' { 'Desfeito' }
                'SKIPPED' { 'Ignorado' }
                'ERROR' { 'Erro' }
                'UNMAPPED' { 'Sem regra' }
                'COLLISION' { 'Colisão' }
                'WARNING' { 'Aviso' }
                'PLANNED_WARNING' { 'Aviso' }
                default {
                    if ([string]::IsNullOrWhiteSpace($rawStatus)) { 'Indefinido' } else { $rawStatus }
                }
            }

            $category = 'success'
            if ($ruleName -eq 'UNMAPPED' -or $statusUpper -eq 'UNMAPPED') {
                $category = 'unmapped'
            }
            elseif ($statusUpper -in @('ERROR', 'FAILED')) {
                $category = 'error'
            }
            elseif ($statusUpper -in @('SKIPPED', 'WARNING', 'PLANNED_WARNING', 'COLLISION')) {
                $category = 'warning'
            }

            $statusBackground = '#0B3B2E'
            $statusBorder = '#0E9F6E'
            $statusForeground = '#86EFAC'

            switch ($category) {
                'warning' {
                    $statusBackground = '#3A2A05'
                    $statusBorder = '#D97706'
                    $statusForeground = '#FCD34D'
                }
                'error' {
                    $statusBackground = '#3F0B13'
                    $statusBorder = '#EF4444'
                    $statusForeground = '#FCA5A5'
                }
                'unmapped' {
                    $statusBackground = '#1E1B4B'
                    $statusBorder = '#6366F1'
                    $statusForeground = '#C7D2FE'
                }
            }

            $searchBlob = @(
                $itemType
                $rawStatus
                $displayStatus
                $fileName
                $extension
                $ruleName
                $strategyValue
                $sourcePath
                $destinationPath
                ([string]$row.Note)
            ) -join ' | '

            [pscustomobject]@{
                DisplayItemType        = $itemType.ToUpperInvariant()
                DisplayStatus          = $displayStatus
                DisplayFileName        = $fileName
                DisplayExtension       = $extension
                DisplayRuleName        = $ruleName
                DisplayStrategy        = $strategyValue
                StrategyLabel          = $strategyLabel
                DisplaySourcePath      = $sourcePath
                DisplayDestinationPath = $destinationPath
                DisplayNote            = [string]$row.Note
                Category               = $category
                StatusBackground       = $statusBackground
                StatusBorder           = $statusBorder
                StatusForeground       = $statusForeground
                TypeBadgeBackground    = '#162C52'
                TypeBadgeBorder        = '#2563EB'
                TypeBadgeForeground    = '#BFDBFE'
                SearchBlob             = $searchBlob.ToLowerInvariant()
                RawStatusUpper         = $statusUpper
            }
        }
    )

    $plannedCount = @($viewRows | Where-Object { $_.RawStatusUpper -eq 'PLANNED' }).Count
    $unmappedCount = @($viewRows | Where-Object { $_.Category -eq 'unmapped' }).Count

    [xml]$xaml = @"
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    Title="Auto Organizer — Preview Dashboard"
    Height="900"
    Width="1500"
    MinHeight="760"
    MinWidth="1220"
    WindowStartupLocation="CenterScreen"
    ResizeMode="CanResize"
    Background="#030712"
    Foreground="#E5E7EB"
    FontFamily="Segoe UI">
    <Window.Resources>
        <SolidColorBrush x:Key="PanelBrush" Color="#06152C" />
        <SolidColorBrush x:Key="PanelBorderBrush" Color="#17325B" />
        <SolidColorBrush x:Key="CardBrush" Color="#091A33" />
        <SolidColorBrush x:Key="CardBorderBrush" Color="#17325B" />
        <SolidColorBrush x:Key="MutedBrush" Color="#9FB3D9" />

        <Style TargetType="Border">
            <Setter Property="SnapsToDevicePixels" Value="True" />
        </Style>

        <Style x:Key="PillButtonStyle" TargetType="Button">
            <Setter Property="Height" Value="34" />
            <Setter Property="Padding" Value="14,0" />
            <Setter Property="Margin" Value="0,0,8,0" />
            <Setter Property="Foreground" Value="#D8E5FF" />
            <Setter Property="Background" Value="#09172D" />
            <Setter Property="BorderBrush" Value="#17325B" />
            <Setter Property="BorderThickness" Value="1" />
            <Setter Property="Cursor" Value="Hand" />
            <Setter Property="FontSize" Value="12" />
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="6">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"
                                              RecognizesAccessKey="True"
                                              Margin="0,-1,0,0" />
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="PrimaryButtonStyle" TargetType="Button" BasedOn="{StaticResource PillButtonStyle}">
            <Setter Property="Height" Value="42" />
            <Setter Property="Padding" Value="22,0" />
            <Setter Property="Background" Value="#3B82F6" />
            <Setter Property="BorderBrush" Value="#3B82F6" />
            <Setter Property="Foreground" Value="White" />
            <Setter Property="FontWeight" Value="SemiBold" />
        </Style>

        <Style x:Key="SecondaryButtonStyle" TargetType="Button" BasedOn="{StaticResource PillButtonStyle}">
            <Setter Property="Height" Value="42" />
            <Setter Property="Padding" Value="22,0" />
            <Setter Property="Background" Value="#1B2A44" />
            <Setter Property="BorderBrush" Value="#27456F" />
            <Setter Property="Foreground" Value="#F3F4F6" />
        </Style>

        <Style TargetType="TextBox">
            <Setter Property="Foreground" Value="#E5E7EB" />
            <Setter Property="Background" Value="#06152C" />
            <Setter Property="BorderBrush" Value="#17325B" />
            <Setter Property="BorderThickness" Value="1" />
            <Setter Property="Padding" Value="14,10" />
            <Setter Property="FontSize" Value="13" />
            <Setter Property="CaretBrush" Value="#93C5FD" />
        </Style>

        <Style TargetType="DataGrid">
            <Setter Property="Background" Value="#06152C" />
            <Setter Property="Foreground" Value="#E5E7EB" />
            <Setter Property="BorderBrush" Value="#17325B" />
            <Setter Property="BorderThickness" Value="0" />
            <Setter Property="RowBackground" Value="#071427" />
            <Setter Property="AlternatingRowBackground" Value="#091A33" />
            <Setter Property="HorizontalGridLinesBrush" Value="#102544" />
            <Setter Property="VerticalGridLinesBrush" Value="#102544" />
            <Setter Property="GridLinesVisibility" Value="Horizontal" />
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="#06152C" />
            <Setter Property="Foreground" Value="#AFC4E9" />
            <Setter Property="BorderBrush" Value="#17325B" />
            <Setter Property="BorderThickness" Value="0,0,0,1" />
            <Setter Property="Padding" Value="14,12" />
            <Setter Property="FontWeight" Value="SemiBold" />
            <Setter Property="FontSize" Value="11" />
            <Setter Property="HorizontalContentAlignment" Value="Left" />
        </Style>

        <Style TargetType="DataGridCell">
            <Setter Property="Background" Value="Transparent" />
            <Setter Property="Foreground" Value="#E5E7EB" />
            <Setter Property="BorderBrush" Value="#102544" />
            <Setter Property="BorderThickness" Value="0,0,0,1" />
            <Setter Property="Padding" Value="10,12" />
        </Style>

        <Style TargetType="DataGridRow">
            <Setter Property="Foreground" Value="#E5E7EB" />
            <Setter Property="Background" Value="#071427" />
            <Setter Property="MinHeight" Value="74" />
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="#0D1E37" />
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="#0F2747" />
                    <Setter Property="Foreground" Value="White" />
                </Trigger>
            </Style.Triggers>
        </Style>
    </Window.Resources>

    <Grid Margin="18">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="*" />
            <RowDefinition Height="Auto" />
        </Grid.RowDefinitions>

        <Border Grid.Row="0"
                Padding="18,16"
                CornerRadius="8"
                Background="#051225"
                BorderBrush="#17325B"
                BorderThickness="1"
                Margin="0,0,0,14">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*" />
                    <ColumnDefinition Width="Auto" />
                </Grid.ColumnDefinitions>

                <StackPanel Grid.Column="0">
                    <TextBlock Text="Auto Organizer — Preview Dashboard"
                               FontSize="28"
                               FontWeight="SemiBold"
                               Foreground="#F8FAFC" />
                    <TextBlock x:Name="SubtitleText"
                               Margin="0,8,0,0"
                               Foreground="#9FB3D9"
                               FontSize="13"
                               TextWrapping="Wrap" />
                    <TextBlock x:Name="CsvPathText"
                               Margin="0,12,0,0"
                               Foreground="#D8E5FF"
                               FontSize="12"
                               TextWrapping="Wrap" />
                </StackPanel>

                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Top">
                    <Border Margin="0,0,10,0"
                            Padding="14,10"
                            CornerRadius="6"
                            Background="#09172D"
                            BorderBrush="#17325B"
                            BorderThickness="1">
                        <StackPanel>
                            <TextBlock Text="Itens" FontSize="11" Foreground="#9FB3D9" HorizontalAlignment="Center" />
                            <TextBlock x:Name="TotalCountText" Margin="0,4,0,0" FontSize="24" FontWeight="Bold" HorizontalAlignment="Center" />
                        </StackPanel>
                    </Border>

                    <Border Margin="0,0,10,0"
                            Padding="14,10"
                            CornerRadius="6"
                            Background="#09172D"
                            BorderBrush="#1D4ED8"
                            BorderThickness="1">
                        <StackPanel>
                            <TextBlock Text="Planejados" FontSize="11" Foreground="#93C5FD" HorizontalAlignment="Center" />
                            <TextBlock x:Name="PlannedCountText" Margin="0,4,0,0" FontSize="24" FontWeight="Bold" HorizontalAlignment="Center" Foreground="#60A5FA" />
                        </StackPanel>
                    </Border>

                    <Border Padding="14,10"
                            CornerRadius="6"
                            Background="#09172D"
                            BorderBrush="#27456F"
                            BorderThickness="1">
                        <StackPanel>
                            <TextBlock Text="Sem regra" FontSize="11" Foreground="#9FB3D9" HorizontalAlignment="Center" />
                            <TextBlock x:Name="UnmappedCountText" Margin="0,4,0,0" FontSize="24" FontWeight="Bold" HorizontalAlignment="Center" />
                        </StackPanel>
                    </Border>
                </StackPanel>
            </Grid>
        </Border>

        <Border Grid.Row="1"
                Padding="14"
                CornerRadius="8"
                Background="#051225"
                BorderBrush="#17325B"
                BorderThickness="1"
                Margin="0,0,0,12">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*" />
                    <ColumnDefinition Width="Auto" />
                </Grid.ColumnDefinitions>

                <TextBox x:Name="SearchBox"
                         Grid.Column="0"
                         Height="36"
                         ToolTip="Buscar arquivo, regra, caminho, status ou observação..." />

                <WrapPanel Grid.Column="1" Margin="14,0,0,0">
                    <Button x:Name="FilterAllButton" Content="Todos" Style="{StaticResource PillButtonStyle}" />
                    <Button x:Name="FilterSuccessButton" Content="Sucesso" Style="{StaticResource PillButtonStyle}" />
                    <Button x:Name="FilterWarningButton" Content="Avisos" Style="{StaticResource PillButtonStyle}" />
                    <Button x:Name="FilterErrorButton" Content="Erros" Style="{StaticResource PillButtonStyle}" />
                    <Button x:Name="FilterUnmappedButton" Content="Sem regra" Style="{StaticResource PillButtonStyle}" Margin="0,0,0,0" />
                </WrapPanel>
            </Grid>
        </Border>

        <Grid Grid.Row="2" Margin="0,0,0,10">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*" />
                <ColumnDefinition Width="Auto" />
            </Grid.ColumnDefinitions>

            <TextBlock x:Name="VisibleCountText"
                       Grid.Column="0"
                       VerticalAlignment="Center"
                       Foreground="#AFC4E9"
                       FontSize="13" />

            <WrapPanel Grid.Column="1">
                <Border Margin="0,0,8,0" Padding="10,6" Background="#09172D" BorderBrush="#17325B" BorderThickness="1" CornerRadius="4">
                    <TextBlock Text="Sucesso = verde" Foreground="#C7D2FE" FontSize="11" />
                </Border>
                <Border Margin="0,0,8,0" Padding="10,6" Background="#09172D" BorderBrush="#17325B" BorderThickness="1" CornerRadius="4">
                    <TextBlock Text="Atenção = amarelo" Foreground="#C7D2FE" FontSize="11" />
                </Border>
                <Border Margin="0,0,8,0" Padding="10,6" Background="#09172D" BorderBrush="#17325B" BorderThickness="1" CornerRadius="4">
                    <TextBlock Text="Erro = vermelho" Foreground="#C7D2FE" FontSize="11" />
                </Border>
                <Border Padding="10,6" Background="#09172D" BorderBrush="#17325B" BorderThickness="1" CornerRadius="4">
                    <TextBlock Text="Sem regra = violeta" Foreground="#C7D2FE" FontSize="11" />
                </Border>
            </WrapPanel>
        </Grid>

        <Border Grid.Row="3"
                Background="#051225"
                BorderBrush="#17325B"
                BorderThickness="1"
                CornerRadius="6"
                Padding="0">
            <DataGrid x:Name="PreviewGrid"
                      AutoGenerateColumns="False"
                      IsReadOnly="True"
                      CanUserAddRows="False"
                      CanUserDeleteRows="False"
                      CanUserReorderColumns="False"
                      CanUserResizeRows="False"
                      CanUserSortColumns="True"
                      HeadersVisibility="Column"
                      RowHeaderWidth="0"
                      SelectionMode="Single"
                      SelectionUnit="FullRow"
                      HorizontalScrollBarVisibility="Auto"
                      VerticalScrollBarVisibility="Auto"
                      AlternationCount="2">
                <DataGrid.Columns>
                    <DataGridTemplateColumn Header="TIPO" Width="90">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <Border Background="{Binding TypeBadgeBackground}"
                                        BorderBrush="{Binding TypeBadgeBorder}"
                                        BorderThickness="1"
                                        CornerRadius="4"
                                        Padding="10,6"
                                        HorizontalAlignment="Left">
                                    <TextBlock Text="{Binding DisplayItemType}"
                                               Foreground="{Binding TypeBadgeForeground}"
                                               FontWeight="SemiBold"
                                               FontSize="11" />
                                </Border>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>

                    <DataGridTemplateColumn Header="STATUS" Width="110">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <Border Background="{Binding StatusBackground}"
                                        BorderBrush="{Binding StatusBorder}"
                                        BorderThickness="1"
                                        CornerRadius="4"
                                        Padding="10,6"
                                        HorizontalAlignment="Left">
                                    <StackPanel Orientation="Horizontal">
                                        <Ellipse Width="8" Height="8" Fill="{Binding StatusForeground}" Margin="0,0,8,0" VerticalAlignment="Center" />
                                        <TextBlock Text="{Binding DisplayStatus}"
                                                   Foreground="{Binding StatusForeground}"
                                                   FontWeight="SemiBold"
                                                   FontSize="11" />
                                    </StackPanel>
                                </Border>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>

                    <DataGridTemplateColumn Header="ARQUIVO" Width="250">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <StackPanel>
                                    <TextBlock Text="{Binding DisplayFileName}"
                                               Foreground="#F8FAFC"
                                               FontWeight="SemiBold"
                                               TextWrapping="Wrap"
                                               MaxWidth="220" />
                                    <TextBlock Text="{Binding DisplayExtension}"
                                               Foreground="#8FA7D3"
                                               FontSize="11"
                                               Margin="0,6,0,0" />
                                </StackPanel>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>

                    <DataGridTemplateColumn Header="REGRA" Width="170">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <StackPanel>
                                    <TextBlock Text="{Binding DisplayRuleName}"
                                               Foreground="#F8FAFC"
                                               FontWeight="SemiBold"
                                               TextWrapping="Wrap"
                                               MaxWidth="150" />
                                    <TextBlock Text="{Binding StrategyLabel}"
                                               Foreground="#8FA7D3"
                                               FontSize="11"
                                               Margin="0,6,0,0" />
                                    <TextBlock Text="{Binding DisplayStrategy}"
                                               Foreground="#D8E5FF"
                                               TextWrapping="Wrap"
                                               MaxWidth="150" />
                                </StackPanel>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>

                    <DataGridTemplateColumn Header="MOVIMENTAÇÃO" Width="500">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <StackPanel>
                                    <StackPanel Orientation="Horizontal" Margin="0,0,0,8">
                                        <Border Background="#09172D"
                                                BorderBrush="#17325B"
                                                BorderThickness="1"
                                                CornerRadius="4"
                                                Padding="8,4"
                                                Margin="0,0,10,0"
                                                VerticalAlignment="Top">
                                            <TextBlock Text="ORIGEM" Foreground="#D8E5FF" FontSize="11" />
                                        </Border>
                                        <TextBlock Text="{Binding DisplaySourcePath}"
                                                   Foreground="#D8E5FF"
                                                   TextWrapping="Wrap"
                                                   TextTrimming="CharacterEllipsis"
                                                   MaxWidth="400"
                                                   ToolTip="{Binding DisplaySourcePath}" />
                                    </StackPanel>

                                    <StackPanel Orientation="Horizontal">
                                        <Border Background="#09172D"
                                                BorderBrush="#17325B"
                                                BorderThickness="1"
                                                CornerRadius="4"
                                                Padding="8,4"
                                                Margin="0,0,10,0"
                                                VerticalAlignment="Top">
                                            <TextBlock Text="DESTINO" Foreground="#D8E5FF" FontSize="11" />
                                        </Border>
                                        <TextBlock Text="{Binding DisplayDestinationPath}"
                                                   Foreground="#D8E5FF"
                                                   TextWrapping="Wrap"
                                                   TextTrimming="CharacterEllipsis"
                                                   MaxWidth="400"
                                                   ToolTip="{Binding DisplayDestinationPath}" />
                                    </StackPanel>
                                </StackPanel>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>

                    <DataGridTemplateColumn Header="OBSERVAÇÃO" Width="260">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <TextBlock Text="{Binding DisplayNote}"
                                           Foreground="#D8E5FF"
                                           TextWrapping="Wrap"
                                           MaxWidth="240" />
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>
                </DataGrid.Columns>
            </DataGrid>
        </Border>

        <DockPanel Grid.Row="4" Margin="0,16,0,0" LastChildFill="False">
            <TextBlock x:Name="HintText"
                       DockPanel.Dock="Left"
                       VerticalAlignment="Center"
                       Foreground="#9FB3D9"
                       FontSize="12"
                       TextWrapping="Wrap" />

            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                <Button x:Name="CancelButton"
                        Content="Cancelar"
                        Width="150"
                        Margin="0,0,12,0"
                        Style="{StaticResource SecondaryButtonStyle}" />
                <Button x:Name="ExecuteButton"
                        Content="Executar Agora"
                        Width="190"
                        Style="{StaticResource PrimaryButtonStyle}" />
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@

    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [Windows.Markup.XamlReader]::Load($reader)

    $subtitleText = $window.FindName('SubtitleText')
    $csvPathText = $window.FindName('CsvPathText')
    $totalCountText = $window.FindName('TotalCountText')
    $plannedCountText = $window.FindName('PlannedCountText')
    $unmappedCountText = $window.FindName('UnmappedCountText')
    $searchBox = $window.FindName('SearchBox')
    $visibleCountText = $window.FindName('VisibleCountText')
    $hintText = $window.FindName('HintText')
    $previewGrid = $window.FindName('PreviewGrid')
    $executeButton = $window.FindName('ExecuteButton')
    $cancelButton = $window.FindName('CancelButton')
    $filterAllButton = $window.FindName('FilterAllButton')
    $filterSuccessButton = $window.FindName('FilterSuccessButton')
    $filterWarningButton = $window.FindName('FilterWarningButton')
    $filterErrorButton = $window.FindName('FilterErrorButton')
    $filterUnmappedButton = $window.FindName('FilterUnmappedButton')

    $subtitleText.Text = 'Interface inspirada no dashboard BI: busca única, filtros rápidos, badges visuais e grade mais legível para revisão antes da execução.'
    $csvPathText.Text = "Fonte de verdade: $resolvedCsvPath"
    $totalCountText.Text = [string]$viewRows.Count
    $plannedCountText.Text = [string]$plannedCount
    $unmappedCountText.Text = [string]$unmappedCount
    $hintText.Text = ('Planejados: {0}  |  Sem regra: {1}  |  Cancelar ou fechar aborta o Execute sem chamar Move-Item.' -f $plannedCount, $unmappedCount)


    $filterState = [ordered]@{
        Current = 'all'
    }

    $brushConverter = New-Object System.Windows.Media.BrushConverter
    $setBrush = {
        param([string]$Color)
        return $brushConverter.ConvertFromString($Color)
    }

    $setFilterButtonState = {
        param(
            [Parameter(Mandatory = $true)]
            [System.Windows.Controls.Button]$Button,
            [Parameter(Mandatory = $true)]
            [bool]$IsActive
        )

        if ($IsActive) {
            $Button.Background = & $setBrush '#1B2A44'
            $Button.BorderBrush = & $setBrush '#3566B7'
            $Button.Foreground = [System.Windows.Media.Brushes]::White
            $Button.BorderThickness = New-Object System.Windows.Thickness(1)
            $Button.FontWeight = [System.Windows.FontWeights]::SemiBold
        }
        else {
            $Button.Background = & $setBrush '#09172D'
            $Button.BorderBrush = & $setBrush '#17325B'
            $Button.Foreground = & $setBrush '#D8E5FF'
            $Button.BorderThickness = New-Object System.Windows.Thickness(1)
            $Button.FontWeight = [System.Windows.FontWeights]::Normal
        }
    }

    $applyFilterVisuals = {
        & $setFilterButtonState -Button $filterAllButton      -IsActive ($filterState.Current -eq 'all')
        & $setFilterButtonState -Button $filterSuccessButton  -IsActive ($filterState.Current -eq 'success')
        & $setFilterButtonState -Button $filterWarningButton  -IsActive ($filterState.Current -eq 'warning')
        & $setFilterButtonState -Button $filterErrorButton    -IsActive ($filterState.Current -eq 'error')
        & $setFilterButtonState -Button $filterUnmappedButton -IsActive ($filterState.Current -eq 'unmapped')
    }.GetNewClosure()

    $applyFilter = {
        $term = [string]$searchBox.Text
        $needle = if ([string]::IsNullOrWhiteSpace($term)) { '' } else { $term.Trim().ToLowerInvariant() }

        $filteredRows = @(
            $viewRows | Where-Object {
                $matchesFilter = $filterState.Current -eq 'all' -or $_.Category -eq $filterState.Current
                $matchesSearch = [string]::IsNullOrWhiteSpace($needle) -or $_.SearchBlob.Contains($needle)
                $matchesFilter -and $matchesSearch
            }
        )

        $previewGrid.ItemsSource = $null
        $previewGrid.ItemsSource = $filteredRows
        $visibleCountText.Text = ('{0} itens após filtros' -f $filteredRows.Count)

        & $applyFilterVisuals
    }.GetNewClosure()

    $searchBox.Add_TextChanged({
            & $applyFilter
        })

    $filterAllButton.Add_Click({
            $filterState.Current = 'all'
            & $applyFilter
        })

    $filterSuccessButton.Add_Click({
            $filterState.Current = 'success'
            & $applyFilter
        })

    $filterWarningButton.Add_Click({
            $filterState.Current = 'warning'
            & $applyFilter
        })

    $filterErrorButton.Add_Click({
            $filterState.Current = 'error'
            & $applyFilter
        })

    $filterUnmappedButton.Add_Click({
            $filterState.Current = 'unmapped'
            & $applyFilter
        })

    & $applyFilter

    $window.Tag = $false

    $executeButton.Add_Click({
            $window.Tag = $true
            $window.DialogResult = $true
            $window.Close()
        })

    $cancelButton.Add_Click({
            $window.Tag = $false
            $window.DialogResult = $false
            $window.Close()
        })

    $window.Add_Closing({
            if ($null -eq $window.Tag) {
                $window.Tag = $false
            }
        })

    $null = $window.ShowDialog()
    return [bool]$window.Tag
}


if ([string]::IsNullOrWhiteSpace($RulesPath)) { $RulesPath = Join-Path $script:AppRoot 'rules.json' }
if ([string]::IsNullOrWhiteSpace($RunRoot)) { $RunRoot = Join-Path $script:AppRoot '_shared\runs' }
$script:RunContext = $null
$script:LogFile = $null
$script:LogWriter = $null
$script:SelectedSourceRoot = $null
$script:ManagedRoot = $null
$script:SafetyAckToken = 'EU_ASSUMO_O_RISCO'
$script:Summary = [ordered]@{
    Mode                 = $Mode
    RunId                = $null
    RunDir               = $null
    StartedAt            = (Get-Date).ToString('o')
    EndedAt              = $null
    DurationMs           = 0
    RulesPath            = $null
    TargetRoot           = $null
    SelectedSourceRoot   = $null
    ManagedRoot          = $null
    Found                = 0
    Mapped               = 0
    Unmapped             = 0
    PreviewRows          = 0
    JournalRows          = 0
    RollbackRows         = 0
    Moved                = 0
    RolledBack           = 0
    FolderMoves          = 0
    StructureCreated     = 0
    Skipped              = 0
    Errors               = 0
    Warnings             = 0
    CollisionsTreated    = 0
    EmptyDirsRemoved     = 0
    SourcePathsMissing   = 0
    PreviewPath          = $null
    JournalPath          = $null
    RollbackPlanPath     = $null
    RollbackJournalPath  = $null
    LastExecutionJournal = $null
    SafetyOverrideUsed   = $false
    FatalError           = $null
    FatalStack           = $null
    ExecutionAborted     = $false
    AbortReason          = $null
}

$script:ConsoleState = [ordered]@{
    SafetyWarnings            = @{}
    CollisionExamples         = New-Object System.Collections.Generic.List[string]
    EmptyDirExamples          = New-Object System.Collections.Generic.List[string]
    SourcePathMissingExamples = New-Object System.Collections.Generic.List[string]
    MaxExamples               = 3
    MaxCollisionExamples      = 5
}

function Test-ConsoleDetailed {
    return ($VerbosePreference -eq 'Continue')
}

function Get-ShortDisplayPath {
    param(
        [string]$Path,
        [int]$MaxLength = 84
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ''
    }

    $value = [string]$Path
    if ($value.Length -le $MaxLength) {
        return $value
    }

    $prefixLength = [Math]::Max(16, [int][Math]::Floor(($MaxLength - 3) * 0.45))
    $suffixLength = [Math]::Max(24, $MaxLength - 3 - $prefixLength)

    if (($prefixLength + $suffixLength + 3) -ge $value.Length) {
        return $value
    }

    return $value.Substring(0, $prefixLength) + '...' + $value.Substring($value.Length - $suffixLength)
}

function Write-ConsoleStyled {
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS', 'HEADER')][string]$Level = 'INFO'
    )

    $color = switch ($Level) {
        'WARN' { 'Yellow' }
        'ERROR' { 'Red' }
        'SUCCESS' { 'Green' }
        'HEADER' { 'Cyan' }
        default { 'Gray' }
    }

    Write-Host $Text -ForegroundColor $color
}

function Write-SectionHeader {
    param([Parameter(Mandatory = $true)][string]$Title)

    Write-Host ''
    Write-ConsoleStyled -Text ("=== {0} ===" -f $Title.ToUpperInvariant()) -Level 'HEADER'
}

function Write-CompactStatus {
    param(
        [Parameter(Mandatory = $true)][string]$Block,
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO'
    )

    Write-ConsoleStyled -Text ("[{0}] {1}" -f $Block.ToUpperInvariant(), $Message) -Level $Level
}

function Write-CompactWarning {
    param([Parameter(Mandatory = $true)][string]$Message)

    Write-CompactStatus -Block 'ATENCAO' -Message $Message -Level 'WARN'
}

function Write-CompactSummary {
    param(
        [Parameter(Mandatory = $true)][string]$Title,
        [Parameter(Mandatory = $true)]$Items
    )

    Write-SectionHeader -Title $Title
    foreach ($entry in $Items.GetEnumerator()) {
        Write-Host ("- {0}: {1}" -f $entry.Key, $entry.Value) -ForegroundColor Gray
    }
}

function Add-ExampleValue {
    param(
        [Parameter(Mandatory = $true)]$List,
        [Parameter(Mandatory = $true)][string]$Value,
        [int]$Limit = 3
    )

    if ($List.Count -ge $Limit) {
        return
    }

    $display = Get-ShortDisplayPath -Path $Value
    if (-not $List.Contains($display)) {
        $List.Add($display) | Out-Null
    }
}

function Register-SafetyWarning {
    param(
        [Parameter(Mandatory = $true)][string]$Label,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Reason
    )

    $key = "{0}|{1}" -f (Get-CanonicalComparablePath -Path $Path), $Reason
    if (-not $script:ConsoleState.SafetyWarnings.Contains($key)) {
        $labels = New-Object System.Collections.Generic.List[string]
        $labels.Add($Label) | Out-Null
        $script:ConsoleState.SafetyWarnings[$key] = [pscustomobject]@{
            Labels = $labels
            Path   = $Path
            Reason = $Reason
        }
        return
    }

    $entry = $script:ConsoleState.SafetyWarnings[$key]
    if (-not $entry.Labels.Contains($Label)) {
        $entry.Labels.Add($Label) | Out-Null
    }
}

function Flush-SafetyWarnings {
    if ($script:ConsoleState.SafetyWarnings.Count -eq 0) {
        return
    }

    foreach ($entry in $script:ConsoleState.SafetyWarnings.Values) {
        $labels = (($entry.Labels | Sort-Object -Unique) -join ', ')
        Write-CompactWarning -Message ("{0}: {1} ({2})" -f $labels, (Get-ShortDisplayPath -Path ([string]$entry.Path)), [string]$entry.Reason)
    }

    $script:ConsoleState.SafetyWarnings.Clear()
}

function Register-Collision {
    param([Parameter(Mandatory = $true)][string]$Path)

    $script:Summary.CollisionsTreated++
    Add-ExampleValue -List $script:ConsoleState.CollisionExamples -Value $Path -Limit $script:ConsoleState.MaxCollisionExamples
}

function Register-EmptyDirectoryRemoval {
    param([Parameter(Mandatory = $true)][string]$Path)

    $script:Summary.EmptyDirsRemoved++
    Add-ExampleValue -List $script:ConsoleState.EmptyDirExamples -Value $Path -Limit $script:ConsoleState.MaxExamples
}

function Register-SourcePathMissing {
    param([Parameter(Mandatory = $true)][string]$Path)

    $script:Summary.SourcePathsMissing++
    Add-ExampleValue -List $script:ConsoleState.SourcePathMissingExamples -Value $Path -Limit $script:ConsoleState.MaxExamples
}

function Write-PreviewConsoleSummary {
    param(
        [Parameter(Mandatory = $true)][string]$PreviewPath,
        [Parameter(Mandatory = $true)]$Rows
    )

    $plannedMoves = @($Rows | Where-Object {
            ([string]$_.Status) -eq 'PLANNED' -and ([string]$_.Action) -in @('MOVE', 'MOVE_FOLDER')
        }).Count

    if ($script:Summary.SourcePathsMissing -gt 0) {
        $examples = if ($script:ConsoleState.SourcePathMissingExamples.Count -gt 0) {
            ' | exemplos: ' + ($script:ConsoleState.SourcePathMissingExamples -join '; ')
        }
        else {
            ''
        }

        Write-CompactWarning -Message ("SourcePath ausente(s): {0}{1}" -f $script:Summary.SourcePathsMissing, $examples)
    }

    Write-CompactSummary -Title 'RESULTADO' -Items ([ordered]@{
            'Pasta alvo'            = Get-ShortDisplayPath -Path $script:SelectedSourceRoot
            'Itens analisados'      = $script:Summary.Found
            'Planejados para mover' = $plannedMoves
            'Sem regra'             = $script:Summary.Unmapped
            'preview.csv'           = Get-ShortDisplayPath -Path $PreviewPath
        })
}

function Write-ExecuteConsoleSummary {
    param(
        [Parameter(Mandatory = $true)][string]$JournalPath,
        [Parameter(Mandatory = $true)]$JournalRows
    )

    $executedCount = @($JournalRows | Where-Object { ([string]$_.Status) -eq 'MOVED' }).Count

    if ($script:Summary.CollisionsTreated -gt 0) {
        $collisionExamples = if ($script:ConsoleState.CollisionExamples.Count -gt 0) {
            ' | exemplos: ' + (($script:ConsoleState.CollisionExamples | Select-Object -First $script:ConsoleState.MaxCollisionExamples) -join '; ')
        }
        else {
            ''
        }

        Write-CompactWarning -Message ("Colisoes tratadas: {0}{1}" -f $script:Summary.CollisionsTreated, $collisionExamples)
    }

    if ($script:Summary.EmptyDirsRemoved -gt 0) {
        $removedExamples = if ($script:ConsoleState.EmptyDirExamples.Count -gt 0) {
            ' | exemplos: ' + ($script:ConsoleState.EmptyDirExamples -join '; ')
        }
        else {
            ''
        }

        Write-CompactStatus -Block 'LIMPEZA' -Message ("Pastas vazias removidas: {0}{1}" -f $script:Summary.EmptyDirsRemoved, $removedExamples) -Level 'SUCCESS'
    }

    $finalStatus = if ($script:Summary.Errors -gt 0) { 'Concluido com erros' } else { 'Concluido' }

    Write-CompactSummary -Title 'RESULTADO' -Items ([ordered]@{
            'Pasta alvo'              = Get-ShortDisplayPath -Path $script:SelectedSourceRoot
            'Total executado'         = $executedCount
            'Colisoes tratadas'       = $script:Summary.CollisionsTreated
            'Pastas vazias removidas' = $script:Summary.EmptyDirsRemoved
            'journal.csv'             = Get-ShortDisplayPath -Path $JournalPath
            'Status final'            = $finalStatus
        })
}

function Write-RollbackConsoleSummary {
    param(
        [Parameter(Mandatory = $true)][string]$JournalPath,
        [int]$RowsCount
    )

    $finalStatus = if ($script:Summary.Errors -gt 0) { 'Concluido com erros' } else { 'Concluido' }

    Write-CompactSummary -Title 'RESULTADO' -Items ([ordered]@{
            'Pasta alvo'     = Get-ShortDisplayPath -Path $script:SelectedSourceRoot
            'Itens tratados' = $RowsCount
            'journal.csv'    = Get-ShortDisplayPath -Path $JournalPath
            'Status final'   = $finalStatus
        })
}

function Write-ModeConsoleIntro {
    param([Parameter(Mandatory = $true)][string]$CurrentMode)

    Write-SectionHeader -Title 'AUTO ORGANIZER'
    Write-CompactSummary -Title 'ALVO' -Items ([ordered]@{
            'Modo'   = $CurrentMode
            'Origem' = Get-ShortDisplayPath -Path $script:SelectedSourceRoot
            'RunDir' = Get-ShortDisplayPath -Path $script:RunContext.RunDir
        })
}

function Write-VerboseDetail {
    param([Parameter(Mandatory = $true)][string]$Message)

    if (Test-ConsoleDetailed) {
        Write-Verbose $Message
    }
}

function Get-ObjectPropertyValue {
    param(
        [Parameter(Mandatory = $true)]$InputObject,
        [Parameter(Mandatory = $true)][string]$Name,
        $Default = $null
    )

    if ($null -eq $InputObject) {
        return $Default
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $Default
    }

    return $property.Value
}

function Get-ObjectPropertyArray {
    param(
        [Parameter(Mandatory = $true)]$InputObject,
        [Parameter(Mandatory = $true)][string]$Name
    )

    $value = Get-ObjectPropertyValue -InputObject $InputObject -Name $Name
    if ($null -eq $value) {
        return @()
    }

    return @($value)
}

function ConvertTo-UniqueStringArray {
    param($Values)

    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $buffer = New-Object System.Collections.Generic.List[string]

    foreach ($value in @($Values)) {
        $text = [string]$value
        if ([string]::IsNullOrWhiteSpace($text)) {
            continue
        }

        $normalized = $text.Trim()
        if ($set.Add($normalized)) {
            $buffer.Add($normalized) | Out-Null
        }
    }

    return $buffer.ToArray()
}

function Sanitize-PathInput {
    param(
        [Parameter(Mandatory = $true)][string]$RawValue,
        [string]$Label = 'caminho'
    )

    $original = $RawValue
    $sanitized = $RawValue

    # 1. remover caracteres de controle invisíveis (0x00-0x1F, 0x7F, U+200B, U+FEFF)
    $sanitized = [System.Text.RegularExpressions.Regex]::Replace(
        $sanitized,
        '[\x00-\x1F\x7F\u200B\uFEFF]',
        ''
    )

    # 2. Trim de espaços residuais
    $sanitized = $sanitized.Trim()

    # 3. remover aspas (simples ou duplas) de qualquer extremidade, independente
    #    de serem simetricas — o Explorer pode entregar "D:\ ou D:\" sem o par
    $prev = ''
    while ($prev -ne $sanitized) {
        $prev = $sanitized
        $sanitized = $sanitized.Trim('"', "'")
        $sanitized = $sanitized.Trim()
    }

    # 4. converter "X:" (sem barra) para "X:\" para evitar comportamento de
    #    diretório atual da unidade em GetFullPath
    if ($sanitized -match '^[A-Za-z]:$') {
        $sanitized = $sanitized + '\'
    }

    # 5. falha explícita se ficou vazio após sanitização
    if ([string]::IsNullOrWhiteSpace($sanitized)) {
        throw "[$Label] Caminho ficou vazio apos sanitizacao. Valor original: '$original'"
    }

    Write-Verbose "[Sanitize-PathInput] $Label | bruto='$original' -> sanitizado='$sanitized'"

    return $sanitized
}

function Resolve-AppPath {
    param(
        [Parameter(Mandatory = $true)][string]$PathValue,
        [string]$BasePath = $script:AppRoot
    )

    if ([string]::IsNullOrWhiteSpace($PathValue)) {
        throw 'Caminho vazio.'
    }

    $clean = Sanitize-PathInput -RawValue $PathValue -Label 'Resolve-AppPath'

    if ([System.IO.Path]::IsPathRooted($clean)) {
        return [System.IO.Path]::GetFullPath($clean)
    }

    return [System.IO.Path]::GetFullPath((Join-Path $BasePath $clean))
}

function Ensure-Directory {
    param([Parameter(Mandatory = $true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }

    return $Path
}

function Clear-DirectoryContents {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string[]]$ExcludeNames = @()
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
        return
    }

    $excludeLookup = @{}
    foreach ($name in $ExcludeNames) {
        if (-not [string]::IsNullOrWhiteSpace($name)) {
            $excludeLookup[$name.ToLowerInvariant()] = $true
        }
    }

    Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue | ForEach-Object {
        if ($excludeLookup.ContainsKey($_.Name.ToLowerInvariant())) {
            return
        }

        Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction Stop
    }
}

function Get-AvailableRunLogPath {
    param([Parameter(Mandatory = $true)][string]$RunDir)

    $primaryLogPath = Join-Path $RunDir 'engine.log'

    if (Test-Path -LiteralPath $primaryLogPath -PathType Leaf) {
        try {
            Remove-Item -LiteralPath $primaryLogPath -Force -ErrorAction Stop
        }
        catch {
            return (Join-Path $RunDir (('engine_{0}.log' -f (Get-Date).ToString('yyyyMMdd_HHmmss_fff'))))
        }
    }

    return $primaryLogPath
}

function Get-RunDirectoryName {
    param([Parameter(Mandatory = $true)][string]$CurrentMode)

    switch ($CurrentMode) {
        'Preview' { return 'preview' }
        'Execute' { return 'execute_last' }
        'RollbackPlan' { return 'rollback_plan_last' }
        'RollbackExecute' { return 'rollback_execute_last' }
        default { throw "Modo de run nao suportado para diretorio fixo: $CurrentMode" }
    }
}

function Save-Json {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)]$Data
    )

    $json = $Data | ConvertTo-Json -Depth 10
    Set-Content -LiteralPath $Path -Value $json -Encoding UTF8
}

function Save-Csv {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)]$Rows
    )

    $buffer = @($Rows | ForEach-Object { $_ })
    if ($buffer.Count -eq 0) {
        Set-Content -LiteralPath $Path -Value '' -Encoding UTF8
        return
    }

    $buffer | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
}

function Write-LatestPointer {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$Value
    )

    $pointerPath = Join-Path $RunRoot $Name
    Set-Content -LiteralPath $pointerPath -Value $Value -Encoding UTF8
}

function Read-LatestPointer {
    param([Parameter(Mandatory = $true)][string]$Name)

    $pointerPath = Join-Path $RunRoot $Name
    if (-not (Test-Path -LiteralPath $pointerPath)) {
        return $null
    }

    $value = (Get-Content -LiteralPath $pointerPath -Raw -ErrorAction Stop).Trim()
    if ([string]::IsNullOrWhiteSpace($value)) {
        return $null
    }

    return $value
}

function New-RunContext {
    param([Parameter(Mandatory = $true)][string]$CurrentMode)

    Ensure-Directory -Path $RunRoot | Out-Null

    $runId = (Get-Date).ToString('yyyyMMdd_HHmmss_fff')
    $runDirName = Get-RunDirectoryName -CurrentMode $CurrentMode
    $runDir = Ensure-Directory -Path (Join-Path $RunRoot $runDirName)

    if ($null -ne $script:LogWriter) {
        try {
            $script:LogWriter.Dispose()
        }
        catch {
        }
    }

    $script:LogWriter = $null
    $script:LogFile = $null

    Clear-DirectoryContents -Path $runDir -ExcludeNames @('engine.log')

    $script:LogFile = Get-AvailableRunLogPath -RunDir $runDir
    $script:LogWriter = New-Object System.IO.StreamWriter($script:LogFile, $false, [System.Text.UTF8Encoding]::new($false))
    $script:LogWriter.AutoFlush = $true

    $script:RunContext = [pscustomobject]@{
        RunId  = $runId
        RunDir = $runDir
        Mode   = $CurrentMode
    }

    $script:Summary.RunId = $runId
    $script:Summary.RunDir = $runDir

    return $script:RunContext
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO'
    )

    $timestamp = (Get-Date).ToString('HH:mm:ss')
    $line = "[$timestamp] [$Level] $Message"

    if ($null -ne $script:LogWriter) {
        $script:LogWriter.WriteLine($line)
    }
    elseif ($null -ne $script:LogFile) {
        Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8
    }

    switch ($Level) {
        'WARN' { $script:Summary.Warnings++ }
        'ERROR' { $script:Summary.Errors++ }
    }

    if (Test-ConsoleDetailed) {
        Write-ConsoleStyled -Text $line -Level $Level
        return
    }

    if ($Level -eq 'ERROR') {
        Write-CompactStatus -Block 'ERRO' -Message $Message -Level 'ERROR'
    }
}

function Get-ManagedRoot {
    $candidate = 'D:\'
    if (Test-Path -LiteralPath $candidate -PathType Container) {
        return [System.IO.Path]::GetFullPath($candidate)
    }

    throw "Raiz gerenciada fixa não encontrada: $candidate"
}

function Get-SelectedSourceRoot {
    if (-not [string]::IsNullOrWhiteSpace($TargetRoot)) {
        return (Resolve-AppPath -PathValue $TargetRoot -BasePath (Get-Location).Path)
    }

    foreach ($candidate in @(
            (Join-Path (Get-ManagedResolveBasePath) 'Downloads'),
            (Get-ManagedResolveBasePath),
            $script:AppRoot
        )) {
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate -PathType Container)) {
            return [System.IO.Path]::GetFullPath($candidate)
        }
    }

    return $script:AppRoot
}

function Get-ManagedResolveBasePath {
    if (-not [string]::IsNullOrWhiteSpace($script:ManagedRoot)) {
        return $script:ManagedRoot
    }

    return $script:AppRoot
}

function Get-ActiveSourcePaths {
    param(
        [Parameter(Mandatory = $true)][string[]]$ConfiguredSourcePaths,
        [Parameter(Mandatory = $true)][string]$SelectedScopePath
    )

    $selectedScopeFullPath = [System.IO.Path]::GetFullPath($SelectedScopePath)
    $normalizedConfigured = @(ConvertTo-UniqueStringArray -Values $ConfiguredSourcePaths)

    foreach ($sourcePath in $normalizedConfigured) {
        if (Test-PathsEqual -Left $selectedScopeFullPath -Right $sourcePath) {
            return @($selectedScopeFullPath)
        }
    }

    foreach ($sourcePath in $normalizedConfigured) {
        if (Test-PathStartsWith -Path $selectedScopeFullPath -BasePath $sourcePath) {
            return @($selectedScopeFullPath)
        }
    }

    $active = New-Object System.Collections.Generic.List[string]
    foreach ($sourcePath in $normalizedConfigured) {
        if (Test-PathStartsWith -Path $sourcePath -BasePath $selectedScopeFullPath) {
            $active.Add($sourcePath) | Out-Null
        }
    }

    if ($active.Count -eq 0) {
        $active.Add($selectedScopeFullPath) | Out-Null
    }

    return (ConvertTo-UniqueStringArray -Values $active)
}

function Test-IsWithinSelectedScope {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string]$ScopeRoot
    )

    if ([string]::IsNullOrWhiteSpace($ScopeRoot)) {
        return $true
    }

    return (Test-PathStartsWith -Path $Path -BasePath $ScopeRoot)
}

function Get-CanonicalComparablePath {
    param([Parameter(Mandatory = $true)][string]$Path)

    $resolved = [System.IO.Path]::GetFullPath($Path)
    $root = [System.IO.Path]::GetPathRoot($resolved)
    if ($resolved.Length -gt $root.Length) {
        return $resolved.TrimEnd('\\')
    }

    return $resolved
}

function Test-PathStartsWith {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$BasePath
    )

    $normalizedPath = Get-CanonicalComparablePath -Path $Path
    $normalizedBase = Get-CanonicalComparablePath -Path $BasePath

    if ($normalizedPath.Equals($normalizedBase, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    return $normalizedPath.StartsWith($normalizedBase + [System.IO.Path]::DirectorySeparatorChar, [System.StringComparison]::OrdinalIgnoreCase)
}

function Test-PathsEqual {
    param(
        [Parameter(Mandatory = $true)][string]$Left,
        [Parameter(Mandatory = $true)][string]$Right
    )

    $leftCanonical = Get-CanonicalComparablePath -Path $Left
    $rightCanonical = Get-CanonicalComparablePath -Path $Right

    return $leftCanonical.Equals($rightCanonical, [System.StringComparison]::OrdinalIgnoreCase)
}

function Get-SystemDriveRoot {
    $systemDrive = if ([string]::IsNullOrWhiteSpace($env:SystemDrive)) { 'C:' } else { $env:SystemDrive }
    return [System.IO.Path]::GetFullPath($systemDrive + '\')
}

# ─── safety policy ───────────────────────────────────────────────────────────
# Three levels: FATAL (throw), WARN (log + continue), OK (silent)
#
# FATAL — system internals, dev workspace, cloud sync, app config:
#   C:\Windows, C:\Program Files, C:\ProgramData, C:\android-sdk, C:\LDPlayer,
#   C:\SamFw*, C:\inetpub, C:\OneDriveTemp, C:\$WinREAgent, C:\dev,
#   C:\Users\*\AppData, C:\Users\*\OneDrive, C:\Users\*\.<dot-folder>
#
# WARN — user work folders inside C:\Users that are safe to organise,
#   but still worth flagging since they live on the system drive:
#   Downloads, Desktop, Documents, Music, Pictures, Videos, and
#   any non-dot, non-AppData, non-OneDrive subfolder of the user profile.
#
# OK — everything on D:\ or any non-system drive.

function Get-SafetyLevel {
    param([Parameter(Mandatory = $true)][string]$Path)

    $normalized = Get-CanonicalComparablePath -Path $Path
    $sysDrive = Get-SystemDriveRoot                          # e.g. C:\
    $sysDriveNoSlash = $sysDrive.TrimEnd('\')                       # e.g. C:

    # Helper: is $normalized exactly $base or under it?
    function Under { param($b) Test-PathStartsWith -Path $normalized -BasePath (Get-CanonicalComparablePath -Path $b) }

    # ── level 1: FATAL ───────────────────────────────────────────────────────

    # System drive root itself
    if ($normalized.Equals((Get-CanonicalComparablePath -Path $sysDrive), [System.StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ Level = 'FATAL'; Reason = 'raiz do disco do sistema' }
    }

    # Fixed system directories
    $fatalFixed = @(
        @{ P = "$sysDriveNoSlash\Windows"; L = 'diretorio Windows' },
        @{ P = "$sysDriveNoSlash\Program Files"; L = 'Program Files' },
        @{ P = "$sysDriveNoSlash\Program Files (x86)"; L = 'Program Files (x86)' },
        @{ P = "$sysDriveNoSlash\Arquivos de Programas"; L = 'Arquivos de Programas' },
        @{ P = "$sysDriveNoSlash\ProgramData"; L = 'ProgramData' },
        @{ P = "$sysDriveNoSlash\android-sdk"; L = 'android-sdk (SDK do Android)' },
        @{ P = "$sysDriveNoSlash\LDPlayer"; L = 'LDPlayer (emulador)' },
        @{ P = "$sysDriveNoSlash\SamFw"; L = 'SamFw (firmware Samsung)' },
        @{ P = "$sysDriveNoSlash\SamFwTool"; L = 'SamFwTool (firmware Samsung)' },
        @{ P = "$sysDriveNoSlash\inetpub"; L = 'inetpub (servidor IIS)' },
        @{ P = "$sysDriveNoSlash\OneDriveTemp"; L = 'OneDriveTemp (sincronizacao de nuvem)' },
        @{ P = "$sysDriveNoSlash\`$WinREAgent"; L = 'WinREAgent (recuperacao do Windows)' },
        @{ P = "$sysDriveNoSlash\dev"; L = 'dev (workspace de desenvolvimento)' }
    )

    foreach ($entry in $fatalFixed) {
        if (Under $entry.P) {
            return [pscustomobject]@{ Level = 'FATAL'; Reason = $entry.L }
        }
    }

    # Any path inside C:\Users\*\AppData
    $usersRoot = "$sysDriveNoSlash\Users"
    if ((Under $usersRoot)) {
        # strip "C:\Users\" and get next segment (the username)
        $relative = $normalized.Substring((Get-CanonicalComparablePath -Path $usersRoot).Length).TrimStart('\')
        $segments = $relative -split '\\'

        if ($segments.Count -ge 1) {
            $userName = $segments[0]
            $userRoot = "$usersRoot\$userName"

            # AppData — always fatal regardless of subfolder
            if ((Under "$userRoot\AppData")) {
                return [pscustomobject]@{ Level = 'FATAL'; Reason = "AppData do usuario '$userName' (configuracoes de aplicativos)" }
            }

            $oneDriveRoot = "$userRoot\OneDrive"
            $oneDriveDesktop = "$oneDriveRoot\Desktop"

            if ((Under $oneDriveDesktop)) {
                return [pscustomobject]@{
                    Level  = 'WARN'
                    Reason = "Desktop redirecionado via OneDrive do usuario '$userName' (disco do sistema)"
                }
            }

            if ((Under $oneDriveRoot)) {
                return [pscustomobject]@{
                    Level  = 'FATAL'
                    Reason = "OneDrive do usuario '$userName' (sincronizacao ativa)"
                }
            }

            # Dot-folders (.ssh, .android, .gradle, .vscode, etc.) — fatal
            if ($segments.Count -ge 2 -and $segments[1].StartsWith('.')) {
                return [pscustomobject]@{ Level = 'FATAL'; Reason = "pasta de configuracao oculta '$($segments[1])' do usuario '$userName'" }
            }

            # ── level 2: WARN ────────────────────────────────────────────────
            # User profile subfolders that are safe work areas
            $warnFolders = @('Downloads', 'Desktop', 'Documents', 'Music', 'Pictures', 'Videos',
                'Meus Documentos', 'Imagens', 'Videos', 'Musica')
            if ($segments.Count -ge 2 -and $warnFolders -contains $segments[1]) {
                return [pscustomobject]@{ Level = 'WARN'; Reason = "pasta de usuario '$($segments[1])' em C:\Users\$userName (disco do sistema)" }
            }

            # Any other direct subfolder of the user profile that is not a system junction
            $systemJunctions = @('AppData', 'OneDrive', 'Ambiente de Impressao', 'Ambiente de Rede',
                'Configuraes Locais', 'Cookies', 'Dados de Aplicativos', 'Favoritos',
                'Links', 'Menu Iniciar', 'Meus Documentos', 'Modelos', 'Recent',
                'SendTo', 'Contacts', 'Searches', 'Saved Games', '3D Objects',
                'Configuraçoes Locais', 'Configurações Locais')
            if ($segments.Count -ge 2 -and -not ($systemJunctions -contains $segments[1]) -and -not $segments[1].StartsWith('.')) {
                return [pscustomobject]@{ Level = 'WARN'; Reason = "pasta '$($segments[1])' dentro do perfil do usuario '$userName' (disco do sistema)" }
            }

            # The user root itself or a junction — fatal
            return [pscustomobject]@{ Level = 'FATAL'; Reason = "raiz do perfil ou junction de sistema em C:\Users\$userName" }
        }

        # C:\Users itself
        return [pscustomobject]@{ Level = 'FATAL'; Reason = 'raiz de C:\Users' }
    }

    # Any other location on the system drive not listed above
    if ($normalized.StartsWith($sysDriveNoSlash + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ Level = 'WARN'; Reason = "localizacao nao mapeada no disco do sistema ($sysDriveNoSlash)" }
    }

    # Non-system drive — OK
    return [pscustomobject]@{ Level = 'OK'; Reason = '' }
}

function Assert-SafePath {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Label
    )

    $result = Get-SafetyLevel -Path $Path

    switch ($result.Level) {
        'FATAL' {
            throw ("$Label bloqueado: '$Path' cai em area protegida ($($result.Reason)). " +
                "Esta localizacao nao pode ser usada como origem.")
        }
        'WARN' {
            Register-SafetyWarning -Label $Label -Path $Path -Reason $result.Reason
            Write-Log -Message ("$Label em disco do sistema: '$Path' ($($result.Reason)). " +
                "Prosseguindo — destinos permanecem em D:\") -Level 'WARN'
        }
        # 'OK' — silent, no action needed
    }
}

function Get-ScriptExclusions {
    $items = @(
        (Resolve-AppPath -PathValue $RunRoot -BasePath $script:AppRoot),
        (Resolve-AppPath -PathValue $RulesPath -BasePath $script:AppRoot),
        (Resolve-AppPath -PathValue (Join-Path $script:AppRoot 'engine.ps1') -BasePath $script:AppRoot),
        (Resolve-AppPath -PathValue (Join-Path $script:AppRoot 'ui.ps1') -BasePath $script:AppRoot),
        (Resolve-AppPath -PathValue (Join-Path $script:AppRoot 'README.txt') -BasePath $script:AppRoot)
    )

    return $items | Sort-Object -Unique
}

function Test-IsExcludedPath {
    param(
        [Parameter(Mandatory = $true)][string]$FullPath,
        [Parameter(Mandatory = $true)][string[]]$Exclusions
    )

    foreach ($excluded in $Exclusions) {
        if (Test-PathStartsWith -Path $FullPath -BasePath $excluded) {
            return $true
        }
    }

    return $false
}

function Get-NormalizedExtension {
    param([Parameter(Mandatory = $true)][string]$Extension)

    $value = $Extension.Trim().ToLowerInvariant()
    if (-not $value.StartsWith('.')) {
        $value = '.' + $value
    }

    return $value
}

function Normalize-RelativeFragment {
    param([string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return ''
    }

    $normalized = $Value.Trim().Replace('/', '\').TrimStart('.', '\')
    return $normalized.TrimEnd('\\')
}

function Get-RelativePathValue {
    param(
        [Parameter(Mandatory = $true)][string]$BasePath,
        [Parameter(Mandatory = $true)][string]$TargetPath
    )

    $baseCanonical = (Get-CanonicalComparablePath -Path $BasePath)
    $targetCanonical = (Get-CanonicalComparablePath -Path $TargetPath)

    if ($baseCanonical.Equals($targetCanonical, [System.StringComparison]::OrdinalIgnoreCase)) {
        return ''
    }

    $baseUri = New-Object System.Uri(($baseCanonical.TrimEnd('\\') + '\\'))
    $targetUri = New-Object System.Uri($targetCanonical)
    $relative = [System.Uri]::UnescapeDataString($baseUri.MakeRelativeUri($targetUri).ToString()).Replace('/', '\\')
    return Normalize-RelativeFragment -Value $relative
}

function ConvertTo-BoolLike {
    param($Value)

    if ($null -eq $Value) {
        return $false
    }

    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $false
    }

    return $text.Trim().ToLowerInvariant() -in @('1', 'true', 'yes', 'sim')
}

function Load-Rules {
    if (-not (Test-Path -LiteralPath $RulesPath)) {
        throw "Arquivo de regras não encontrado: $RulesPath"
    }

    $raw = Get-Content -LiteralPath $RulesPath -Raw -Encoding UTF8
    $config = $raw | ConvertFrom-Json

    $sourcePaths = @(Get-ObjectPropertyArray -InputObject $config -Name 'SourcePaths')
    if ($sourcePaths.Count -eq 0) {
        throw 'rules.json inválido: SourcePaths deve conter ao menos um diretório.'
    }

    $rawRules = @(Get-ObjectPropertyArray -InputObject $config -Name 'Rules')
    if ($rawRules.Count -eq 0) {
        throw 'rules.json inválido: Rules deve conter ao menos uma regra.'
    }

    $rawFolderRules = @(Get-ObjectPropertyArray -InputObject $config -Name 'FolderRules')
    $rawStructurePaths = @(Get-ObjectPropertyArray -InputObject $config -Name 'StructurePaths')

    $managedBasePath = Get-ManagedResolveBasePath

    $resolvedSourcePaths = @()
    foreach ($source in $sourcePaths) {
        $resolvedSourcePaths += (Resolve-AppPath -PathValue ([string]$source) -BasePath $managedBasePath)
    }

    $structurePaths = @()
    foreach ($pathValue in $rawStructurePaths) {
        if (-not [string]::IsNullOrWhiteSpace([string]$pathValue)) {
            $structurePaths += (Resolve-AppPath -PathValue ([string]$pathValue) -BasePath $managedBasePath)
        }
    }

    $resolvedRules = @()
    foreach ($rule in $rawRules) {
        if ([string]::IsNullOrWhiteSpace([string](Get-ObjectPropertyValue -InputObject $rule -Name 'Name'))) {
            throw 'rules.json inválido: toda regra precisa de Name.'
        }

        $ruleExtensions = @(Get-ObjectPropertyArray -InputObject $rule -Name 'Extensions')
        if ($ruleExtensions.Count -eq 0) {
            throw "rules.json inválido: a regra '$($rule.Name)' não possui Extensions."
        }

        $destinationValue = [string](Get-ObjectPropertyValue -InputObject $rule -Name 'Destination')
        if ([string]::IsNullOrWhiteSpace($destinationValue)) {
            throw "rules.json inválido: a regra '$($rule.Name)' não possui Destination."
        }

        $extensions = @()
        foreach ($ext in $ruleExtensions) {
            $extensions += (Get-NormalizedExtension -Extension ([string]$ext))
        }

        $parentHints = @()
        foreach ($hint in (Get-ObjectPropertyArray -InputObject $rule -Name 'SourceRelativeParents')) {
            $normalizedHint = Normalize-RelativeFragment -Value ([string]$hint)
            if (-not [string]::IsNullOrWhiteSpace($normalizedHint)) {
                $parentHints += $normalizedHint
            }
        }

        $resolvedRules += [pscustomobject]@{
            Name                  = [string]$rule.Name
            Extensions            = (ConvertTo-UniqueStringArray -Values $extensions)
            Destination           = (Resolve-AppPath -PathValue $destinationValue -BasePath $managedBasePath)
            SourceRelativeParents = (ConvertTo-UniqueStringArray -Values $parentHints)
        }
    }

    $ruleLookup = @{}
    foreach ($resolvedRule in $resolvedRules) {
        foreach ($extension in @($resolvedRule.Extensions)) {
            $key = [string]$extension
            if (-not $ruleLookup.ContainsKey($key)) {
                $ruleLookup[$key] = New-Object System.Collections.Generic.List[object]
            }

            $ruleLookup[$key].Add($resolvedRule) | Out-Null
        }
    }

    $resolvedFolderRules = @()
    foreach ($rule in $rawFolderRules) {
        if ([string]::IsNullOrWhiteSpace([string](Get-ObjectPropertyValue -InputObject $rule -Name 'Name'))) {
            throw 'rules.json inválido: toda FolderRule precisa de Name.'
        }

        $destinationValue = [string](Get-ObjectPropertyValue -InputObject $rule -Name 'Destination')
        if ([string]::IsNullOrWhiteSpace($destinationValue)) {
            throw "rules.json inválido: a FolderRule '$($rule.Name)' não possui Destination."
        }

        $parentHints = @()
        foreach ($hint in (Get-ObjectPropertyArray -InputObject $rule -Name 'SourceRelativeParents')) {
            $normalizedHint = Normalize-RelativeFragment -Value ([string]$hint)
            if (-not [string]::IsNullOrWhiteSpace($normalizedHint)) {
                $parentHints += $normalizedHint
            }
        }

        if ($parentHints.Count -eq 0) {
            throw "rules.json inválido: a FolderRule '$($rule.Name)' não possui SourceRelativeParents."
        }

        $resolvedFolderRules += [pscustomobject]@{
            Name                  = [string]$rule.Name
            Destination           = (Resolve-AppPath -PathValue $destinationValue -BasePath $managedBasePath)
            SourceRelativeParents = (ConvertTo-UniqueStringArray -Values $parentHints)
        }
    }

    $fallbackFilesDestination = $null
    $fallbackFilesValue = [string](Get-ObjectPropertyValue -InputObject $config -Name 'FallbackFilesDestination')
    if (-not [string]::IsNullOrWhiteSpace($fallbackFilesValue)) {
        $fallbackFilesDestination = Resolve-AppPath -PathValue $fallbackFilesValue -BasePath $managedBasePath
    }

    $fallbackFoldersDestination = $null
    $fallbackFoldersValue = [string](Get-ObjectPropertyValue -InputObject $config -Name 'FallbackFoldersDestination')
    if (-not [string]::IsNullOrWhiteSpace($fallbackFoldersValue)) {
        $fallbackFoldersDestination = Resolve-AppPath -PathValue $fallbackFoldersValue -BasePath $managedBasePath
    }

    $configuredSourcePaths = (ConvertTo-UniqueStringArray -Values $resolvedSourcePaths)
    $activeSourcePaths = Get-ActiveSourcePaths -ConfiguredSourcePaths $configuredSourcePaths -SelectedScopePath $script:SelectedSourceRoot

    return [pscustomobject]@{
        Recursive                  = [bool](Get-ObjectPropertyValue -InputObject $config -Name 'Recursive')
        ConfiguredSourcePaths      = $configuredSourcePaths
        SourcePaths                = $activeSourcePaths
        SelectedScopePath          = [string]$script:SelectedSourceRoot
        ManagedRoot                = [string]$script:ManagedRoot
        StructurePaths             = (ConvertTo-UniqueStringArray -Values $structurePaths)
        Rules                      = $resolvedRules
        RuleLookup                 = $ruleLookup
        FolderRules                = $resolvedFolderRules
        FallbackFilesDestination   = $fallbackFilesDestination
        FallbackFoldersDestination = $fallbackFoldersDestination
    }
}

function Ensure-ManagedStructure {
    param([Parameter(Mandatory = $true)]$Config)

    $targets = New-Object System.Collections.Generic.List[string]
    [void]$targets.Add((Get-ManagedResolveBasePath))

    foreach ($pathValue in @($Config.StructurePaths)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$pathValue)) {
            [void]$targets.Add([string]$pathValue)
        }
    }

    foreach ($rule in @($Config.Rules)) {
        [void]$targets.Add([string]$rule.Destination)
    }

    foreach ($rule in @($Config.FolderRules)) {
        [void]$targets.Add([string]$rule.Destination)
    }

    foreach ($pathValue in @($Config.FallbackFilesDestination, $Config.FallbackFoldersDestination)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$pathValue)) {
            [void]$targets.Add([string]$pathValue)
        }
    }

    foreach ($target in (ConvertTo-UniqueStringArray -Values $targets)) {
        if (-not (Test-Path -LiteralPath $target)) {
            Ensure-Directory -Path $target | Out-Null
            $script:Summary.StructureCreated++
            Write-Log -Message ("Estrutura garantida: {0}" -f $target)
        }
    }
}

function Test-IsUnderAnyRoot {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string[]]$Roots
    )

    $normalizedPath = Get-CanonicalComparablePath -Path $Path

    foreach ($root in $Roots) {
        if (Test-PathStartsWith -Path $normalizedPath -BasePath $root) {
            return $true
        }
    }

    return $false
}

function Get-FileRuleMatch {
    param(
        [Parameter(Mandatory = $true)]$File,
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [Parameter(Mandatory = $true)]$Config
    )

    $relativeDirectory = ''
    if (-not [string]::IsNullOrWhiteSpace([string]$File.DirectoryName)) {
        $relativeDirectory = Get-RelativePathValue -BasePath $SourceRoot -TargetPath ([string]$File.DirectoryName)
    }

    $normalizedDirectory = Normalize-RelativeFragment -Value $relativeDirectory
    $extension = $File.Extension.ToLowerInvariant()
    $candidateRules = @()

    if (($Config.PSObject.Properties.Name -contains 'RuleLookup') -and $null -ne $Config.RuleLookup) {
        $htRef = [System.Collections.Hashtable]$Config.RuleLookup
        if ($htRef.ContainsKey($extension)) {
            $candidateRules = [object[]]($htRef[$extension]).ToArray()
        }
        else {
            $candidateRules = @($Config.Rules | Where-Object { $_.Extensions -contains $extension })
        }
    }
    else {
        $candidateRules = @($Config.Rules | Where-Object { $_.Extensions -contains $extension })
    }

    foreach ($rule in $candidateRules) {
        $parentHints = @(Get-ObjectPropertyArray -InputObject $rule -Name 'SourceRelativeParents')
        if ($parentHints.Count -eq 0) {
            return $rule
        }

        if ([string]::IsNullOrWhiteSpace($normalizedDirectory)) {
            continue
        }

        foreach ($parentHint in $parentHints) {
            $hintValue = [string]$parentHint
            if (
                $normalizedDirectory.Equals($hintValue, [System.StringComparison]::OrdinalIgnoreCase) -or
                $normalizedDirectory.StartsWith($hintValue + '\', [System.StringComparison]::OrdinalIgnoreCase)
            ) {
                return $rule
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace([string]$Config.FallbackFilesDestination)) {
        return [pscustomobject]@{
            Name                  = 'ManualReviewFiles'
            Extensions            = @($extension)
            Destination           = [string]$Config.FallbackFilesDestination
            SourceRelativeParents = @()
        }
    }

    return $null
}

function Build-FolderCandidates {
    param([Parameter(Mandatory = $true)]$Config)

    $candidates = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $exclusions = Get-ScriptExclusions

    foreach ($sourceRoot in $Config.SourcePaths) {
        foreach ($rule in @($Config.FolderRules)) {
            foreach ($parentHint in @($rule.SourceRelativeParents)) {
                $parentPath = Resolve-AppPath -PathValue $parentHint -BasePath $sourceRoot
                if (-not (Test-Path -LiteralPath $parentPath -PathType Container)) {
                    continue
                }

                $children = Get-ChildItem -LiteralPath $parentPath -Directory -Force -ErrorAction SilentlyContinue
                foreach ($child in $children) {
                    if (-not (Test-IsWithinSelectedScope -Path $child.FullName -ScopeRoot ([string]$Config.SelectedScopePath))) {
                        continue
                    }

                    if (Test-IsExcludedPath -FullPath $child.FullName -Exclusions $exclusions) {
                        continue
                    }

                    if ($seen.ContainsKey($child.FullName.ToLowerInvariant())) {
                        continue
                    }

                    $seen[$child.FullName.ToLowerInvariant()] = $true
                    [void]$candidates.Add([pscustomobject]@{
                            SourceRoot  = $sourceRoot
                            SourcePath  = $child.FullName
                            FolderName  = $child.Name
                            RuleName    = [string]$rule.Name
                            Destination = [string]$rule.Destination
                        })
                }
            }
        }
    }

    return $candidates
}

function Get-ProjectFoldersDestination {
    param([Parameter(Mandatory = $true)]$Config)

    foreach ($rule in @($Config.FolderRules)) {
        if (
            ([string]$rule.Name).Equals('ProjectFolders', [System.StringComparison]::OrdinalIgnoreCase) -and
            -not [string]::IsNullOrWhiteSpace([string]$rule.Destination)
        ) {
            return [string]$rule.Destination
        }
    }

    return (Resolve-AppPath -PathValue '.\04_Projetos_e_Codigo\Pastas_Projeto' -BasePath (Get-ManagedResolveBasePath))
}

function Test-ProjectFolderSignature {
    param([Parameter(Mandatory = $true)][string]$DirectoryPath)

    if (-not (Test-Path -LiteralPath $DirectoryPath -PathType Container)) {
        return [pscustomobject]@{
            IsProject = $false
            Reason    = ''
        }
    }

    $rootFiles = @{}
    $rootDirectories = @{}

    Get-ChildItem -LiteralPath $DirectoryPath -Force -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.PSIsContainer) {
            $rootDirectories[$_.Name.ToLowerInvariant()] = $true
        }
        else {
            $rootFiles[$_.Name.ToLowerInvariant()] = $true
        }
    }

    function HasProjectFile {
        param([Parameter(Mandatory = $true)][string]$Name)

        return $rootFiles.ContainsKey($Name.ToLowerInvariant())
    }

    function HasProjectFilePattern {
        param([Parameter(Mandatory = $true)][string]$Pattern)

        $normalizedPattern = $Pattern.ToLowerInvariant()
        foreach ($fileName in $rootFiles.Keys) {
            if ($fileName -like $normalizedPattern) {
                return $true
            }
        }

        return $false
    }

    function Get-ProjectFilePatternCount {
        param([Parameter(Mandatory = $true)][string]$Pattern)

        $normalizedPattern = $Pattern.ToLowerInvariant()
        $count = 0
        foreach ($fileName in $rootFiles.Keys) {
            if ($fileName -like $normalizedPattern) {
                $count++
            }
        }

        return $count
    }

    function HasProjectDirectory {
        param([Parameter(Mandatory = $true)][string]$Name)

        return $rootDirectories.ContainsKey($Name.ToLowerInvariant())
    }

    function Get-ChildDirectoryFilePatternCount {
        param(
            [Parameter(Mandatory = $true)][string]$ChildDirectoryName,
            [Parameter(Mandatory = $true)][string]$Pattern
        )

        $childDirectoryPath = Join-Path $DirectoryPath $ChildDirectoryName
        if (-not (Test-Path -LiteralPath $childDirectoryPath -PathType Container)) {
            return 0
        }

        $count = 0
        Get-ChildItem -LiteralPath $childDirectoryPath -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
            if ([string]$_.Name -like $Pattern) {
                $count++
            }
        }

        return $count
    }

    if (HasProjectDirectory '.git') {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Marcador '.git' encontrado na raiz."
        }
    }

    $strongFileMarkers = @(
        @{ Pattern = '*.sln'; Reason = "Marcador '*.sln' encontrado na raiz." },
        @{ Pattern = '*.csproj'; Reason = "Marcador '*.csproj' encontrado na raiz." },
        @{ Pattern = 'go.mod'; Reason = "Marcador 'go.mod' encontrado na raiz." },
        @{ Pattern = 'cargo.toml'; Reason = "Marcador 'Cargo.toml' encontrado na raiz." },
        @{ Pattern = 'composer.json'; Reason = "Marcador 'composer.json' encontrado na raiz." },
        @{ Pattern = 'pom.xml'; Reason = "Marcador 'pom.xml' encontrado na raiz." },
        @{ Pattern = 'build.gradle'; Reason = "Marcador 'build.gradle' encontrado na raiz." },
        @{ Pattern = 'package.json'; Reason = "Marcador 'package.json' encontrado na raiz." },
        @{ Pattern = 'pyproject.toml'; Reason = "Marcador 'pyproject.toml' encontrado na raiz." }
    )

    foreach ($marker in $strongFileMarkers) {
        if (HasProjectFilePattern $marker.Pattern) {
            return [pscustomobject]@{
                IsProject = $true
                Reason    = [string]$marker.Reason
            }
        }
    }

    if ((HasProjectFile 'requirements.txt') -and (HasProjectDirectory 'src')) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'requirements.txt' + 'src' encontrada na raiz."
        }
    }

    if ((HasProjectFile 'package.json') -and (HasProjectDirectory 'src')) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'package.json' + 'src' encontrada na raiz."
        }
    }

    if ((HasProjectFile 'package.json') -and (HasProjectDirectory 'public')) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'package.json' + 'public' encontrada na raiz."
        }
    }

    if ((HasProjectFile 'tsconfig.json') -and (HasProjectDirectory 'src')) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'tsconfig.json' + 'src' encontrada na raiz."
        }
    }

    if ((HasProjectFilePattern 'vite.config.*') -and (HasProjectDirectory 'src')) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'vite.config.*' + 'src' encontrada na raiz."
        }
    }

    if ((HasProjectFilePattern 'next.config.*') -and ((HasProjectDirectory 'app') -or (HasProjectDirectory 'pages'))) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'next.config.*' + 'app/pages' encontrada na raiz."
        }
    }

    $rootDiffCount = Get-ProjectFilePatternCount -Pattern '*.diff'
    $modulePsm1Count = if (HasProjectDirectory 'modules') {
        Get-ChildDirectoryFilePatternCount -ChildDirectoryName 'modules' -Pattern '*.psm1'
    }
    else {
        0
    }

    if ((HasProjectDirectory 'modules') -and (HasProjectFile 'project-bundler.ps1')) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Combinação 'modules' + 'project-bundler.ps1' encontrada na raiz."
        }
    }

    if ((HasProjectDirectory 'modules') -and ($modulePsm1Count -ge 2) -and ($rootDiffCount -ge 1)) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Pacote técnico coeso detectado: 'modules' com múltiplos '*.psm1' e patch '*.diff' na raiz."
        }
    }

    if ((HasProjectFile 'project-bundler.ps1') -and ($rootDiffCount -ge 2)) {
        return [pscustomobject]@{
            IsProject = $true
            Reason    = "Pacote técnico coeso detectado: 'project-bundler.ps1' com múltiplos '*.diff' na raiz."
        }
    }

    return [pscustomobject]@{
        IsProject = $false
        Reason    = ''
    }
}

function Build-ProjectFolderCandidates {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string[]]$ExistingProtectedRoots = @()
    )

    $destination = Get-ProjectFoldersDestination -Config $Config
    $exclusions = Get-ScriptExclusions
    $seen = @{}
    $rawCandidates = New-Object System.Collections.Generic.List[object]
    $projectCandidates = New-Object System.Collections.Generic.List[object]
    $protectedRoots = @(ConvertTo-UniqueStringArray -Values $ExistingProtectedRoots)

    foreach ($sourceRoot in @($Config.SourcePaths)) {
        if (-not (Test-Path -LiteralPath $sourceRoot -PathType Container)) {
            continue
        }

        $rootPathsToCheck = New-Object System.Collections.Generic.List[string]
        if (Test-IsWithinSelectedScope -Path $sourceRoot -ScopeRoot ([string]$Config.SelectedScopePath)) {
            [void]$rootPathsToCheck.Add([string]$sourceRoot)
        }

        if (
            -not [string]::IsNullOrWhiteSpace([string]$Config.SelectedScopePath) -and
            (Test-Path -LiteralPath ([string]$Config.SelectedScopePath) -PathType Container) -and
            (Test-PathStartsWith -Path ([string]$Config.SelectedScopePath) -BasePath $sourceRoot)
        ) {
            [void]$rootPathsToCheck.Add([string]$Config.SelectedScopePath)
        }

        foreach ($rootPath in (ConvertTo-UniqueStringArray -Values $rootPathsToCheck)) {
            $canonicalRootPath = Get-CanonicalComparablePath -Path $rootPath
            if (-not $seen.ContainsKey($canonicalRootPath.ToLowerInvariant())) {
                $seen[$canonicalRootPath.ToLowerInvariant()] = $true
                [void]$rawCandidates.Add([pscustomobject]@{
                        SourceRoot = $sourceRoot
                        SourcePath = $rootPath
                    })
            }
        }

        $enumerationArgs = @{
            LiteralPath = $sourceRoot
            Directory   = $true
            Force       = $true
            ErrorAction = 'SilentlyContinue'
        }

        if ($Config.Recursive) {
            $enumerationArgs['Recurse'] = $true
        }

        Get-ChildItem @enumerationArgs | ForEach-Object {
            $directory = $_

            if (-not (Test-IsWithinSelectedScope -Path $directory.FullName -ScopeRoot ([string]$Config.SelectedScopePath))) {
                continue
            }

            if (Test-IsExcludedPath -FullPath $directory.FullName -Exclusions $exclusions) {
                continue
            }

            $canonicalDirectoryPath = Get-CanonicalComparablePath -Path $directory.FullName
            if ($seen.ContainsKey($canonicalDirectoryPath.ToLowerInvariant())) {
                continue
            }

            $seen[$canonicalDirectoryPath.ToLowerInvariant()] = $true
            [void]$rawCandidates.Add([pscustomobject]@{
                    SourceRoot = $sourceRoot
                    SourcePath = $directory.FullName
                })
        }
    }

    $orderedCandidates = @(
        $rawCandidates |
        Sort-Object `
        @{ Expression = { (Get-CanonicalComparablePath -Path ([string]$_.SourcePath)).Length }; Ascending = $true }, `
        @{ Expression = { Get-CanonicalComparablePath -Path ([string]$_.SourcePath) }; Ascending = $true }
    )

    foreach ($candidate in $orderedCandidates) {
        $candidatePath = [string]$candidate.SourcePath
        $canonicalCandidatePath = Get-CanonicalComparablePath -Path $candidatePath

        if (Test-IsExcludedPath -FullPath $candidatePath -Exclusions $exclusions) {
            continue
        }

        if ($protectedRoots.Count -gt 0 -and (Test-IsUnderAnyRoot -Path $canonicalCandidatePath -Roots $protectedRoots)) {
            continue
        }

        $signature = Test-ProjectFolderSignature -DirectoryPath $candidatePath
        if (-not [bool]$signature.IsProject) {
            continue
        }

        $folderName = Split-Path -Path $candidatePath -Leaf
        if ([string]::IsNullOrWhiteSpace($folderName)) {
            continue
        }

        [void]$projectCandidates.Add([pscustomobject]@{
                SourceRoot      = [string]$candidate.SourceRoot
                SourcePath      = $candidatePath
                FolderName      = $folderName
                RuleName        = 'ProjectFolderDetection'
                Destination     = $destination
                DetectionReason = [string]$signature.Reason
            })

        $protectedRoots += $canonicalCandidatePath
        $protectedRoots = @(ConvertTo-UniqueStringArray -Values $protectedRoots)
    }

    return $projectCandidates
}

function Get-ProtectedFolderRoots {
    param([Parameter(Mandatory = $true)]$FolderCandidates)

    return @(
        @($FolderCandidates) |
        ForEach-Object {
            $candidatePath = [string]$_.SourcePath
            if ([string]::IsNullOrWhiteSpace($candidatePath)) {
                return
            }

            Get-CanonicalComparablePath -Path $candidatePath
        } |
        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
        Sort-Object -Unique
    )
}

function Get-WebCaptureFolderDestination {
    param([Parameter(Mandatory = $true)]$Config)

    # Prefer the destination of the WebAssets file rule, if present
    foreach ($rule in @($Config.Rules)) {
        if (([string]$rule.Name).Equals('WebAssets', [System.StringComparison]::OrdinalIgnoreCase)) {
            return [string]$rule.Destination
        }
    }

    return (Resolve-AppPath -PathValue '.\06_Web_Capturas\Assets' -BasePath (Get-ManagedResolveBasePath))
}

function Test-WebCaptureFolderSignature {
    param([Parameter(Mandatory = $true)][string]$DirectoryPath)

    $folderName = Split-Path -Path $DirectoryPath -Leaf

    # Only folders whose names end with _files qualify (browser "save page" convention)
    if (-not $folderName.EndsWith('_files', [System.StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ IsWebCapture = $false; Reason = '' }
    }

    if (-not (Test-Path -LiteralPath $DirectoryPath -PathType Container)) {
        return [pscustomobject]@{ IsWebCapture = $false; Reason = '' }
    }

    $webExtensions = @(
        '.css', '.js', '.html', '.htm', '.svg', '.png', '.jpg', '.jpeg',
        '.webp', '.gif', '.woff', '.woff2', '.ttf', '.eot', '.json', '.map'
    )

    $children = @(Get-ChildItem -LiteralPath $DirectoryPath -File -Force -ErrorAction SilentlyContinue)

    if ($children.Count -eq 0) {
        # Empty _files folder — treat as web capture by name alone
        return [pscustomobject]@{
            IsWebCapture = $true
            Reason       = "Pasta '_files' vazia — convenção de captura de página do navegador."
        }
    }

    # Count files with download-in-progress markers or web extensions
    $ephemeralCount = @($children | Where-Object {
            $ext = $_.Extension.ToLowerInvariant()
            $ext -in @('.download', '.crdownload', '.part', '.partial', '.tmp') -or
            $_.Name.EndsWith('.js.download', [System.StringComparison]::OrdinalIgnoreCase)
        }).Count

    $webCount = @($children | Where-Object {
            $webExtensions -contains $_.Extension.ToLowerInvariant()
        }).Count

    $totalRelevant = $webCount + $ephemeralCount

    if ($totalRelevant -ge 1) {
        return [pscustomobject]@{
            IsWebCapture = $true
            Reason       = "Pasta '_files' com $totalRelevant arquivo(s) web/parciais de $($children.Count) total."
        }
    }

    # Name ends with _files but no recognizable web content — still move as web capture
    # (could be image-heavy or custom resource types); move rather than leave in fallback
    return [pscustomobject]@{
        IsWebCapture = $true
        Reason       = "Pasta '_files' detectada pelo padrão de nome (captura de página do navegador)."
    }
}

function Build-WebCaptureFolderCandidates {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string[]]$ExistingProtectedRoots = @()
    )

    $destination = Get-WebCaptureFolderDestination -Config $Config
    $exclusions = Get-ScriptExclusions
    $seen = @{}
    $candidates = New-Object System.Collections.Generic.List[object]
    $protectedRoots = @(ConvertTo-UniqueStringArray -Values $ExistingProtectedRoots)

    foreach ($sourceRoot in @($Config.SourcePaths)) {
        if (-not (Test-Path -LiteralPath $sourceRoot -PathType Container)) {
            continue
        }

        $enumerationArgs = @{
            LiteralPath = $sourceRoot
            Directory   = $true
            Force       = $true
            ErrorAction = 'SilentlyContinue'
        }

        if ($Config.Recursive) {
            $enumerationArgs['Recurse'] = $true
        }

        Get-ChildItem @enumerationArgs | ForEach-Object {
            $directory = $_

            if (-not (Test-IsWithinSelectedScope -Path $directory.FullName -ScopeRoot ([string]$Config.SelectedScopePath))) {
                return
            }

            if (Test-IsExcludedPath -FullPath $directory.FullName -Exclusions $exclusions) {
                return
            }

            $canonicalPath = Get-CanonicalComparablePath -Path $directory.FullName

            if ($seen.ContainsKey($canonicalPath.ToLowerInvariant())) {
                return
            }

            if ($protectedRoots.Count -gt 0 -and (Test-IsUnderAnyRoot -Path $canonicalPath -Roots $protectedRoots)) {
                return
            }

            $sig = Test-WebCaptureFolderSignature -DirectoryPath $directory.FullName
            if (-not [bool]$sig.IsWebCapture) {
                return
            }

            $seen[$canonicalPath.ToLowerInvariant()] = $true

            [void]$candidates.Add([pscustomobject]@{
                    SourceRoot      = $sourceRoot
                    SourcePath      = $directory.FullName
                    FolderName      = $directory.Name
                    RuleName        = 'WebCaptureFolderDetection'
                    Destination     = $destination
                    DetectionReason = [string]$sig.Reason
                })
        }
    }

    return $candidates
}

function Get-TxtExportFolderDestination {
    param([Parameter(Mandatory = $true)]$Config)

    foreach ($rule in @($Config.Rules)) {
        if (([string]$rule.Name).Equals('Textos', [System.StringComparison]::OrdinalIgnoreCase)) {
            return [string]$rule.Destination
        }
    }

    return (Resolve-AppPath -PathValue '.\02_Trabalho_e_Documentos\TXT_MD_SRT_RTF' -BasePath (Get-ManagedResolveBasePath))
}

function Test-TxtExportFolderSignature {
    param([Parameter(Mandatory = $true)][string]$DirectoryPath)

    $folderName = Split-Path -Path $DirectoryPath -Leaf

    if (-not $folderName.StartsWith('_TXT_EXPORT__', [System.StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ IsTxtExport = $false; Reason = '' }
    }

    return [pscustomobject]@{
        IsTxtExport = $true
        Reason      = "Prefixo '_TXT_EXPORT__' detectado — exportacao textual de conversacao ou sessao."
    }
}

function Build-TxtExportFolderCandidates {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string[]]$ExistingProtectedRoots = @()
    )

    $destination = Get-TxtExportFolderDestination -Config $Config
    $exclusions = Get-ScriptExclusions
    $seen = @{}
    $candidates = New-Object System.Collections.Generic.List[object]
    $protectedRoots = @(ConvertTo-UniqueStringArray -Values $ExistingProtectedRoots)

    foreach ($sourceRoot in @($Config.SourcePaths)) {
        if (-not (Test-Path -LiteralPath $sourceRoot -PathType Container)) {
            continue
        }

        $enumerationArgs = @{
            LiteralPath = $sourceRoot
            Directory   = $true
            Force       = $true
            ErrorAction = 'SilentlyContinue'
        }

        if ($Config.Recursive) {
            $enumerationArgs['Recurse'] = $true
        }

        Get-ChildItem @enumerationArgs | ForEach-Object {
            $directory = $_

            if (-not (Test-IsWithinSelectedScope -Path $directory.FullName -ScopeRoot ([string]$Config.SelectedScopePath))) {
                return
            }

            if (Test-IsExcludedPath -FullPath $directory.FullName -Exclusions $exclusions) {
                return
            }

            $canonicalPath = Get-CanonicalComparablePath -Path $directory.FullName

            if ($seen.ContainsKey($canonicalPath.ToLowerInvariant())) {
                return
            }

            if ($protectedRoots.Count -gt 0 -and (Test-IsUnderAnyRoot -Path $canonicalPath -Roots $protectedRoots)) {
                return
            }

            $sig = Test-TxtExportFolderSignature -DirectoryPath $directory.FullName
            if (-not [bool]$sig.IsTxtExport) {
                return
            }

            $seen[$canonicalPath.ToLowerInvariant()] = $true

            [void]$candidates.Add([pscustomobject]@{
                    SourceRoot      = $sourceRoot
                    SourcePath      = $directory.FullName
                    FolderName      = $directory.Name
                    RuleName        = 'TxtExportFolderDetection'
                    Destination     = $destination
                    DetectionReason = [string]$sig.Reason
                })
        }
    }

    return $candidates
}

function Get-PortableToolFolderDestination {
    param([Parameter(Mandatory = $true)]$Config)

    foreach ($rule in @($Config.Rules)) {
        if (([string]$rule.Name).Equals('PortableFiles', [System.StringComparison]::OrdinalIgnoreCase)) {
            return [string]$rule.Destination
        }
    }

    return (Resolve-AppPath -PathValue '.\01_Software_e_Instaladores\Ferramentas_Portateis' -BasePath (Get-ManagedResolveBasePath))
}

function Test-PortableToolFolderSignature {
    param([Parameter(Mandatory = $true)][string]$DirectoryPath)

    if (-not (Test-Path -LiteralPath $DirectoryPath -PathType Container)) {
        return [pscustomobject]@{ IsPortableTool = $false; Reason = '' }
    }

    $rootFiles = @{}
    $rootDirs = @{}

    Get-ChildItem -LiteralPath $DirectoryPath -Force -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.PSIsContainer) {
            $rootDirs[$_.Name.ToLowerInvariant()] = $true
        }
        else {
            $rootFiles[$_.Name.ToLowerInvariant()] = $true
        }
    }

    # Must have at least one .exe at root
    $hasExe = $false
    foreach ($fname in $rootFiles.Keys) {
        if ($fname.EndsWith('.exe', [System.StringComparison]::OrdinalIgnoreCase)) {
            $hasExe = $true
            break
        }
    }

    if (-not $hasExe) {
        return [pscustomobject]@{ IsPortableTool = $false; Reason = '' }
    }

    # Must also have .dll — rules out single-file installers and lone scripts
    $hasDll = $false
    foreach ($fname in $rootFiles.Keys) {
        if ($fname.EndsWith('.dll', [System.StringComparison]::OrdinalIgnoreCase)) {
            $hasDll = $true
            break
        }
    }

    if (-not $hasDll) {
        return [pscustomobject]@{ IsPortableTool = $false; Reason = '' }
    }

    # Reject folders that look like project source trees
    $projectDirMarkers = @('src', '.git', 'node_modules', 'dist', 'build', 'out', 'obj', 'bin')
    foreach ($marker in $projectDirMarkers) {
        if ($rootDirs.ContainsKey($marker)) {
            return [pscustomobject]@{ IsPortableTool = $false; Reason = '' }
        }
    }

    # Reject folders with project-file markers
    $projectFilePatterns = @(
        'package.json', '*.sln', '*.csproj', 'go.mod', 'cargo.toml',
        'pyproject.toml', 'composer.json', 'pom.xml', 'build.gradle'
    )
    foreach ($pattern in $projectFilePatterns) {
        foreach ($fname in $rootFiles.Keys) {
            if ($fname -like $pattern) {
                return [pscustomobject]@{ IsPortableTool = $false; Reason = '' }
            }
        }
    }

    $dllCount = @($rootFiles.Keys | Where-Object { $_.EndsWith('.dll', [System.StringComparison]::OrdinalIgnoreCase) }).Count
    $exeCount = @($rootFiles.Keys | Where-Object { $_.EndsWith('.exe', [System.StringComparison]::OrdinalIgnoreCase) }).Count

    return [pscustomobject]@{
        IsPortableTool = $true
        Reason         = "Ferramenta portatil detectada: $exeCount .exe + $dllCount .dll na raiz, sem marcadores de projeto."
    }
}

function Build-PortableToolFolderCandidates {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string[]]$ExistingProtectedRoots = @()
    )

    $destination = Get-PortableToolFolderDestination -Config $Config
    $exclusions = Get-ScriptExclusions
    $seen = @{}
    $candidates = New-Object System.Collections.Generic.List[object]
    $protectedRoots = @(ConvertTo-UniqueStringArray -Values $ExistingProtectedRoots)

    foreach ($sourceRoot in @($Config.SourcePaths)) {
        if (-not (Test-Path -LiteralPath $sourceRoot -PathType Container)) {
            continue
        }

        $enumerationArgs = @{
            LiteralPath = $sourceRoot
            Directory   = $true
            Force       = $true
            ErrorAction = 'SilentlyContinue'
        }

        if ($Config.Recursive) {
            $enumerationArgs['Recurse'] = $true
        }

        Get-ChildItem @enumerationArgs | ForEach-Object {
            $directory = $_

            if (-not (Test-IsWithinSelectedScope -Path $directory.FullName -ScopeRoot ([string]$Config.SelectedScopePath))) {
                return
            }

            if (Test-IsExcludedPath -FullPath $directory.FullName -Exclusions $exclusions) {
                return
            }

            $canonicalPath = Get-CanonicalComparablePath -Path $directory.FullName

            if ($seen.ContainsKey($canonicalPath.ToLowerInvariant())) {
                return
            }

            if ($protectedRoots.Count -gt 0 -and (Test-IsUnderAnyRoot -Path $canonicalPath -Roots $protectedRoots)) {
                return
            }

            $sig = Test-PortableToolFolderSignature -DirectoryPath $directory.FullName
            if (-not [bool]$sig.IsPortableTool) {
                return
            }

            $seen[$canonicalPath.ToLowerInvariant()] = $true

            [void]$candidates.Add([pscustomobject]@{
                    SourceRoot      = $sourceRoot
                    SourcePath      = $directory.FullName
                    FolderName      = $directory.Name
                    RuleName        = 'PortableToolFolderDetection'
                    Destination     = $destination
                    DetectionReason = [string]$sig.Reason
                })
        }
    }

    return $candidates
}

function Test-IsEphemeralDownloadFile {
    param([Parameter(Mandatory = $true)]$File)

    if ($null -eq $File) {
        return $false
    }

    $name = [string]$File.Name
    $extension = [string]$File.Extension

    if ([string]::IsNullOrWhiteSpace($name) -and [string]::IsNullOrWhiteSpace($extension)) {
        return $false
    }

    $ephemeralExtensions = @(
        '.download'
        '.crdownload'
        '.part'
        '.partial'
        '.tmp'
        '.temp'
    )

    foreach ($item in $ephemeralExtensions) {
        if ($extension.Equals($item, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }

    return $false
}

function Get-PreviewRows {
    param([Parameter(Mandatory = $true)]$Config)

    $rows = New-Object System.Collections.Generic.List[object]
    $exclusions = Get-ScriptExclusions
    $folderCandidates = @(Build-FolderCandidates -Config $Config)
    $protectedFolderRoots = @(Get-ProtectedFolderRoots -FolderCandidates $folderCandidates)
    $projectFolderCandidates = @(Build-ProjectFolderCandidates -Config $Config -ExistingProtectedRoots $protectedFolderRoots)

    if ($projectFolderCandidates.Count -gt 0) {
        $folderCandidates = @($folderCandidates + $projectFolderCandidates)
    }

    $protectedFolderRoots = @(Get-ProtectedFolderRoots -FolderCandidates $folderCandidates)

    $webCaptureFolderCandidates = @(Build-WebCaptureFolderCandidates -Config $Config -ExistingProtectedRoots $protectedFolderRoots)

    if ($webCaptureFolderCandidates.Count -gt 0) {
        $folderCandidates = @($folderCandidates + $webCaptureFolderCandidates)
    }

    $protectedFolderRoots = @(Get-ProtectedFolderRoots -FolderCandidates $folderCandidates)

    $txtExportFolderCandidates = @(Build-TxtExportFolderCandidates -Config $Config -ExistingProtectedRoots $protectedFolderRoots)

    if ($txtExportFolderCandidates.Count -gt 0) {
        $folderCandidates = @($folderCandidates + $txtExportFolderCandidates)
    }

    $protectedFolderRoots = @(Get-ProtectedFolderRoots -FolderCandidates $folderCandidates)

    $portableToolFolderCandidates = @(Build-PortableToolFolderCandidates -Config $Config -ExistingProtectedRoots $protectedFolderRoots)

    if ($portableToolFolderCandidates.Count -gt 0) {
        $folderCandidates = @($folderCandidates + $portableToolFolderCandidates)
    }

    $protectedFolderRoots = @(Get-ProtectedFolderRoots -FolderCandidates $folderCandidates)

    foreach ($folderCandidate in $folderCandidates) {
        $script:Summary.Found++
        $script:Summary.Mapped++

        $plannedDestination = Join-Path $folderCandidate.Destination $folderCandidate.FolderName
        $samePath = Test-PathsEqual -Left ([string]$folderCandidate.SourcePath) -Right ([string]$plannedDestination)
        $folderNote = if (
            ($folderCandidate.PSObject.Properties.Name -contains 'DetectionReason') -and
            -not [string]::IsNullOrWhiteSpace([string]$folderCandidate.DetectionReason)
        ) {
            "Pasta de projeto detectada automaticamente. $([string]$folderCandidate.DetectionReason)"
        }
        elseif ([string]$folderCandidate.RuleName -eq 'ProjectFolderDetection') {
            'Pasta de projeto detectada automaticamente.'
        }
        else {
            'Movimentação de pasta planejada.'
        }

        $row = [ordered]@{
            PlanRunId              = $script:RunContext.RunId
            ItemType               = 'FOLDER'
            Action                 = 'MOVE_FOLDER'
            Status                 = 'PLANNED'
            SourceRoot             = $folderCandidate.SourceRoot
            SourcePath             = $folderCandidate.SourcePath
            SourceDirectory        = (Split-Path -Path $folderCandidate.SourcePath -Parent)
            FileName               = $folderCandidate.FolderName
            Extension              = ''
            RuleName               = $folderCandidate.RuleName
            DestinationRulePath    = $folderCandidate.Destination
            PlannedDestinationPath = $plannedDestination
            Note                   = $folderNote
        }

        if ($samePath) {
            $row.Action = 'SKIP'
            $row.Status = 'ALREADY_IN_DESTINATION'
            $row.Note = 'Pasta já está no destino esperado.'
            $script:Summary.Skipped++
        }

        [void]$rows.Add([pscustomobject]$row)
    }

    $seenFileRows = @{}

    function Add-PreviewFileRow {
        param(
            [Parameter(Mandatory = $true)]$File,
            [Parameter(Mandatory = $true)][string]$SourceRootForRule
        )

        if ($null -eq $File) {
            return
        }

        $canonicalFilePath = (Get-CanonicalComparablePath -Path ([string]$File.FullName)).ToLowerInvariant()
        if ($seenFileRows.ContainsKey($canonicalFilePath)) {
            return
        }

        if (Test-IsEphemeralDownloadFile -File $File) {
            return
        }

        if (-not (Test-IsWithinSelectedScope -Path $File.FullName -ScopeRoot ([string]$Config.SelectedScopePath))) {
            return
        }

        if (Test-IsExcludedPath -FullPath $File.FullName -Exclusions $exclusions) {
            return
        }

        if ($protectedFolderRoots.Count -gt 0 -and (Test-IsUnderAnyRoot -Path $File.FullName -Roots $protectedFolderRoots)) {
            return
        }

        $seenFileRows[$canonicalFilePath] = $true
        $script:Summary.Found++

        $row = [ordered]@{
            PlanRunId              = $script:RunContext.RunId
            ItemType               = 'FILE'
            Action                 = 'SKIP'
            Status                 = 'UNMAPPED'
            SourceRoot             = $SourceRootForRule
            SourcePath             = $file.FullName
            SourceDirectory        = $file.DirectoryName
            FileName               = $file.Name
            Extension              = $file.Extension
            RuleName               = ''
            DestinationRulePath    = ''
            PlannedDestinationPath = ''
            Note                   = 'Sem regra correspondente.'
        }

        $rule = Get-FileRuleMatch -File $file -SourceRoot $SourceRootForRule -Config $Config
        if ($null -eq $rule) {
            $script:Summary.Unmapped++
            [void]$rows.Add([pscustomobject]$row)
            return
        }

        $script:Summary.Mapped++
        $plannedDestination = Join-Path $rule.Destination $file.Name
        $samePath = Test-PathsEqual -Left ([string]$file.FullName) -Right ([string]$plannedDestination)

        $row.RuleName = $rule.Name
        $row.DestinationRulePath = $rule.Destination
        $row.PlannedDestinationPath = $plannedDestination

        if ($samePath) {
            $row.Action = 'SKIP'
            $row.Status = 'ALREADY_IN_DESTINATION'
            $row.Note = 'Arquivo já está no destino esperado.'
            $script:Summary.Skipped++
        }
        else {
            $row.Action = 'MOVE'
            $row.Status = 'PLANNED'
            $row.Note = 'Movimentação planejada.'
        }

        [void]$rows.Add([pscustomobject]$row)
    }

    foreach ($sourcePath in $Config.SourcePaths) {
        if (-not (Test-Path -LiteralPath $sourcePath)) {
            Register-SourcePathMissing -Path $sourcePath
            Write-Log -Message "SourcePath não encontrado: $sourcePath" -Level 'WARN'
            continue
        }

        $scopeDirectFileRoots = New-Object System.Collections.Generic.List[string]
        if (
            -not [string]::IsNullOrWhiteSpace([string]$Config.SelectedScopePath) -and
            (Test-Path -LiteralPath ([string]$Config.SelectedScopePath) -PathType Container) -and
            (Test-PathStartsWith -Path ([string]$Config.SelectedScopePath) -BasePath $sourcePath)
        ) {
            [void]$scopeDirectFileRoots.Add([string]$Config.SelectedScopePath)
        }

        if (Test-IsWithinSelectedScope -Path $sourcePath -ScopeRoot ([string]$Config.SelectedScopePath)) {
            [void]$scopeDirectFileRoots.Add([string]$sourcePath)
        }

        foreach ($directRoot in (ConvertTo-UniqueStringArray -Values $scopeDirectFileRoots)) {
            Get-ChildItem -LiteralPath $directRoot -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
                Add-PreviewFileRow -File $_ -SourceRootForRule $sourcePath
            }
        }

        $enumerationArgs = @{
            LiteralPath = $sourcePath
            File        = $true
            Force       = $true
            ErrorAction = 'SilentlyContinue'
        }

        if ($Config.Recursive) {
            $enumerationArgs['Recurse'] = $true
        }

        Get-ChildItem @enumerationArgs | ForEach-Object {
            Add-PreviewFileRow -File $_ -SourceRootForRule $sourcePath
        }
    }

    return $rows
}

function Get-AvailableDestinationPath {
    param([Parameter(Mandatory = $true)][string]$DesiredPath)

    if (-not (Test-Path -LiteralPath $DesiredPath)) {
        return $DesiredPath
    }

    $directory = Split-Path -Path $DesiredPath -Parent
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($DesiredPath)
    $extension = [System.IO.Path]::GetExtension($DesiredPath)
    $index = 1

    do {
        $candidate = Join-Path $directory ("{0} ({1}){2}" -f $baseName, $index, $extension)
        $index++
    } while (Test-Path -LiteralPath $candidate)

    return $candidate
}

function Get-AvailableDirectoryPath {
    param([Parameter(Mandatory = $true)][string]$DesiredPath)

    if (-not (Test-Path -LiteralPath $DesiredPath)) {
        return $DesiredPath
    }

    $parent = Split-Path -Path $DesiredPath -Parent
    $leaf = Split-Path -Path $DesiredPath -Leaf
    $index = 1

    do {
        $candidate = Join-Path $parent ("{0} ({1})" -f $leaf, $index)
        $index++
    } while (Test-Path -LiteralPath $candidate)

    return $candidate
}

function Remove-DirectoryIfEmpty {
    param([Parameter(Mandatory = $true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
        return
    }

    $remaining = @(Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue)
    if ($remaining.Count -eq 0) {
        Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    }
}

function Merge-DirectoryContents {
    param(
        [Parameter(Mandatory = $true)][string]$SourceDir,
        [Parameter(Mandatory = $true)][string]$DestinationDir
    )

    Ensure-Directory -Path $DestinationDir | Out-Null
    $children = @(Get-ChildItem -LiteralPath $SourceDir -Force -ErrorAction Stop)

    foreach ($child in $children) {
        $destinationPath = Join-Path $DestinationDir $child.Name

        if ($child.PSIsContainer) {
            if (Test-Path -LiteralPath $destinationPath -PathType Container) {
                Merge-DirectoryContents -SourceDir $child.FullName -DestinationDir $destinationPath
                Remove-DirectoryIfEmpty -Path $child.FullName
            }
            elseif (Test-Path -LiteralPath $destinationPath) {
                $availablePath = Get-AvailableDirectoryPath -DesiredPath $destinationPath
                Move-Item -LiteralPath $child.FullName -Destination $availablePath -ErrorAction Stop
            }
            else {
                Move-Item -LiteralPath $child.FullName -Destination $destinationPath -ErrorAction Stop
            }
        }
        else {
            $finalDestination = $destinationPath
            if (Test-Path -LiteralPath $finalDestination) {
                $finalDestination = Get-AvailableDestinationPath -DesiredPath $finalDestination
            }

            Move-Item -LiteralPath $child.FullName -Destination $finalDestination -ErrorAction Stop
        }
    }

    Remove-DirectoryIfEmpty -Path $SourceDir
}

function Move-FolderSmart {
    param(
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$DesiredPath
    )

    $parentDir = Split-Path -Path $DesiredPath -Parent
    Ensure-Directory -Path $parentDir | Out-Null

    if (-not (Test-Path -LiteralPath $DesiredPath)) {
        Move-Item -LiteralPath $SourcePath -Destination $DesiredPath -ErrorAction Stop
        return [pscustomobject]@{
            ActualPath        = $DesiredPath
            Strategy          = 'MOVE_DIR'
            RollbackSupported = $true
            Note              = 'Pasta movida integralmente.'
        }
    }

    Merge-DirectoryContents -SourceDir $SourcePath -DestinationDir $DesiredPath
    return [pscustomobject]@{
        ActualPath        = $DesiredPath
        Strategy          = 'MERGE_DIR'
        RollbackSupported = $false
        Note              = 'Conteúdo da pasta mesclado em destino existente.'
    }
}

function Import-RequiredCsv {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Label
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "$Label não encontrado: $Path"
    }

    $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return @()
    }

    return ($raw | ConvertFrom-Csv)
}

function Invoke-Preview {
    $config = Load-Rules

    Write-Log -Message ("Source scope selecionado: {0}" -f $config.SelectedScopePath)
    Write-Log -Message ("SourcePaths ativos: {0}" -f (($config.SourcePaths -join '; ')))

    foreach ($sourcePath in $config.SourcePaths) {
        Assert-SafePath -Path $sourcePath -Label 'SourcePath'
    }

    if (-not (Test-ConsoleDetailed)) {
        Flush-SafetyWarnings
        Write-CompactStatus -Block 'PROCESSANDO' -Message 'Gerando preview e classificando itens...'
    }

    Ensure-ManagedStructure -Config $config
    $rows = @(Get-PreviewRows -Config $config)
    $previewPath = Join-Path $script:RunContext.RunDir 'preview.csv'

    Save-Csv -Path $previewPath -Rows $rows

    $script:Summary.RulesPath = (Resolve-AppPath -PathValue $RulesPath -BasePath $script:AppRoot)
    $script:Summary.PreviewRows = $rows.Count
    $script:Summary.PreviewPath = $previewPath

    Write-LatestPointer -Name 'latest_preview.txt' -Value $previewPath
    Write-Log -Message "Preview gerado: $previewPath" -Level 'SUCCESS'

    if (-not (Test-ConsoleDetailed)) {
        Write-PreviewConsoleSummary -PreviewPath $previewPath -Rows $rows
    }
}

function Get-LatestPreviewPath {
    if (-not [string]::IsNullOrWhiteSpace($PlanPath)) {
        return (Resolve-AppPath -PathValue $PlanPath -BasePath $script:AppRoot)
    }

    $latest = Read-LatestPointer -Name 'latest_preview.txt'
    if ($null -eq $latest) {
        throw 'Nenhum preview encontrado. Rode -Mode Preview primeiro antes de executar.'
    }
    if (-not (Test-Path -LiteralPath $latest)) {
        throw "Preview nao encontrado em disco: $latest. Rode -Mode Preview novamente."
    }

    # Validate TargetRoot matches the preview that was generated
    $previewDir = Split-Path -Parent $latest
    $previewSummary = Join-Path $previewDir 'summary.json'
    if (Test-Path -LiteralPath $previewSummary) {
        $raw = Get-Content -LiteralPath $previewSummary -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $psum = $raw | ConvertFrom-Json
            $previewTarget = [string](Get-ObjectPropertyValue -InputObject $psum -Name 'SelectedSourceRoot')
            $currentTarget = [string]$script:SelectedSourceRoot

            $previewCanon = if (-not [string]::IsNullOrWhiteSpace($previewTarget)) {
                Get-CanonicalComparablePath -Path $previewTarget
            }
            else { '' }
            $currentCanon = if (-not [string]::IsNullOrWhiteSpace($currentTarget)) {
                Get-CanonicalComparablePath -Path $currentTarget
            }
            else { '' }

            if (
                -not [string]::IsNullOrWhiteSpace($previewCanon) -and
                -not [string]::IsNullOrWhiteSpace($currentCanon) -and
                -not $previewCanon.Equals($currentCanon, [System.StringComparison]::OrdinalIgnoreCase)
            ) {
                throw (
                    "Execute bloqueado: ultimo Preview foi para '$previewTarget', " +
                    "mas TargetRoot atual e '$currentTarget'. " +
                    "Rode -Mode Preview com o TargetRoot correto antes de executar."
                )
            }
        }
    }

    return $latest
}

function Remove-EmptyDirectories {
    param([Parameter(Mandatory = $true)][string]$ScopeRoot)

    if ([string]::IsNullOrWhiteSpace($ScopeRoot) -or -not (Test-Path -LiteralPath $ScopeRoot -PathType Container)) {
        return
    }

    $scopeCanon = Get-CanonicalComparablePath -Path $ScopeRoot
    $removed = 0

    # Get all subdirectories sorted deepest-first so children are cleaned before parents
    $dirs = Get-ChildItem -LiteralPath $ScopeRoot -Directory -Recurse -Force -ErrorAction SilentlyContinue |
    Sort-Object { $_.FullName.Length } -Descending

    foreach ($dir in $dirs) {
        $dirCanon = Get-CanonicalComparablePath -Path $dir.FullName

        # Never touch the scope root itself
        if ($dirCanon.Equals($scopeCanon, [System.StringComparison]::OrdinalIgnoreCase)) { continue }

        # Safety: must still be inside scope root
        if (-not (Test-PathStartsWith -Path $dirCanon -BasePath $scopeCanon)) { continue }

        if (-not (Test-Path -LiteralPath $dir.FullName -PathType Container)) { continue }

        $children = @(Get-ChildItem -LiteralPath $dir.FullName -Force -ErrorAction SilentlyContinue)
        if ($children.Count -eq 0) {
            try {
                Remove-Item -LiteralPath $dir.FullName -Force -ErrorAction Stop
                $removed++
                Register-EmptyDirectoryRemoval -Path $dir.FullName
                Write-Log -Message ("Pasta vazia removida: {0}" -f $dir.FullName)
            }
            catch {
                Write-Log -Message ("Falha ao remover pasta vazia '{0}': {1}" -f $dir.FullName, $_.Exception.Message) -Level 'WARN'
            }
        }
    }

    if ($removed -gt 0) {
        Write-Log -Message ("Limpeza: {0} pasta(s) vazia(s) removida(s) de '{1}'." -f $removed, $ScopeRoot) -Level 'SUCCESS'
    }
}

function Invoke-Execute {
    if (-not (Test-ConsoleDetailed)) {
        Flush-SafetyWarnings
    }

    $previewPath = Get-LatestPreviewPath
    Write-Log -Message "Abrindo dashboard de confirmação para o preview: $previewPath"

    $approved = Show-PreviewDashboard -CsvPath $previewPath
    if (-not $approved) {
        $abortMessage = 'Execução cancelada pelo usuário no dashboard de preview.'
        Write-Log -Message $abortMessage -Level 'WARN'
        Write-Host $abortMessage -ForegroundColor DarkGray
        $script:Summary.ExecutionAborted = $true
        $script:Summary.AbortReason = $abortMessage
        return
    }

    $config = Load-Rules
    Ensure-ManagedStructure -Config $config

    $rows = Import-RequiredCsv -Path $previewPath -Label 'Preview'
    $journalRows = New-Object System.Collections.Generic.List[object]

    if (-not (Test-ConsoleDetailed)) {
        $plannedCount = @($rows | Where-Object {
                ([string]$_.Status) -eq 'PLANNED' -and ([string]$_.Action) -in @('MOVE', 'MOVE_FOLDER')
            }).Count
        Write-CompactStatus -Block 'PROCESSANDO' -Message ("Executando plano com {0} item(ns)..." -f $plannedCount)
    }

    foreach ($row in $rows) {
        if (([string]$row.Status) -ne 'PLANNED') {
            continue
        }

        $action = [string]$row.Action
        if ($action -notin @('MOVE', 'MOVE_FOLDER')) {
            continue
        }

        $sourcePath = [string]$row.SourcePath
        $plannedDestination = [string]$row.PlannedDestinationPath
        $actualDestination = $plannedDestination
        $status = 'SKIPPED'
        $note = ''
        $timestamp = (Get-Date).ToString('o')
        $itemType = if (($row.PSObject.Properties.Name -contains 'ItemType') -and -not [string]::IsNullOrWhiteSpace([string]$row.ItemType)) { [string]$row.ItemType } else { 'FILE' }
        $moveStrategy = 'NONE'
        $rollbackSupported = $true

        if (-not (Test-Path -LiteralPath $sourcePath)) {
            $status = 'SOURCE_MISSING'
            $note = 'Origem não existe mais.'
            $script:Summary.Skipped++
            $script:Summary.Errors++
        }
        else {
            try {
                if ($action -eq 'MOVE_FOLDER') {
                    $folderMove = Move-FolderSmart -SourcePath $sourcePath -DesiredPath $plannedDestination
                    $actualDestination = [string]$folderMove.ActualPath
                    $moveStrategy = [string]$folderMove.Strategy
                    $rollbackSupported = [bool]$folderMove.RollbackSupported
                    $status = 'MOVED'
                    $note = [string]$folderMove.Note
                    $script:Summary.Moved++
                    $script:Summary.FolderMoves++
                }
                else {
                    $destinationDir = Split-Path -Path $plannedDestination -Parent
                    Ensure-Directory -Path $destinationDir | Out-Null

                    if (Test-Path -LiteralPath $plannedDestination) {
                        $actualDestination = Get-AvailableDestinationPath -DesiredPath $plannedDestination
                        Register-Collision -Path $actualDestination
                        Write-Log -Message "Colisão detectada. Novo destino calculado: $actualDestination" -Level 'WARN'
                    }

                    Move-Item -LiteralPath $sourcePath -Destination $actualDestination -ErrorAction Stop
                    $status = 'MOVED'
                    $note = 'Arquivo movido com sucesso.'
                    $moveStrategy = 'MOVE_FILE'
                    $script:Summary.Moved++
                }
            }
            catch {
                $status = 'ERROR'
                $note = $_.Exception.Message
                Write-Log -Message "Falha ao mover '$sourcePath': $note" -Level 'ERROR'
            }
        }

        [void]$journalRows.Add([pscustomobject][ordered]@{
                ExecuteRunId           = $script:RunContext.RunId
                Timestamp              = $timestamp
                ItemType               = $itemType
                SourcePath             = $sourcePath
                PlannedDestinationPath = $plannedDestination
                ActualDestinationPath  = $actualDestination
                FileName               = [string]$row.FileName
                Extension              = [string]$row.Extension
                RuleName               = [string]$row.RuleName
                Status                 = $status
                MoveStrategy           = $moveStrategy
                RollbackSupported      = $rollbackSupported
                Note                   = $note
            })
    }

    $journalPath = Join-Path $script:RunContext.RunDir 'journal.csv'
    Save-Csv -Path $journalPath -Rows $journalRows

    $script:Summary.JournalRows = $journalRows.Count
    $script:Summary.JournalPath = $journalPath

    Write-LatestPointer -Name 'latest_execute.txt' -Value $journalPath
    Write-Log -Message "Execução concluída. Journal salvo em: $journalPath" -Level 'SUCCESS'

    # ── cleanup empty dirs inside SelectedSourceRoot ──────────────────────────
    Remove-EmptyDirectories -ScopeRoot $script:SelectedSourceRoot

    if (-not (Test-ConsoleDetailed)) {
        Write-ExecuteConsoleSummary -JournalPath $journalPath -JournalRows $journalRows
    }
}

function Get-LatestJournalPath {
    if (-not [string]::IsNullOrWhiteSpace($JournalPath)) {
        return (Resolve-AppPath -PathValue $JournalPath -BasePath $script:AppRoot)
    }

    $latest = Read-LatestPointer -Name 'latest_execute.txt'
    if ($null -eq $latest) {
        throw 'Nenhum Journal de execução encontrado. Execute uma organização antes de gerar rollback.'
    }

    return $latest
}

function Invoke-RollbackPlan {
    if (-not (Test-ConsoleDetailed)) {
        Flush-SafetyWarnings
    }

    $journalPath = Get-LatestJournalPath
    $rows = Import-RequiredCsv -Path $journalPath -Label 'Journal'
    $rollbackRows = New-Object System.Collections.Generic.List[object]

    foreach ($row in $rows) {
        if (($row.Status -ne 'MOVED')) {
            continue
        }

        if (($row.PSObject.Properties.Name -contains 'RollbackSupported') -and -not (ConvertTo-BoolLike -Value $row.RollbackSupported)) {
            Write-Log -Message ("Item sem rollback automático: {0}" -f [string]$row.SourcePath) -Level 'WARN'
            continue
        }

        [void]$rollbackRows.Add([pscustomobject][ordered]@{
                RollbackRunId        = $script:RunContext.RunId
                ItemType             = if (($row.PSObject.Properties.Name -contains 'ItemType') -and -not [string]::IsNullOrWhiteSpace([string]$row.ItemType)) { [string]$row.ItemType } else { 'FILE' }
                Action               = 'MOVE_BACK'
                Status               = 'PLANNED'
                SourcePath           = [string]$row.ActualDestinationPath
                RollbackTargetPath   = [string]$row.SourcePath
                FileName             = [string]$row.FileName
                Extension            = [string]$row.Extension
                RuleName             = [string]$row.RuleName
                OriginalExecuteRunId = [string]$row.ExecuteRunId
                Note                 = 'Rollback planejado a partir do último journal.'
            })
    }

    $rollbackPlanPath = Join-Path $script:RunContext.RunDir 'rollback-plan.csv'
    Save-Csv -Path $rollbackPlanPath -Rows $rollbackRows

    $script:Summary.RollbackRows = $rollbackRows.Count
    $script:Summary.RollbackPlanPath = $rollbackPlanPath
    $script:Summary.LastExecutionJournal = $journalPath

    Write-LatestPointer -Name 'latest_rollback_plan.txt' -Value $rollbackPlanPath
    Write-Log -Message "Plano de rollback gerado: $rollbackPlanPath" -Level 'SUCCESS'

    if (-not (Test-ConsoleDetailed)) {
        Write-RollbackConsoleSummary -JournalPath $rollbackPlanPath -RowsCount $rollbackRows.Count
    }
}

function Get-LatestRollbackPlanPath {
    if (-not [string]::IsNullOrWhiteSpace($PlanPath)) {
        return (Resolve-AppPath -PathValue $PlanPath -BasePath $script:AppRoot)
    }

    $latest = Read-LatestPointer -Name 'latest_rollback_plan.txt'
    if ($null -eq $latest) {
        Write-Log -Message 'Nenhum rollback-plan encontrado. Gerando rollback-plan a partir do último journal.' -Level 'WARN'
        Invoke-RollbackPlan
        return $script:Summary.RollbackPlanPath
    }

    return $latest
}

function Invoke-RollbackExecute {
    if (-not (Test-ConsoleDetailed)) {
        Flush-SafetyWarnings
    }

    $rollbackPlanPath = Get-LatestRollbackPlanPath
    $rows = Import-RequiredCsv -Path $rollbackPlanPath -Label 'Rollback Plan'
    $rollbackJournalRows = New-Object System.Collections.Generic.List[object]

    foreach ($row in $rows) {
        if ($row.Action -ne 'MOVE_BACK' -or $row.Status -ne 'PLANNED') {
            continue
        }

        $sourcePath = [string]$row.SourcePath
        $targetPath = [string]$row.RollbackTargetPath
        $status = 'SKIPPED'
        $note = ''
        $timestamp = (Get-Date).ToString('o')
        $itemType = if (($row.PSObject.Properties.Name -contains 'ItemType') -and -not [string]::IsNullOrWhiteSpace([string]$row.ItemType)) { [string]$row.ItemType } else { 'FILE' }

        if (-not (Test-Path -LiteralPath $sourcePath)) {
            $status = 'SOURCE_MISSING'
            $note = 'Arquivo ou pasta de rollback não existe mais no destino atual.'
            $script:Summary.Skipped++
            $script:Summary.Errors++
        }
        elseif (Test-Path -LiteralPath $targetPath) {
            $status = 'TARGET_OCCUPIED'
            $note = 'O caminho de origem original já está ocupado. Rollback abortado para este item.'
            $script:Summary.Skipped++
            $script:Summary.Errors++
        }
        else {
            try {
                $targetDir = Split-Path -Path $targetPath -Parent
                Ensure-Directory -Path $targetDir | Out-Null

                Move-Item -LiteralPath $sourcePath -Destination $targetPath -ErrorAction Stop
                $status = 'ROLLED_BACK'
                $note = 'Item restaurado com sucesso.'
                $script:Summary.RolledBack++
            }
            catch {
                $status = 'ERROR'
                $note = $_.Exception.Message
                Write-Log -Message "Falha no rollback de '$sourcePath': $note" -Level 'ERROR'
            }
        }

        [void]$rollbackJournalRows.Add([pscustomobject][ordered]@{
                RollbackExecuteRunId = $script:RunContext.RunId
                Timestamp            = $timestamp
                ItemType             = $itemType
                SourcePath           = $sourcePath
                RestoredPath         = $targetPath
                FileName             = [string]$row.FileName
                Extension            = [string]$row.Extension
                RuleName             = [string]$row.RuleName
                Status               = $status
                Note                 = $note
            })
    }

    $rollbackJournalPath = Join-Path $script:RunContext.RunDir 'rollback-journal.csv'
    Save-Csv -Path $rollbackJournalPath -Rows $rollbackJournalRows

    $script:Summary.RollbackJournalPath = $rollbackJournalPath
    $script:Summary.RollbackRows = $rollbackJournalRows.Count

    Write-LatestPointer -Name 'latest_rollback_execute.txt' -Value $rollbackJournalPath
    Write-Log -Message "Rollback executado. Journal salvo em: $rollbackJournalPath" -Level 'SUCCESS'

    if (-not (Test-ConsoleDetailed)) {
        Write-RollbackConsoleSummary -JournalPath $rollbackJournalPath -RowsCount $rollbackJournalRows.Count
    }
}

$startedAt = Get-Date

try {
    New-RunContext -CurrentMode $Mode | Out-Null

    $script:ManagedRoot = Get-ManagedRoot
    $script:SelectedSourceRoot = Get-SelectedSourceRoot
    if (-not (Test-Path -LiteralPath $script:SelectedSourceRoot -PathType Container)) {
        throw "TargetRoot não encontrado: $($script:SelectedSourceRoot)"
    }

    Assert-SafePath -Path $script:SelectedSourceRoot -Label 'TargetRoot'

    $script:Summary.RulesPath = (Resolve-AppPath -PathValue $RulesPath -BasePath $script:AppRoot)
    $script:Summary.TargetRoot = $script:SelectedSourceRoot
    $script:Summary.SelectedSourceRoot = $script:SelectedSourceRoot
    $script:Summary.ManagedRoot = $script:ManagedRoot

    Write-Log -Message "Motor iniciado em modo: $Mode"
    Write-Log -Message "RulesPath: $($script:Summary.RulesPath)"
    Write-Log -Message "SourceScopeRoot: $($script:Summary.SelectedSourceRoot)"
    Write-Log -Message "ManagedRoot: $($script:Summary.ManagedRoot)"
    Write-Log -Message "RunDir: $($script:RunContext.RunDir)"

    if (-not (Test-ConsoleDetailed)) {
        Write-ModeConsoleIntro -CurrentMode $Mode
    }

    switch ($Mode) {
        'Preview' { Invoke-Preview }
        'Execute' { Invoke-Execute }
        'RollbackPlan' { Invoke-RollbackPlan }
        'RollbackExecute' { Invoke-RollbackExecute }
        default { throw "Modo inválido: $Mode" }
    }

    Write-Log -Message 'Processo finalizado.' -Level 'SUCCESS'
}
catch {
    $message = $_.Exception.Message
    $stack = $_.ScriptStackTrace
    $detail = $_ | Out-String
    $script:Summary.Errors++
    $script:Summary.FatalError = $message
    if (-not [string]::IsNullOrWhiteSpace($stack)) {
        $script:Summary.FatalStack = $stack
    }
    if ($null -eq $script:LogFile) {
        Write-Output "[FATAL] $message"
        if (-not [string]::IsNullOrWhiteSpace($stack)) {
            Write-Output "[STACK] $stack"
        }
    }
    else {
        Write-Log -Message $message -Level 'ERROR'
        if (-not [string]::IsNullOrWhiteSpace($stack)) {
            Write-Log -Message ("STACK: {0}" -f $stack) -Level 'ERROR'
        }
        Write-Log -Message ("DETAIL: {0}" -f $detail.Trim()) -Level 'ERROR'
    }
}
finally {
    $endedAt = Get-Date
    $script:Summary.EndedAt = $endedAt.ToString('o')
    $script:Summary.DurationMs = [int][Math]::Round(($endedAt - $startedAt).TotalMilliseconds)

    if ($null -ne $script:RunContext) {
        $summaryPath = Join-Path $script:RunContext.RunDir 'summary.json'
        Save-Json -Path $summaryPath -Data $script:Summary
    }

    if ($null -ne $script:LogWriter) {
        try {
            $script:LogWriter.Dispose()
        }
        catch {
        }
        finally {
            $script:LogWriter = $null
        }
    }

    if ($EmitJson) {
        $result = $script:Summary | ConvertTo-Json -Compress -Depth 10
        Write-Output "__ENGINE_RESULT__=$result"
    }
}
if ([bool]$script:Summary.ExecutionAborted) {
    exit 2
}

if (-not [string]::IsNullOrWhiteSpace([string]$script:Summary.FatalError)) {
    exit 1
}

exit 0