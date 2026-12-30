#requires -Version 5.1
<#
.SYNOPSIS
    Standalone, read-only WPF workspace for Visma Personec P support.
.EXAMPLE
    powershell.exe -NoProfile -STA -File .\vismascriptWPF.ps1 -VismaPath D:\Visma
.NOTES
    Requires Windows and .NET WPF. Upgrade operations remain in CygateScript.ps1.
#>
[CmdletBinding()]
param (
    [string]$VismaPath = 'D:\Visma',
    [ValidateRange(1, 10000)]
    [int]$MaxEvents = 500
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'VismaScript WPF requires Windows. Start it with powershell.exe -NoProfile -STA -File .\vismascriptWPF.ps1.'
}
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    throw 'WPF requires an STA thread. Restart with powershell.exe -NoProfile -STA -File .\vismascriptWPF.ps1.'
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

$script:Query = {
    param ($Page, $Bigram, $EventLog, $Limit)
    $ErrorActionPreference = 'Stop'

    switch ($Page) {
        'Products' {
            $uninstallPaths = @(
                'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
                'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
            )
            foreach ($path in $uninstallPaths) {
                if (-not (Test-Path -Path (Split-Path $path))) { continue }
                Get-ItemProperty -Path $path | Where-Object {
                    $_.DisplayName -and ($_.DisplayName -match 'Visma|Personec|Neptune|Ciceron' -or $_.Publisher -match 'Visma')
                } | ForEach-Object {
                    [pscustomobject]@{
                        Time = $null; Level = 'Information'; Source = 'Installed products'
                        Id = $_.DisplayVersion; Summary = $_.DisplayName
                        Details = "Product: $($_.DisplayName)`r`nVersion: $($_.DisplayVersion)`r`nPublisher: $($_.Publisher)`r`nLocation: $($_.InstallLocation)"
                    }
                }
            }
        }
        'Services' {
            Get-CimInstance -ClassName Win32_Service | Where-Object {
                ($_.Name -match 'Visma|Personec|Neptune|PBS|RSPFlex|Ciceron|^Scheduler$' -or
                    $_.DisplayName -match 'Visma|Personec|Neptune|Ciceron') -and
                ([string]::IsNullOrWhiteSpace($Bigram) -or
                    $_.Name.IndexOf($Bigram, [StringComparison]::OrdinalIgnoreCase) -ge 0 -or
                    $_.DisplayName.IndexOf($Bigram, [StringComparison]::OrdinalIgnoreCase) -ge 0)
            } | Sort-Object DisplayName | ForEach-Object {
                [pscustomobject]@{
                    Time = $null; Level = $_.State; Source = 'Windows services'
                    Id = $_.Name; Summary = $_.DisplayName
                    Details = "Service: $($_.Name)`r`nDisplay name: $($_.DisplayName)`r`nState: $($_.State)`r`nStartup: $($_.StartMode)`r`nAccount: $($_.StartName)`r`nPath: $($_.PathName)"
                }
            }
        }
        'Events' {
            try {
                $events = @(Get-WinEvent -FilterHashtable @{ LogName = $EventLog } -MaxEvents $Limit -ErrorAction Stop)
            }
            catch {
                if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { throw }
                $events = @()
            }
            foreach ($event in $events) {
                $level = switch ($event.Level) {
                    1 { 'Critical' }
                    2 { 'Error' }
                    3 { 'Warning' }
                    4 { 'Information' }
                    5 { 'Verbose' }
                    default { 'Information' }
                }
                $message = $event.Message
                if ([string]::IsNullOrWhiteSpace($message)) {
                    $message = 'No provider description is available. See the event XML below.'
                }
                [pscustomobject]@{
                    Time = $event.TimeCreated; Level = $level; Source = $event.ProviderName
                    Id = $event.Id; Summary = ($message -replace '\s+', ' ').Trim()
                    Details = "Log: $($event.LogName)`r`nComputer: $($event.MachineName)`r`nSource: $($event.ProviderName)`r`nEvent ID: $($event.Id)`r`nLevel: $level`r`nTime: $($event.TimeCreated)`r`n`r`n$message`r`n`r`n$($event.ToXml())"
                }
            }
        }
        default { throw "Unknown view: $Page" }
    }
}

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="VismaScript | Support workspace" Width="1280" Height="820"
        MinWidth="980" MinHeight="640" WindowStartupLocation="CenterScreen"
        Background="{DynamicResource Canvas}" Foreground="{DynamicResource Ink}"
        FontFamily="Segoe UI" FontSize="13">
    <Window.Resources>
        <SolidColorBrush x:Key="Canvas" Color="#F3F5F8"/>
        <SolidColorBrush x:Key="Surface" Color="#FFFFFF"/>
        <SolidColorBrush x:Key="Ink" Color="#202938"/>
        <SolidColorBrush x:Key="Muted" Color="#586579"/>
        <SolidColorBrush x:Key="Line" Color="#D8DFE9"/>
        <SolidColorBrush x:Key="Selection" Color="#DFEBFC"/>
        <SolidColorBrush x:Key="ErrorInk" Color="#C83D45"/>
        <SolidColorBrush x:Key="WarningInk" Color="#996500"/>
        <Style TargetType="Control">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
        </Style>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="14,7"/>
            <Setter Property="Margin" Value="0,0,8,0"/>
            <Setter Property="Background" Value="{DynamicResource Surface}"/>
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource Line}"/>
            <Setter Property="Cursor" Value="Hand"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="Background" Value="{DynamicResource Surface}"/>
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource Line}"/>
            <Setter Property="CaretBrush" Value="{DynamicResource Ink}"/>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Padding" Value="6"/>
            <Setter Property="Foreground" Value="#202938"/>
            <Setter Property="Background" Value="#FFFFFF"/>
        </Style>
        <Style TargetType="ListBoxItem">
            <Setter Property="Padding" Value="12"/>
            <Setter Property="Margin" Value="0,2"/>
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{DynamicResource Selection}"/>
                    <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="{DynamicResource Canvas}"/>
            <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
            <Setter Property="Padding" Value="10"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="BorderBrush" Value="{DynamicResource Line}"/>
            <Setter Property="BorderThickness" Value="0,0,0,1"/>
        </Style>
        <Style TargetType="DataGridCell">
            <Setter Property="Padding" Value="8,5"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=DataGridRow}}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="DataGridCell">
                        <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}">
                            <ContentPresenter VerticalAlignment="Center"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="DataGridRow">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Background" Value="{DynamicResource Surface}"/>
            <Style.Triggers>
                <DataTrigger Binding="{Binding Level}" Value="Error">
                    <Setter Property="Foreground" Value="{DynamicResource ErrorInk}"/>
                </DataTrigger>
                <DataTrigger Binding="{Binding Level}" Value="Critical">
                    <Setter Property="Foreground" Value="{DynamicResource ErrorInk}"/>
                </DataTrigger>
                <DataTrigger Binding="{Binding Level}" Value="Warning">
                    <Setter Property="Foreground" Value="{DynamicResource WarningInk}"/>
                </DataTrigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{DynamicResource Selection}"/>
                    <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
    </Window.Resources>
    <DockPanel>
        <Border DockPanel.Dock="Top" Background="#12243B" Padding="20,14">
            <Grid>
                <StackPanel>
                    <TextBlock Text="VismaScript" FontSize="23" FontWeight="SemiBold" Foreground="White"/>
                    <TextBlock Text="PERSONEC P / SUPPORT WORKSPACE" FontSize="11" Foreground="#AFC6E5" Margin="0,3,0,0"/>
                </StackPanel>
                <TextBlock Text="READ-ONLY DIAGNOSTICS" Foreground="#AFC6E5" HorizontalAlignment="Right" VerticalAlignment="Center"/>
            </Grid>
        </Border>
        <Border DockPanel.Dock="Top" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Line}" BorderThickness="0,0,0,1" Padding="16,10">
            <StackPanel Orientation="Horizontal">
                <Button x:Name="RefreshButton" Content="_Refresh" ToolTip="Reload the selected view (F5)"/>
                <Button x:Name="ExportButton" Content="_Export CSV" ToolTip="Export all currently filtered rows"/>
                <Button x:Name="CopyButton" Content="_Copy details"/>
                <Separator Margin="4,0,12,0"/>
                <Button x:Name="LegacyButton" Content="Open upgrade _tools" ToolTip="Start the existing CygateScript.ps1 in a separate elevated process"/>
                <Button x:Name="ThemeButton" Content="_Dark theme"/>
            </StackPanel>
        </Border>
        <StatusBar DockPanel.Dock="Bottom" Background="{DynamicResource Surface}" Foreground="{DynamicResource Ink}" Padding="12,5">
            <StatusBarItem><TextBlock x:Name="StatusText" Text="Ready"/></StatusBarItem>
            <Separator/>
            <StatusBarItem><TextBlock x:Name="CountText" Text="0 records"/></StatusBarItem>
        </StatusBar>
        <Grid Margin="12">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="235" MinWidth="210"/>
                <ColumnDefinition Width="8"/>
                <ColumnDefinition Width="*" MinWidth="620"/>
            </Grid.ColumnDefinitions>
            <Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Line}" BorderThickness="1" Padding="14">
                <DockPanel>
                    <StackPanel DockPanel.Dock="Bottom">
                        <TextBlock Text="ENVIRONMENT" Foreground="{DynamicResource Muted}" FontSize="11" FontWeight="SemiBold" Margin="0,20,0,8"/>
                        <TextBlock Text="Visma root" Margin="0,0,0,4"/>
                        <TextBox x:Name="RootBox" IsReadOnly="True" TextWrapping="Wrap" Margin="0,0,0,10"/>
                        <TextBlock Text="BIGRAM (service filter)" Margin="0,0,0,4"/>
                        <TextBox x:Name="BigramBox" ToolTip="Optional literal text in a service name. Click Refresh to apply." Margin="0,0,0,10"/>
                        <Button x:Name="FolderButton" Content="Open backup folder" Margin="0,0,0,8"/>
                        <TextBlock Text="Upgrade, backup and SQL operations remain in the existing upgrade tools." TextWrapping="Wrap" Foreground="{DynamicResource Muted}" FontSize="12"/>
                    </StackPanel>
                    <StackPanel>
                        <TextBlock Text="WORKSPACE" Foreground="{DynamicResource Muted}" FontSize="11" FontWeight="SemiBold" Margin="0,0,0,8"/>
                        <ListBox x:Name="Navigation" Background="Transparent" BorderThickness="0">
                            <ListBoxItem Content="Installed products" Tag="Products"/>
                            <ListBoxItem Content="Visma services" Tag="Services"/>
                            <ListBoxItem Content="Windows events" Tag="Events"/>
                        </ListBox>
                    </StackPanel>
                </DockPanel>
            </Border>
            <GridSplitter Grid.Column="1" Width="4" HorizontalAlignment="Center" Background="{DynamicResource Line}"/>
            <Grid Grid.Column="2">
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="*" MinHeight="120"/>
                    <RowDefinition Height="6"/>
                    <RowDefinition Height="210" MinHeight="100"/>
                </Grid.RowDefinitions>
                <StackPanel Margin="10,4,0,12">
                    <TextBlock x:Name="PageTitle" Text="Installed products" FontSize="21" FontWeight="SemiBold"/>
                    <TextBlock x:Name="PageHint" Foreground="{DynamicResource Muted}" Margin="0,4,0,0" TextWrapping="Wrap"/>
                </StackPanel>
                <Border Grid.Row="1" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Line}" BorderThickness="1,1,1,0" Padding="10">
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="140"/>
                            <ColumnDefinition Width="140"/>
                        </Grid.ColumnDefinitions>
                        <TextBox x:Name="SearchBox" ToolTip="Search all loaded fields, including details" AutomationProperties.Name="Search loaded records" Margin="0,0,10,0"/>
                        <ComboBox x:Name="LevelBox" Grid.Column="1" SelectedIndex="0" Margin="0,0,10,0" AutomationProperties.Name="Level or service state">
                            <ComboBoxItem Content="All levels / states"/>
                            <ComboBoxItem Content="Critical"/>
                            <ComboBoxItem Content="Error"/>
                            <ComboBoxItem Content="Warning"/>
                            <ComboBoxItem Content="Information"/>
                            <ComboBoxItem Content="Verbose"/>
                            <ComboBoxItem Content="Running"/>
                            <ComboBoxItem Content="Stopped"/>
                            <ComboBoxItem Content="Paused"/>
                        </ComboBox>
                        <ComboBox x:Name="LogBox" Grid.Column="2" SelectedIndex="0" IsEnabled="False" AutomationProperties.Name="Windows event channel">
                            <ComboBoxItem Content="Application"/>
                            <ComboBoxItem Content="System"/>
                        </ComboBox>
                    </Grid>
                </Border>
                <Grid Grid.Row="2">
                    <DataGrid x:Name="RecordsGrid" AutoGenerateColumns="False" IsReadOnly="True"
                              CanUserAddRows="False" CanUserDeleteRows="False" SelectionMode="Single"
                              SelectionUnit="FullRow" HeadersVisibility="Column" GridLinesVisibility="Horizontal"
                              HorizontalGridLinesBrush="{DynamicResource Line}" BorderBrush="{DynamicResource Line}"
                              Background="{DynamicResource Surface}" RowHeaderWidth="0"
                              EnableRowVirtualization="True" EnableColumnVirtualization="True">
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="Level / State" Binding="{Binding Level}" Width="110"/>
                            <DataGridTextColumn Header="Date and time" Binding="{Binding Time, StringFormat=yyyy-MM-dd HH:mm:ss}" Width="155"/>
                            <DataGridTextColumn Header="Source" Binding="{Binding Source}" Width="160"/>
                            <DataGridTextColumn Header="ID / Version" Binding="{Binding Id}" Width="110"/>
                            <DataGridTextColumn Header="Description" Binding="{Binding Summary}" Width="*" MinWidth="160"/>
                        </DataGrid.Columns>
                    </DataGrid>
                    <TextBlock x:Name="EmptyText" Text="No matching records." HorizontalAlignment="Center" VerticalAlignment="Center"
                               IsHitTestVisible="False" Foreground="{DynamicResource Muted}"/>
                </Grid>
                <GridSplitter Grid.Row="3" Height="4" HorizontalAlignment="Stretch" Background="{DynamicResource Line}"/>
                <Border Grid.Row="4" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Line}" BorderThickness="1" Padding="12">
                    <DockPanel>
                        <TextBlock DockPanel.Dock="Top" Text="DETAILS" FontWeight="SemiBold" Foreground="{DynamicResource Muted}" Margin="0,0,0,8"/>
                        <TextBox x:Name="DetailsBox" Text="Select a record to inspect its details." IsReadOnly="True" TextWrapping="Wrap"
                                 VerticalScrollBarVisibility="Auto" BorderThickness="0" FontFamily="Consolas" FontSize="12"/>
                    </DockPanel>
                </Border>
            </Grid>
        </Grid>
    </DockPanel>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
try { $script:Window = [Windows.Markup.XamlReader]::Load($reader) }
finally { $reader.Close() }
$script:Controls = @{}
foreach ($node in $xaml.GetElementsByTagName('*')) {
    $name = $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
    if ($name) { $script:Controls[$name] = $script:Window.FindName($name) }
}
$script:Rows = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
$script:View = [Windows.Data.CollectionViewSource]::GetDefaultView($script:Rows)
$script:Controls.RecordsGrid.ItemsSource = $script:View
$script:Controls.RootBox.Text = $VismaPath
$script:Worker = $null
$script:Pending = $null
$script:DarkTheme = $false

function Show-UiError {
    param ([string]$Message)
    $script:Controls.StatusText.Text = 'Operation failed'
    [void][Windows.MessageBox]::Show($script:Window, $Message, 'VismaScript', 'OK', 'Error')
}

function Update-RecordFilter {
    $script:SearchText = $script:Controls.SearchBox.Text.Trim()
    $script:SelectedLevel = [string]$script:Controls.LevelBox.SelectedItem.Content
    $script:View.Filter = [Predicate[object]]{
        param ($row)
        $matchesLevel = $script:SelectedLevel -eq 'All levels / states' -or $row.Level -eq $script:SelectedLevel
        $text = "$($row.Time) $($row.Level) $($row.Source) $($row.Id) $($row.Summary) $($row.Details)"
        return $matchesLevel -and ($text.IndexOf($script:SearchText, [StringComparison]::OrdinalIgnoreCase) -ge 0)
    }
    $count = @($script:View).Count
    $script:Controls.CountText.Text = "$count of $($script:Rows.Count) records"
    $script:Controls.EmptyText.Visibility = if ($count -eq 0) { 'Visible' } else { 'Collapsed' }
}

function Set-QueryBusy {
    param ([bool]$Busy)
    foreach ($name in @('RefreshButton', 'Navigation', 'BigramBox')) {
        $script:Controls[$name].IsEnabled = -not $Busy
    }
    $script:Controls.LogBox.IsEnabled = -not $Busy -and $script:Controls.Navigation.SelectedItem.Tag -eq 'Events'
    $script:Controls.RefreshButton.Content = if ($Busy) { 'Loading...' } else { '_Refresh' }
}

function Start-RecordQuery {
    if ($null -ne $script:Worker) { return }
    $page = [string]$script:Controls.Navigation.SelectedItem.Tag
    $script:Controls.PageTitle.Text = [string]$script:Controls.Navigation.SelectedItem.Content
    $script:Controls.PageHint.Text = switch ($page) {
        'Products' { 'Visma-related products registered on this computer (32-bit and 64-bit).' }
        'Services' { 'Read-only service inventory. BIGRAM filters service names, not installed products or events.' }
        'Events' { "Newest $MaxEvents events in the selected channel, all providers. Search filters only the loaded records." }
    }
    $script:Rows.Clear()
    $script:Controls.DetailsBox.Text = 'Select a record to inspect its details.'
    Update-RecordFilter
    Set-QueryBusy $true
    $script:Controls.StatusText.Text = "Loading $($script:Controls.PageTitle.Text.ToLowerInvariant())..."
    try {
        $script:Worker = [PowerShell]::Create()
        [void]$script:Worker.AddScript($script:Query.ToString()).AddArgument($page).
            AddArgument($script:Controls.BigramBox.Text.Trim()).
            AddArgument([string]$script:Controls.LogBox.SelectedItem.Content).AddArgument($MaxEvents)
        $script:Pending = $script:Worker.BeginInvoke()
        $script:Timer.Start()
    }
    catch {
        if ($null -ne $script:Worker) { $script:Worker.Dispose() }
        $script:Worker = $null
        $script:Pending = $null
        Set-QueryBusy $false
        Show-UiError $_.Exception.Message
    }
}

$script:Timer = New-Object Windows.Threading.DispatcherTimer
$script:Timer.Interval = [TimeSpan]::FromMilliseconds(150)
$script:Timer.Add_Tick({
    if ($null -eq $script:Pending -or -not $script:Pending.IsCompleted) { return }
    $script:Timer.Stop()
    try {
        $results = $script:Worker.EndInvoke($script:Pending)
        if ($script:Worker.Streams.Error.Count -gt 0) {
            throw ($script:Worker.Streams.Error | Out-String)
        }
        foreach ($row in $results) { $script:Rows.Add($row) }
        $script:Controls.StatusText.Text = "Updated $(Get-Date -Format 'HH:mm:ss') | $env:COMPUTERNAME"
    }
    catch {
        $script:Rows.Clear()
        Show-UiError $_.Exception.Message
    }
    finally {
        $script:Worker.Dispose()
        $script:Worker = $null
        $script:Pending = $null
        Set-QueryBusy $false
        Update-RecordFilter
    }
})

$script:Controls.Navigation.Add_SelectionChanged({
    $script:Controls.SearchBox.Clear()
    $script:Controls.LevelBox.SelectedIndex = 0
    Start-RecordQuery
})
$script:Controls.RefreshButton.Add_Click({ Start-RecordQuery })
$script:Controls.LogBox.Add_SelectionChanged({
    if ($script:Controls.Navigation.SelectedItem.Tag -eq 'Events') { Start-RecordQuery }
})
$script:Controls.SearchBox.Add_TextChanged({ Update-RecordFilter })
$script:Controls.LevelBox.Add_SelectionChanged({ Update-RecordFilter })
$script:Controls.RecordsGrid.Add_SelectionChanged({
    $row = $script:Controls.RecordsGrid.SelectedItem
    $script:Controls.DetailsBox.Text = if ($null -ne $row) { [string]$row.Details } else { 'Select a record to inspect its details.' }
})
$script:Controls.CopyButton.Add_Click({
    if ($null -eq $script:Controls.RecordsGrid.SelectedItem) { return }
    try {
        [Windows.Clipboard]::SetText([string]$script:Controls.RecordsGrid.SelectedItem.Details)
        $script:Controls.StatusText.Text = 'Selected record details copied to clipboard'
    }
    catch { Show-UiError $_.Exception.Message }
})
$script:Controls.ExportButton.Add_Click({
    if (@($script:View).Count -eq 0) {
        [void][Windows.MessageBox]::Show($script:Window, 'There are no visible records to export.', 'VismaScript', 'OK', 'Information')
        return
    }
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Filter = 'CSV files (*.csv)|*.csv'
    $dialog.FileName = "VismaScript-$($script:Controls.Navigation.SelectedItem.Tag)-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
    if ($dialog.ShowDialog($script:Window) -eq $true) {
        try {
            $script:View | Select-Object Time, Level, Source, Id, Summary, Details |
                Export-Csv -LiteralPath $dialog.FileName -NoTypeInformation -Encoding UTF8
            $script:Controls.StatusText.Text = "Exported $(@($script:View).Count) records to $($dialog.FileName)"
        }
        catch { Show-UiError $_.Exception.Message }
    }
})
$script:Controls.FolderButton.Add_Click({
    try {
        $path = Join-Path $VismaPath 'Install\Backup'
        if (-not (Test-Path -LiteralPath $path -PathType Container)) { throw "Backup folder does not exist: $path" }
        Invoke-Item -LiteralPath $path
    }
    catch { Show-UiError $_.Exception.Message }
})
$script:Controls.LegacyButton.Add_Click({
    try {
        $path = Join-Path $PSScriptRoot 'CygateScript.ps1'
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Place CygateScript.ps1 next to this script to open the existing upgrade tools." }
        $answer = [Windows.MessageBox]::Show($script:Window,
            'Open the existing upgrade tools as administrator? Those tools can change this computer. Their normal access checks and prerequisites still apply.',
            'Open upgrade tools', 'YesNo', 'Warning')
        if ($answer -eq 'Yes') {
            $powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
            Start-Process -FilePath $powershell -Verb RunAs -ArgumentList "-NoProfile -STA -File `"$path`""
        }
    }
    catch { Show-UiError $_.Exception.Message }
})
$script:Controls.ThemeButton.Add_Click({
    $script:DarkTheme = -not $script:DarkTheme
    $colors = if ($script:DarkTheme) {
        @{ Canvas = '#171C24'; Surface = '#202733'; Ink = '#E5EAF1'; Muted = '#A4B1C4'; Line = '#364153'; Selection = '#29476E'; ErrorInk = '#FF9299'; WarningInk = '#F2CC75' }
    }
    else {
        @{ Canvas = '#F3F5F8'; Surface = '#FFFFFF'; Ink = '#202938'; Muted = '#586579'; Line = '#D8DFE9'; Selection = '#DFEBFC'; ErrorInk = '#C83D45'; WarningInk = '#996500' }
    }
    foreach ($key in $colors.Keys) {
        $script:Window.Resources[$key] = [Windows.Media.BrushConverter]::new().ConvertFromString($colors[$key])
    }
    $script:Controls.ThemeButton.Content = if ($script:DarkTheme) { '_Light theme' } else { '_Dark theme' }
})
$script:Window.Add_KeyDown({
    param ($sender, $eventArgs)
    if ($eventArgs.Key -eq 'F5') {
        Start-RecordQuery
        $eventArgs.Handled = $true
    }
})
$script:Window.Add_ContentRendered({ $script:Controls.Navigation.SelectedIndex = 0 })

try { [void]$script:Window.ShowDialog() }
finally {
    $script:Timer.Stop()
    if ($null -ne $script:Worker) {
        $script:Worker.Stop()
        $script:Worker.Dispose()
    }
}
