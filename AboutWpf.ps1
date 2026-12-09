function Show-About_psf
{
	param ([IntPtr]$OwnerHandle = [IntPtr]::Zero)

	Add-Type -AssemblyName PresentationFramework

	[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="About" Width="340" Height="200" MinWidth="300" MinHeight="180"
        WindowStartupLocation="CenterOwner" ShowInTaskbar="False" FontFamily="Segoe UI">
    <Grid Margin="24">
        <Grid.RowDefinitions>
            <RowDefinition Height="*" />
            <RowDefinition Height="Auto" />
        </Grid.RowDefinitions>
        <TextBlock HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="15">
            <Hyperlink x:Name="GithubLink">Github VismaScript</Hyperlink>
        </TextBlock>
        <Button Grid.Row="1" Content="_Close" IsCancel="True"
                HorizontalAlignment="Right" MinWidth="90" Padding="12,5" />
    </Grid>
</Window>
'@
	$reader = [System.Xml.XmlNodeReader]::new($xaml)
	try
	{
		$window = [Windows.Markup.XamlReader]::Load($reader)
	}
	finally
	{
		$reader.Close()
	}

	$link = $window.FindName('GithubLink')
	$link.Add_Click({ Start-Process 'https://github.com/DambergC/VismaScript' })

	$displayMode = Get-RegValue -RegPath 'HKLM:\SOFTWARE\Wow6432Node\Visma\TeliaCygate' -RegName DisplayModeScript
	if ($displayMode -eq 'Dark')
	{
		$window.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(32, 32, 32))
		$window.Foreground = [System.Windows.Media.Brushes]::LawnGreen
		$link.Foreground = [System.Windows.Media.Brushes]::LightSkyBlue
	}
	elseif ($displayMode -eq 'Light')
	{
		$window.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(203, 180, 230))
		$window.Foreground = [System.Windows.Media.Brushes]::Black
	}

	if ($OwnerHandle -ne [IntPtr]::Zero)
	{
		$interop = [System.Windows.Interop.WindowInteropHelper]::new($window)
		$interop.Owner = $OwnerHandle
	}
	else
	{
		$window.WindowStartupLocation = 'CenterScreen'
		$window.ShowInTaskbar = $true
	}

	[void]$window.ShowDialog()
}
