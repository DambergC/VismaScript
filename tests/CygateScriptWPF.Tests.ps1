#requires -Version 5.1
# Run with: powershell.exe -NoProfile -File .\tests\vismascriptWPF.Tests.ps1
$ErrorActionPreference = 'Stop'
$path = Join-Path (Split-Path $PSScriptRoot) 'CygateScriptWPF.ps1'
$tokens = $null
$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }

function Assert-True {
    param ([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

$queryAssignment = $ast.Find({
    param ($node)
    $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
        $node.Left.Extent.Text -eq '$script:Query'
}, $true)
$query = $queryAssignment.Right.Expression.ScriptBlock.GetScriptBlock()
$xamlAssignment = $ast.Find({
    param ($node)
    $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
        $node.Left.Extent.Text -eq '[xml]$xaml'
}, $true)
[xml]$markup = $xamlAssignment.Right.Expression.Value
$namespaces = New-Object System.Xml.XmlNamespaceManager $markup.NameTable
$namespaces.AddNamespace('x', 'http://schemas.microsoft.com/winfx/2006/xaml')
$names = @($markup.SelectNodes('//*[@x:Name]', $namespaces) | ForEach-Object { $_.GetAttribute('x:Name') })
Assert-True ($names.Count -eq @($names | Select-Object -Unique).Count) 'XAML control names must be unique.'
$navigationTags = @($markup.SelectNodes('//*[@Tag]', $namespaces) | ForEach-Object { $_.GetAttribute('Tag') })
foreach ($feature in @('File backup', 'Inventory', 'SQL Tools', 'Clean Up', 'Quick Fix Tools', 'Stop & Start', 'About')) {
    Assert-True ($feature -in $navigationTags) "Missing Cygate feature in navigation: $feature"
}
$controlReferences = [regex]::Matches($ast.Extent.Text, '\$script:Controls\.(\w+)') | ForEach-Object { $_.Groups[1].Value }
foreach ($name in $controlReferences) {
    Assert-True ($name -in $names) "Missing XAML control: $name"
}

function Test-Path { param ($Path) return $true }
function Get-ItemProperty {
    param ($Path)
    if ($Path -like '*WOW6432Node*') { return }
    @(
        [pscustomobject]@{ DisplayName = 'Personec P'; DisplayVersion = '1.2'; Publisher = 'Visma'; InstallLocation = 'D:\Visma' }
        [pscustomobject]@{ DisplayName = 'Other app'; DisplayVersion = '2.0'; Publisher = 'Other'; InstallLocation = 'C:\Other' }
    )
}
$products = @(& $query 'Products' '' 'Application' 500)
Assert-True ($products.Count -eq 1 -and $products[0].Id -eq '1.2') 'Inventory must include Visma products and exclude unrelated apps.'
Assert-True ($products[0].Details -like '*D:\Visma*') 'Product details must include the installation path.'

function Get-CimInstance {
    param ($ClassName)
    @(
        [pscustomobject]@{ Name = 'PBSScheduler_AB'; DisplayName = 'Scheduler AB'; State = 'Running'; StartMode = 'Auto'; StartName = 'LocalSystem'; PathName = 'D:\Visma\service.exe' }
        [pscustomobject]@{ Name = 'PBSScheduler_CD'; DisplayName = 'Scheduler CD'; State = 'Stopped'; StartMode = 'Manual'; StartName = 'LocalSystem'; PathName = 'D:\Visma\service.exe' }
        [pscustomobject]@{ Name = 'Other'; DisplayName = 'Other service'; State = 'Running'; StartMode = 'Auto'; StartName = 'LocalSystem'; PathName = 'C:\Other.exe' }
    )
}
$services = @(& $query 'Services' '' 'Application' 500)
Assert-True ($services.Count -eq 2) 'Service inventory must exclude unrelated services.'
$services = @(& $query 'Services' 'ab' 'Application' 500)
Assert-True ($services.Count -eq 1 -and $services[0].Id -eq 'PBSScheduler_AB') 'BIGRAM must match case-insensitively.'
$services = @(& $query 'Services' '[AB]' 'Application' 500)
Assert-True ($services.Count -eq 0) 'BIGRAM must be literal, not a regular expression.'

$script:EventMode = 'Normal'
function Get-WinEvent {
    [CmdletBinding()]
    param ($FilterHashtable, $MaxEvents)
    if ($script:EventMode -eq 'Empty') {
        $record = New-Object System.Management.Automation.ErrorRecord (
            [Exception]::new('No events'), 'NoMatchingEventsFound',
            [System.Management.Automation.ErrorCategory]::ObjectNotFound, $null)
        $PSCmdlet.ThrowTerminatingError($record)
    }
    if ($script:EventMode -eq 'Denied') { throw 'Access denied to event channel' }
    Assert-True ($FilterHashtable.LogName -eq 'System' -and $MaxEvents -eq 17) 'The event channel and limit must reach Get-WinEvent.'
    $event = [pscustomobject]@{
        Level = 2; Message = "First line`r`nSecond line"; TimeCreated = [datetime]'2026-01-01'
        ProviderName = 'Visma'; Id = 42; LogName = 'System'; MachineName = 'TEST'
    }
    $event | Add-Member -MemberType ScriptMethod -Name ToXml -Value { '<Event />' }
    $event
    $eventWithoutMessage = $event.PSObject.Copy()
    $eventWithoutMessage.Message = $null
    $eventWithoutMessage.Level = 0
    $eventWithoutMessage
}
$events = @(& $query 'Events' '' 'System' 17)
Assert-True ($events.Count -eq 2 -and $events[0].Level -eq 'Error') 'Numeric event levels must map to stable filter labels.'
Assert-True ($events[0].Summary -eq 'First line Second line') 'Event summaries must stay on one line.'
Assert-True ($events[0].Details -like '*<Event />*') 'Details must preserve event XML.'
Assert-True ($events[1].Summary -like 'No provider description*') 'Missing provider descriptions must be explained.'
Assert-True ($events[1].Level -eq 'Information') 'Unspecified event levels must remain visible as information.'
$script:EventMode = 'Empty'
Assert-True (@(& $query 'Events' '' 'System' 17).Count -eq 0) 'Empty logs must return no rows, not an error.'
$script:EventMode = 'Denied'
$denied = $false
try { & $query 'Events' '' 'System' 17 }
catch { $denied = $_.Exception.Message -like '*Access denied*' }
Assert-True $denied 'Event access failures must propagate to the UI.'

foreach ($mode in @('Empty', 'Denied')) {
    $worker = [PowerShell]::Create()
    try {
        $mock = "function Get-WinEvent { $((Get-Command Get-WinEvent).Definition) }"
        [void]$worker.AddScript("`$script:EventMode = '$mode'; $mock")
        [void]$worker.AddStatement().AddScript($query.ToString()).AddArgument('Events').
            AddArgument('').AddArgument('System').AddArgument(17)
        $pending = $worker.BeginInvoke()
        $failed = $false
        try { $output = @($worker.EndInvoke($pending)) }
        catch { $failed = $true }
        if ($mode -eq 'Empty') {
            Assert-True (-not $failed -and $worker.Streams.Error.Count -eq 0 -and $output.Count -eq 0) 'An empty log must not poison the background error stream.'
        }
        else {
            Assert-True ($failed -or $worker.Streams.Error.Count -gt 0) 'Background access failures must remain observable.'
        }
    }
    finally { $worker.Dispose() }
}

$filterAssignment = $ast.Find({
    param ($node)
    $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
        $node.Left.Extent.Text -eq '$script:View.Filter'
}, $true)
$filter = $filterAssignment.Right.Expression.Child.ScriptBlock.GetScriptBlock()
$script:SelectedLevel = 'All levels / states'
$script:SearchText = 'second LINE'
Assert-True (& $filter $events[0]) 'Search must be case-insensitive and include details.'
$script:SelectedLevel = 'Warning'
Assert-True (-not (& $filter $events[0])) 'Level and search filters must be combined.'
$script:SelectedLevel = 'Error'
$script:SearchText = '['
Assert-True (-not (& $filter $events[0])) 'Search must treat regex metacharacters literally.'
$script:SearchText = ''
Assert-True (& $filter $events[0]) 'An empty search must include rows matching the selected level.'

Write-Output 'PASS: PowerShell syntax, XAML structure, inventory, BIGRAM filtering, event queries, background errors, and search filters.'
