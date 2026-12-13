# Gui.Tests.ps1
# Opens the real window from the bundled install.ps1 and drives it. Nothing is downloaded or installed:
# the deployment engine is replaced by a stub that records what it was asked to do.

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$script:Passed = 0
$script:Failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) { $script:Passed++; Write-Host "  [PASS] $Message" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  [FAIL] $Message" -ForegroundColor Red }
}

# Load exactly what users run, minus its last line that opens the window
$bundle = [System.IO.File]::ReadAllText((Join-Path $root 'install.ps1'))
$launch = 'Start-OfficeInstallerGui -XamlContent $EmbeddedMainWindowXaml'
Assert-True ($bundle.TrimEnd().EndsWith($launch)) 'install.ps1 ends by opening the window'
Assert-True ($bundle -notmatch '[^\x00-\x7F]') 'install.ps1 is pure ASCII'
. ([scriptblock]::Create($bundle.Substring(0, $bundle.LastIndexOf($launch))))

function Test-IsAdministrator { return $true }
function Get-OfficeInstallerDefaultLanguage { return 'en' }
$script:LegacyCopy = ''
function Find-LegacyOfficeSource { param($VersionId, $Folders) return $script:LegacyCopy }
function Invoke-OfficeDeployment {
    param($Engine, $XmlContent, $Mode, $MsiSetupPath, $WorkDir, $Architecture, $ServicePack, [scriptblock]$LogCallback)
    & $LogCallback "stub engine=$Engine mode=$Mode"
    Start-Sleep -Milliseconds 600
    if ($XmlContent -match 'ja-jp') { throw 'Simulated failure' }
    if ($XmlContent -match 'ko-kr') { return 17002 }
    return 0
}

Write-Host 'Running GUI tests...' -ForegroundColor Cyan

# Every text the user can see needs a Hebrew version
$hebrew = Get-OfficeInstallerHebrew
$needed = @()
[xml]$layout = $EmbeddedMainWindowXaml
foreach ($name in 'Text', 'Content', 'Header', 'Tag', 'ToolTip', 'AutomationProperties.Name') {
    $needed += $layout.SelectNodes("//@*[name()='$name']") | ForEach-Object { $_.Value } | Where-Object { $_ -notmatch '^\{' }
}
$ast = [System.Management.Automation.Language.Parser]::ParseInput($bundle, [ref]$null, [ref]$null)
$needed += $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.CommandElements[0].Extent.Text -in '$t', '$ask' }, $true) |
    ForEach-Object { $_.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -ne 'BareWord' }, $true) } | ForEach-Object { $_.Value }
$needed += (Get-OfficeLanguagesCatalog).Name + (Get-OfficeUpdateChannels).Name
$same = ', ', 'Dark', 'Question', 'Warning', 'he', 'Office 2024', 'Install Office 2024', '2 selected', 'XXXXX-XXXXX-XXXXX-XXXXX-XXXXX'
$missing = @($needed | Sort-Object -Unique | Where-Object { $_ -notin $same -and -not $hebrew.ContainsKey($_) })
Assert-True ($needed.Count -gt 100 -and $missing.Count -eq 0) "Every text has a Hebrew version$(if ($missing) { ': missing ' + ($missing -join ' | ') })"
Assert-True ((ConvertTo-OfficeInstallerText -Message 'There is no setup.exe in D:\x.' -Strings $hebrew) -match '[\u0590-\u05FF].*D:\\x') 'Engine messages are translated with their values'
Start-OfficeInstallerGui -XamlContent $EmbeddedMainWindowXaml -OnLoaded {
    param($window, $controls, $state)

    $settle = {
        param([int]$Ms = 60)
        $frame = [System.Windows.Threading.DispatcherFrame]::new()
        $wait = [System.Windows.Threading.DispatcherTimer]::new()
        $wait.Interval = [TimeSpan]::FromMilliseconds($Ms)
        $wait.Tag = $frame
        $wait.Add_Tick({ param($s, $e) $s.Stop(); $s.Tag.Continue = $false })
        $wait.Start()
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    }
    $click = {
        param($Control)
        # OnClick toggles check boxes and raises Click, the same as a mouse or the keyboard
        [void]$Control.GetType().GetMethod('OnClick', [System.Reflection.BindingFlags]'Instance,NonPublic').Invoke($Control, $null)
    }
    $xml = { [xml]$controls.TxtXmlPreview.Text }
    $finish = {
        $limit = (Get-Date).AddSeconds(15)
        while ($state.IsRunning -and (Get-Date) -lt $limit) { & $settle 100 }
        Assert-True (-not $state.IsRunning) 'Run ends and the window is usable again'
    }

    try {
        $doc = & $xml
        Assert-True ($doc.Configuration.Add.Product.ID -eq 'ProPlus2024Volume') 'Opens on Office 2024'
        Assert-True (($doc.Configuration.Add.Product.Language.ID -join ',') -eq 'he-il,en-us') 'Hebrew comes first by default'
        $nativeName = -join [char[]](0x5E2, 0x5D1, 0x5E8, 0x5D9, 0x5EA)
        Assert-True ($state.LangCheckBoxes['he-il'].Tag.NativeName -eq $nativeName) 'Native language names survive bundling'

        $controls.CmbPrimaryLang.SelectedIndex = 1
        Assert-True (((& $xml).Configuration.Add.Product.Language.ID -join ',') -eq 'en-us,he-il') 'Display language moves to the front'

        & $click $state.AppCheckBoxes['Word']
        Assert-True ((& $xml).Configuration.Add.Product.ExcludeApp.ID -contains 'Word') 'Turning a tile off excludes the app'
        & $click $controls.BtnAppsNone
        Assert-True (-not $controls.BtnInstall.IsEnabled -and $controls.TxtStatus.Text -match 'app') 'No apps: install is blocked and says why'
        & $click $controls.BtnAppsAll
        Assert-True ($controls.BtnInstall.IsEnabled) 'Select all: install is available'
        & $click $controls.BtnLangClear
        Assert-True (-not $controls.BtnInstall.IsEnabled -and $controls.TxtStatus.Text -match 'language') 'No language: install is blocked and says why'

        $controls.TxtLangSearch.Text = 'hebrew'
        Assert-True (@($state.LangCheckBoxes.Values | Where-Object Visibility -eq 'Visible').Count -eq 1) 'Language search filters the list'
        $controls.TxtLangSearch.Text = 'zzz'
        Assert-True ($controls.TxtLangEmpty.Visibility -eq 'Visible') 'Language search says when nothing matches'

        & $click $controls.BtnReset
        Assert-True ($controls.BtnInstall.IsEnabled -and $controls.TxtLangCount.Text -eq '2 selected') 'Start over restores the defaults'

        $controls.TxtProductKey.Text = 'ABC'
        Assert-True (-not $controls.BtnInstall.IsEnabled) 'Incomplete product key is caught'
        $controls.TxtProductKey.Text = 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE'
        Assert-True ((& $xml).Configuration.Add.Product.PIDKEY -eq 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE') 'Product key reaches the file'

        # Every version and edition must produce a valid file with the right channel
        for ($v = 0; $v -lt $controls.LstVersion.Items.Count; $v++) {
            $controls.LstVersion.SelectedIndex = $v
            $ver = $controls.LstVersion.SelectedItem
            $ok = $true
            for ($e = 0; $e -lt $controls.CmbEdition.Items.Count; $e++) {
                $controls.CmbEdition.SelectedIndex = $e
                $ed = $controls.CmbEdition.SelectedItem
                $c = (& $xml).Configuration
                foreach ($box in $controls.CmbEdition, $controls.CmbChannel, $controls.CmbVisio, $controls.CmbProject) {
                    $ok = $ok -and @($box.Items | Where-Object { -not $_.Label }).Count -eq 0
                }
                if ($ver.Engine -eq 'MSI') { $ok = $ok -and $c.Product -eq $ed.ProductId }
                else {
                    if ($controls.CmbVisio.Items.Count -gt 1) { $controls.CmbVisio.SelectedIndex = 1 }
                    $c = (& $xml).Configuration
                    $ids = @($c.Add.Product | ForEach-Object { $_.ID })
                    $ok = $ok -and $ids[0] -eq $ed.ProductId -and $ids.Count -eq 2
                    if ($ed.ProductId -match '20\d\d(Volume|Retail)$') { $ok = $ok -and $ids[1].EndsWith($Matches[1]) }
                    if ($ver.Engine -eq 'ODT') { $ok = $ok -and $c.Add.Channel -eq $ed.Channel }
                }
            }
            Assert-True $ok "$($ver.ProductName): all $($controls.CmbEdition.Items.Count) editions give a matching file"
        }

        # Last one is Office 2007
        Assert-True ($controls.MsiSourcePanel.Visibility -eq 'Visible' -and -not $controls.BtnInstall.IsEnabled) 'Office 2007 asks for setup.exe'
        $controls.TxtMsiPath.Text = (Get-Process -Id $PID).Path
        Assert-True ($controls.BtnInstall.IsEnabled -and -not $controls.BtnDownloadOnly.IsEnabled) 'Office 2007 can install, not download'

        $script:LegacyCopy = (Get-Process -Id $PID).Path
        $controls.LstVersion.SelectedIndex = 6
        Assert-True ($controls.TxtMsiPath.Text -eq $script:LegacyCopy -and $controls.BtnInstall.IsEnabled -and $controls.MsiTitle.Text -match '^Found') 'Office 2010 finds the copy by itself'
        Assert-True ($controls.ChkServicePack.IsEnabled -and $controls.ChkServicePack.IsChecked) 'Office 2010 gets Service Pack 2 by default'

        & $click $controls.BtnReset
        $before = $window.Resources['Canvas'].Color
        & $click $controls.BtnTheme
        Assert-True ($window.Resources['Canvas'].Color -ne $before) 'Theme button switches colours'

        $fileBefore = $controls.TxtXmlPreview.Text
        $controls.LstVersion.SelectedIndex = 0
        $controls.CmbChannel.SelectedIndex = 1
        & $click $controls.BtnLanguage
        Assert-True ($controls.RootGrid.FlowDirection -eq 'RightToLeft' -and $controls.TabApps.Header -match '[\u0590-\u05FF]' -and $controls.BtnInstall.Content -match '[\u0590-\u05FF]') 'Hebrew turns the window right to left'
        Assert-True ($controls.LstVersion.SelectedIndex -eq 0 -and (& $xml).Configuration.Add.Channel -eq 'MonthlyEnterprise') 'Switching language keeps the choices'
        & $click $controls.BtnReset
        Assert-True ($controls.TxtXmlPreview.Text -eq $fileBefore) 'The configuration file is the same in Hebrew'
        & $click $controls.BtnAppsNone
        Assert-True ($controls.TxtStatus.Text -eq $hebrew['Choose at least one app.']) 'Problems are explained in Hebrew'
        & $click $controls.BtnReset
        & $click $controls.BtnLanguage
        Assert-True ($controls.RootGrid.FlowDirection -eq 'LeftToRight' -and $controls.TabApps.Header -eq 'Apps') 'English comes back'

        & $click $controls.BtnRansomware
        Assert-True ($controls.LicensePanel.Visibility -eq 'Collapsed') 'The license note can be dismissed'

        & $click $controls.BtnInstall
        Assert-True ($state.IsRunning -and -not $controls.BtnInstall.IsEnabled -and $controls.Progress.Visibility -eq 'Visible') 'Install shows progress and locks the button'
        & $finish
        & $settle 600
        Assert-True ($controls.TxtLog.Text -match 'mode=Configure' -and $controls.TxtStatus.Text -eq 'Office 2024 is installed.') 'Success is reported'
        Assert-True (([regex]::Matches($controls.TxtLog.Text, 'Finished\.')).Count -eq 1) 'Success is reported once'

        & $click $controls.BtnDownloadOnly
        & $finish
        Assert-True ($controls.TxtLog.Text -match 'mode=Download' -and $controls.TxtStatus.Text -match '^Downloaded to ') 'Download only says where the files are'

        & $click $state.LangCheckBoxes['ko-kr']
        & $click $controls.BtnInstall
        & $finish
        Assert-True ($controls.TxtStatus.Text -match '17002') 'Setup error code is shown'

        & $click $state.LangCheckBoxes['ja-jp']
        & $click $controls.BtnInstall
        & $finish
        Assert-True ($controls.TxtStatus.Text -eq 'Simulated failure' -and $controls.BtnInstall.IsEnabled) 'Failure is shown and can be retried'
    }
    catch { Assert-True $false "Unexpected error: $_ $($_.ScriptStackTrace)" }
    finally { $state.IsRunning = $false; $window.Close() }
}

Write-Host "`nSummary: $script:Passed passed, $script:Failed failed." -ForegroundColor Cyan
if ($script:Failed -gt 0) { exit 1 }
