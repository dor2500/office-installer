# GuiController.ps1
# Controls the WPF GUI, binds catalog data, updates the summary and XML preview, and runs deployment in a background runspace.

function Get-OfficeInstallerPalette {
    param([bool]$Dark)

    if ($Dark) {
        return @{
            Canvas = '#252423'; Surface = '#2F2E2D'; Field = '#1B1A19'; Hover = '#3B3A39'; Line = '#484644'; LineStrong = '#8A8886'
            Ink = '#F3F2F1'; InkHover = '#D2D0CE'; OnInk = '#1B1A19'; Muted = '#BEBBB8'; Good = '#7FD18B'; Warn = '#F2C661'; Bad = '#FF9F94'
        }
    }
    return @{
        Canvas = '#F3F2F1'; Surface = '#FFFFFF'; Field = '#FFFFFF'; Hover = '#E6E4E2'; Line = '#D2D0CE'; LineStrong = '#7A7876'
        Ink = '#201F1E'; InkHover = '#3B3A39'; OnInk = '#FFFFFF'; Muted = '#5A5856'; Good = '#0E6B2B'; Warn = '#7A4F00'; Bad = '#A4262C'
    }
}

function Test-SystemDarkTheme {
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
        return (Get-ItemProperty -Path $key -Name AppsUseLightTheme -ErrorAction Stop).AppsUseLightTheme -eq 0
    }
    catch { return $false }
}

function Set-WindowTitleBarTheme {
    # Colours the native title bar to match. Windows versions without support simply keep the default one.
    param([object]$Window, [bool]$Dark)
    try {
        if (-not ('OfficeInstaller.Dwm' -as [type])) {
            Add-Type -Namespace OfficeInstaller -Name Dwm -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);'
        }
        $hwnd = [System.Windows.Interop.WindowInteropHelper]::new($Window).Handle
        if ($hwnd -eq [IntPtr]::Zero) { return }
        $value = [int]$Dark
        [void][OfficeInstaller.Dwm]::DwmSetWindowAttribute($hwnd, 20, [ref]$value, 4)
    }
    catch { Write-Verbose $_.Exception.Message }
}

function Start-OfficeInstallerGui {
    [CmdletBinding()]
    param(
        [string]$XamlContent,

        # Runs once the window is on screen with ($window, $controls, $state). Used by tests and by docs/capture-screenshots.ps1.
        [scriptblock]$OnLoaded
    )

    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

    if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
        [System.Windows.MessageBox]::Show(
            'PowerShell must be running in STA mode to display the GUI. Please run powershell.exe -STA.',
            'Office Installer', 'OK', 'Warning'
        ) | Out-Null
        return
    }

    if ([string]::IsNullOrWhiteSpace($XamlContent)) {
        $XamlContent = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'MainWindow.xaml'))
    }

    [xml]$xmlDoc = $XamlContent
    $window = [Windows.Markup.XamlReader]::Load([System.Xml.XmlNodeReader]::new($xmlDoc))

    $controls = @{}
    foreach ($node in $xmlDoc.SelectNodes("//*[@*[local-name()='Name']]")) {
        $name = $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
        if ($name) {
            $found = $window.FindName($name)
            if ($found) { $controls[$name] = $found }
        }
    }

    # Fit small or heavily scaled screens
    $work = [System.Windows.SystemParameters]::WorkArea
    $window.MinHeight = [Math]::Min($window.MinHeight, $work.Height)
    $window.MinWidth = [Math]::Min($window.MinWidth, $work.Width)
    $window.Height = [Math]::Min($window.Height, $work.Height)
    $window.Width = [Math]::Min($window.Width, $work.Width)

    $versions = Get-OfficeVersionsCatalog
    $apps = Get-OfficeAppsCatalog
    $languages = Get-OfficeLanguagesCatalog

    $state = [hashtable]::Synchronized(@{
        AppCheckBoxes  = [ordered]@{}
        LangCheckBoxes = [ordered]@{}
        Dark           = (Test-SystemDarkTheme)
        Suspend        = $false
        IsRunning      = $false
        LogQueue       = [System.Collections.Concurrent.ConcurrentQueue[string]]::new()
        ExitCode       = $null
        Error          = $null
        Completed      = $false
        Mode           = ''
        Started        = $null
        Job            = $null
    })

    $brushes = [System.Windows.Media.BrushConverter]::new()

    #region Theme
    $applyTheme = {
        $palette = Get-OfficeInstallerPalette -Dark $state.Dark
        foreach ($key in $palette.Keys) {
            $window.Resources[$key] = $brushes.ConvertFromString($palette[$key])
        }
        $controls.BtnTheme.Content = if ($state.Dark) { 'Light theme' } else { 'Dark theme' }
        Set-WindowTitleBarTheme -Window $window -Dark $state.Dark
    }
    $controls.BtnTheme.Add_Click({
        $state.Dark = -not $state.Dark
        & $applyTheme
    })
    $window.Add_SourceInitialized({ & $applyTheme })
    #endregion

    #region Status
    $setStatus = {
        param([string]$Text, [string]$Tone = 'Muted')
        $controls.TxtStatus.Text = $Text
        $controls.TxtStatus.Visibility = if ($Text) { 'Visible' } else { 'Collapsed' }
        $controls.TxtStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $Tone)
    }
    $appendLog = {
        param([string]$Msg)
        $controls.TxtLog.AppendText("[$((Get-Date).ToString('HH:mm:ss'))] $Msg`r`n")
        $controls.TxtLog.ScrollToEnd()
    }
    #endregion

    #region Administrator rights
    if (-not (Test-IsAdministrator)) { $controls.AdminPanel.Visibility = 'Visible' }

    $controls.BtnElevate.Add_Click({
        # From disk: run the same file again. From `irm | iex`: run the same command again.
        $target = if ($PSCommandPath -and (Split-Path $PSCommandPath -Leaf) -eq 'install.ps1') {
            '-File "{0}"' -f $PSCommandPath
        }
        else {
            '-Command "irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex"'
        }
        try {
            Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA $target" -Verb RunAs
            $window.Close()
        }
        catch {
            & $setStatus 'Windows did not grant administrator rights. Nothing has changed.' 'Warn'
        }
    })
    #endregion

    #region Fill lists
    foreach ($v in $versions) {
        $text = 'Subscription'
        $ended = $false
        if ($v.SupportEnds) {
            $end = [datetime]::ParseExact($v.SupportEnds, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)
            $ended = $end -lt (Get-Date)
            $text = if ($ended) { "Support ended $($end.Year)" } else { "Supported to $($end.Year)" }
        }
        $v | Add-Member -NotePropertyName SupportText -NotePropertyValue $text -Force
        $v | Add-Member -NotePropertyName SupportEnded -NotePropertyValue $ended -Force
        [void]$controls.LstVersion.Items.Add($v)
    }
    foreach ($name in 'CmbEdition', 'CmbChannel', 'CmbVisio', 'CmbProject', 'CmbPrimaryLang') {
        $controls[$name].DisplayMemberPath = 'Name'
    }

    foreach ($app in $apps) {
        $cb = [System.Windows.Controls.CheckBox]::new()
        $cb.Style = $window.FindResource('AppTile')
        $cb.Background = $brushes.ConvertFromString($app.Color)
        $cb.DataContext = $app
        $cb.Tag = $app
        $cb.ToolTip = $app.Name
        $cb.IsChecked = $app.DefaultSelected
        [System.Windows.Automation.AutomationProperties]::SetName($cb, $app.Name)
        $state.AppCheckBoxes[$app.Id] = $cb
        [void]$controls.AppsPanel.Children.Add($cb)
    }

    foreach ($lang in $languages) {
        $native = [System.Windows.Controls.TextBlock]::new()
        $native.Text = $lang.NativeName
        $native.FontSize = 14
        $english = [System.Windows.Controls.TextBlock]::new()
        $english.Text = $lang.Name
        $english.Style = $window.FindResource('Hint')
        $stack = [System.Windows.Controls.StackPanel]::new()
        [void]$stack.Children.Add($native)
        [void]$stack.Children.Add($english)

        $cb = [System.Windows.Controls.CheckBox]::new()
        $cb.Content = $stack
        $cb.Tag = $lang
        $cb.ToolTip = $lang.Code
        $cb.IsChecked = $lang.DefaultSelected
        [System.Windows.Automation.AutomationProperties]::SetName($cb, $lang.Name)
        $state.LangCheckBoxes[$lang.Code] = $cb
        [void]$controls.LanguagesPanel.Children.Add($cb)
    }
    #endregion

    #region Reading the current choices
    $getSelectedApps = {
        @($state.AppCheckBoxes.Values | Where-Object { $_.IsChecked -and $_.Visibility -eq 'Visible' } | ForEach-Object { $_.Tag })
    }

    # The first language in the file decides which language Office opens in, so the chosen one goes first
    $getSelectedLanguages = {
        $picked = @($state.LangCheckBoxes.Values | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
        $primary = $controls.CmbPrimaryLang.SelectedItem
        if ($primary) { $picked = @($picked | Where-Object { $_.Code -eq $primary.Code }) + @($picked | Where-Object { $_.Code -ne $primary.Code }) }
        $picked
    }

    $buildXmlFromUi = {
        $ver = $controls.LstVersion.SelectedItem
        $ed = $controls.CmbEdition.SelectedItem
        if (-not $ver -or -not $ed) { return '' }

        $selectedApps = @(& $getSelectedApps | ForEach-Object { $_.Id })
        $excluded = @($apps | Where-Object { $selectedApps -notcontains $_.Id } | ForEach-Object { $_.OdtExcludeId })
        $langs = @(& $getSelectedLanguages | ForEach-Object { $_.Code })
        if ($langs.Count -eq 0) { $langs = @('en-us') }

        $params = @{
            Engine               = $ver.Engine
            ProductId            = $ed.ProductId
            Architecture         = $(if ($controls.RbArch32.IsChecked) { '32' } else { '64' })
            Channel              = $(if ($controls.CmbChannel.SelectedItem) { $controls.CmbChannel.SelectedItem.Id } else { $ver.DefaultChannel })
            Languages            = $langs
            ExcludedAppIds       = $excluded
            VisioProductId       = $(if ($controls.CmbVisio.SelectedItem) { $controls.CmbVisio.SelectedItem.ProductId } else { '' })
            ProjectProductId     = $(if ($controls.CmbProject.SelectedItem) { $controls.CmbProject.SelectedItem.ProductId } else { '' })
            IncludeProofingTools = [bool]$controls.ChkProofingTools.IsChecked
            AcceptEula           = [bool]$controls.ChkAcceptEula.IsChecked
            SilentInstall        = [bool]$controls.ChkSilentInstall.IsChecked
            RemoveMsi            = [bool]$controls.ChkRemoveMsi.IsChecked
            EnableUpdates        = [bool]$controls.ChkEnableUpdates.IsChecked
            ProductKey           = $controls.TxtProductKey.Text
            SourcePath           = $controls.TxtSourcePath.Text
            CompanyName          = $controls.TxtCompanyName.Text
        }
        New-OfficeConfigurationXml @params
    }

    # Returns what still has to be fixed before setup can run, or an empty string
    $getProblem = {
        if (@(& $getSelectedApps).Count -eq 0) { return 'Choose at least one app.' }
        if (@(& $getSelectedLanguages).Count -eq 0) { return 'Choose at least one language.' }
        $key = $controls.TxtProductKey.Text.Trim()
        if ($key -and $key -notmatch '^[A-Z0-9]{5}(-?[A-Z0-9]{5}){4}$') { return 'The product key needs five groups of five characters.' }
        if ($controls.LstVersion.SelectedItem.Engine -eq 'MSI') {
            $path = $controls.TxtMsiPath.Text.Trim().Trim('"')
            if (-not $path) { return 'Choose your own Office disc, ISO or setup.exe.' }
            if (-not (Test-Path -LiteralPath $path)) { return 'There is no file at that path.' }
        }
        return ''
    }
    #endregion

    #region Summary and preview
    $refreshActions = {
        if ($state.IsRunning) { return }
        $problem = & $getProblem
        $controls.BtnInstall.IsEnabled = -not $problem
        $controls.BtnDownloadOnly.IsEnabled = (-not $problem -and $controls.LstVersion.SelectedItem.Engine -ne 'MSI')
        & $setStatus $problem 'Warn'
    }

    $refreshPreview = {
        if ($state.Suspend) { return }
        $ver = $controls.LstVersion.SelectedItem
        $ed = $controls.CmbEdition.SelectedItem
        if (-not $ver -or -not $ed) { return }

        # Display language list follows the ticked languages
        $state.Suspend = $true
        $picked = @($state.LangCheckBoxes.Values | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
        $previous = $controls.CmbPrimaryLang.SelectedItem
        $controls.CmbPrimaryLang.Items.Clear()
        foreach ($l in $picked) { [void]$controls.CmbPrimaryLang.Items.Add($l) }
        if ($previous -and $picked.Code -contains $previous.Code) { $controls.CmbPrimaryLang.SelectedItem = $previous }
        elseif ($picked.Count -gt 0) { $controls.CmbPrimaryLang.SelectedIndex = 0 }
        $controls.CmbPrimaryLang.IsEnabled = $picked.Count -gt 0
        $state.Suspend = $false
        $controls.TxtLangCount.Text = "$($picked.Count) selected"

        $controls.SumVersion.Text = $ver.ProductName
        $bits = if ($controls.RbArch32.IsChecked) { '32-bit' } else { '64-bit' }
        $controls.SumEdition.Text = if ($ver.Engine -eq 'MSI') { $ed.Name } else { "$($ed.Name), $bits" }

        $controls.SumApps.Children.Clear()
        $selectedApps = @(& $getSelectedApps)
        foreach ($app in $selectedApps) {
            $letter = [System.Windows.Controls.TextBlock]::new()
            $letter.Text = $app.Letter
            $letter.Foreground = [System.Windows.Media.Brushes]::White
            $letter.FontSize = 15
            $letter.FontWeight = 'SemiBold'
            $letter.HorizontalAlignment = 'Center'
            $letter.VerticalAlignment = 'Center'
            $chip = [System.Windows.Controls.Border]::new()
            $chip.Width = 30
            $chip.Height = 30
            $chip.CornerRadius = [System.Windows.CornerRadius]::new(4)
            $chip.Margin = [System.Windows.Thickness]::new(0, 0, 5, 5)
            $chip.Background = $brushes.ConvertFromString($app.Color)
            $chip.ToolTip = $app.Name
            $chip.Child = $letter
            [void]$controls.SumApps.Children.Add($chip)
        }

        $langNames = @(& $getSelectedLanguages | ForEach-Object { $_.Name })
        $controls.SumLanguages.Text = if ($langNames.Count -eq 0) { 'No language yet' }
            elseif ($langNames.Count -le 4) { $langNames -join ', ' }
            else { "$(($langNames | Select-Object -First 3) -join ', ') and $($langNames.Count - 3) more" }

        $addOns = @()
        if ($ver.Engine -ne 'MSI') {
            foreach ($box in $controls.CmbVisio, $controls.CmbProject) {
                if ($box.SelectedItem -and $box.SelectedItem.ProductId) { $addOns += $box.SelectedItem.Name }
            }
        }
        $controls.SumAddOns.Text = if ($addOns) { "With $($addOns -join ' and ')" } else { '' }
        $controls.SumAddOns.Visibility = if ($addOns) { 'Visible' } else { 'Collapsed' }

        $controls.SumSupport.Text = "Microsoft no longer sends security updates for $($ver.ProductName)."
        $controls.SumSupport.Visibility = if ($ver.SupportEnded) { 'Visible' } else { 'Collapsed' }
        $controls.BtnInstall.Content = "Install $($ver.ProductName)"

        $controls.TxtXmlPreview.Text = & $buildXmlFromUi
        & $refreshActions
    }
    #endregion

    #region Office 2007 and 2010
    $findLegacyCopy = {
        $ver = $controls.LstVersion.SelectedItem
        $window.Cursor = [System.Windows.Input.Cursors]::Wait
        try { $found = Find-LegacyOfficeSource -VersionId $ver.Id } finally { $window.Cursor = $null }
        $controls.TxtMsiPath.Text = $found
        if ($found) {
            $controls.MsiTitle.Text = "Found your copy of $($ver.ProductName)"
            $controls.MsiHint.Text = 'Setup will run from here. You can choose a different one.'
        }
        else {
            $controls.MsiTitle.Text = "$($ver.ProductName) installs from your own copy"
            $controls.MsiHint.Text = 'Microsoft no longer offers it for download. Insert the disc, or put the ISO in Downloads, then search again.'
        }
    }
    $controls.BtnFindMsi.Add_Click({ & $findLegacyCopy })
    #endregion

    #region Version and edition
    $fillCombo = {
        param($Combo, $Items, [string]$KeepId, [string]$IdProperty)
        $Combo.Items.Clear()
        foreach ($item in $Items) { [void]$Combo.Items.Add($item) }
        if ($Combo.Items.Count -eq 0) { return }
        $Combo.SelectedIndex = 0
        foreach ($item in $Combo.Items) {
            if ($KeepId -and $item.$IdProperty -eq $KeepId) { $Combo.SelectedItem = $item; break }
        }
    }

    $onEditionChanged = {
        $ver = $controls.LstVersion.SelectedItem
        $ed = $controls.CmbEdition.SelectedItem
        if (-not $ver -or -not $ed) { return }

        $available = Get-OfficeAvailableAppIds -VersionId $ver.Id -ProductId $ed.ProductId
        foreach ($cb in $state.AppCheckBoxes.Values) {
            $cb.Visibility = if ($available -contains $cb.Tag.Id) { 'Visible' } else { 'Collapsed' }
        }
        $wasSuspended = $state.Suspend
        $state.Suspend = $true
        & $fillCombo $controls.CmbChannel @(Get-OfficeEditionChannels -Engine $ver.Engine -Edition $ed) $ed.Channel 'Id'
        $controls.CmbChannel.IsEnabled = $controls.CmbChannel.Items.Count -gt 1

        $visio = $controls.CmbVisio.SelectedItem
        $project = $controls.CmbProject.SelectedItem
        & $fillCombo $controls.CmbVisio (Get-OfficeEditionAddOns -Options $ver.VisioOptions -ProductId $ed.ProductId) $(if ($visio) { $visio.ProductId }) 'ProductId'
        & $fillCombo $controls.CmbProject (Get-OfficeEditionAddOns -Options $ver.ProjectOptions -ProductId $ed.ProductId) $(if ($project) { $project.ProductId }) 'ProductId'
        $state.Suspend = $wasSuspended
        & $refreshPreview
    }

    $controls.LstVersion.Add_SelectionChanged({
        $ver = $controls.LstVersion.SelectedItem
        if (-not $ver) { return }

        $isMsi = $ver.Engine -eq 'MSI'
        $controls.MsiSourcePanel.Visibility = if ($isMsi) { 'Visible' } else { 'Collapsed' }
        $controls.AddOnsPanel.Visibility = if ($isMsi) { 'Collapsed' } else { 'Visible' }
        foreach ($name in 'RbArch64', 'RbArch32') { $controls[$name].IsEnabled = $ver.Id -ne '2007' } # 2007 is 32-bit only
        $controls.ChkServicePack.IsEnabled = $ver.Id -eq '2010'
        foreach ($name in 'ChkEnableUpdates', 'ChkProofingTools', 'TxtSourcePath', 'BtnBrowseSource') {
            $controls[$name].IsEnabled = -not $isMsi
        }
        $controls.ChkRemoveMsi.IsEnabled = $ver.Engine -eq 'ODT'
        $controls.TxtCompanyName.IsEnabled = $isMsi

        $state.Suspend = $true
        & $fillCombo $controls.CmbEdition $ver.Editions '' 'ProductId'
        if ($isMsi) { & $findLegacyCopy }
        $state.Suspend = $false
        & $onEditionChanged
    })
    $controls.CmbEdition.Add_SelectionChanged({ if (-not $state.Suspend) { & $onEditionChanged } })
    #endregion

    #region Other inputs
    foreach ($name in 'RbArch64', 'RbArch32') { $controls[$name].Add_Checked($refreshPreview) }
    foreach ($name in 'CmbChannel', 'CmbVisio', 'CmbProject', 'CmbPrimaryLang') { $controls[$name].Add_SelectionChanged($refreshPreview) }
    foreach ($name in 'ChkProofingTools', 'ChkAcceptEula', 'ChkSilentInstall', 'ChkRemoveMsi', 'ChkEnableUpdates') { $controls[$name].Add_Click($refreshPreview) }
    foreach ($name in 'TxtProductKey', 'TxtSourcePath', 'TxtCompanyName', 'TxtMsiPath') { $controls[$name].Add_TextChanged($refreshPreview) }
    foreach ($cb in $state.AppCheckBoxes.Values) { $cb.Add_Click($refreshPreview) }
    foreach ($cb in $state.LangCheckBoxes.Values) { $cb.Add_Click($refreshPreview) }

    $controls.TxtLangSearch.Add_TextChanged({
        $q = $controls.TxtLangSearch.Text.Trim().ToLowerInvariant()
        $shown = 0
        foreach ($cb in $state.LangCheckBoxes.Values) {
            $haystack = "$($cb.Tag.Name) $($cb.Tag.NativeName) $($cb.Tag.Code)".ToLowerInvariant()
            $match = -not $q -or $haystack.Contains($q)
            $cb.Visibility = if ($match) { 'Visible' } else { 'Collapsed' }
            if ($match) { $shown++ }
        }
        $controls.TxtLangEmpty.Visibility = if ($shown -eq 0) { 'Visible' } else { 'Collapsed' }
    })
    $controls.BtnLangClear.Add_Click({
        foreach ($cb in $state.LangCheckBoxes.Values) { $cb.IsChecked = $false }
        & $refreshPreview
    })

    $controls.BtnAppsAll.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) { $cb.IsChecked = $true }
        & $refreshPreview
    })
    $controls.BtnAppsCore.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) { $cb.IsChecked = ($cb.Tag.Category -eq 'Core') }
        & $refreshPreview
    })
    $controls.BtnAppsNone.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) { $cb.IsChecked = $false }
        & $refreshPreview
    })

    $resetChoices = {
        $state.Suspend = $true
        foreach ($cb in $state.AppCheckBoxes.Values) { $cb.IsChecked = $cb.Tag.DefaultSelected }
        foreach ($cb in $state.LangCheckBoxes.Values) { $cb.IsChecked = $cb.Tag.DefaultSelected }
        $controls.CmbPrimaryLang.Items.Clear()
        $controls.RbArch64.IsChecked = $true
        foreach ($name in 'ChkAcceptEula', 'ChkRemoveMsi', 'ChkEnableUpdates', 'ChkServicePack') { $controls[$name].IsChecked = $true }
        foreach ($name in 'ChkSilentInstall', 'ChkProofingTools') { $controls[$name].IsChecked = $false }
        foreach ($name in 'TxtProductKey', 'TxtSourcePath', 'TxtCompanyName', 'TxtMsiPath', 'TxtLangSearch') { $controls[$name].Clear() }
        foreach ($name in 'CmbVisio', 'CmbProject') { $controls[$name].SelectedIndex = -1 }
        $controls.LstVersion.SelectedIndex = -1
        $state.Suspend = $false
        $controls.LstVersion.SelectedIndex = 1 # Office 2024
        $controls.MainTabs.SelectedItem = $controls.TabApps
    }
    $controls.BtnReset.Add_Click({ & $resetChoices })

    $controls.BtnBrowseMsi.Add_Click({
        $dlg = [Microsoft.Win32.OpenFileDialog]::new()
        $dlg.Filter = 'Office disc image or setup|*.iso;setup.exe'
        $dlg.Title = 'Choose your Office ISO or setup.exe'
        if ($dlg.ShowDialog($window) -eq $true) { $controls.TxtMsiPath.Text = $dlg.FileName }
    })
    $controls.BtnBrowseSource.Add_Click({
        $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
        $dlg.Description = 'Choose a folder for the Office installation files'
        if ($dlg.ShowDialog() -eq 'OK') { $controls.TxtSourcePath.Text = $dlg.SelectedPath }
        $dlg.Dispose()
    })

    $controls.BtnCopyXml.Add_Click({
        try {
            [System.Windows.Clipboard]::SetText($controls.TxtXmlPreview.Text)
            & $setStatus 'Configuration file copied.' 'Good'
        }
        catch { & $setStatus 'Another program is using the clipboard. Try again.' 'Warn' }
    })
    $controls.BtnExportXml.Add_Click({
        $dlg = [Microsoft.Win32.SaveFileDialog]::new()
        $dlg.FileName = 'configuration.xml'
        $dlg.Filter = 'XML files (*.xml)|*.xml'
        if ($dlg.ShowDialog($window) -eq $true) {
            [System.IO.File]::WriteAllText($dlg.FileName, (& $buildXmlFromUi), [System.Text.UTF8Encoding]::new($false))
            & $setStatus "Saved to $($dlg.FileName)" 'Good'
        }
    })
    $controls.BtnClearLog.Add_Click({ $controls.TxtLog.Clear() })
    #endregion

    #region Deployment
    # Everything the timer needs lives in $state: the scope of $startDeployment is gone by the time it ticks
    $onTick = {
        $msg = $null
        while ($state.LogQueue.TryDequeue([ref]$msg)) { & $appendLog $msg }

        if (-not $state.Completed) {
            $elapsed = (Get-Date) - $state.Started
            $verb = if ($state.Mode -eq 'Download') { 'Downloading' } else { 'Installing' }
            & $setStatus ('{0}, {1}:{2:00} so far. Keep this window open.' -f $verb, [int][Math]::Floor($elapsed.TotalMinutes), $elapsed.Seconds) 'Ink'
            return
        }

        $job = $state.Job
        $job.Timer.Stop()
        try { $job.PowerShell.EndInvoke($job.Handle) } catch { $state.Error = $_.Exception.Message }
        $job.PowerShell.Dispose()
        $job.Runspace.Dispose()
        $state.Job = $null
        $state.IsRunning = $false
        $controls.Progress.IsIndeterminate = $false
        $controls.Progress.Visibility = 'Collapsed'
        $controls.LstVersion.IsEnabled = $true
        $controls.BtnReset.IsEnabled = $true
        & $refreshActions

        if ($state.Error) {
            & $appendLog "Failed: $($state.Error)"
            & $setStatus $state.Error 'Bad'
        }
        elseif ($state.ExitCode -eq 0) {
            & $appendLog 'Finished.'
            if ($state.Mode -eq 'Download') { & $setStatus "Downloaded to $($state.DownloadDir)" 'Good' }
            else { & $setStatus "$($state.ProductName) is installed." 'Good' }
        }
        elseif ($state.ExitCode -eq 3010) {
            & $appendLog 'Finished. Windows needs a restart.'
            & $setStatus "$($state.ProductName) is installed. Restart Windows to finish." 'Good'
        }
        else {
            & $appendLog "Setup stopped with code $($state.ExitCode)."
            & $setStatus "Setup stopped with code $($state.ExitCode). The log lists the steps that ran." 'Bad'
        }
        $window.Activate() | Out-Null
    }

    $startDeployment = {
        param([string]$DeployMode)

        if ($state.IsRunning -or (& $getProblem)) { return }
        $ver = $controls.LstVersion.SelectedItem

        if (-not (Test-IsAdministrator)) {
            $res = [System.Windows.MessageBox]::Show(
                $window,
                'This window is not running as administrator, so Windows will ask for permission during setup. Continue?',
                'Office Installer', 'YesNo', 'Question'
            )
            if ($res -ne 'Yes') { return }
        }

        $xml = & $buildXmlFromUi
        $controls.TxtXmlPreview.Text = $xml
        $controls.MainTabs.SelectedItem = $controls.TabLog

        $dropped = $null
        while ($state.LogQueue.TryDequeue([ref]$dropped)) {}
        $workDir = Join-Path $env:TEMP 'OfficeInstaller'
        $source = $controls.TxtSourcePath.Text.Trim()
        $state.IsRunning = $true
        $state.Completed = $false
        $state.ExitCode = $null
        $state.Error = $null
        $state.Mode = $DeployMode
        $state.Started = Get-Date
        $state.ProductName = $ver.ProductName
        $state.DownloadDir = if ($source) { $source } elseif ($ver.Engine -eq 'ODT2013') { Join-Path $workDir '2013' } else { $workDir }

        $controls.BtnInstall.IsEnabled = $false
        $controls.BtnDownloadOnly.IsEnabled = $false
        $controls.LstVersion.IsEnabled = $false
        $controls.BtnReset.IsEnabled = $false
        $controls.Progress.Visibility = 'Visible'
        $controls.Progress.IsIndeterminate = $true
        & $appendLog "$(if ($DeployMode -eq 'Download') { 'Downloading' } else { 'Installing' }) $($ver.ProductName)"

        # The background runspace starts empty, so hand it the engine functions
        $functions = @{}
        foreach ($fn in 'Get-OfficeDownloadUrl', 'Assert-MicrosoftSignature', 'Save-MicrosoftFile', 'Install-OfficeDeploymentTool', 'Get-ExeArchitecture', 'Install-Office2010ServicePack', 'Invoke-OfficeDeployment') {
            $functions[$fn] = (Get-Item "function:$fn").ScriptBlock.ToString()
        }
        $arguments = @{
            Engine       = $ver.Engine
            XmlContent   = $xml
            Mode         = $DeployMode
            MsiSetupPath = $controls.TxtMsiPath.Text.Trim().Trim('"')
            WorkDir      = $workDir
            Architecture = $(if ($controls.RbArch32.IsChecked) { '32' } else { '64' })
            ServicePack  = ($ver.Id -eq '2010' -and [bool]$controls.ChkServicePack.IsChecked)
        }

        $rs = [runspacefactory]::CreateRunspace()
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            param($State, $Functions, $Arguments)
            $ErrorActionPreference = 'Stop'
            $ProgressPreference = 'SilentlyContinue' # the progress bar makes downloads many times slower in 5.1
            foreach ($fn in $Functions.Keys) { Set-Item -Path "function:$fn" -Value $Functions[$fn] }
            try {
                $State.ExitCode = Invoke-OfficeDeployment @Arguments -LogCallback { param($m) $State.LogQueue.Enqueue($m) }
            }
            catch { $State.Error = $_.Exception.Message }
            finally { $State.Completed = $true }
        }).AddArgument($state).AddArgument($functions).AddArgument($arguments)

        $timer = [System.Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromMilliseconds(250)
        $timer.Add_Tick($onTick)
        $state.Job = @{ PowerShell = $ps; Runspace = $rs; Handle = $ps.BeginInvoke(); Timer = $timer }
        $timer.Start()
    }

    $controls.BtnInstall.Add_Click({ & $startDeployment 'Configure' })
    $controls.BtnDownloadOnly.Add_Click({ & $startDeployment 'Download' })

    $window.Add_Closing({
        param($source, $e)
        if (-not $state.IsRunning) { return }
        $res = [System.Windows.MessageBox]::Show(
            $window,
            "Microsoft's setup keeps running in the background if you close this window, but you won't see the result. Close anyway?",
            'Office Installer', 'YesNo', 'Warning'
        )
        if ($res -ne 'Yes') { $e.Cancel = $true }
        elseif ($state.Job) { $state.Job.Timer.Stop() }
    })
    #endregion

    & $applyTheme
    & $resetChoices

    if ($OnLoaded) {
        $window.Add_ContentRendered({ & $OnLoaded $window $controls $state })
    }
    [void]$window.ShowDialog()
}
