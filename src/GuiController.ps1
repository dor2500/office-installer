# GuiController.ps1
# Controls the WPF GUI, binds catalog data, updates live XML preview, and runs deployment in a background runspace.

function Start-OfficeInstallerGui {
    [CmdletBinding()]
    param(
        [string]$XamlContent
    )

    if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
        [System.Windows.MessageBox]::Show(
            'PowerShell must be running in STA mode to display the GUI. Please run powershell.exe -STA.',
            'STA Required',
            'OK',
            'Warning'
        ) | Out-Null
        return
    }

    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

    if ([string]::IsNullOrWhiteSpace($XamlContent)) {
        $xamlPath = Join-Path $PSScriptRoot 'MainWindow.xaml'
        $XamlContent = [System.IO.File]::ReadAllText($xamlPath)
    }

    [xml]$xmlDoc = $XamlContent
    $reader = [System.Xml.XmlNodeReader]::new($xmlDoc)
    $window = [Windows.Markup.XamlReader]::Load($reader)

    # Locate controls
    $controls = @{}
    $controlNames = @(
        'AdminBadge', 'AdminBadgeText', 'BtnElevate', 'BtnPresetRecommended', 'BtnPresetFull',
        'MainTabs', 'CmbVersion', 'CmbEdition', 'RbArch64', 'RbArch32', 'CmbChannel',
        'MsiSourcePanel', 'TxtMsiPath', 'BtnBrowseMsi',
        'CmbVisio', 'CmbProject', 'ChkProofingTools',
        'BtnAppsAll', 'BtnAppsCore', 'BtnAppsNone', 'AppsPanel',
        'TxtLangCount', 'TxtLangSearch', 'BtnLangClear', 'LanguagesPanel',
        'ChkAcceptEula', 'ChkSilentInstall', 'ChkRemoveMsi', 'ChkEnableUpdates',
        'TxtProductKey', 'TxtSourcePath', 'TxtCompanyName', 'BtnExportXml',
        'TabPreviewLog', 'BtnCopyXml', 'TxtXmlPreview', 'BtnClearLog', 'TxtLog',
        'TxtStatus', 'BtnDownloadOnly', 'BtnInstall'
    )
    foreach ($name in $controlNames) {
        $controls[$name] = $window.FindName($name)
    }

    # Admin status badge
    $isAdmin = Test-IsAdministrator
    if (-not $isAdmin) {
        $controls.AdminBadge.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#7F1D1D')
        $controls.AdminBadgeText.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#FCA5A5')
        $controls.AdminBadgeText.Text = 'Not Admin'
        $controls.BtnElevate.Visibility = 'Visible'
    }

    $controls.BtnElevate.Add_Click({
        $exe = (Get-Process -Id $PID).Path
        if ($PSCommandPath) {
            Start-Process -FilePath $exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -File `"$PSCommandPath`"" -Verb RunAs
            $window.Close()
        }
        else {
            [System.Windows.MessageBox]::Show(
                'To elevate an IEX session, open PowerShell as Administrator and re-run the IEX command.',
                'Run as Administrator',
                'OK',
                'Information'
            ) | Out-Null
        }
    })

    # Load catalogs
    $versions = Get-OfficeVersionsCatalog
    $apps = Get-OfficeAppsCatalog
    $languages = Get-OfficeLanguagesCatalog
    $channels = Get-OfficeUpdateChannels

    # State tracking for dynamic checkboxes
    $state = [hashtable]::Synchronized(@{
        AppCheckBoxes  = @{}
        LangCheckBoxes = @{}
        IsRunning      = $false
        LogQueue       = [System.Collections.Concurrent.ConcurrentQueue[string]]::new()
        ExitCode       = $null
        Error          = $null
        Completed      = $false
    })

    $appendLog = {
        param([string]$Msg)
        $stamp = (Get-Date).ToString('HH:mm:ss')
        $controls.TxtLog.AppendText("[$stamp] $Msg`r`n")
        $controls.TxtLog.ScrollToEnd()
    }

    # Populate Versions
    $controls.CmbVersion.DisplayMemberPath = 'DisplayName'
    foreach ($v in $versions) {
        [void]$controls.CmbVersion.Items.Add($v)
    }

    # Populate Channels
    $controls.CmbChannel.DisplayMemberPath = 'Name'
    foreach ($ch in $channels) {
        [void]$controls.CmbChannel.Items.Add($ch)
    }

    # Populate Apps CheckBoxes
    foreach ($app in $apps) {
        $cb = [System.Windows.Controls.CheckBox]::new()
        $cb.Content = $app.Name
        $cb.Tag = $app
        $cb.IsChecked = $app.DefaultSelected
        $state.AppCheckBoxes[$app.Id] = $cb
        [void]$controls.AppsPanel.Children.Add($cb)
    }

    # Populate Languages CheckBoxes
    foreach ($lang in $languages) {
        $cb = [System.Windows.Controls.CheckBox]::new()
        $cb.Content = "$($lang.Name)  [$($lang.NativeName)]  ($($lang.Code))"
        $cb.Tag = $lang
        $cb.IsChecked = $lang.DefaultSelected
        $state.LangCheckBoxes[$lang.Code] = $cb
        [void]$controls.LanguagesPanel.Children.Add($cb)
    }

    $updateLangCount = {
        $count = @($state.LangCheckBoxes.Values | Where-Object { $_.IsChecked -eq $true }).Count
        $controls.TxtLangCount.Text = "$count selected"
    }

    $buildXmlFromUi = {
        $selectedVer = $controls.CmbVersion.SelectedItem
        $selectedEd = $controls.CmbEdition.SelectedItem
        if (-not $selectedVer -or -not $selectedEd) { return '' }

        $arch = if ($controls.RbArch32.IsChecked) { '32' } else { '64' }
        $channelObj = $controls.CmbChannel.SelectedItem
        $channelId = if ($channelObj) { $channelObj.Id } else { $selectedVer.DefaultChannel }

        $selectedLangs = @($state.LangCheckBoxes.Values | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { $_.Tag.Code })
        if ($selectedLangs.Count -eq 0) { $selectedLangs = @('en-us') }

        $excludedApps = @($state.AppCheckBoxes.Values | Where-Object { $_.IsChecked -ne $true } | ForEach-Object { $_.Tag.OdtExcludeId })

        $visioId = if ($controls.CmbVisio.SelectedItem) { $controls.CmbVisio.SelectedItem.ProductId } else { '' }
        $projectId = if ($controls.CmbProject.SelectedItem) { $controls.CmbProject.SelectedItem.ProductId } else { '' }

        return New-OfficeConfigurationXml `
            -Engine $selectedVer.Engine `
            -ProductId $selectedEd.ProductId `
            -Architecture $arch `
            -Channel $channelId `
            -Languages $selectedLangs `
            -ExcludedAppIds $excludedApps `
            -VisioProductId $visioId `
            -ProjectProductId $projectId `
            -IncludeProofingTools ([bool]$controls.ChkProofingTools.IsChecked) `
            -AcceptEula ([bool]$controls.ChkAcceptEula.IsChecked) `
            -SilentInstall ([bool]$controls.ChkSilentInstall.IsChecked) `
            -RemoveMsi ([bool]$controls.ChkRemoveMsi.IsChecked) `
            -EnableUpdates ([bool]$controls.ChkEnableUpdates.IsChecked) `
            -ProductKey $controls.TxtProductKey.Text `
            -SourcePath $controls.TxtSourcePath.Text `
            -CompanyName $controls.TxtCompanyName.Text
    }

    $refreshPreview = {
        & $updateLangCount
        $controls.TxtXmlPreview.Text = & $buildXmlFromUi
    }

    # Wire Version selection -> Editions, Visio, Project, Channel, MSI panel
    $controls.CmbVersion.Add_SelectionChanged({
        $ver = $controls.CmbVersion.SelectedItem
        if (-not $ver) { return }

        $controls.CmbEdition.Items.Clear()
        $controls.CmbEdition.DisplayMemberPath = 'Name'
        foreach ($ed in $ver.Editions) {
            [void]$controls.CmbEdition.Items.Add($ed)
        }
        if ($controls.CmbEdition.Items.Count -gt 0) { $controls.CmbEdition.SelectedIndex = 0 }

        $controls.CmbVisio.Items.Clear()
        $controls.CmbVisio.DisplayMemberPath = 'Name'
        foreach ($vo in $ver.VisioOptions) {
            [void]$controls.CmbVisio.Items.Add($vo)
        }
        if ($controls.CmbVisio.Items.Count -gt 0) { $controls.CmbVisio.SelectedIndex = 0 }

        $controls.CmbProject.Items.Clear()
        $controls.CmbProject.DisplayMemberPath = 'Name'
        foreach ($po in $ver.ProjectOptions) {
            [void]$controls.CmbProject.Items.Add($po)
        }
        if ($controls.CmbProject.Items.Count -gt 0) { $controls.CmbProject.SelectedIndex = 0 }

        $isMsi = ($ver.Engine -eq 'MSI')
        $controls.MsiSourcePanel.Visibility = if ($isMsi) { 'Visible' } else { 'Collapsed' }
        $controls.CmbChannel.IsEnabled = (-not $isMsi -and $ver.Engine -ne 'ODT2013')
        $controls.BtnDownloadOnly.IsEnabled = (-not $isMsi -and -not $state.IsRunning)

        & $refreshPreview
    })

    $controls.CmbEdition.Add_SelectionChanged({
        $ed = $controls.CmbEdition.SelectedItem
        if ($ed -and $ed.Channel -and $ed.Channel -ne 'MSI') {
            for ($i = 0; $i -lt $controls.CmbChannel.Items.Count; $i++) {
                if ($controls.CmbChannel.Items[$i].Id -eq $ed.Channel) {
                    $controls.CmbChannel.SelectedIndex = $i
                    break
                }
            }
        }
        & $refreshPreview
    })

    # Wire other change events for live XML preview
    $controls.RbArch64.Add_Checked($refreshPreview)
    $controls.RbArch32.Add_Checked($refreshPreview)
    $controls.CmbChannel.Add_SelectionChanged($refreshPreview)
    $controls.CmbVisio.Add_SelectionChanged($refreshPreview)
    $controls.CmbProject.Add_SelectionChanged($refreshPreview)
    $controls.ChkProofingTools.Add_Click($refreshPreview)
    $controls.ChkAcceptEula.Add_Click($refreshPreview)
    $controls.ChkSilentInstall.Add_Click($refreshPreview)
    $controls.ChkRemoveMsi.Add_Click($refreshPreview)
    $controls.ChkEnableUpdates.Add_Click($refreshPreview)
    $controls.TxtProductKey.Add_TextChanged($refreshPreview)
    $controls.TxtSourcePath.Add_TextChanged($refreshPreview)
    $controls.TxtCompanyName.Add_TextChanged($refreshPreview)

    foreach ($cb in $state.AppCheckBoxes.Values) { $cb.Add_Click($refreshPreview) }
    foreach ($cb in $state.LangCheckBoxes.Values) { $cb.Add_Click($refreshPreview) }

    # Language search filter
    $controls.TxtLangSearch.Add_TextChanged({
        $q = $controls.TxtLangSearch.Text.Trim().ToLowerInvariant()
        foreach ($cb in $state.LangCheckBoxes.Values) {
            $lang = $cb.Tag
            $haystack = "$($lang.Name) $($lang.NativeName) $($lang.Code)".ToLowerInvariant()
            $cb.Visibility = if ([string]::IsNullOrEmpty($q) -or $haystack.Contains($q)) { 'Visible' } else { 'Collapsed' }
        }
    })

    $controls.BtnLangClear.Add_Click({
        foreach ($cb in $state.LangCheckBoxes.Values) { $cb.IsChecked = $false }
        & $refreshPreview
    })

    # App selection buttons
    $controls.BtnAppsAll.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) { $cb.IsChecked = $true }
        & $refreshPreview
    })
    $controls.BtnAppsCore.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) {
            $cb.IsChecked = ($cb.Tag.Category -eq 'Core')
        }
        & $refreshPreview
    })
    $controls.BtnAppsNone.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) { $cb.IsChecked = $false }
        & $refreshPreview
    })

    # Header Presets
    $controls.BtnPresetRecommended.Add_Click({
        $controls.CmbVersion.SelectedIndex = 1 # Office 2024
        $controls.RbArch64.IsChecked = $true
        foreach ($cb in $state.AppCheckBoxes.Values) {
            $cb.IsChecked = ($cb.Tag.Category -eq 'Core')
        }
        & $refreshPreview
    })
    $controls.BtnPresetFull.Add_Click({
        foreach ($cb in $state.AppCheckBoxes.Values) {
            $cb.IsChecked = ($cb.Tag.Id -ne 'Bing' -and $cb.Tag.Id -ne 'InfoPath')
        }
        & $refreshPreview
    })

    # Browse MSI setup.exe
    $controls.BtnBrowseMsi.Add_Click({
        $dlg = [Microsoft.Win32.OpenFileDialog]::new()
        $dlg.Filter = 'Office Setup (setup.exe)|setup.exe|All Executables (*.exe)|*.exe'
        $dlg.Title = 'Select Legacy Office setup.exe (2007 / 2010)'
        if ($dlg.ShowDialog() -eq $true) {
            $controls.TxtMsiPath.Text = $dlg.FileName
        }
    })

    # Copy & Export XML
    $controls.BtnCopyXml.Add_Click({
        [System.Windows.Clipboard]::SetText($controls.TxtXmlPreview.Text)
        $controls.TxtStatus.Text = 'Configuration XML copied to clipboard.'
    })

    $controls.BtnExportXml.Add_Click({
        $dlg = [Microsoft.Win32.SaveFileDialog]::new()
        $dlg.FileName = 'configuration.xml'
        $dlg.Filter = 'XML Files (*.xml)|*.xml'
        if ($dlg.ShowDialog() -eq $true) {
            $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
            [System.IO.File]::WriteAllText($dlg.FileName, (& $buildXmlFromUi), $utf8NoBom)
            $controls.TxtStatus.Text = "Saved XML to $($dlg.FileName)"
        }
    })

    $controls.BtnClearLog.Add_Click({
        $controls.TxtLog.Clear()
    })

    # Background deployment runner
    $startDeployment = {
        param([string]$DeployMode)

        if ($state.IsRunning) { return }

        $selectedLangs = @($state.LangCheckBoxes.Values | Where-Object { $_.IsChecked -eq $true })
        if ($selectedLangs.Count -eq 0) {
            [System.Windows.MessageBox]::Show('Please select at least one language.', 'Validation', 'OK', 'Warning') | Out-Null
            return
        }

        $selectedVer = $controls.CmbVersion.SelectedItem
        if (-not $selectedVer) { return }

        if ($selectedVer.Engine -eq 'MSI' -and ([string]::IsNullOrWhiteSpace($controls.TxtMsiPath.Text) -or -not (Test-Path $controls.TxtMsiPath.Text))) {
            [System.Windows.MessageBox]::Show(
                'For Office 2007/2010 (Legacy MSI), please browse and select your setup.exe from an extracted ISO or folder.',
                'Legacy Setup Path Required',
                'OK',
                'Warning'
            ) | Out-Null
            return
        }

        if (-not (Test-IsAdministrator)) {
            $res = [System.Windows.MessageBox]::Show(
                'Office installation normally requires Administrator privileges. Continue anyway?',
                'Administrator Recommended',
                'YesNo',
                'Question'
            )
            if ($res -ne 'Yes') { return }
        }

        $xml = & $buildXmlFromUi
        $controls.TxtXmlPreview.Text = $xml
        $controls.MainTabs.SelectedItem = $controls.TabPreviewLog

        $state.IsRunning = $true
        $state.Completed = $false
        $state.ExitCode = $null
        $state.Error = $null
        while ($state.LogQueue.TryDequeue([ref]$null)) {}

        $controls.BtnInstall.IsEnabled = $false
        $controls.BtnDownloadOnly.IsEnabled = $false
        $controls.TxtStatus.Text = if ($DeployMode -eq 'Download') { 'Downloading Office files...' } else { 'Installing Office... Please wait.' }
        & $appendLog "Starting Office deployment ($($selectedVer.DisplayName), Mode=$DeployMode)..."

        $msiPath = $controls.TxtMsiPath.Text
        $engine = $selectedVer.Engine

        $rs = [runspacefactory]::CreateRunspace()
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs

        # Inject required functions into background runspace
        $fnCatalog = ${function:Get-OfficeAppsCatalog}.ToString()
        $fnOdtUrl  = ${function:Get-OdtDownloadUrl}.ToString()
        $fnInstallOdt = ${function:Install-OfficeDeploymentTool}.ToString()
        $fnDeploy  = ${function:Invoke-OfficeDeployment}.ToString()

        [void]$ps.AddScript({
            param($StateHash, $EngineName, $XmlText, $ModeName, $MsiSetup, $FnAppCat, $FnUrl, $FnOdt, $FnDep)

            Set-Item -Path 'function:Get-OfficeAppsCatalog' -Value $FnAppCat
            Set-Item -Path 'function:Get-OdtDownloadUrl' -Value $FnUrl
            Set-Item -Path 'function:Install-OfficeDeploymentTool' -Value $FnOdt
            Set-Item -Path 'function:Invoke-OfficeDeployment' -Value $FnDep

            try {
                $code = Invoke-OfficeDeployment `
                    -Engine $EngineName `
                    -XmlContent $XmlText `
                    -Mode $ModeName `
                    -MsiSetupPath $MsiSetup `
                    -LogCallback {
                        param($m)
                        $StateHash.LogQueue.Enqueue($m)
                    }
                $StateHash.ExitCode = $code
            }
            catch {
                $StateHash.Error = $_.Exception.Message
            }
            finally {
                $StateHash.Completed = $true
            }
        }).AddArgument($state).AddArgument($engine).AddArgument($xml).AddArgument($DeployMode).AddArgument($msiPath).AddArgument($fnCatalog).AddArgument($fnOdtUrl).AddArgument($fnInstallOdt).AddArgument($fnDeploy)

        $asyncHandle = $ps.BeginInvoke()

        $timer = [System.Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromMilliseconds(250)
        $timer.Add_Tick({
            $msg = $null
            while ($state.LogQueue.TryDequeue([ref]$msg)) {
                & $appendLog $msg
            }

            if ($state.Completed) {
                $timer.Stop()
                try { $ps.EndInvoke($asyncHandle) } catch {}
                $ps.Dispose()
                $rs.Close()
                $rs.Dispose()

                $state.IsRunning = $false
                $controls.BtnInstall.IsEnabled = $true
                $controls.BtnDownloadOnly.IsEnabled = ($controls.CmbVersion.SelectedItem.Engine -ne 'MSI')

                if ($state.Error) {
                    & $appendLog "ERROR: $($state.Error)"
                    $controls.TxtStatus.Text = "Failed: $($state.Error)"
                    [System.Windows.MessageBox]::Show($state.Error, 'Deployment Error', 'OK', 'Error') | Out-Null
                }
                elseif ($state.ExitCode -eq 0) {
                    & $appendLog 'Completed successfully (Exit Code 0).'
                    $controls.TxtStatus.Text = 'Completed successfully!'
                    [System.Windows.MessageBox]::Show('Office deployment completed successfully!', 'Success', 'OK', 'Information') | Out-Null
                }
                else {
                    & $appendLog "Finished with exit code $($state.ExitCode)."
                    $controls.TxtStatus.Text = "Finished with exit code $($state.ExitCode)."
                }
            }
        })
        $timer.Start()
    }

    $controls.BtnInstall.Add_Click({ & $startDeployment 'Configure' })
    $controls.BtnDownloadOnly.Add_Click({ & $startDeployment 'Download' })

    # Default selection: Office 2024
    $controls.CmbVersion.SelectedIndex = 1
    & $refreshPreview

    [void]$window.ShowDialog()
}
