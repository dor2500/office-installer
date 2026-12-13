# capture-screenshots.ps1
# Regenerates docs/screenshots from the real window, so the README always shows the current design.
# Run: powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\docs\capture-screenshots.ps1

param([string]$OutDir = (Join-Path $PSScriptRoot 'screenshots'))

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
foreach ($file in 'OfficeCatalog', 'ConfigGenerator', 'DeploymentEngine', 'Strings', 'GuiController') {
    . (Join-Path $root "src\$file.ps1")
}

# Screenshots never install anything and look the same on every PC
function Test-IsAdministrator { return $true }
function Get-OfficeInstallerDefaultLanguage { return 'en' }
function Test-SystemDarkTheme { return $true }
function Find-LegacyOfficeSource { return 'D:\setup.exe' }
function Invoke-OfficeDeployment {
    param($Engine, $XmlContent, $Mode, $MsiSetupPath, $WorkDir, $Architecture, $ServicePack, [scriptblock]$LogCallback)
    & $LogCallback "Downloading Microsoft's Office setup..."
    & $LogCallback 'Setup is ready, signed by Microsoft (version 16.0.20527.20150).'
    & $LogCallback "Microsoft's setup is downloading and installing Office. This can take a while."
    Start-Sleep -Seconds 4
    return 0
}

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

Start-OfficeInstallerGui -XamlContent ([System.IO.File]::ReadAllText((Join-Path $root 'src\MainWindow.xaml'))) -OnLoaded {
    param($window, $controls, $state)

    $settle = {
        param([int]$Ms = 250)
        $frame = [System.Windows.Threading.DispatcherFrame]::new()
        $wait = [System.Windows.Threading.DispatcherTimer]::new()
        $wait.Interval = [TimeSpan]::FromMilliseconds($Ms)
        $wait.Tag = $frame
        $wait.Add_Tick({ param($s, $e) $s.Stop(); $s.Tag.Continue = $false })
        $wait.Start()
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    }
    $shoot = {
        param([string]$Name)
        & $settle
        $el = $controls.RootGrid
        $scale = 2
        $bmp = [System.Windows.Media.Imaging.RenderTargetBitmap]::new([int]($el.ActualWidth * $scale), [int]($el.ActualHeight * $scale), 96 * $scale, 96 * $scale, [System.Windows.Media.PixelFormats]::Pbgra32)
        $bmp.Render($el)
        $enc = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
        $stream = [System.IO.File]::Create((Join-Path $OutDir "$Name.png"))
        $enc.Save($stream)
        $stream.Close()
        Write-Host "Saved $Name.png"
    }
    $click = {
        param($Button)
        $Button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    }

    $controls.RootGrid.IsHitTestVisible = $false # no hover highlight under the mouse
    try {
        & $settle 500
        & $shoot 'apps-dark'
        $controls.MainTabs.SelectedItem = $controls.TabLanguages
        & $shoot 'languages'
        $controls.MainTabs.SelectedItem = $controls.TabOptions
        & $shoot 'options'
        $controls.MainTabs.SelectedItem = $controls.TabXml
        & $shoot 'configuration-file'

        & $click $controls.BtnInstall
        & $settle 1500
        & $shoot 'installing'
        while ($state.IsRunning) { & $settle }

        & $click $controls.BtnReset
        & $click $controls.BtnTheme
        & $shoot 'apps-light'
        & $click $controls.BtnLanguage
        & $shoot 'hebrew-light'
        & $click $controls.BtnTheme
        & $shoot 'hebrew-dark'
        $controls.MainTabs.SelectedItem = $controls.TabOptions
        & $shoot 'hebrew-options'
        $controls.MainTabs.SelectedItem = $controls.TabApps
        & $click $controls.BtnTheme
        & $click $controls.BtnLanguage
        $controls.LstVersion.SelectedIndex = 6
        $controls.BtnInstall.IsEnabled = $true # there is no real disc behind this picture
        $controls.TxtStatus.Visibility = 'Collapsed'
        & $shoot 'office-2010'
    }
    catch { Write-Host "FAILED: $_ $($_.ScriptStackTrace)"; $script:CaptureFailed = $true }
    finally { $state.IsRunning = $false; $window.Close() }
}
if ($script:CaptureFailed) { exit 1 }
