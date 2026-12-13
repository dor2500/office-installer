# build.ps1
# Bundles src/*.ps1 and src/MainWindow.xaml into a single self-contained install.ps1 for IEX execution.

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$srcDir = Join-Path $root 'src'

$catalog    = Get-Content (Join-Path $srcDir 'OfficeCatalog.ps1') -Raw -Encoding UTF8
$configGen  = Get-Content (Join-Path $srcDir 'ConfigGenerator.ps1') -Raw -Encoding UTF8
$deployEng  = Get-Content (Join-Path $srcDir 'DeploymentEngine.ps1') -Raw -Encoding UTF8
$guiCtrl    = Get-Content (Join-Path $srcDir 'GuiController.ps1') -Raw -Encoding UTF8
$xaml       = Get-Content (Join-Path $srcDir 'MainWindow.xaml') -Raw -Encoding UTF8

$bundle = @"
# Microsoft Office Custom Installer GUI (2007 - 2024 and Microsoft 365)
# Run directly via PowerShell:
# irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex

`$ErrorActionPreference = 'Stop'

# Ensure STA mode for WPF
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    Write-Warning 'PowerShell is not in STA mode. Relaunching in STA...'
    `$tmpScript = Join-Path `$env:TEMP 'office-installer-sta.ps1'
    if (`$PSCommandPath) {
        Copy-Item `$PSCommandPath `$tmpScript -Force
    }
    else {
        Write-Error 'Please run from a standard PowerShell window (STA mode).'
        return
    }
    `$exe = (Get-Process -Id `$PID).Path
    Start-Process -FilePath `$exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -File `"`$tmpScript`""
    return
}

#region OfficeCatalog
$catalog
#endregion

#region ConfigGenerator
$configGen
#endregion

#region DeploymentEngine
$deployEng
#endregion

#region GuiController
$guiCtrl
#endregion

#region EmbeddedXaml
`$EmbeddedMainWindowXaml = @'
$xaml
'@
#endregion

Start-OfficeInstallerGui -XamlContent `$EmbeddedMainWindowXaml
"@

$outPath = Join-Path $root 'install.ps1'
# IMPORTANT: No UTF-8 BOM so Windows PowerShell 5.1 `irm ... | iex` parses cleanly
$utf8NoBom = [System.Text.UTF8Encoding]::new($false)
[System.IO.File]::WriteAllText($outPath, $bundle, $utf8NoBom)
Write-Host "Built $outPath successfully." -ForegroundColor Green
