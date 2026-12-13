# build.ps1
# Bundles src/*.ps1 and src/MainWindow.xaml into a single self-contained install.ps1 for IEX execution.

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$srcDir = Join-Path $root 'src'

$catalog    = Get-Content (Join-Path $srcDir 'OfficeCatalog.ps1') -Raw -Encoding UTF8
$configGen  = Get-Content (Join-Path $srcDir 'ConfigGenerator.ps1') -Raw -Encoding UTF8
$deployEng  = Get-Content (Join-Path $srcDir 'DeploymentEngine.ps1') -Raw -Encoding UTF8
$strings    = Get-Content (Join-Path $srcDir 'Strings.ps1') -Raw -Encoding UTF8
$guiCtrl    = Get-Content (Join-Path $srcDir 'GuiController.ps1') -Raw -Encoding UTF8
$xaml       = Get-Content (Join-Path $srcDir 'MainWindow.xaml') -Raw -Encoding UTF8

# Keep the bundle pure ASCII. Windows PowerShell 5.1 reads a BOM-less file as ANSI, which garbles the
# native language names when install.ps1 is run from disk (and a BOM would break `irm | iex`).
$escape = { param($text) [regex]::Replace($text, "'([^'\r\n]*[^\x00-\x7F][^'\r\n]*)'", {
    param($m)
    $escaped = -join ($m.Groups[1].Value.ToCharArray() | ForEach-Object {
        if ([int]$_ -gt 127) { '\u{0:x4}' -f [int]$_ } else { [regex]::Escape([string]$_) }
    })
    "([regex]::Unescape('$escaped'))"
}) }
$catalog = & $escape $catalog
$strings = & $escape $strings

$bundle = @"
# Microsoft Office Custom Installer GUI (2007 - 2024 and Microsoft 365)
# Run directly via PowerShell:
# irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex

`$ErrorActionPreference = 'Stop'

# Ensure STA mode for WPF
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    Write-Warning 'PowerShell is not in STA mode. Relaunching in STA...'
    `$exe = (Get-Process -Id `$PID).Path
    `$target = if (`$PSCommandPath) { '-File "{0}"' -f `$PSCommandPath } else { '-Command "irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex"' }
    Start-Process -FilePath `$exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA `$target"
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

#region Strings
$strings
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

if ($bundle -match '[^\x00-\x7F]') { throw "The bundle contains a non-ASCII character: $($Matches[0])" }

$outPath = Join-Path $root 'install.ps1'
# IMPORTANT: No UTF-8 BOM so Windows PowerShell 5.1 `irm ... | iex` parses cleanly
$utf8NoBom = [System.Text.UTF8Encoding]::new($false)
[System.IO.File]::WriteAllText($outPath, $bundle, $utf8NoBom)
Write-Host "Built $outPath successfully." -ForegroundColor Green
