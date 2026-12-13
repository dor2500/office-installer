# OfficeInstaller.Tests.ps1
# Verification tests for catalog, XML generation (2007-2024 & M365), XAML loading, and bundled install.ps1 syntax.

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

. (Join-Path $root 'src\OfficeCatalog.ps1')
. (Join-Path $root 'src\ConfigGenerator.ps1')

$script:Passed = 0
$script:Failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) {
        $script:Passed++
        Write-Host "  [PASS] $Message" -ForegroundColor Green
    }
    else {
        $script:Failed++
        Write-Host "  [FAIL] $Message" -ForegroundColor Red
    }
}

Write-Host 'Running Office Installer Tests...' -ForegroundColor Cyan

# 1. Catalog coverage 2007-2024 + M365
$versions = Get-OfficeVersionsCatalog
$expectedIds = @('M365', '2024', '2021', '2019', '2016', '2013', '2010', '2007')
foreach ($id in $expectedIds) {
    Assert-True ($null -ne ($versions | Where-Object { $_.Id -eq $id })) "Catalog contains version '$id'"
}

$langs = Get-OfficeLanguagesCatalog
Assert-True ($langs.Count -ge 25) "Languages catalog has at least 25 languages ($($langs.Count) found)"
Assert-True ($null -ne ($langs | Where-Object { $_.Code -eq 'he-il' })) 'Languages catalog includes Hebrew (he-il)'

# 2. ODT 2024 XML generation
$xml2024 = New-OfficeConfigurationXml `
    -Engine 'ODT' `
    -ProductId 'ProPlus2024Volume' `
    -Architecture '64' `
    -Channel 'PerpetualVL2024' `
    -Languages @('he-il', 'en-us') `
    -ExcludedAppIds @('Access', 'Teams', 'Bing') `
    -VisioProductId 'VisioPro2024Volume' `
    -ProjectProductId 'ProjectPro2024Volume' `
    -IncludeProofingTools $true `
    -AcceptEula $true `
    -SilentInstall $false `
    -RemoveMsi $true

[xml]$parsed2024 = $xml2024
Assert-True ($parsed2024.Configuration.Add.OfficeClientEdition -eq '64') '2024 XML sets 64-bit edition'
Assert-True ($parsed2024.Configuration.Add.Channel -eq 'PerpetualVL2024') '2024 XML sets PerpetualVL2024 channel'
Assert-True ($parsed2024.Configuration.Add.Product.Count -eq 4) '2024 XML includes Office + Visio + Project + ProofingTools'
Assert-True ($xml2024 -match '<ExcludeApp ID="Teams" />') '2024 XML excludes Teams'
Assert-True ($xml2024 -match '<Language ID="he-il" />') '2024 XML includes he-il'
Assert-True ($null -ne $parsed2024.Configuration.RemoveMSI) '2024 XML includes RemoveMSI'

# 3. ODT 2013 XML generation (no Channel attribute)
$xml2013 = New-OfficeConfigurationXml `
    -Engine 'ODT2013' `
    -ProductId 'ProPlusRetail' `
    -Architecture '32' `
    -Languages @('en-us')
[xml]$parsed2013 = $xml2013
Assert-True (-not $parsed2013.Configuration.Add.HasAttribute('Channel')) '2013 ODT XML omits Channel attribute'

# 4. Legacy MSI 2007/2010 XML generation
$xml2007 = New-OfficeConfigurationXml `
    -Engine 'MSI' `
    -ProductId 'Enterprise' `
    -Languages @('he-il', 'en-us') `
    -ExcludedAppIds @('Access', 'Publisher') `
    -SilentInstall $true `
    -ProductKey 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE'

[xml]$parsed2007 = $xml2007
Assert-True ($parsed2007.Configuration.Product -eq 'Enterprise') '2007 MSI XML sets Product=Enterprise'
Assert-True ($parsed2007.Configuration.Display.Level -eq 'none') '2007 MSI XML sets Display Level=none for silent'
Assert-True ($xml2007 -match '<OptionState Id="ACCESSFiles" State="Absent"') '2007 MSI XML marks Access Absent'
Assert-True ($xml2007 -match '<OptionState Id="WORDFiles" State="Local"') '2007 MSI XML marks Word Local'
Assert-True ($xml2007 -match '<PIDKEY Value="AAAAABBBBBCCCCCDDDDDEEEEE" />') '2007 MSI XML strips dashes from PIDKEY'

# Apps, channels and add-ons offered per edition
$v2024 = $versions | Where-Object { $_.Id -eq '2024' }
Assert-True ((Get-OfficeAvailableAppIds -VersionId '2024' -ProductId 'ProPlus2024Volume') -notcontains 'Publisher') 'Office 2024 does not offer Publisher'
Assert-True ((Get-OfficeAvailableAppIds -VersionId '2024' -ProductId 'Home2024Retail') -notcontains 'Outlook') 'Office Home 2024 does not offer Outlook'
Assert-True ((Get-OfficeAvailableAppIds -VersionId '2007' -ProductId 'Enterprise') -contains 'InfoPath') 'Office 2007 Enterprise offers InfoPath'
Assert-True (@(Get-OfficeEditionChannels -Engine 'ODT' -Edition $v2024.Editions[0]).Count -eq 1) 'Volume edition is limited to its own channel'
Assert-True (@(Get-OfficeEditionAddOns -Options $v2024.VisioOptions -ProductId 'ProPlus2024Retail' | Where-Object { $_.ProductId -like '*Volume' }).Count -eq 0) 'Retail edition does not offer volume add-ons'
Assert-True ($xml2013 -notmatch 'RemoveMSI') '2013 ODT XML omits RemoveMSI'

# 5. XAML parse check
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
$xamlText = [System.IO.File]::ReadAllText((Join-Path $root 'src\MainWindow.xaml'))
[xml]$xamlDoc = $xamlText
$reader = [System.Xml.XmlNodeReader]::new($xamlDoc)
$win = [Windows.Markup.XamlReader]::Load($reader)
Assert-True ($null -ne $win) 'MainWindow.xaml parses into a WPF Window'
$win.Close()

# 6. Bundled install.ps1 syntax check
$bundlePath = Join-Path $root 'install.ps1'
Assert-True (Test-Path $bundlePath) 'Bundled install.ps1 exists'
$parseErrors = $null
$tokens = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($bundlePath, [ref]$tokens, [ref]$parseErrors)
Assert-True ($parseErrors.Count -eq 0) "install.ps1 has zero PowerShell syntax errors (found $($parseErrors.Count))"

Write-Host "`nSummary: $script:Passed passed, $script:Failed failed." -ForegroundColor Cyan
if ($script:Failed -gt 0) { exit 1 }
