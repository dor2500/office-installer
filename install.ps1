<#
.SYNOPSIS
    Microsoft Office Custom Installer GUI (2007 - 2024 & Microsoft 365)
.DESCRIPTION
    Run directly via PowerShell:
    irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex
#>

$ErrorActionPreference = 'Stop'

# Ensure STA mode for WPF
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    Write-Warning 'PowerShell is not in STA mode. Relaunching in STA...'
    $tmpScript = Join-Path $env:TEMP 'office-installer-sta.ps1'
    if ($PSCommandPath) {
        Copy-Item $PSCommandPath $tmpScript -Force
    }
    else {
        Write-Error 'Please run from a standard PowerShell window (STA mode).'
        return
    }
    $exe = (Get-Process -Id $PID).Path
    Start-Process -FilePath $exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -File "$tmpScript""
    return
}

#region OfficeCatalog
# OfficeCatalog.ps1
# Data catalog for Office versions (2007-2024 & Microsoft 365), editions, apps, add-ons, and languages.

function Get-OfficeVersionsCatalog {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{
            Id             = 'M365'
            DisplayName    = 'Microsoft 365 (Office 365)'
            Year           = 365
            Engine         = 'ODT'
            DefaultChannel = 'Current'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Microsoft 365 Apps for Enterprise'; ProductId = 'O365ProPlusRetail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Microsoft 365 Apps for Business';   ProductId = 'O365BusinessRetail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Microsoft 365 Family / Personal';     ProductId = 'O365HomePremRetail'; Channel = 'Current' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio Plan 2 (M365)'; ProductId = 'VisioProRetail' },
                [PSCustomObject]@{ Name = 'Visio Standard (M365)'; ProductId = 'VisioStdRetail' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project Plan 3/5 (M365)'; ProductId = 'ProjectProRetail' },
                [PSCustomObject]@{ Name = 'Project Standard (M365)'; ProductId = 'ProjectStdRetail' }
            )
        },
        [PSCustomObject]@{
            Id             = '2024'
            DisplayName    = 'Office 2024'
            Year           = 2024
            Engine         = 'ODT'
            DefaultChannel = 'PerpetualVL2024'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office LTSC Professional Plus 2024 (Volume)'; ProductId = 'ProPlus2024Volume'; Channel = 'PerpetualVL2024' },
                [PSCustomObject]@{ Name = 'Office Professional Plus 2024 (Retail)';      ProductId = 'ProPlus2024Retail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office LTSC Standard 2024 (Volume)';          ProductId = 'Standard2024Volume'; Channel = 'PerpetualVL2024' },
                [PSCustomObject]@{ Name = 'Office Home & Business 2024 (Retail)';        ProductId = 'HomeBusiness2024Retail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office Home 2024 (Retail)';                   ProductId = 'Home2024Retail'; Channel = 'Current' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio LTSC Professional 2024 (Volume)'; ProductId = 'VisioPro2024Volume' },
                [PSCustomObject]@{ Name = 'Visio LTSC Standard 2024 (Volume)';     ProductId = 'VisioStd2024Volume' },
                [PSCustomObject]@{ Name = 'Visio Professional 2024 (Retail)';      ProductId = 'VisioPro2024Retail' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project Professional 2024 (Volume)'; ProductId = 'ProjectPro2024Volume' },
                [PSCustomObject]@{ Name = 'Project Standard 2024 (Volume)';     ProductId = 'ProjectStd2024Volume' },
                [PSCustomObject]@{ Name = 'Project Professional 2024 (Retail)'; ProductId = 'ProjectPro2024Retail' }
            )
        },
        [PSCustomObject]@{
            Id             = '2021'
            DisplayName    = 'Office 2021'
            Year           = 2021
            Engine         = 'ODT'
            DefaultChannel = 'PerpetualVL2021'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office LTSC Professional Plus 2021 (Volume)'; ProductId = 'ProPlus2021Volume'; Channel = 'PerpetualVL2021' },
                [PSCustomObject]@{ Name = 'Office Professional Plus 2021 (Retail)';      ProductId = 'ProPlus2021Retail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office LTSC Standard 2021 (Volume)';          ProductId = 'Standard2021Volume'; Channel = 'PerpetualVL2021' },
                [PSCustomObject]@{ Name = 'Office Home & Business 2021 (Retail)';        ProductId = 'HomeBusiness2021Retail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office Home & Student 2021 (Retail)';         ProductId = 'HomeStudent2021Retail'; Channel = 'Current' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio LTSC Professional 2021 (Volume)'; ProductId = 'VisioPro2021Volume' },
                [PSCustomObject]@{ Name = 'Visio LTSC Standard 2021 (Volume)';     ProductId = 'VisioStd2021Volume' },
                [PSCustomObject]@{ Name = 'Visio Professional 2021 (Retail)';      ProductId = 'VisioPro2021Retail' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project Professional 2021 (Volume)'; ProductId = 'ProjectPro2021Volume' },
                [PSCustomObject]@{ Name = 'Project Standard 2021 (Volume)';     ProductId = 'ProjectStd2021Volume' },
                [PSCustomObject]@{ Name = 'Project Professional 2021 (Retail)'; ProductId = 'ProjectPro2021Retail' }
            )
        },
        [PSCustomObject]@{
            Id             = '2019'
            DisplayName    = 'Office 2019'
            Year           = 2019
            Engine         = 'ODT'
            DefaultChannel = 'PerpetualVL2019'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office Professional Plus 2019 (Volume)'; ProductId = 'ProPlus2019Volume'; Channel = 'PerpetualVL2019' },
                [PSCustomObject]@{ Name = 'Office Professional Plus 2019 (Retail)'; ProductId = 'ProPlus2019Retail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office Standard 2019 (Volume)';          ProductId = 'Standard2019Volume'; Channel = 'PerpetualVL2019' },
                [PSCustomObject]@{ Name = 'Office Home & Business 2019 (Retail)';   ProductId = 'HomeBusiness2019Retail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office Home & Student 2019 (Retail)';    ProductId = 'HomeStudent2019Retail'; Channel = 'Current' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio Professional 2019 (Volume)'; ProductId = 'VisioPro2019Volume' },
                [PSCustomObject]@{ Name = 'Visio Standard 2019 (Volume)';     ProductId = 'VisioStd2019Volume' },
                [PSCustomObject]@{ Name = 'Visio Professional 2019 (Retail)'; ProductId = 'VisioPro2019Retail' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project Professional 2019 (Volume)'; ProductId = 'ProjectPro2019Volume' },
                [PSCustomObject]@{ Name = 'Project Standard 2019 (Volume)';     ProductId = 'ProjectStd2019Volume' },
                [PSCustomObject]@{ Name = 'Project Professional 2019 (Retail)'; ProductId = 'ProjectPro2019Retail' }
            )
        },
        [PSCustomObject]@{
            Id             = '2016'
            DisplayName    = 'Office 2016'
            Year           = 2016
            Engine         = 'ODT'
            DefaultChannel = 'Broad'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office Professional Plus 2016 (Retail / C2R)'; ProductId = 'ProPlusRetail'; Channel = 'Broad' },
                [PSCustomObject]@{ Name = 'Office Standard 2016 (Retail / C2R)';          ProductId = 'StandardRetail'; Channel = 'Broad' },
                [PSCustomObject]@{ Name = 'Office Home & Business 2016 (Retail)';         ProductId = 'HomeBusinessRetail'; Channel = 'Broad' },
                [PSCustomObject]@{ Name = 'Office Home & Student 2016 (Retail)';          ProductId = 'HomeStudentRetail'; Channel = 'Broad' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio Professional 2016 (Retail)'; ProductId = 'VisioProRetail' },
                [PSCustomObject]@{ Name = 'Visio Standard 2016 (Retail)';     ProductId = 'VisioStdRetail' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project Professional 2016 (Retail)'; ProductId = 'ProjectProRetail' },
                [PSCustomObject]@{ Name = 'Project Standard 2016 (Retail)';     ProductId = 'ProjectStdRetail' }
            )
        },
        [PSCustomObject]@{
            Id             = '2013'
            DisplayName    = 'Office 2013'
            Year           = 2013
            Engine         = 'ODT2013'
            DefaultChannel = 'Current'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office Professional Plus 2013 (C2R / MSI)'; ProductId = 'ProPlusRetail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office Home & Business 2013 (C2R / MSI)';   ProductId = 'HomeBusinessRetail'; Channel = 'Current' },
                [PSCustomObject]@{ Name = 'Office Home & Student 2013 (C2R / MSI)';    ProductId = 'HomeStudentRetail'; Channel = 'Current' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio Professional 2013'; ProductId = 'VisioProRetail' },
                [PSCustomObject]@{ Name = 'Visio Standard 2013';     ProductId = 'VisioStdRetail' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project Professional 2013'; ProductId = 'ProjectProRetail' },
                [PSCustomObject]@{ Name = 'Project Standard 2013';     ProductId = 'ProjectStdRetail' }
            )
        },
        [PSCustomObject]@{
            Id             = '2010'
            DisplayName    = 'Office 2010 (Legacy MSI)'
            Year           = 2010
            Engine         = 'MSI'
            DefaultChannel = 'MSI'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office Professional Plus 2010 (MSI)'; ProductId = 'ProPlus'; Channel = 'MSI' },
                [PSCustomObject]@{ Name = 'Office Standard 2010 (MSI)';          ProductId = 'Standard'; Channel = 'MSI' },
                [PSCustomObject]@{ Name = 'Office Home & Business 2010 (MSI)';   ProductId = 'HomeBusiness'; Channel = 'MSI' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio 2010 (Separate MSI Setup)'; ProductId = 'Visio2010' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project 2010 (Separate MSI Setup)'; ProductId = 'Project2010' }
            )
        },
        [PSCustomObject]@{
            Id             = '2007'
            DisplayName    = 'Office 2007 (Legacy MSI)'
            Year           = 2007
            Engine         = 'MSI'
            DefaultChannel = 'MSI'
            Editions       = @(
                [PSCustomObject]@{ Name = 'Office Enterprise 2007 (MSI)';        ProductId = 'Enterprise'; Channel = 'MSI' },
                [PSCustomObject]@{ Name = 'Office Professional Plus 2007 (MSI)'; ProductId = 'ProPlus'; Channel = 'MSI' },
                [PSCustomObject]@{ Name = 'Office Standard 2007 (MSI)';          ProductId = 'Standard'; Channel = 'MSI' }
            )
            VisioOptions   = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Visio 2007 (Separate MSI Setup)'; ProductId = 'Visio2007' }
            )
            ProjectOptions = @(
                [PSCustomObject]@{ Name = 'None'; ProductId = '' },
                [PSCustomObject]@{ Name = 'Project 2007 (Separate MSI Setup)'; ProductId = 'Project2007' }
            )
        }
    )
}

function Get-OfficeAppsCatalog {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{ Id = 'Word';       Name = 'Microsoft Word';              OdtExcludeId = 'Word';       MsiOptionId = 'WORDFiles';       DefaultSelected = $true;  Category = 'Core' },
        [PSCustomObject]@{ Id = 'Excel';      Name = 'Microsoft Excel';             OdtExcludeId = 'Excel';      MsiOptionId = 'EXCELFiles';      DefaultSelected = $true;  Category = 'Core' },
        [PSCustomObject]@{ Id = 'PowerPoint'; Name = 'Microsoft PowerPoint';        OdtExcludeId = 'PowerPoint'; MsiOptionId = 'PPTFiles';        DefaultSelected = $true;  Category = 'Core' },
        [PSCustomObject]@{ Id = 'Outlook';    Name = 'Microsoft Outlook';           OdtExcludeId = 'Outlook';    MsiOptionId = 'OUTLOOKFiles';    DefaultSelected = $true;  Category = 'Core' },
        [PSCustomObject]@{ Id = 'OneNote';    Name = 'Microsoft OneNote';           OdtExcludeId = 'OneNote';    MsiOptionId = 'OneNoteFiles';    DefaultSelected = $true;  Category = 'Core' },
        [PSCustomObject]@{ Id = 'Access';     Name = 'Microsoft Access';            OdtExcludeId = 'Access';     MsiOptionId = 'ACCESSFiles';     DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Publisher';  Name = 'Microsoft Publisher';         OdtExcludeId = 'Publisher';  MsiOptionId = 'PUBPrimary';      DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Teams';      Name = 'Microsoft Teams';             OdtExcludeId = 'Teams';      MsiOptionId = '';                DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'OneDrive';   Name = 'OneDrive Desktop';            OdtExcludeId = 'OneDrive';   MsiOptionId = '';                DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Lync';       Name = 'Skype for Business / Lync';   OdtExcludeId = 'Lync';       MsiOptionId = '';                DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Groove';     Name = 'OneDrive for Business (Groove)'; OdtExcludeId = 'Groove';  MsiOptionId = 'GrooveFiles';     DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'InfoPath';   Name = 'Microsoft InfoPath (Legacy)'; OdtExcludeId = 'InfoPath';   MsiOptionId = 'XDOCSFiles';      DefaultSelected = $false; Category = 'Legacy' },
        [PSCustomObject]@{ Id = 'Bing';       Name = 'Bing Search Extension';       OdtExcludeId = 'Bing';       MsiOptionId = '';                DefaultSelected = $false; Category = 'Extra' }
    )
}

function Get-OfficeLanguagesCatalog {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{ Code = 'MatchOS'; Name = 'Match Windows OS Language';          NativeName = 'Auto (MatchOS)';   DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'he-il';   Name = 'Hebrew (Israel)';                    NativeName = 'עברית';            DefaultSelected = $true  },
        [PSCustomObject]@{ Code = 'en-us';   Name = 'English (United States)';            NativeName = 'English (US)';     DefaultSelected = $true  },
        [PSCustomObject]@{ Code = 'en-gb';   Name = 'English (United Kingdom)';           NativeName = 'English (UK)';     DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ar-sa';   Name = 'Arabic (Saudi Arabia)';              NativeName = 'العربية';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ru-ru';   Name = 'Russian';                            NativeName = 'Русский';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'fr-fr';   Name = 'French';                             NativeName = 'Français';         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'de-de';   Name = 'German';                             NativeName = 'Deutsch';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'es-es';   Name = 'Spanish';                            NativeName = 'Español';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'it-it';   Name = 'Italian';                            NativeName = 'Italiano';         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'pt-br';   Name = 'Portuguese (Brazil)';                NativeName = 'Português (BR)';   DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'pt-pt';   Name = 'Portuguese (Portugal)';              NativeName = 'Português (PT)';   DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'nl-nl';   Name = 'Dutch';                              NativeName = 'Nederlands';       DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'pl-pl';   Name = 'Polish';                             NativeName = 'Polski';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'tr-tr';   Name = 'Turkish';                            NativeName = 'Türkçe';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'uk-ua';   Name = 'Ukrainian';                          NativeName = 'Українська';       DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ja-jp';   Name = 'Japanese';                           NativeName = '日本語';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'zh-cn';   Name = 'Chinese (Simplified)';               NativeName = '简体中文';         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'zh-tw';   Name = 'Chinese (Traditional)';              NativeName = '繁體中文';         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ko-kr';   Name = 'Korean';                             NativeName = '한국어';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'hi-in';   Name = 'Hindi';                              NativeName = 'हिन्दी';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'sv-se';   Name = 'Swedish';                            NativeName = 'Svenska';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'da-dk';   Name = 'Danish';                             NativeName = 'Dansk';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'nb-no';   Name = 'Norwegian (Bokmål)';                 NativeName = 'Norsk';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'fi-fi';   Name = 'Finnish';                            NativeName = 'Suomi';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'el-gr';   Name = 'Greek';                              NativeName = 'Ελληνικά';         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'cs-cz';   Name = 'Czech';                              NativeName = 'Čeština';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ro-ro';   Name = 'Romanian';                           NativeName = 'Română';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'hu-hu';   Name = 'Hungarian';                          NativeName = 'Magyar';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'th-th';   Name = 'Thai';                               NativeName = 'ไทย';              DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'vi-vn';   Name = 'Vietnamese';                         NativeName = 'Tiếng Việt';       DefaultSelected = $false }
    )
}

function Get-OfficeUpdateChannels {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{ Id = 'Current';           Name = 'Current Channel (Latest features)' },
        [PSCustomObject]@{ Id = 'MonthlyEnterprise'; Name = 'Monthly Enterprise Channel' },
        [PSCustomObject]@{ Id = 'SemiAnnual';        Name = 'Semi-Annual Enterprise Channel' },
        [PSCustomObject]@{ Id = 'PerpetualVL2024';   Name = 'Office LTSC 2024 Perpetual VL' },
        [PSCustomObject]@{ Id = 'PerpetualVL2021';   Name = 'Office LTSC 2021 Perpetual VL' },
        [PSCustomObject]@{ Id = 'PerpetualVL2019';   Name = 'Office 2019 Perpetual VL' },
        [PSCustomObject]@{ Id = 'Broad';             Name = 'Office 2016 C2R Broad' }
    )
}

#endregion

#region ConfigGenerator
# ConfigGenerator.ps1
# Generates ODT configuration.xml (2013-2024 / M365) and Legacy MSI config.xml (2007-2010).

function ConvertTo-XmlEscaped {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return '' }
    return [System.Security.SecurityElement]::Escape($Value)
}

function New-OfficeConfigurationXml {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('ODT', 'ODT2013', 'MSI')]
        [string]$Engine,

        [Parameter(Mandatory)]
        [string]$ProductId,

        [string]$Architecture = '64',
        [string]$Channel = 'Current',
        [string[]]$Languages = @('en-us'),
        [string[]]$ExcludedAppIds = @(),
        [string]$VisioProductId = '',
        [string]$ProjectProductId = '',
        [bool]$IncludeProofingTools = $false,
        [bool]$AcceptEula = $true,
        [bool]$SilentInstall = $false,
        [bool]$RemoveMsi = $true,
        [bool]$EnableUpdates = $true,
        [string]$ProductKey = '',
        [string]$SourcePath = '',
        [string]$CompanyName = ''
    )

    if (-not $Languages -or $Languages.Count -eq 0) {
        $Languages = @('en-us')
    }

    if ($Engine -eq 'MSI') {
        return New-MsiConfigXml `
            -ProductId $ProductId `
            -Languages $Languages `
            -ExcludedAppIds $ExcludedAppIds `
            -SilentInstall $SilentInstall `
            -AcceptEula $AcceptEula `
            -ProductKey $ProductKey `
            -CompanyName $CompanyName
    }

    $archAttr = if ($Architecture -eq '32') { '32' } else { '64' }
    $displayLevel = if ($SilentInstall) { 'None' } else { 'Full' }
    $eulaAttr = if ($AcceptEula) { 'TRUE' } else { 'FALSE' }
    $updatesAttr = if ($EnableUpdates) { 'TRUE' } else { 'FALSE' }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('<Configuration>')

    $addAttrs = @("OfficeClientEdition=`"$archAttr`"")
    if (-not [string]::IsNullOrWhiteSpace($Channel) -and $Engine -ne 'ODT2013') {
        $addAttrs += "Channel=`"$(ConvertTo-XmlEscaped $Channel)`""
    }
    if (-not [string]::IsNullOrWhiteSpace($SourcePath)) {
        $addAttrs += "SourcePath=`"$(ConvertTo-XmlEscaped $SourcePath)`""
    }
    [void]$sb.AppendLine("  <Add $($addAttrs -join ' ')>")

    # Primary Office Product
    $prodAttrs = @("ID=`"$(ConvertTo-XmlEscaped $ProductId)`"")
    if (-not [string]::IsNullOrWhiteSpace($ProductKey)) {
        $prodAttrs += "PIDKEY=`"$(ConvertTo-XmlEscaped $ProductKey.Trim())`""
    }
    [void]$sb.AppendLine("    <Product $($prodAttrs -join ' ')>")

    foreach ($lang in $Languages) {
        [void]$sb.AppendLine("      <Language ID=`"$(ConvertTo-XmlEscaped $lang)`" />")
    }

    foreach ($appId in ($ExcludedAppIds | Sort-Object -Unique)) {
        if (-not [string]::IsNullOrWhiteSpace($appId)) {
            [void]$sb.AppendLine("      <ExcludeApp ID=`"$(ConvertTo-XmlEscaped $appId)`" />")
        }
    }
    [void]$sb.AppendLine('    </Product>')

    # Optional Visio Add-on
    if (-not [string]::IsNullOrWhiteSpace($VisioProductId)) {
        [void]$sb.AppendLine("    <Product ID=`"$(ConvertTo-XmlEscaped $VisioProductId)`">")
        foreach ($lang in $Languages) {
            [void]$sb.AppendLine("      <Language ID=`"$(ConvertTo-XmlEscaped $lang)`" />")
        }
        [void]$sb.AppendLine('    </Product>')
    }

    # Optional Project Add-on
    if (-not [string]::IsNullOrWhiteSpace($ProjectProductId)) {
        [void]$sb.AppendLine("    <Product ID=`"$(ConvertTo-XmlEscaped $ProjectProductId)`">")
        foreach ($lang in $Languages) {
            [void]$sb.AppendLine("      <Language ID=`"$(ConvertTo-XmlEscaped $lang)`" />")
        }
        [void]$sb.AppendLine('    </Product>')
    }

    # Optional Proofing Tools (exclude MatchOS because ProofingTools expects explicit locale IDs)
    if ($IncludeProofingTools) {
        $explicitLangs = $Languages | Where-Object { $_ -ne 'MatchOS' }
        if ($explicitLangs.Count -gt 0) {
            [void]$sb.AppendLine('    <Product ID="ProofingTools">')
            foreach ($lang in $explicitLangs) {
                [void]$sb.AppendLine("      <Language ID=`"$(ConvertTo-XmlEscaped $lang)`" />")
            }
            [void]$sb.AppendLine('    </Product>')
        }
    }

    [void]$sb.AppendLine('  </Add>')

    if ($RemoveMsi) {
        [void]$sb.AppendLine('  <RemoveMSI />')
    }

    [void]$sb.AppendLine("  <Updates Enabled=`"$updatesAttr`" />")
    [void]$sb.AppendLine("  <Display Level=`"$displayLevel`" AcceptEULA=`"$eulaAttr`" />")
    [void]$sb.AppendLine('  <Property Name="AUTOACTIVATE" Value="0" />')
    [void]$sb.AppendLine('  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />')
    [void]$sb.AppendLine('</Configuration>')

    return $sb.ToString()
}

function New-MsiConfigXml {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ProductId,
        [string[]]$Languages = @('en-us'),
        [string[]]$ExcludedAppIds = @(),
        [bool]$SilentInstall = $false,
        [bool]$AcceptEula = $true,
        [string]$ProductKey = '',
        [string]$CompanyName = ''
    )

    $appsCatalog = Get-OfficeAppsCatalog
    $displayLevel = if ($SilentInstall) { 'none' } else { 'basic' }
    $completionNotice = if ($SilentInstall) { 'no' } else { 'yes' }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("<Configuration Product=`"$(ConvertTo-XmlEscaped $ProductId)`">")
    [void]$sb.AppendLine("  <Display Level=`"$displayLevel`" CompletionNotice=`"$completionNotice`" SuppressModal=`"yes`" AcceptEula=`"$(if ($AcceptEula) { 'Yes' } else { 'No' })`" />")
    [void]$sb.AppendLine('  <Logging Type="standard" Path="%temp%" Template="Microsoft_Office_Setup(*).txt" />')

    if (-not [string]::IsNullOrWhiteSpace($ProductKey)) {
        $cleanKey = $ProductKey.Trim() -replace '-', ''
        [void]$sb.AppendLine("  <PIDKEY Value=`"$(ConvertTo-XmlEscaped $cleanKey)`" />")
    }

    if (-not [string]::IsNullOrWhiteSpace($CompanyName)) {
        [void]$sb.AppendLine("  <COMPANYNAME Value=`"$(ConvertTo-XmlEscaped $CompanyName)`" />")
    }

    $explicitLangs = $Languages | Where-Object { $_ -ne 'MatchOS' }
    if ($explicitLangs.Count -gt 0) {
        [void]$sb.AppendLine('  <AddLanguage Id="match" ShellTransform="yes" />')
        foreach ($lang in $explicitLangs) {
            [void]$sb.AppendLine("  <AddLanguage Id=`"$(ConvertTo-XmlEscaped $lang)`" />")
        }
    }

    foreach ($app in $appsCatalog) {
        if (-not [string]::IsNullOrWhiteSpace($app.MsiOptionId)) {
            $state = if ($ExcludedAppIds -contains $app.OdtExcludeId) { 'Absent' } else { 'Local' }
            [void]$sb.AppendLine("  <OptionState Id=`"$($app.MsiOptionId)`" State=`"$state`" Children=`"force`" />")
        }
    }

    [void]$sb.AppendLine('  <Setting Id="SETUP_REBOOT" Value="Never" />')
    [void]$sb.AppendLine('</Configuration>')
    return $sb.ToString()
}

#endregion

#region DeploymentEngine
# DeploymentEngine.ps1
# Handles ODT download/extraction and Office installation execution (ODT C2R and Legacy MSI).

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-OdtDownloadUrl {
    [CmdletBinding()]
    param()

    $detailsUrl = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $response = Invoke-WebRequest -Uri $detailsUrl -UseBasicParsing -TimeoutSec 20
        $match = [regex]::Match($response.Content, 'https://download\.microsoft\.com/download/[^"''\s<>]+officedeploymenttool_[^"''\s<>]+\.exe')
        if ($match.Success) {
            return $match.Value
        }
    }
    catch {
        # Fallback below
    }

    # Official Microsoft fallback URL
    return 'https://download.microsoft.com/download/2/7/A/27AF1BE6-DD20-4CB4-B154-EBAB8A7D4A7E/officedeploymenttool_18129-20030.exe'
}

function Install-OfficeDeploymentTool {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$WorkDir,
        [scriptblock]$LogCallback
    )

    $log = {
        param([string]$Message)
        if ($LogCallback) { & $LogCallback $Message }
    }

    if (-not (Test-Path $WorkDir)) {
        New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
    }

    $setupExe = Join-Path $WorkDir 'setup.exe'
    if (Test-Path $setupExe) {
        & $log "Found existing ODT setup.exe at $setupExe"
        return $setupExe
    }

    $odtUrl = Get-OdtDownloadUrl
    $odtInstaller = Join-Path $WorkDir 'officedeploymenttool.exe'

    & $log "Downloading official Microsoft Office Deployment Tool..."
    & $log "Source: $odtUrl"

    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -Uri $odtUrl -OutFile $odtInstaller -UseBasicParsing -TimeoutSec 120

    if (-not (Test-Path $odtInstaller)) {
        throw "Failed to download Office Deployment Tool from $odtUrl"
    }

    & $log "Extracting Office Deployment Tool to $WorkDir..."
    $extractProc = Start-Process -FilePath $odtInstaller -ArgumentList "/quiet /extract:`"$WorkDir`"" -Wait -PassThru -NoNewWindow
    if ($extractProc.ExitCode -ne 0) {
        throw "ODT extraction failed with exit code $($extractProc.ExitCode)"
    }

    if (-not (Test-Path $setupExe)) {
        throw "ODT extracted, but setup.exe was not found in $WorkDir"
    }

    & $log "ODT setup.exe ready."
    return $setupExe
}

function Invoke-OfficeDeployment {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('ODT', 'ODT2013', 'MSI')]
        [string]$Engine,

        [Parameter(Mandatory)]
        [string]$XmlContent,

        [ValidateSet('Configure', 'Download')]
        [string]$Mode = 'Configure',

        [string]$MsiSetupPath = '',
        [string]$WorkDir = (Join-Path $env:TEMP 'OfficeInstaller'),
        [scriptblock]$LogCallback
    )

    $log = {
        param([string]$Message)
        if ($LogCallback) { & $LogCallback $Message }
    }

    if (-not (Test-Path $WorkDir)) {
        New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
    }

    if ($Engine -eq 'MSI') {
        if ([string]::IsNullOrWhiteSpace($MsiSetupPath) -or -not (Test-Path $MsiSetupPath)) {
            throw "Legacy Office 2007/2010 requires a valid path to setup.exe (from your ISO or extracted installer folder)."
        }

        $resolvedSetup = $MsiSetupPath
        if ((Get-Item $MsiSetupPath).PSIsContainer) {
            $resolvedSetup = Join-Path $MsiSetupPath 'setup.exe'
        }
        if (-not (Test-Path $resolvedSetup)) {
            throw "Could not find setup.exe at '$resolvedSetup'."
        }

        $msiConfigPath = Join-Path $WorkDir 'config.xml'
        $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
        [System.IO.File]::WriteAllText($msiConfigPath, $XmlContent, $utf8NoBom)

        & $log "Saved MSI config.xml to $msiConfigPath"
        & $log "Launching Legacy MSI Installer: `"$resolvedSetup`" /config `"$msiConfigPath`""

        $proc = Start-Process -FilePath $resolvedSetup -ArgumentList "/config `"$msiConfigPath`"" -Wait -PassThru
        & $log "Installer exited with code: $($proc.ExitCode)"
        return $proc.ExitCode
    }

    # Click-to-Run via Office Deployment Tool (2013-2024 / M365)
    $setupExe = Install-OfficeDeploymentTool -WorkDir $WorkDir -LogCallback $LogCallback
    $configXmlPath = Join-Path $WorkDir 'configuration.xml'
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($configXmlPath, $XmlContent, $utf8NoBom)

    & $log "Saved configuration.xml to $configXmlPath"
    $odtArg = if ($Mode -eq 'Download') { '/download' } else { '/configure' }
    & $log "Running: `"$setupExe`" $odtArg `"$configXmlPath`""
    & $log "Please wait — Microsoft Office Setup is downloading and installing..."

    $proc = Start-Process -FilePath $setupExe -ArgumentList "$odtArg `"$configXmlPath`"" -Wait -PassThru
    & $log "Office setup exited with code: $($proc.ExitCode)"
    return $proc.ExitCode
}

#endregion

#region GuiController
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

#endregion

#region EmbeddedXaml
$EmbeddedMainWindowXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Office Installer (2007 - 2024 &amp; M365)"
        Height="760" Width="1120"
        MinHeight="660" MinWidth="960"
        WindowStartupLocation="CenterScreen"
        Background="#0F172A"
        Foreground="#F8FAFC"
        FontFamily="Segoe UI">

    <Window.Resources>
        <SolidColorBrush x:Key="BgPrimary" Color="#0F172A"/>
        <SolidColorBrush x:Key="BgCard" Color="#1E293B"/>
        <SolidColorBrush x:Key="BgInput" Color="#0B1220"/>
        <SolidColorBrush x:Key="BorderSubtle" Color="#334155"/>
        <SolidColorBrush x:Key="AccentBlue" Color="#3B82F6"/>
        <SolidColorBrush x:Key="AccentBlueHover" Color="#2563EB"/>
        <SolidColorBrush x:Key="TextPrimary" Color="#F8FAFC"/>
        <SolidColorBrush x:Key="TextMuted" Color="#94A3B8"/>

        <Style TargetType="TextBlock">
            <Setter Property="Foreground" Value="#F8FAFC"/>
        </Style>

        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="#E2E8F0"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Margin" Value="0,4,0,4"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Cursor" Value="Hand"/>
        </Style>

        <Style TargetType="RadioButton">
            <Setter Property="Foreground" Value="#E2E8F0"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Cursor" Value="Hand"/>
        </Style>

        <Style TargetType="TextBox">
            <Setter Property="Background" Value="#0B1220"/>
            <Setter Property="Foreground" Value="#F8FAFC"/>
            <Setter Property="BorderBrush" Value="#334155"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="CaretBrush" Value="#F8FAFC"/>
        </Style>

        <Style TargetType="ComboBox">
            <Setter Property="Background" Value="#0B1220"/>
            <Setter Property="Foreground" Value="#0F172A"/>
            <Setter Property="BorderBrush" Value="#334155"/>
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="FontSize" Value="13"/>
        </Style>

        <Style x:Key="PrimaryButton" TargetType="Button">
            <Setter Property="Background" Value="#3B82F6"/>
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="18,10"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="border" Property="Background" Value="#2563EB"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="border" Property="Background" Value="#334155"/>
                                <Setter Property="Foreground" Value="#64748B"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="SecondaryButton" TargetType="Button">
            <Setter Property="Background" Value="#1E293B"/>
            <Setter Property="Foreground" Value="#E2E8F0"/>
            <Setter Property="BorderBrush" Value="#334155"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="12,7"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="border" Property="Background" Value="#334155"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="border" Property="Opacity" Value="0.5"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="TabControl">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
        </Style>

        <Style TargetType="TabItem">
            <Setter Property="Foreground" Value="#94A3B8"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Padding" Value="16,8"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border x:Name="Border" Background="Transparent" BorderThickness="0,0,0,2" BorderBrush="Transparent" Padding="{TemplateBinding Padding}" Margin="0,0,8,0" Cursor="Hand">
                            <ContentPresenter ContentSource="Header"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Border" Property="BorderBrush" Value="#3B82F6"/>
                                <Setter Property="Foreground" Value="#F8FAFC"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter Property="Foreground" Value="#E2E8F0"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>

    <Grid Margin="18">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- Header -->
        <Border Grid.Row="0" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="18,14" Margin="0,0,0,14">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0">
                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                        <TextBlock Text="Microsoft Office Custom Installer" FontSize="20" FontWeight="Bold" Foreground="#F8FAFC"/>
                        <Border x:Name="AdminBadge" Background="#14532D" CornerRadius="4" Padding="8,2" Margin="12,0,0,0" VerticalAlignment="Center">
                            <TextBlock x:Name="AdminBadgeText" Text="Administrator" FontSize="11" FontWeight="SemiBold" Foreground="#86EFAC"/>
                        </Border>
                    </StackPanel>
                    <TextBlock Text="Install Office 2007 - 2024 &amp; Microsoft 365 with custom apps, add-ons, and multi-language packs" FontSize="12" Foreground="#94A3B8" Margin="0,4,0,0"/>
                </StackPanel>
                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                    <Button x:Name="BtnElevate" Content="Restart as Admin" Style="{StaticResource SecondaryButton}" Margin="0,0,8,0" Visibility="Collapsed"/>
                    <Button x:Name="BtnPresetRecommended" Content="Recommended" Style="{StaticResource SecondaryButton}" Margin="0,0,8,0"/>
                    <Button x:Name="BtnPresetFull" Content="Full Suite" Style="{StaticResource SecondaryButton}"/>
                </StackPanel>
            </Grid>
        </Border>

        <!-- Main Tabs -->
        <TabControl x:Name="MainTabs" Grid.Row="1">
            <!-- Tab 1: Office, Apps & Languages -->
            <TabItem Header="1. Version, Apps &amp; Languages">
                <Grid Margin="0,12,0,0">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="1.05*"/>
                        <ColumnDefinition Width="1.1*"/>
                        <ColumnDefinition Width="1.05*"/>
                    </Grid.ColumnDefinitions>

                    <!-- Column 1: Version & Add-ons -->
                    <Border Grid.Column="0" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,10,0">
                        <ScrollViewer VerticalScrollBarVisibility="Auto">
                            <StackPanel>
                                <TextBlock Text="Office Version &amp; Edition" FontSize="15" FontWeight="SemiBold" Margin="0,0,0,12"/>

                                <TextBlock Text="Office Version (2007 - 2024 / M365)" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                                <ComboBox x:Name="CmbVersion" Margin="0,0,0,12"/>

                                <TextBlock Text="Edition / Product" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                                <ComboBox x:Name="CmbEdition" Margin="0,0,0,12"/>

                                <TextBlock Text="Architecture" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                                <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
                                    <RadioButton x:Name="RbArch64" Content="64-bit (Recommended)" IsChecked="True" Margin="0,0,16,0"/>
                                    <RadioButton x:Name="RbArch32" Content="32-bit (x86)"/>
                                </StackPanel>

                                <TextBlock Text="Update Channel" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                                <ComboBox x:Name="CmbChannel" Margin="0,0,0,14"/>

                                <!-- Legacy MSI Source Panel (2007/2010) -->
                                <Border x:Name="MsiSourcePanel" Background="#0B1220" BorderBrush="#F59E0B" BorderThickness="1" CornerRadius="6" Padding="10" Margin="0,0,0,14" Visibility="Collapsed">
                                    <StackPanel>
                                        <TextBlock Text="Legacy MSI Setup Path (2007 / 2010)" FontSize="12" FontWeight="SemiBold" Foreground="#FBBF24"/>
                                        <TextBlock Text="Microsoft no longer hosts public CDN downloads for 2007/2010. Select your extracted ISO folder or setup.exe:" TextWrapping="Wrap" FontSize="11" Foreground="#CBD5E1" Margin="0,4,0,8"/>
                                        <Grid>
                                            <Grid.ColumnDefinitions>
                                                <ColumnDefinition Width="*"/>
                                                <ColumnDefinition Width="Auto"/>
                                            </Grid.ColumnDefinitions>
                                            <TextBox x:Name="TxtMsiPath" Grid.Column="0" Margin="0,0,6,0"/>
                                            <Button x:Name="BtnBrowseMsi" Grid.Column="1" Content="Browse" Style="{StaticResource SecondaryButton}"/>
                                        </Grid>
                                    </StackPanel>
                                </Border>

                                <Separator Background="#334155" Margin="0,4,0,12"/>
                                <TextBlock Text="Add-ons &amp; Companion Suites" FontSize="15" FontWeight="SemiBold" Margin="0,0,0,10"/>

                                <TextBlock Text="Microsoft Visio" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                                <ComboBox x:Name="CmbVisio" Margin="0,0,0,10"/>

                                <TextBlock Text="Microsoft Project" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                                <ComboBox x:Name="CmbProject" Margin="0,0,0,10"/>

                                <CheckBox x:Name="ChkProofingTools" Content="Include Proofing Tools for selected languages"/>
                            </StackPanel>
                        </ScrollViewer>
                    </Border>

                    <!-- Column 2: Applications Selection -->
                    <Border Grid.Column="1" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,10,0">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>

                            <TextBlock Grid.Row="0" Text="Applications to Install" FontSize="15" FontWeight="SemiBold" Margin="0,0,0,8"/>

                            <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,0,0,10">
                                <Button x:Name="BtnAppsAll" Content="Select All" Style="{StaticResource SecondaryButton}" Margin="0,0,6,0"/>
                                <Button x:Name="BtnAppsCore" Content="Core Only" Style="{StaticResource SecondaryButton}" Margin="0,0,6,0"/>
                                <Button x:Name="BtnAppsNone" Content="Clear" Style="{StaticResource SecondaryButton}"/>
                            </StackPanel>

                            <ScrollViewer Grid.Row="2" VerticalScrollBarVisibility="Auto">
                                <StackPanel x:Name="AppsPanel"/>
                            </ScrollViewer>
                        </Grid>
                    </Border>

                    <!-- Column 3: Languages Selection -->
                    <Border Grid.Column="2" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="16">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>

                            <Grid Grid.Row="0" Margin="0,0,0,8">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="Auto"/>
                                </Grid.ColumnDefinitions>
                                <TextBlock Grid.Column="0" Text="Languages" FontSize="15" FontWeight="SemiBold"/>
                                <TextBlock x:Name="TxtLangCount" Grid.Column="1" Text="2 selected" FontSize="12" Foreground="#60A5FA" VerticalAlignment="Center"/>
                            </Grid>

                            <Grid Grid.Row="1" Margin="0,0,0,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="Auto"/>
                                </Grid.ColumnDefinitions>
                                <TextBox x:Name="TxtLangSearch" Grid.Column="0" Margin="0,0,6,0" ToolTip="Search languages (e.g. Hebrew, English, ar-sa)"/>
                                <Button x:Name="BtnLangClear" Grid.Column="1" Content="Clear" Style="{StaticResource SecondaryButton}"/>
                            </Grid>

                            <ScrollViewer Grid.Row="2" VerticalScrollBarVisibility="Auto">
                                <StackPanel x:Name="LanguagesPanel"/>
                            </ScrollViewer>
                        </Grid>
                    </Border>
                </Grid>
            </TabItem>

            <!-- Tab 2: Advanced Options -->
            <TabItem Header="2. Installation Options">
                <Border Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="20" Margin="0,12,0,0">
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>

                        <StackPanel Grid.Column="0" Margin="0,0,18,0">
                            <TextBlock Text="Deployment Behavior" FontSize="15" FontWeight="SemiBold" Margin="0,0,0,12"/>
                            <CheckBox x:Name="ChkAcceptEula" Content="Automatically accept Microsoft License Terms (EULA)" IsChecked="True"/>
                            <CheckBox x:Name="ChkSilentInstall" Content="Silent installation (hide Microsoft setup progress UI)"/>
                            <CheckBox x:Name="ChkRemoveMsi" Content="Uninstall previous MSI Office versions before installing" IsChecked="True"/>
                            <CheckBox x:Name="ChkEnableUpdates" Content="Enable automatic Office updates" IsChecked="True"/>

                            <TextBlock Text="Optional Product Key (MAK / Retail Key)" FontSize="12" Foreground="#94A3B8" Margin="0,16,0,4"/>
                            <TextBox x:Name="TxtProductKey" ToolTip="XXXXX-XXXXX-XXXXX-XXXXX-XXXXX"/>
                        </StackPanel>

                        <StackPanel Grid.Column="1">
                            <TextBlock Text="Offline / Local Cache Options" FontSize="15" FontWeight="SemiBold" Margin="0,0,0,12"/>
                            <TextBlock Text="Local SourcePath (optional — leave empty to stream from Microsoft CDN)" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                            <TextBox x:Name="TxtSourcePath" Margin="0,0,0,14"/>

                            <TextBlock Text="Company / Organization Name (MSI 2007/2010)" FontSize="12" Foreground="#94A3B8" Margin="0,0,0,4"/>
                            <TextBox x:Name="TxtCompanyName" Margin="0,0,0,16"/>

                            <StackPanel Orientation="Horizontal">
                                <Button x:Name="BtnExportXml" Content="Export configuration.xml" Style="{StaticResource SecondaryButton}"/>
                            </StackPanel>
                        </StackPanel>
                    </Grid>
                </Border>
            </TabItem>

            <!-- Tab 3: XML Preview & Log -->
            <TabItem x:Name="TabPreviewLog" Header="3. XML Preview &amp; Log">
                <Grid Margin="0,12,0,0">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>

                    <Border Grid.Column="0" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,10,0">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <Grid Grid.Row="0" Margin="0,0,0,10">
                                <TextBlock Text="Generated XML Configuration" FontSize="15" FontWeight="SemiBold" VerticalAlignment="Center"/>
                                <Button x:Name="BtnCopyXml" Content="Copy XML" Style="{StaticResource SecondaryButton}" HorizontalAlignment="Right"/>
                            </Grid>
                            <TextBox x:Name="TxtXmlPreview" Grid.Row="1" FontFamily="Consolas" FontSize="12" IsReadOnly="True" AcceptsReturn="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
                        </Grid>
                    </Border>

                    <Border Grid.Column="1" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="16">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <Grid Grid.Row="0" Margin="0,0,0,10">
                                <TextBlock Text="Deployment Log" FontSize="15" FontWeight="SemiBold" VerticalAlignment="Center"/>
                                <Button x:Name="BtnClearLog" Content="Clear Log" Style="{StaticResource SecondaryButton}" HorizontalAlignment="Right"/>
                            </Grid>
                            <TextBox x:Name="TxtLog" Grid.Row="1" FontFamily="Consolas" FontSize="12" IsReadOnly="True" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"/>
                        </Grid>
                    </Border>
                </Grid>
            </TabItem>
        </TabControl>

        <!-- Footer -->
        <Border Grid.Row="2" Background="#1E293B" BorderBrush="#334155" BorderThickness="1" CornerRadius="10" Padding="16,12" Margin="0,14,0,0">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0" VerticalAlignment="Center">
                    <TextBlock x:Name="TxtStatus" Text="Ready. Select your Office version, apps, and languages." FontSize="13" Foreground="#CBD5E1"/>
                </StackPanel>
                <StackPanel Grid.Column="1" Orientation="Horizontal">
                    <Button x:Name="BtnDownloadOnly" Content="Download Only" Style="{StaticResource SecondaryButton}" Margin="0,0,10,0"/>
                    <Button x:Name="BtnInstall" Content="Install Office" Style="{StaticResource PrimaryButton}"/>
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>

'@
#endregion

Start-OfficeInstallerGui -XamlContent $EmbeddedMainWindowXaml