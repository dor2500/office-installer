# Microsoft Office Custom Installer GUI (2007 - 2024 and Microsoft 365)
# Run directly via PowerShell:
# irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex

$ErrorActionPreference = 'Stop'

# Ensure STA mode for WPF
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    Write-Warning 'PowerShell is not in STA mode. Relaunching in STA...'
    $exe = (Get-Process -Id $PID).Path
    $target = if ($PSCommandPath) { '-File "{0}"' -f $PSCommandPath } else { '-Command "irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex"' }
    Start-Process -FilePath $exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA $target"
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
            ShortName      = '365'
            ProductName    = 'Microsoft 365'
            SupportEnds    = ''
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
            ShortName      = '2024'
            ProductName    = 'Office 2024'
            SupportEnds    = '2029-10-09'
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
            ShortName      = '2021'
            ProductName    = 'Office 2021'
            SupportEnds    = '2026-10-13'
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
            ShortName      = '2019'
            ProductName    = 'Office 2019'
            SupportEnds    = '2025-10-14'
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
            ShortName      = '2016'
            ProductName    = 'Office 2016'
            SupportEnds    = '2025-10-14'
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
            ShortName      = '2013'
            ProductName    = 'Office 2013'
            SupportEnds    = '2023-04-11'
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
            ShortName      = '2010'
            ProductName    = 'Office 2010'
            SupportEnds    = '2020-10-13'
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
            ShortName      = '2007'
            ProductName    = 'Office 2007'
            SupportEnds    = '2017-10-10'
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
        [PSCustomObject]@{ Id = 'Word'; Name = 'Microsoft Word'; Short = 'Word'; Letter = 'W'; Color = '#185ABD'; OdtExcludeId = 'Word'; MsiOptionId = 'WORDFiles'; DefaultSelected = $true; Category = 'Core' },
        [PSCustomObject]@{ Id = 'Excel'; Name = 'Microsoft Excel'; Short = 'Excel'; Letter = 'X'; Color = '#107C41'; OdtExcludeId = 'Excel'; MsiOptionId = 'EXCELFiles'; DefaultSelected = $true; Category = 'Core' },
        [PSCustomObject]@{ Id = 'PowerPoint'; Name = 'Microsoft PowerPoint'; Short = 'PowerPoint'; Letter = 'P'; Color = '#C43E1C'; OdtExcludeId = 'PowerPoint'; MsiOptionId = 'PPTFiles'; DefaultSelected = $true; Category = 'Core' },
        [PSCustomObject]@{ Id = 'Outlook'; Name = 'Microsoft Outlook'; Short = 'Outlook'; Letter = 'O'; Color = '#0F6CBD'; OdtExcludeId = 'Outlook'; MsiOptionId = 'OUTLOOKFiles'; DefaultSelected = $true; Category = 'Core' },
        [PSCustomObject]@{ Id = 'OneNote'; Name = 'Microsoft OneNote'; Short = 'OneNote'; Letter = 'N'; Color = '#7719AA'; OdtExcludeId = 'OneNote'; MsiOptionId = 'OneNoteFiles'; DefaultSelected = $true; Category = 'Core' },
        [PSCustomObject]@{ Id = 'Access'; Name = 'Microsoft Access'; Short = 'Access'; Letter = 'A'; Color = '#A4262C'; OdtExcludeId = 'Access'; MsiOptionId = 'ACCESSFiles'; DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Publisher'; Name = 'Microsoft Publisher'; Short = 'Publisher'; Letter = 'P'; Color = '#077568'; OdtExcludeId = 'Publisher'; MsiOptionId = 'PUBPrimary'; DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Teams'; Name = 'Microsoft Teams'; Short = 'Teams'; Letter = 'T'; Color = '#5059C9'; OdtExcludeId = 'Teams'; MsiOptionId = ''; DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'OneDrive'; Name = 'OneDrive Desktop'; Short = 'OneDrive'; Letter = 'D'; Color = '#0364B8'; OdtExcludeId = 'OneDrive'; MsiOptionId = ''; DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Lync'; Name = 'Skype for Business / Lync'; Short = 'Skype for Business'; Letter = 'S'; Color = '#00708F'; OdtExcludeId = 'Lync'; MsiOptionId = ''; DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'Groove'; Name = 'OneDrive for Business (Groove)'; Short = 'Groove'; Letter = 'G'; Color = '#3B5998'; OdtExcludeId = 'Groove'; MsiOptionId = 'GrooveFiles'; DefaultSelected = $false; Category = 'Extra' },
        [PSCustomObject]@{ Id = 'InfoPath'; Name = 'Microsoft InfoPath (Legacy)'; Short = 'InfoPath'; Letter = 'I'; Color = '#742774'; OdtExcludeId = 'InfoPath'; MsiOptionId = 'XDOCSFiles'; DefaultSelected = $false; Category = 'Legacy' },
        [PSCustomObject]@{ Id = 'Bing'; Name = 'Bing Search Extension'; Short = 'Bing search'; Letter = 'B'; Color = '#00695C'; OdtExcludeId = 'Bing'; MsiOptionId = ''; DefaultSelected = $false; Category = 'Extra' }
    )
}

function Get-OfficeAvailableAppIds {
    # Apps that ship with an edition, so the GUI never offers one that cannot be installed.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$VersionId,
        [Parameter(Mandatory)][string]$ProductId
    )

    $base = @('Word', 'Excel', 'PowerPoint', 'OneNote')
    if ($ProductId -match '^Home(Student)?(20\d\d)?Retail$') { $ids = $base }
    elseif ($ProductId -match '^HomeBusiness') { $ids = $base + 'Outlook' }
    elseif ($ProductId -match '^Standard') { $ids = $base + @('Outlook', 'Publisher') }
    elseif ($ProductId -eq 'O365HomePremRetail') { $ids = $base + @('Outlook', 'Access') }
    else { $ids = $base + @('Outlook', 'Access', 'Publisher', 'Lync', 'Groove') }

    switch ($VersionId) {
        # Publisher was retired in October 2026 and never shipped with Office 2024
        'M365'  { $ids = @($ids -ne 'Publisher') + @('Teams', 'OneDrive', 'Bing') }
        '2024'  { $ids = @($ids -ne 'Publisher') + 'OneDrive' }
        '2021'  { $ids = $ids + @('Teams', 'OneDrive') }
        '2019'  { $ids = $ids + @('Teams', 'OneDrive') }
        '2016'  { $ids = $ids + 'OneDrive' }
        default {
            # InfoPath came with the Professional Plus and Enterprise suites up to 2013
            if ($ProductId -match '^(ProPlus|Enterprise)') { $ids = $ids + 'InfoPath' }
            if ($VersionId -ne '2013') { $ids = @($ids -ne 'Lync') }
        }
    }
    return $ids
}

function Get-OfficeEditionAddOns {
    # Volume and retail add-ons cannot be mixed with the other licence type in one installation.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object[]]$Options,
        [Parameter(Mandatory)][string]$ProductId
    )

    if ($ProductId -notmatch '20\d\d(Volume|Retail)$') { return $Options }
    $licence = $Matches[1]
    return @($Options | Where-Object { $_.ProductId -eq '' -or $_.ProductId.EndsWith($licence) })
}

function Get-OfficeEditionChannels {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Engine,
        [Parameter(Mandatory)][object]$Edition
    )

    if ($Engine -ne 'ODT') { return @() }
    $all = Get-OfficeUpdateChannels
    if ($Edition.Channel -like 'PerpetualVL*') { return @($all | Where-Object { $_.Id -eq $Edition.Channel }) }
    $ids = if ($Edition.Channel -eq 'Broad') { @('Broad', 'Current', 'MonthlyEnterprise') } else { @('Current', 'MonthlyEnterprise', 'SemiAnnual') }
    return @($all | Where-Object { $ids -contains $_.Id })
}

function Get-OfficeLanguagesCatalog {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{ Code = 'MatchOS'; Name = 'Match Windows OS Language';          NativeName = 'Auto (MatchOS)';   DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'he-il';   Name = 'Hebrew (Israel)';                    NativeName = ([regex]::Unescape('\u05e2\u05d1\u05e8\u05d9\u05ea'));            DefaultSelected = $true  },
        [PSCustomObject]@{ Code = 'en-us';   Name = 'English (United States)';            NativeName = 'English (US)';     DefaultSelected = $true  },
        [PSCustomObject]@{ Code = 'en-gb';   Name = 'English (United Kingdom)';           NativeName = 'English (UK)';     DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ar-sa';   Name = 'Arabic (Saudi Arabia)';              NativeName = ([regex]::Unescape('\u0627\u0644\u0639\u0631\u0628\u064a\u0629'));          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ru-ru';   Name = 'Russian';                            NativeName = ([regex]::Unescape('\u0420\u0443\u0441\u0441\u043a\u0438\u0439'));          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'fr-fr';   Name = 'French';                             NativeName = ([regex]::Unescape('Fran\u00e7ais'));         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'de-de';   Name = 'German';                             NativeName = 'Deutsch';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'es-es';   Name = 'Spanish';                            NativeName = ([regex]::Unescape('Espa\u00f1ol'));          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'it-it';   Name = 'Italian';                            NativeName = 'Italiano';         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'pt-br';   Name = 'Portuguese (Brazil)';                NativeName = ([regex]::Unescape('Portugu\u00eas\ \(BR\)'));   DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'pt-pt';   Name = 'Portuguese (Portugal)';              NativeName = ([regex]::Unescape('Portugu\u00eas\ \(PT\)'));   DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'nl-nl';   Name = 'Dutch';                              NativeName = 'Nederlands';       DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'pl-pl';   Name = 'Polish';                             NativeName = 'Polski';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'tr-tr';   Name = 'Turkish';                            NativeName = ([regex]::Unescape('T\u00fcrk\u00e7e'));           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'uk-ua';   Name = 'Ukrainian';                          NativeName = ([regex]::Unescape('\u0423\u043a\u0440\u0430\u0457\u043d\u0441\u044c\u043a\u0430'));       DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ja-jp';   Name = 'Japanese';                           NativeName = ([regex]::Unescape('\u65e5\u672c\u8a9e'));           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'zh-cn';   Name = 'Chinese (Simplified)';               NativeName = ([regex]::Unescape('\u7b80\u4f53\u4e2d\u6587'));         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'zh-tw';   Name = 'Chinese (Traditional)';              NativeName = ([regex]::Unescape('\u7e41\u9ad4\u4e2d\u6587'));         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ko-kr';   Name = 'Korean';                             NativeName = ([regex]::Unescape('\ud55c\uad6d\uc5b4'));           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'hi-in';   Name = 'Hindi';                              NativeName = ([regex]::Unescape('\u0939\u093f\u0928\u094d\u0926\u0940'));            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'sv-se';   Name = 'Swedish';                            NativeName = 'Svenska';          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'da-dk';   Name = 'Danish';                             NativeName = 'Dansk';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'nb-no';   Name = ([regex]::Unescape('Norwegian\ \(Bokm\u00e5l\)'));                 NativeName = 'Norsk';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'fi-fi';   Name = 'Finnish';                            NativeName = 'Suomi';            DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'el-gr';   Name = 'Greek';                              NativeName = ([regex]::Unescape('\u0395\u03bb\u03bb\u03b7\u03bd\u03b9\u03ba\u03ac'));         DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'cs-cz';   Name = 'Czech';                              NativeName = ([regex]::Unescape('\u010ce\u0161tina'));          DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'ro-ro';   Name = 'Romanian';                           NativeName = ([regex]::Unescape('Rom\u00e2n\u0103'));           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'hu-hu';   Name = 'Hungarian';                          NativeName = 'Magyar';           DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'th-th';   Name = 'Thai';                               NativeName = ([regex]::Unescape('\u0e44\u0e17\u0e22'));              DefaultSelected = $false },
        [PSCustomObject]@{ Code = 'vi-vn';   Name = 'Vietnamese';                         NativeName = ([regex]::Unescape('Ti\u1ebfng\ Vi\u1ec7t'));       DefaultSelected = $false }
    )
}

function Get-OfficeUpdateChannels {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{ Id = 'Current';           Name = 'Current (newest features)' },
        [PSCustomObject]@{ Id = 'MonthlyEnterprise'; Name = 'Monthly Enterprise' },
        [PSCustomObject]@{ Id = 'SemiAnnual';        Name = 'Semi-Annual Enterprise' },
        [PSCustomObject]@{ Id = 'PerpetualVL2024';   Name = 'LTSC 2024 volume' },
        [PSCustomObject]@{ Id = 'PerpetualVL2021';   Name = 'LTSC 2021 volume' },
        [PSCustomObject]@{ Id = 'PerpetualVL2019';   Name = 'Office 2019 volume' },
        [PSCustomObject]@{ Id = 'Broad';             Name = 'Semi-Annual (Broad)' }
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
        # InfoPath is not a valid ExcludeApp ID after Office 2013
        if ($appId -eq 'InfoPath' -and $Engine -ne 'ODT2013') { continue }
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
        $explicitLangs = @($Languages | Where-Object { $_ -ne 'MatchOS' })
        if ($explicitLangs.Count -gt 0) {
            [void]$sb.AppendLine('    <Product ID="ProofingTools">')
            foreach ($lang in $explicitLangs) {
                [void]$sb.AppendLine("      <Language ID=`"$(ConvertTo-XmlEscaped $lang)`" />")
            }
            [void]$sb.AppendLine('    </Product>')
        }
    }

    [void]$sb.AppendLine('  </Add>')

    # The Office 2013 deployment tool predates RemoveMSI
    if ($RemoveMsi -and $Engine -ne 'ODT2013') {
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

    $explicitLangs = @($Languages | Where-Object { $_ -ne 'MatchOS' })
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

function Assert-MicrosoftSignature {
    param([Parameter(Mandatory)][string]$Path)
    $sig = Get-AuthenticodeSignature -FilePath $Path
    if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
        throw "$Path is not signed by Microsoft. Delete it and try again."
    }
}

function Get-OfficeDownloadUrl {
    # Every address here is on Microsoft's own servers
    param([Parameter(Mandatory)][ValidateSet('Setup', 'Setup2013', 'ServicePack2010x86', 'ServicePack2010x64')][string]$Name)
    switch ($Name) {
        'Setup'              { 'https://officecdn.microsoft.com/pr/wsus/setup.exe' }
        'Setup2013'          { 'https://download.microsoft.com/download/6/2/3/6230f7a2-d8a9-478b-ac5c-57091b632fcf/officedeploymenttool_x86_5031-1000.exe' }
        'ServicePack2010x86' { 'https://download.microsoft.com/download/4/9/9/499a1b0d-6ff3-466e-888e-dc7d7c788a61/officesp2010-kb2687455-fullfile-x86-en-us.exe' }
        'ServicePack2010x64' { 'https://download.microsoft.com/download/1/f/6/1f6654c2-cf7f-49a0-b01c-e278a2fa5d41/officesp2010-kb2687455-fullfile-x64-en-us.exe' }
    }
}

function Save-MicrosoftFile {
    # Downloads to a temporary name first, so an interrupted download is never mistaken for a finished one
    param([Parameter(Mandatory)][string]$Url, [Parameter(Mandatory)][string]$Path)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $partial = "$Path.partial.exe"
    Invoke-WebRequest -Uri $Url -OutFile $partial -UseBasicParsing
    Assert-MicrosoftSignature $partial
    Move-Item -LiteralPath $partial -Destination $Path -Force
}

function Install-OfficeDeploymentTool {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$WorkDir,
        [string]$Engine = 'ODT',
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

    if ($Engine -eq 'ODT2013') {
        # Office 2013 has its own tool; the current one only installs 2016 and later
        if (-not (Test-Path $setupExe)) {
            $package = Join-Path $WorkDir 'officedeploymenttool.exe'
            & $log 'Downloading the Office 2013 deployment tool from Microsoft...'
            Save-MicrosoftFile -Url (Get-OfficeDownloadUrl 'Setup2013') -Path $package
            $extract = Start-Process -FilePath $package -ArgumentList "/quiet /extract:`"$WorkDir`"" -Wait -PassThru
            if ($extract.ExitCode -ne 0) { throw "The deployment tool could not be unpacked (code $($extract.ExitCode))." }
        }
    }
    else {
        # Keep the tool current, but still work offline with the copy from last time
        $fresh = (Test-Path $setupExe) -and (Get-Item $setupExe).LastWriteTime -gt (Get-Date).AddDays(-7)
        if (-not $fresh) {
            & $log "Downloading Microsoft's Office setup..."
            try { Save-MicrosoftFile -Url (Get-OfficeDownloadUrl 'Setup') -Path $setupExe }
            catch {
                if (-not (Test-Path $setupExe)) { throw "Could not download Microsoft's setup. Check the internet connection. $($_.Exception.Message)" }
                & $log 'Could not reach Microsoft. Using the setup downloaded earlier.'
            }
        }
    }

    if (-not (Test-Path $setupExe)) { throw "setup.exe was not found in $WorkDir." }
    Assert-MicrosoftSignature $setupExe
    & $log "Setup is ready, signed by Microsoft (version $((Get-Item $setupExe).VersionInfo.FileVersion))."
    return $setupExe
}

function Test-LegacyOfficeSetup {
    # True when the file is the setup program of the given version (2007 = 12.x, 2010 = 14.x)
    param([string]$Path, [string]$VersionId)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $major = @{ '2007' = 12; '2010' = 14 }[$VersionId]
    $info = (Get-Item -LiteralPath $Path).VersionInfo
    return $info.FileMajorPart -eq $major -and "$($info.ProductName) $($info.FileDescription)" -match 'Office'
}

function Find-LegacyOfficeSource {
    # Looks for the user's own Office 2007/2010 copy: discs, USB drives and mounted images, then ISO files and unpacked folders
    param([Parameter(Mandatory)][string]$VersionId, [string[]]$Folders)

    if (-not $Folders) {
        foreach ($drive in [System.IO.DriveInfo]::GetDrives()) {
            if ($drive.DriveType -notin 'CDRom', 'Removable', 'Fixed' -or -not $drive.IsReady) { continue }
            $setup = Join-Path $drive.RootDirectory.FullName 'setup.exe'
            if (Test-LegacyOfficeSetup $setup $VersionId) { return $setup }
        }
        $userProfile = [Environment]::GetFolderPath('UserProfile')
        $Folders = @((Join-Path $userProfile 'Downloads'), [Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'))
    }
    foreach ($folder in $Folders) {
        if (-not $folder -or -not (Test-Path -LiteralPath $folder)) { continue }
        foreach ($exe in Get-ChildItem -LiteralPath $folder -Filter 'setup.exe' -File -Recurse -Depth 2 -ErrorAction SilentlyContinue) {
            if (Test-LegacyOfficeSetup $exe.FullName $VersionId) { return $exe.FullName }
        }
        $iso = Get-ChildItem -LiteralPath $folder -Filter '*.iso' -File -Recurse -Depth 1 -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match 'office' -and $_.Name -match $VersionId } | Select-Object -First 1
        if ($iso) { return $iso.FullName }
    }
    return ''
}

function Get-ExeArchitecture {
    param([Parameter(Mandatory)][string]$Path)
    $stream = [System.IO.File]::OpenRead($Path)
    try {
        $reader = [System.IO.BinaryReader]::new($stream)
        $stream.Position = 0x3C
        $stream.Position = $reader.ReadInt32() + 4
        if ($reader.ReadUInt16() -eq 0x8664) { return 'x64' }
        return 'x86'
    }
    finally { $stream.Dispose() }
}

function Install-Office2010ServicePack {
    param([string]$Architecture, [string]$WorkDir, [scriptblock]$LogCallback)
    $file = Join-Path $WorkDir "office2010-sp2-$Architecture.exe"
    if (-not (Test-Path $file)) {
        & $LogCallback 'Downloading Office 2010 Service Pack 2 from Microsoft (about 650 MB)...'
        Save-MicrosoftFile -Url (Get-OfficeDownloadUrl "ServicePack2010$Architecture") -Path $file
    }
    Assert-MicrosoftSignature $file
    & $LogCallback 'Installing Service Pack 2...'
    $code = (Start-Process -FilePath $file -ArgumentList '/quiet /norestart' -Wait -PassThru).ExitCode
    # 17025: already installed
    if ($code -in 0, 17025) { & $LogCallback 'Service Pack 2 is installed.'; return 0 }
    if ($code -eq 3010) { & $LogCallback 'Service Pack 2 is installed. Windows needs a restart.'; return 3010 }
    throw "Office 2010 is installed, but Service Pack 2 stopped with code $code."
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
        [string]$Architecture = '64',
        [bool]$ServicePack = $false,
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
            throw 'There is no file at that path.'
        }

        $image = $null
        try {
            $source = $MsiSetupPath
            if ([System.IO.Path]::GetExtension($source) -eq '.iso') {
                & $log "Opening $source"
                $image = Mount-DiskImage -ImagePath $source -PassThru
                $letter = ($image | Get-Volume).DriveLetter
                if (-not $letter) { throw "Windows could not open $source." }
                $source = "${letter}:\"
            }
            if (Test-Path -LiteralPath $source -PathType Leaf) { $source = Split-Path $source -Parent }

            # Some Office 2010 discs hold both architectures in separate folders
            $arch = if ($Architecture -eq '32') { 'x86' } else { 'x64' }
            $resolvedSetup = (Join-Path $source "$arch\setup.exe"), (Join-Path $source 'setup.exe') |
                Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
            if (-not $resolvedSetup) { throw "There is no setup.exe in $MsiSetupPath." }

            $msiConfigPath = Join-Path $WorkDir 'config.xml'
            [System.IO.File]::WriteAllText($msiConfigPath, $XmlContent, [System.Text.UTF8Encoding]::new($false))
            & $log "Running: `"$resolvedSetup`" /config `"$msiConfigPath`""
            $code = (Start-Process -FilePath $resolvedSetup -ArgumentList "/config `"$msiConfigPath`"" -Wait -PassThru).ExitCode
            & $log "Office setup exited with code: $code"

            if ($ServicePack -and $code -in 0, 3010) {
                $spCode = Install-Office2010ServicePack -Architecture (Get-ExeArchitecture $resolvedSetup) -WorkDir $WorkDir -LogCallback $log
                if ($spCode -eq 3010) { $code = 3010 }
            }
            return $code
        }
        finally {
            if ($image) { Dismount-DiskImage -ImagePath $MsiSetupPath | Out-Null }
        }
    }

    # Click-to-Run via Office Deployment Tool (2013-2024 / M365)
    if ($Engine -eq 'ODT2013') { $WorkDir = Join-Path $WorkDir '2013' }
    $setupExe = Install-OfficeDeploymentTool -WorkDir $WorkDir -Engine $Engine -LogCallback $LogCallback
    $configXmlPath = Join-Path $WorkDir 'configuration.xml'
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($configXmlPath, $XmlContent, $utf8NoBom)

    & $log "Saved configuration.xml to $configXmlPath"
    $odtArg = if ($Mode -eq 'Download') { '/download' } else { '/configure' }
    & $log "Running: `"$setupExe`" $odtArg `"$configXmlPath`""
    $doing = if ($Mode -eq 'Download') { 'downloading' } else { 'downloading and installing' }
    & $log "Microsoft's setup is $doing Office. This can take a while."

    $proc = Start-Process -FilePath $setupExe -ArgumentList "$odtArg `"$configXmlPath`"" -Wait -PassThru
    & $log "Office setup exited with code: $($proc.ExitCode)"
    return $proc.ExitCode
}

#endregion

#region Strings
# Strings.ps1
# Hebrew texts, keyed by the English text they replace. tests/Gui.Tests.ps1 fails when one is missing.
# {0}, {1} stand for values such as a product name.

function Get-OfficeInstallerHebrew {
    return @{
        # Window
        'Office Installer' = ([regex]::Unescape('\u05d4\u05ea\u05e7\u05e0\u05ea\ Office'))
        'Which Office do you want to install?' = ([regex]::Unescape('\u05d0\u05d9\u05d6\u05d4\ Office\ \u05dc\u05d4\u05ea\u05e7\u05d9\u05df\?'))
        'Apps' = ([regex]::Unescape('\u05d0\u05e4\u05dc\u05d9\u05e7\u05e6\u05d9\u05d5\u05ea'))
        'Languages' = ([regex]::Unescape('\u05e9\u05e4\u05d5\u05ea'))
        'Options' = ([regex]::Unescape('\u05d0\u05e4\u05e9\u05e8\u05d5\u05d9\u05d5\u05ea'))
        'Configuration file' = ([regex]::Unescape('\u05e7\u05d5\u05d1\u05e5\ \u05d4\u05d2\u05d3\u05e8\u05d5\u05ea'))
        'Log' = ([regex]::Unescape('\u05d9\u05d5\u05de\u05df'))
        'Office version' = ([regex]::Unescape('\u05d2\u05e8\u05e1\u05ea\ Office'))

        # Apps page
        'Edition' = ([regex]::Unescape('\u05de\u05d4\u05d3\u05d5\u05e8\u05d4'))
        'Update channel' = ([regex]::Unescape('\u05e2\u05e8\u05d5\u05e5\ \u05e2\u05d3\u05db\u05d5\u05e0\u05d9\u05dd'))
        'Not used by this version' = ([regex]::Unescape('\u05dc\u05d0\ \u05e8\u05dc\u05d5\u05d5\u05e0\u05d8\u05d9\ \u05dc\u05d2\u05e8\u05e1\u05d4\ \u05d4\u05d6\u05d5'))
        'Architecture' = ([regex]::Unescape('\u05d0\u05e8\u05db\u05d9\u05d8\u05e7\u05d8\u05d5\u05e8\u05d4'))
        '64-bit' = ([regex]::Unescape('64\ \u05d1\u05d9\u05d8'))
        '32-bit' = ([regex]::Unescape('32\ \u05d1\u05d9\u05d8'))
        'Choose your apps' = ([regex]::Unescape('\u05d0\u05d9\u05dc\u05d5\ \u05d0\u05e4\u05dc\u05d9\u05e7\u05e6\u05d9\u05d5\u05ea\ \u05dc\u05d4\u05ea\u05e7\u05d9\u05df\?'))
        'Core apps' = ([regex]::Unescape('\u05d0\u05e4\u05dc\u05d9\u05e7\u05e6\u05d9\u05d5\u05ea\ \u05d1\u05e1\u05d9\u05e1'))
        'Select all' = ([regex]::Unescape('\u05d1\u05d7\u05d9\u05e8\u05ea\ \u05d4\u05db\u05d5\u05dc'))
        'Clear' = ([regex]::Unescape('\u05e0\u05d9\u05e7\u05d5\u05d9'))
        'Add Visio' = ([regex]::Unescape('\u05d4\u05d5\u05e1\u05e4\u05ea\ Visio'))
        'Add Project' = ([regex]::Unescape('\u05d4\u05d5\u05e1\u05e4\u05ea\ Project'))
        'None' = ([regex]::Unescape('\u05dc\u05dc\u05d0'))
        'Browse' = ([regex]::Unescape('\u05e2\u05d9\u05d5\u05df'))
        'Search again' = ([regex]::Unescape('\u05d7\u05d9\u05e4\u05d5\u05e9\ \u05d7\u05d5\u05d6\u05e8'))
        'ISO file or setup.exe' = ([regex]::Unescape('\u05e7\u05d5\u05d1\u05e5\ ISO\ \u05d0\u05d5\ setup\.exe'))
        'Path to your ISO file or setup.exe' = ([regex]::Unescape('\u05e0\u05ea\u05d9\u05d1\ \u05dc\u05e7\u05d5\u05d1\u05e5\ ISO\ \u05d0\u05d5\ setup\.exe'))
        'Found your copy of {0}' = ([regex]::Unescape('\u05e0\u05de\u05e6\u05d0\ \u05d4\u05e2\u05d5\u05ea\u05e7\ \u05e9\u05dc\u05da\ \u05e9\u05dc\ \{0}'))
        'Setup will run from here. You can choose a different one.' = ([regex]::Unescape('\u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05ea\u05e8\u05d5\u05e5\ \u05de\u05db\u05d0\u05df\.\ \u05d0\u05e4\u05e9\u05e8\ \u05d2\u05dd\ \u05dc\u05d1\u05d7\u05d5\u05e8\ \u05e2\u05d5\u05ea\u05e7\ \u05d0\u05d7\u05e8\.'))
        '{0} installs from your own copy' = ([regex]::Unescape('\{0}\ \u05de\u05d5\u05ea\u05e7\u05df\ \u05de\u05e2\u05d5\u05ea\u05e7\ \u05e9\u05d1\u05e8\u05e9\u05d5\u05ea\u05da'))
        'Microsoft no longer offers it for download. Insert the disc, or put the ISO in Downloads, then search again.' = ([regex]::Unescape('\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05db\u05d1\u05e8\ \u05dc\u05d0\ \u05de\u05e6\u05d9\u05e2\u05d4\ \u05d0\u05d5\u05ea\u05d5\ \u05dc\u05d4\u05d5\u05e8\u05d3\u05d4\.\ \u05d9\u05e9\ \u05dc\u05d4\u05db\u05e0\u05d9\u05e1\ \u05d0\u05ea\ \u05d4\u05d3\u05d9\u05e1\u05e7\ \u05d0\u05d5\ \u05dc\u05e9\u05d9\u05dd\ \u05d0\u05ea\ \u05e7\u05d5\u05d1\u05e5\ \u05d4-ISO\ \u05d1\u05ea\u05d9\u05e7\u05d9\u05d9\u05ea\ \u05d4\u05d4\u05d5\u05e8\u05d3\u05d5\u05ea,\ \u05d5\u05d0\u05d6\ \u05dc\u05d7\u05e4\u05e9\ \u05e9\u05d5\u05d1\.'))
        'Choose your Office ISO or setup.exe' = ([regex]::Unescape('\u05d1\u05d7\u05d9\u05e8\u05ea\ \u05e7\u05d5\u05d1\u05e5\ ISO\ \u05d0\u05d5\ setup\.exe\ \u05e9\u05dc\ Office'))
        'Office disc image or setup' = ([regex]::Unescape('\u05ea\u05de\u05d5\u05e0\u05ea\ \u05d3\u05d9\u05e1\u05e7\ \u05d0\u05d5\ \u05ea\u05d5\u05db\u05e0\u05d9\u05ea\ \u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ Office'))

        # Languages page
        '{0} selected' = ([regex]::Unescape('\u05e0\u05d1\u05d7\u05e8\u05d5:\ \{0}'))
        'Search by name or code' = ([regex]::Unescape('\u05d7\u05d9\u05e4\u05d5\u05e9\ \u05dc\u05e4\u05d9\ \u05e9\u05dd\ \u05d0\u05d5\ \u05e7\u05d5\u05d3'))
        'Search languages' = ([regex]::Unescape('\u05d7\u05d9\u05e4\u05d5\u05e9\ \u05e9\u05e4\u05d5\u05ea'))
        'Clear selection' = ([regex]::Unescape('\u05e0\u05d9\u05e7\u05d5\u05d9\ \u05d4\u05d1\u05d7\u05d9\u05e8\u05d4'))
        'Office opens in' = ([regex]::Unescape('Office\ \u05d9\u05d9\u05e4\u05ea\u05d7\ \u05d1\u05e9\u05e4\u05d4'))
        'Office display language' = ([regex]::Unescape('\u05e9\u05e4\u05ea\ \u05d4\u05ea\u05e6\u05d5\u05d2\u05d4\ \u05e9\u05dc\ Office'))
        'Choose a language below' = ([regex]::Unescape('\u05d9\u05e9\ \u05dc\u05d1\u05d7\u05d5\u05e8\ \u05e9\u05e4\u05d4\ \u05dc\u05de\u05d8\u05d4'))
        'No language matches that search.' = ([regex]::Unescape('\u05dc\u05d0\ \u05e0\u05de\u05e6\u05d0\u05d4\ \u05e9\u05e4\u05d4\ \u05de\u05ea\u05d0\u05d9\u05de\u05d4\.'))

        # Options page
        'During setup' = ([regex]::Unescape('\u05d1\u05de\u05d4\u05dc\u05da\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4'))
        'Accept the Microsoft license terms' = ([regex]::Unescape('\u05d0\u05d9\u05e9\u05d5\u05e8\ \u05ea\u05e0\u05d0\u05d9\ \u05d4\u05e8\u05d9\u05e9\u05d9\u05d5\u05df\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8'))
        "Setup won't stop to ask." = ([regex]::Unescape('\u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05dc\u05d0\ \u05ea\u05d9\u05e2\u05e6\u05e8\ \u05db\u05d3\u05d9\ \u05dc\u05e9\u05d0\u05d5\u05dc\.'))
        'Install silently' = ([regex]::Unescape('\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05e7\u05d8\u05d4'))
        "Hides Microsoft's own progress window." = ([regex]::Unescape('\u05de\u05e1\u05ea\u05d9\u05e8\u05d4\ \u05d0\u05ea\ \u05d7\u05dc\u05d5\u05df\ \u05d4\u05d4\u05ea\u05e7\u05d3\u05de\u05d5\u05ea\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\.'))
        'Remove older MSI versions of Office' = ([regex]::Unescape('\u05d4\u05e1\u05e8\u05ea\ \u05d2\u05e8\u05e1\u05d0\u05d5\u05ea\ MSI\ \u05d9\u05e9\u05e0\u05d5\u05ea\ \u05e9\u05dc\ Office'))
        'Uninstalls Office 2007 to 2016 copies that came from a disc or ISO.' = ([regex]::Unescape('\u05de\u05e1\u05d9\u05e8\u05d4\ \u05e2\u05d5\u05ea\u05e7\u05d9\u05dd\ \u05e9\u05dc\ Office\ 2007\ \u05e2\u05d3\ 2016\ \u05e9\u05d4\u05d5\u05ea\u05e7\u05e0\u05d5\ \u05de\u05d3\u05d9\u05e1\u05e7\ \u05d0\u05d5\ \u05de-ISO\.'))
        'Keep Office up to date' = ([regex]::Unescape('\u05e2\u05d3\u05db\u05d5\u05df\ \u05d0\u05d5\u05d8\u05d5\u05de\u05d8\u05d9\ \u05e9\u05dc\ Office'))
        'Office downloads updates from Microsoft in the background.' = ([regex]::Unescape('Office\ \u05de\u05d5\u05e8\u05d9\u05d3\ \u05e2\u05d3\u05db\u05d5\u05e0\u05d9\u05dd\ \u05de\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05d1\u05e8\u05e7\u05e2\.'))
        'Add proofing tools' = ([regex]::Unescape('\u05d4\u05d5\u05e1\u05e4\u05ea\ \u05db\u05dc\u05d9\ \u05d4\u05d2\u05d4\u05d4'))
        'Spelling and grammar for every language you selected.' = ([regex]::Unescape('\u05d1\u05d3\u05d9\u05e7\u05ea\ \u05d0\u05d9\u05d5\u05ea\ \u05d5\u05d3\u05e7\u05d3\u05d5\u05e7\ \u05dc\u05db\u05dc\ \u05d4\u05e9\u05e4\u05d5\u05ea\ \u05e9\u05e0\u05d1\u05d7\u05e8\u05d5\.'))
        'Add Service Pack 2 (Office 2010)' = ([regex]::Unescape('\u05d4\u05d5\u05e1\u05e4\u05ea\ Service\ Pack\ 2\ \(\u05dc-Office\ 2010\)'))
        'Add Service Pack 2 to Office 2010' = ([regex]::Unescape('\u05d4\u05d5\u05e1\u05e4\u05ea\ Service\ Pack\ 2\ \u05dc-Office\ 2010'))
        'Downloads about 650 MB from Microsoft after Office is installed.' = ([regex]::Unescape('\u05de\u05d5\u05e8\u05d9\u05d3\ \u05db-650\ \u05de\u05d2\u05d4\ \u05de\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05d0\u05d7\u05e8\u05d9\ \u05d4\u05ea\u05e7\u05e0\u05ea\ Office\.'))
        'License and source' = ([regex]::Unescape('\u05e8\u05d9\u05e9\u05d9\u05d5\u05df\ \u05d5\u05de\u05e7\u05d5\u05e8'))
        'Product key (optional)' = ([regex]::Unescape('\u05de\u05e4\u05ea\u05d7\ \u05de\u05d5\u05e6\u05e8\ \(\u05dc\u05d0\ \u05d7\u05d5\u05d1\u05d4\)'))
        'Product key' = ([regex]::Unescape('\u05de\u05e4\u05ea\u05d7\ \u05de\u05d5\u05e6\u05e8'))
        'Leave empty to sign in or activate later.' = ([regex]::Unescape('\u05d0\u05e4\u05e9\u05e8\ \u05dc\u05d4\u05e9\u05d0\u05d9\u05e8\ \u05e8\u05d9\u05e7\ \u05d5\u05dc\u05d4\u05ea\u05d7\u05d1\u05e8\ \u05d0\u05d5\ \u05dc\u05d4\u05e4\u05e2\u05d9\u05dc\ \u05d0\u05d7\u05e8\ \u05db\u05da\.'))
        'Folder for Office files (optional)' = ([regex]::Unescape('\u05ea\u05d9\u05e7\u05d9\u05d9\u05d4\ \u05dc\u05e7\u05d5\u05d1\u05e6\u05d9\ Office\ \(\u05dc\u05d0\ \u05d7\u05d5\u05d1\u05d4\)'))
        'Folder for Office files' = ([regex]::Unescape('\u05ea\u05d9\u05e7\u05d9\u05d9\u05d4\ \u05dc\u05e7\u05d5\u05d1\u05e6\u05d9\ Office'))
        'Stream from Microsoft' = ([regex]::Unescape('\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05d9\u05e9\u05d9\u05e8\u05d4\ \u05de\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8'))
        'Download only saves to this folder. Install then reads from it, so you can install offline.' = ([regex]::Unescape('"\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05d1\u05dc\u05d1\u05d3"\ \u05e9\u05d5\u05de\u05e8\u05ea\ \u05dc\u05ea\u05d9\u05e7\u05d9\u05d9\u05d4\ \u05d4\u05d6\u05d5\.\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e7\u05d5\u05e8\u05d0\u05ea\ \u05de\u05de\u05e0\u05d4,\ \u05db\u05da\ \u05e9\u05d0\u05e4\u05e9\u05e8\ \u05dc\u05d4\u05ea\u05e7\u05d9\u05df\ \u05d1\u05dc\u05d9\ \u05d0\u05d9\u05e0\u05d8\u05e8\u05e0\u05d8\.'))
        'Company name (Office 2007 and 2010)' = ([regex]::Unescape('\u05e9\u05dd\ \u05d7\u05d1\u05e8\u05d4\ \(Office\ 2007\ \u05d5-2010\)'))
        'Company name' = ([regex]::Unescape('\u05e9\u05dd\ \u05d7\u05d1\u05e8\u05d4'))
        'Choose a folder for the Office installation files' = ([regex]::Unescape('\u05d1\u05d7\u05d9\u05e8\u05ea\ \u05ea\u05d9\u05e7\u05d9\u05d9\u05d4\ \u05dc\u05e7\u05d5\u05d1\u05e6\u05d9\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ Office'))

        # Configuration file and log
        'Copy' = ([regex]::Unescape('\u05d4\u05e2\u05ea\u05e7\u05d4'))
        'Save as' = ([regex]::Unescape('\u05e9\u05de\u05d9\u05e8\u05d4\ \u05d1\u05e9\u05dd'))
        "This is the file handed to Microsoft's setup. It updates as you change your choices." = ([regex]::Unescape('\u05d6\u05d4\ \u05d4\u05e7\u05d5\u05d1\u05e5\ \u05e9\u05de\u05d5\u05e2\u05d1\u05e8\ \u05dc\u05ea\u05d5\u05db\u05e0\u05d9\u05ea\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\.\ \u05d4\u05d5\u05d0\ \u05de\u05ea\u05e2\u05d3\u05db\u05df\ \u05e2\u05dd\ \u05db\u05dc\ \u05e9\u05d9\u05e0\u05d5\u05d9\ \u05d1\u05d1\u05d7\u05d9\u05e8\u05d4\.'))
        'XML files' = ([regex]::Unescape('\u05e7\u05d5\u05d1\u05e6\u05d9\ XML'))
        'Clear log' = ([regex]::Unescape('\u05e0\u05d9\u05e7\u05d5\u05d9\ \u05d4\u05d9\u05d5\u05de\u05df'))
        'Each step of the download and installation.' = ([regex]::Unescape('\u05db\u05dc\ \u05e9\u05dc\u05d1\ \u05d1\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05d5\u05d1\u05d4\u05ea\u05e7\u05e0\u05d4\.'))
        'Nothing has run yet. Steps appear here when you install or download.' = ([regex]::Unescape('\u05e2\u05d3\u05d9\u05d9\u05df\ \u05dc\u05d0\ \u05d4\u05d5\u05e4\u05e2\u05dc\ \u05d3\u05d1\u05e8\.\ \u05d4\u05e9\u05dc\u05d1\u05d9\u05dd\ \u05d9\u05d5\u05e4\u05d9\u05e2\u05d5\ \u05db\u05d0\u05df\ \u05d1\u05d6\u05de\u05df\ \u05d4\u05ea\u05e7\u05e0\u05d4\ \u05d0\u05d5\ \u05d4\u05d5\u05e8\u05d3\u05d4\.'))

        # Summary
        'Start over' = ([regex]::Unescape('\u05d4\u05ea\u05d7\u05dc\u05d4\ \u05de\u05d7\u05d3\u05e9'))
        'Light theme' = ([regex]::Unescape('\u05de\u05e6\u05d1\ \u05d1\u05d4\u05d9\u05e8'))
        'Dark theme' = ([regex]::Unescape('\u05de\u05e6\u05d1\ \u05db\u05d4\u05d4'))
        'Go back to the recommended setup: Office 2024, 64-bit, core apps' = ([regex]::Unescape('\u05d7\u05d6\u05e8\u05d4\ \u05dc\u05d4\u05d2\u05d3\u05e8\u05d5\u05ea\ \u05d4\u05de\u05d5\u05de\u05dc\u05e6\u05d5\u05ea:\ Office\ 2024,\ 64\ \u05d1\u05d9\u05d8,\ \u05d0\u05e4\u05dc\u05d9\u05e7\u05e6\u05d9\u05d5\u05ea\ \u05d1\u05e1\u05d9\u05e1'))
        'Subscription' = ([regex]::Unescape('\u05de\u05e0\u05d5\u05d9'))
        'Support ended {0}' = ([regex]::Unescape('\u05d4\u05ea\u05de\u05d9\u05db\u05d4\ \u05d4\u05e1\u05ea\u05d9\u05d9\u05de\u05d4\ \u05d1-\{0}'))
        'Supported to {0}' = ([regex]::Unescape('\u05e0\u05ea\u05de\u05da\ \u05e2\u05d3\ \{0}'))
        'No language yet' = ([regex]::Unescape('\u05e2\u05d3\u05d9\u05d9\u05df\ \u05dc\u05d0\ \u05e0\u05d1\u05d7\u05e8\u05d4\ \u05e9\u05e4\u05d4'))
        '{0} and {1} more' = ([regex]::Unescape('\{0}\ \u05d5\u05e2\u05d5\u05d3\ \{1}'))
        'With {0}' = ([regex]::Unescape('\u05d1\u05ea\u05d5\u05e1\u05e4\u05ea\ \{0}'))
        ' and ' = ([regex]::Unescape('\ \u05d5-'))
        'Microsoft no longer sends security updates for {0}.' = ([regex]::Unescape('\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05db\u05d1\u05e8\ \u05dc\u05d0\ \u05e9\u05d5\u05dc\u05d7\u05ea\ \u05e2\u05d3\u05db\u05d5\u05e0\u05d9\ \u05d0\u05d1\u05d8\u05d7\u05d4\ \u05dc-\{0}\.'))
        'Install {0}' = ([regex]::Unescape('\u05d4\u05ea\u05e7\u05e0\u05ea\ \{0}'))
        'Download only' = ([regex]::Unescape('\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05d1\u05dc\u05d1\u05d3'))
        'Save the installation files without installing' = ([regex]::Unescape('\u05e9\u05de\u05d9\u05e8\u05ea\ \u05e7\u05d5\u05d1\u05e6\u05d9\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05d1\u05dc\u05d9\ \u05dc\u05d4\u05ea\u05e7\u05d9\u05df'))
        'Installing needs administrator rights.' = ([regex]::Unescape('\u05dc\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e0\u05d3\u05e8\u05e9\u05d5\u05ea\ \u05d4\u05e8\u05e9\u05d0\u05d5\u05ea\ \u05de\u05e0\u05d4\u05dc\.'))
        'Restart as administrator' = ([regex]::Unescape('\u05d4\u05e4\u05e2\u05dc\u05d4\ \u05de\u05d7\u05d3\u05e9\ \u05db\u05de\u05e0\u05d4\u05dc'))

        # Activation
        'Office needs a license after it is installed.' = ([regex]::Unescape('\u05d0\u05d7\u05e8\u05d9\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e6\u05e8\u05d9\u05da\ \u05dc\u05d4\u05e4\u05e2\u05d9\u05dc\ \u05d0\u05ea\ Office\ \u05e2\u05dd\ \u05e8\u05d9\u05e9\u05d9\u05d5\u05df\.'))
        'Activate with my license' = ([regex]::Unescape('\u05d4\u05e4\u05e2\u05dc\u05d4\ \u05e2\u05dd\ \u05d4\u05e8\u05d9\u05e9\u05d9\u05d5\u05df\ \u05e9\u05dc\u05d9'))
        "Opens Microsoft's activation guide in your browser" = ([regex]::Unescape('\u05e4\u05d5\u05ea\u05d7\ \u05d1\u05d3\u05e4\u05d3\u05e4\u05df\ \u05d0\u05ea\ \u05de\u05d3\u05e8\u05d9\u05da\ \u05d4\u05d4\u05e4\u05e2\u05dc\u05d4\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8'))
        'Run: irm get.activated.win | iex' = ([regex]::Unescape('\u05d4\u05e4\u05e2\u05dc\u05ea\ \u05e7\u05d9\u05e6\u05d5\u05e8\ PowerShell:\ irm\ get\.activated\.win\ \|\ iex'))
        'Runs irm https://get.activated.win | iex in PowerShell' = ([regex]::Unescape('\u05de\u05e8\u05d9\u05e5\ \u05d1-PowerShell\ \u05d0\u05ea\ \u05d4\u05e4\u05e7\u05d5\u05d3\u05d4\ irm\ https://get\.activated\.win\ \|\ iex'))
        'No thanks, I gave to ransomware at home' = ([regex]::Unescape('\u05ea\u05d5\u05d3\u05d4,\ \u05d0\u05d9\u05df\ \u05e6\u05d5\u05e8\u05da\.\ \u05ea\u05e8\u05de\u05ea\u05d9\ \u05dc\u05db\u05d5\u05e4\u05e8\u05d4\ \u05d1\u05d1\u05d9\u05ea'))

        # Problems and results
        'Choose at least one app.' = ([regex]::Unescape('\u05d9\u05e9\ \u05dc\u05d1\u05d7\u05d5\u05e8\ \u05dc\u05e4\u05d7\u05d5\u05ea\ \u05d0\u05e4\u05dc\u05d9\u05e7\u05e6\u05d9\u05d4\ \u05d0\u05d7\u05ea\.'))
        'Choose at least one language.' = ([regex]::Unescape('\u05d9\u05e9\ \u05dc\u05d1\u05d7\u05d5\u05e8\ \u05dc\u05e4\u05d7\u05d5\u05ea\ \u05e9\u05e4\u05d4\ \u05d0\u05d7\u05ea\.'))
        'The product key needs five groups of five characters.' = ([regex]::Unescape('\u05de\u05e4\u05ea\u05d7\ \u05d4\u05de\u05d5\u05e6\u05e8\ \u05e6\u05e8\u05d9\u05da\ \u05dc\u05d4\u05db\u05d9\u05dc\ \u05d7\u05de\u05e9\ \u05e7\u05d1\u05d5\u05e6\u05d5\u05ea\ \u05e9\u05dc\ \u05d7\u05de\u05d9\u05e9\u05d4\ \u05ea\u05d5\u05d5\u05d9\u05dd\.'))
        'Choose your own Office disc, ISO or setup.exe.' = ([regex]::Unescape('\u05d9\u05e9\ \u05dc\u05d1\u05d7\u05d5\u05e8\ \u05d3\u05d9\u05e1\u05e7,\ ISO\ \u05d0\u05d5\ setup\.exe\ \u05e9\u05dc\ Office\ \u05e9\u05d1\u05e8\u05e9\u05d5\u05ea\u05da\.'))
        'There is no file at that path.' = ([regex]::Unescape('\u05d0\u05d9\u05df\ \u05e7\u05d5\u05d1\u05e5\ \u05d1\u05e0\u05ea\u05d9\u05d1\ \u05d4\u05d6\u05d4\.'))
        'Windows did not grant administrator rights. Nothing has changed.' = ([regex]::Unescape('\u05dc\u05d0\ \u05d4\u05ea\u05e7\u05d1\u05dc\u05d5\ \u05d4\u05e8\u05e9\u05d0\u05d5\u05ea\ \u05de\u05e0\u05d4\u05dc\.\ \u05e9\u05d5\u05dd\ \u05d3\u05d1\u05e8\ \u05dc\u05d0\ \u05d4\u05e9\u05ea\u05e0\u05d4\.'))
        'Configuration file copied.' = ([regex]::Unescape('\u05e7\u05d5\u05d1\u05e5\ \u05d4\u05d4\u05d2\u05d3\u05e8\u05d5\u05ea\ \u05d4\u05d5\u05e2\u05ea\u05e7\.'))
        'Another program is using the clipboard. Try again.' = ([regex]::Unescape('\u05ea\u05d5\u05db\u05e0\u05d4\ \u05d0\u05d7\u05e8\u05ea\ \u05de\u05e9\u05ea\u05de\u05e9\u05ea\ \u05d1\u05dc\u05d5\u05d7\ \u05d4\u05d4\u05e2\u05ea\u05e7\u05d4\.\ \u05db\u05d3\u05d0\u05d9\ \u05dc\u05e0\u05e1\u05d5\u05ea\ \u05e9\u05d5\u05d1\.'))
        'Saved to {0}' = ([regex]::Unescape('\u05e0\u05e9\u05de\u05e8\ \u05d0\u05dc\ \{0}'))
        'Downloading, {0} so far. Keep this window open.' = ([regex]::Unescape('\u05de\u05d5\u05e8\u05d9\u05d3\ \u05db\u05d1\u05e8\ \{0}\.\ \u05d9\u05e9\ \u05dc\u05d4\u05e9\u05d0\u05d9\u05e8\ \u05d0\u05ea\ \u05d4\u05d7\u05dc\u05d5\u05df\ \u05e4\u05ea\u05d5\u05d7\.'))
        'Installing, {0} so far. Keep this window open.' = ([regex]::Unescape('\u05de\u05ea\u05e7\u05d9\u05df\ \u05db\u05d1\u05e8\ \{0}\.\ \u05d9\u05e9\ \u05dc\u05d4\u05e9\u05d0\u05d9\u05e8\ \u05d0\u05ea\ \u05d4\u05d7\u05dc\u05d5\u05df\ \u05e4\u05ea\u05d5\u05d7\.'))
        'Downloading {0}' = ([regex]::Unescape('\u05de\u05d5\u05e8\u05d9\u05d3\ \u05d0\u05ea\ \{0}'))
        'Installing {0}' = ([regex]::Unescape('\u05de\u05ea\u05e7\u05d9\u05df\ \u05d0\u05ea\ \{0}'))
        'Finished.' = ([regex]::Unescape('\u05d4\u05e1\u05ea\u05d9\u05d9\u05dd\.'))
        'Finished. Windows needs a restart.' = ([regex]::Unescape('\u05d4\u05e1\u05ea\u05d9\u05d9\u05dd\.\ \u05e6\u05e8\u05d9\u05da\ \u05dc\u05d4\u05e4\u05e2\u05d9\u05dc\ \u05de\u05d7\u05d3\u05e9\ \u05d0\u05ea\ Windows\.'))
        'Failed: {0}' = ([regex]::Unescape('\u05e0\u05db\u05e9\u05dc:\ \{0}'))
        'Downloaded to {0}' = ([regex]::Unescape('\u05d4\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05e0\u05e9\u05de\u05e8\u05d4\ \u05d0\u05dc\ \{0}'))
        '{0} is installed.' = ([regex]::Unescape('\{0}\ \u05d4\u05d5\u05ea\u05e7\u05df\.'))
        '{0} is installed. Restart Windows to finish.' = ([regex]::Unescape('\{0}\ \u05d4\u05d5\u05ea\u05e7\u05df\.\ \u05db\u05d3\u05d9\ \u05dc\u05e1\u05d9\u05d9\u05dd\ \u05e6\u05e8\u05d9\u05da\ \u05dc\u05d4\u05e4\u05e2\u05d9\u05dc\ \u05de\u05d7\u05d3\u05e9\ \u05d0\u05ea\ Windows\.'))
        'Setup stopped with code {0}.' = ([regex]::Unescape('\u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e0\u05e2\u05e6\u05e8\u05d4\ \u05e2\u05dd\ \u05e7\u05d5\u05d3\ \{0}\.'))
        'Setup stopped with code {0}. The log lists the steps that ran.' = ([regex]::Unescape('\u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e0\u05e2\u05e6\u05e8\u05d4\ \u05e2\u05dd\ \u05e7\u05d5\u05d3\ \{0}\.\ \u05d4\u05e9\u05dc\u05d1\u05d9\u05dd\ \u05e9\u05e8\u05e6\u05d5\ \u05de\u05d5\u05e4\u05d9\u05e2\u05d9\u05dd\ \u05d1\u05d9\u05d5\u05de\u05df\.'))
        'This window is not running as administrator, so Windows will ask for permission during setup. Continue?' = ([regex]::Unescape('\u05d4\u05d7\u05dc\u05d5\u05df\ \u05dc\u05d0\ \u05e4\u05d5\u05e2\u05dc\ \u05db\u05de\u05e0\u05d4\u05dc,\ \u05d5\u05dc\u05db\u05df\ Windows\ \u05d9\u05d1\u05e7\u05e9\ \u05d4\u05e8\u05e9\u05d0\u05d4\ \u05d1\u05de\u05d4\u05dc\u05da\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\.\ \u05dc\u05d4\u05de\u05e9\u05d9\u05da\?'))
        "Microsoft's setup keeps running in the background if you close this window, but you won't see the result. Close anyway?" = ([regex]::Unescape('\u05d0\u05dd\ \u05d4\u05d7\u05dc\u05d5\u05df\ \u05d9\u05d9\u05e1\u05d2\u05e8,\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05ea\u05de\u05e9\u05d9\u05da\ \u05d1\u05e8\u05e7\u05e2\ \u05d0\u05d1\u05dc\ \u05d4\u05ea\u05d5\u05e6\u05d0\u05d4\ \u05dc\u05d0\ \u05ea\u05d5\u05e6\u05d2\.\ \u05dc\u05e1\u05d2\u05d5\u05e8\ \u05d1\u05db\u05dc\ \u05d6\u05d0\u05ea\?'))

        # Messages from DeploymentEngine.ps1
        '{0} is not signed by Microsoft. Delete it and try again.' = ([regex]::Unescape('\u05d4\u05e7\u05d5\u05d1\u05e5\ \{0}\ \u05dc\u05d0\ \u05d7\u05ea\u05d5\u05dd\ \u05e2\u05dc\ \u05d9\u05d3\u05d9\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\.\ \u05d9\u05e9\ \u05dc\u05de\u05d7\u05d5\u05e7\ \u05d0\u05d5\u05ea\u05d5\ \u05d5\u05dc\u05e0\u05e1\u05d5\u05ea\ \u05e9\u05d5\u05d1\.'))
        'Downloading the Office 2013 deployment tool from Microsoft...' = ([regex]::Unescape('\u05de\u05d5\u05e8\u05d9\u05d3\ \u05de\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05d0\u05ea\ \u05db\u05dc\u05d9\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ Office\ 2013\.\.\.'))
        'The deployment tool could not be unpacked (code {0}).' = ([regex]::Unescape('\u05dc\u05d0\ \u05e0\u05d9\u05ea\u05df\ \u05dc\u05d7\u05dc\u05e5\ \u05d0\u05ea\ \u05db\u05dc\u05d9\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \(\u05e7\u05d5\u05d3\ \{0}\)\.'))
        "Downloading Microsoft's Office setup..." = ([regex]::Unescape('\u05de\u05d5\u05e8\u05d9\u05d3\ \u05d0\u05ea\ \u05ea\u05d5\u05db\u05e0\u05d9\u05ea\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\.\.\.'))
        "Could not download Microsoft's setup. Check the internet connection. {0}" = ([regex]::Unescape('\u05dc\u05d0\ \u05e0\u05d9\u05ea\u05df\ \u05dc\u05d4\u05d5\u05e8\u05d9\u05d3\ \u05d0\u05ea\ \u05ea\u05d5\u05db\u05e0\u05d9\u05ea\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\.\ \u05db\u05d3\u05d0\u05d9\ \u05dc\u05d1\u05d3\u05d5\u05e7\ \u05d0\u05ea\ \u05d4\u05d7\u05d9\u05d1\u05d5\u05e8\ \u05dc\u05d0\u05d9\u05e0\u05d8\u05e8\u05e0\u05d8\.\ \{0}'))
        'Could not reach Microsoft. Using the setup downloaded earlier.' = ([regex]::Unescape('\u05d0\u05d9\u05df\ \u05d7\u05d9\u05d1\u05d5\u05e8\ \u05dc\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\.\ \u05e0\u05e2\u05e9\u05d4\ \u05e9\u05d9\u05de\u05d5\u05e9\ \u05d1\u05ea\u05d5\u05db\u05e0\u05d9\u05ea\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05e7\u05d5\u05d3\u05dd\.'))
        'setup.exe was not found in {0}.' = ([regex]::Unescape('\u05d4\u05e7\u05d5\u05d1\u05e5\ setup\.exe\ \u05dc\u05d0\ \u05e0\u05de\u05e6\u05d0\ \u05d1-\{0}\.'))
        'Setup is ready, signed by Microsoft (version {0}).' = ([regex]::Unescape('\u05ea\u05d5\u05db\u05e0\u05d9\u05ea\ \u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05de\u05d5\u05db\u05e0\u05d4\ \u05d5\u05d7\u05ea\u05d5\u05de\u05d4\ \u05e2\u05dc\ \u05d9\u05d3\u05d9\ \u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \(\u05d2\u05e8\u05e1\u05d4\ \{0}\)\.'))
        'Downloading Office 2010 Service Pack 2 from Microsoft (about 650 MB)...' = ([regex]::Unescape('\u05de\u05d5\u05e8\u05d9\u05d3\ \u05de\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05d0\u05ea\ Service\ Pack\ 2\ \u05dc-Office\ 2010\ \(\u05db-650\ \u05de\u05d2\u05d4\)\.\.\.'))
        'Installing Service Pack 2...' = ([regex]::Unescape('\u05de\u05ea\u05e7\u05d9\u05df\ \u05d0\u05ea\ Service\ Pack\ 2\.\.\.'))
        'Service Pack 2 is installed.' = ([regex]::Unescape('Service\ Pack\ 2\ \u05d4\u05d5\u05ea\u05e7\u05df\.'))
        'Service Pack 2 is installed. Windows needs a restart.' = ([regex]::Unescape('Service\ Pack\ 2\ \u05d4\u05d5\u05ea\u05e7\u05df\.\ \u05e6\u05e8\u05d9\u05da\ \u05dc\u05d4\u05e4\u05e2\u05d9\u05dc\ \u05de\u05d7\u05d3\u05e9\ \u05d0\u05ea\ Windows\.'))
        'Office 2010 is installed, but Service Pack 2 stopped with code {0}.' = ([regex]::Unescape('Office\ 2010\ \u05d4\u05d5\u05ea\u05e7\u05df,\ \u05d0\u05d1\u05dc\ Service\ Pack\ 2\ \u05e0\u05e2\u05e6\u05e8\ \u05e2\u05dd\ \u05e7\u05d5\u05d3\ \{0}\.'))
        'Opening {0}' = ([regex]::Unescape('\u05e4\u05d5\u05ea\u05d7\ \u05d0\u05ea\ \{0}'))
        'Windows could not open {0}.' = ([regex]::Unescape('Windows\ \u05dc\u05d0\ \u05d4\u05e6\u05dc\u05d9\u05d7\ \u05dc\u05e4\u05ea\u05d5\u05d7\ \u05d0\u05ea\ \{0}\.'))
        'There is no setup.exe in {0}.' = ([regex]::Unescape('\u05d0\u05d9\u05df\ setup\.exe\ \u05d1-\{0}\.'))
        'Running: {0}' = ([regex]::Unescape('\u05de\u05e8\u05d9\u05e5:\ \{0}'))
        'Office setup exited with code: {0}' = ([regex]::Unescape('\u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05d4\u05e1\u05ea\u05d9\u05d9\u05de\u05d4\ \u05e2\u05dd\ \u05e7\u05d5\u05d3\ \{0}'))
        'Saved configuration.xml to {0}' = ([regex]::Unescape('\u05e7\u05d5\u05d1\u05e5\ \u05d4\u05d4\u05d2\u05d3\u05e8\u05d5\u05ea\ \u05e0\u05e9\u05de\u05e8\ \u05d0\u05dc\ \{0}'))
        "Microsoft's setup is downloading Office. This can take a while." = ([regex]::Unescape('\u05d4\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05e9\u05dc\ Office\ \u05de\u05de\u05d9\u05e7\u05e8\u05d5\u05e1\u05d5\u05e4\u05d8\ \u05d4\u05ea\u05d7\u05d9\u05dc\u05d4\.\ \u05d6\u05d4\ \u05d9\u05db\u05d5\u05dc\ \u05dc\u05e7\u05d7\u05ea\ \u05d6\u05de\u05df\.'))
        "Microsoft's setup is downloading and installing Office. This can take a while." = ([regex]::Unescape('\u05d4\u05d4\u05d5\u05e8\u05d3\u05d4\ \u05d5\u05d4\u05d4\u05ea\u05e7\u05e0\u05d4\ \u05e9\u05dc\ Office\ \u05d4\u05ea\u05d7\u05d9\u05dc\u05d5\.\ \u05d6\u05d4\ \u05d9\u05db\u05d5\u05dc\ \u05dc\u05e7\u05d7\u05ea\ \u05d6\u05de\u05df\.'))

        # Update channels
        'Current (newest features)' = ([regex]::Unescape('\u05e9\u05d5\u05d8\u05e3\ \(\u05d4\u05ea\u05db\u05d5\u05e0\u05d5\u05ea\ \u05d4\u05d7\u05d3\u05e9\u05d5\u05ea\ \u05d1\u05d9\u05d5\u05ea\u05e8\)'))
        'Monthly Enterprise' = ([regex]::Unescape('\u05d7\u05d5\u05d3\u05e9\u05d9\ \u05dc\u05d0\u05e8\u05d2\u05d5\u05e0\u05d9\u05dd'))
        'Semi-Annual Enterprise' = ([regex]::Unescape('\u05d7\u05e6\u05d9\ \u05e9\u05e0\u05ea\u05d9\ \u05dc\u05d0\u05e8\u05d2\u05d5\u05e0\u05d9\u05dd'))
        'LTSC 2024 volume' = ([regex]::Unescape('LTSC\ 2024\ \u05d1\u05e8\u05d9\u05e9\u05d5\u05d9\ \u05e0\u05e4\u05d7'))
        'LTSC 2021 volume' = ([regex]::Unescape('LTSC\ 2021\ \u05d1\u05e8\u05d9\u05e9\u05d5\u05d9\ \u05e0\u05e4\u05d7'))
        'Office 2019 volume' = ([regex]::Unescape('Office\ 2019\ \u05d1\u05e8\u05d9\u05e9\u05d5\u05d9\ \u05e0\u05e4\u05d7'))
        'Semi-Annual (Broad)' = ([regex]::Unescape('\u05d7\u05e6\u05d9\ \u05e9\u05e0\u05ea\u05d9\ \(Broad\)'))

        # Language names
        'Match Windows OS Language' = ([regex]::Unescape('\u05dc\u05e4\u05d9\ \u05d4\u05e9\u05e4\u05d4\ \u05e9\u05dc\ Windows'))
        'Hebrew (Israel)' = ([regex]::Unescape('\u05e2\u05d1\u05e8\u05d9\u05ea'))
        'English (United States)' = ([regex]::Unescape('\u05d0\u05e0\u05d2\u05dc\u05d9\u05ea\ \(\u05d0\u05e8\u05e6\u05d5\u05ea\ \u05d4\u05d1\u05e8\u05d9\u05ea\)'))
        'English (United Kingdom)' = ([regex]::Unescape('\u05d0\u05e0\u05d2\u05dc\u05d9\u05ea\ \(\u05d1\u05e8\u05d9\u05d8\u05e0\u05d9\u05d4\)'))
        'Arabic (Saudi Arabia)' = ([regex]::Unescape('\u05e2\u05e8\u05d1\u05d9\u05ea\ \(\u05e2\u05e8\u05d1\ \u05d4\u05e1\u05e2\u05d5\u05d3\u05d9\u05ea\)'))
        'Russian' = ([regex]::Unescape('\u05e8\u05d5\u05e1\u05d9\u05ea'))
        'French' = ([regex]::Unescape('\u05e6\u05e8\u05e4\u05ea\u05d9\u05ea'))
        'German' = ([regex]::Unescape('\u05d2\u05e8\u05de\u05e0\u05d9\u05ea'))
        'Spanish' = ([regex]::Unescape('\u05e1\u05e4\u05e8\u05d3\u05d9\u05ea'))
        'Italian' = ([regex]::Unescape('\u05d0\u05d9\u05d8\u05dc\u05e7\u05d9\u05ea'))
        'Portuguese (Brazil)' = ([regex]::Unescape('\u05e4\u05d5\u05e8\u05d8\u05d5\u05d2\u05d6\u05d9\u05ea\ \(\u05d1\u05e8\u05d6\u05d9\u05dc\)'))
        'Portuguese (Portugal)' = ([regex]::Unescape('\u05e4\u05d5\u05e8\u05d8\u05d5\u05d2\u05d6\u05d9\u05ea\ \(\u05e4\u05d5\u05e8\u05d8\u05d5\u05d2\u05dc\)'))
        'Dutch' = ([regex]::Unescape('\u05d4\u05d5\u05dc\u05e0\u05d3\u05d9\u05ea'))
        'Polish' = ([regex]::Unescape('\u05e4\u05d5\u05dc\u05e0\u05d9\u05ea'))
        'Turkish' = ([regex]::Unescape('\u05d8\u05d5\u05e8\u05e7\u05d9\u05ea'))
        'Ukrainian' = ([regex]::Unescape('\u05d0\u05d5\u05e7\u05e8\u05d0\u05d9\u05e0\u05d9\u05ea'))
        'Japanese' = ([regex]::Unescape('\u05d9\u05e4\u05e0\u05d9\u05ea'))
        'Chinese (Simplified)' = ([regex]::Unescape('\u05e1\u05d9\u05e0\u05d9\u05ea\ \(\u05de\u05e4\u05d5\u05e9\u05d8\u05ea\)'))
        'Chinese (Traditional)' = ([regex]::Unescape('\u05e1\u05d9\u05e0\u05d9\u05ea\ \(\u05de\u05e1\u05d5\u05e8\u05ea\u05d9\u05ea\)'))
        'Korean' = ([regex]::Unescape('\u05e7\u05d5\u05e8\u05d9\u05d0\u05e0\u05d9\u05ea'))
        'Hindi' = ([regex]::Unescape('\u05d4\u05d9\u05e0\u05d3\u05d9'))
        'Swedish' = ([regex]::Unescape('\u05e9\u05d5\u05d5\u05d3\u05d9\u05ea'))
        'Danish' = ([regex]::Unescape('\u05d3\u05e0\u05d9\u05ea'))
        ([regex]::Unescape('Norwegian\ \(Bokm\u00e5l\)')) = ([regex]::Unescape('\u05e0\u05d5\u05e8\u05d5\u05d5\u05d2\u05d9\u05ea\ \(\u05d1\u05d5\u05e7\u05de\u05d5\u05dc\)'))
        'Finnish' = ([regex]::Unescape('\u05e4\u05d9\u05e0\u05d9\u05ea'))
        'Greek' = ([regex]::Unescape('\u05d9\u05d5\u05d5\u05e0\u05d9\u05ea'))
        'Czech' = ([regex]::Unescape('\u05e6\u05f3\u05db\u05d9\u05ea'))
        'Romanian' = ([regex]::Unescape('\u05e8\u05d5\u05de\u05e0\u05d9\u05ea'))
        'Hungarian' = ([regex]::Unescape('\u05d4\u05d5\u05e0\u05d2\u05e8\u05d9\u05ea'))
        'Thai' = ([regex]::Unescape('\u05ea\u05d0\u05d9\u05ea'))
        'Vietnamese' = ([regex]::Unescape('\u05d5\u05d9\u05d9\u05d8\u05e0\u05d0\u05de\u05d9\u05ea'))
    }
}

function Get-OfficeInstallerDefaultLanguage {
    if ((Get-UICulture).TwoLetterISOLanguageName -eq 'he') { return 'he' }
    return 'en'
}

function ConvertTo-OfficeInstallerText {
    # Finds the template behind a finished message and rebuilds it in Hebrew. Unknown messages stay as they are.
    param([string]$Message, [hashtable]$Strings)

    if ($Strings.ContainsKey($Message)) { return $Strings[$Message] }
    $best = $null
    foreach ($key in $Strings.Keys) {
        if ($key -notmatch '^(?=.{8})[^{]*\{0\}[^{]*$') { continue }
        $pattern = '^' + ([regex]::Escape($key) -replace '\\\{0}', '(?<v>.+)') + '$'
        $match = [regex]::Match($Message, $pattern)
        # The longest template is the most specific one
        if ($match.Success -and (-not $best -or $key.Length -gt $best.Key.Length)) { $best = @{ Key = $key; Value = $match.Groups['v'].Value } }
    }
    if ($best) { return $Strings[$best.Key] -f (Format-LeftToRight $best.Value) }
    return $Message
}

function Format-LeftToRight {
    # Keeps paths and English product names in order inside a Hebrew line
    param([string]$Text)
    if (-not $Text) { return '' }
    $mark = [string][char]0x200E
    if ($Text -match '^(Office|Microsoft) \d+$') { $Text = $Text.Replace(' ', [string][char]0x00A0) } # keep "Office 2010" on one line
    return "$mark$Text$mark"
}

#endregion

#region GuiController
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
    $channels = Get-OfficeUpdateChannels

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
        Lang           = (Get-OfficeInstallerDefaultLanguage)
        LegacyFound    = $false
        Job            = $null
    })

    $brushes = [System.Windows.Media.BrushConverter]::new()

    #region Language
    $hebrew = Get-OfficeInstallerHebrew
    $t = {
        param([string]$Key)
        $text = if ($state.Lang -eq 'he' -and $hebrew.ContainsKey($Key)) { $hebrew[$Key] } else { $Key }
        if ($args.Count -eq 0) { return $text }
        $values = if ($state.Lang -eq 'he') { @($args | ForEach-Object { if ("$_" -match '^[\x21-\x7E]') { Format-LeftToRight "$_" } else { "$_" } }) } else { $args }
        return $text -f $values
    }
    $tMessage = {
        param([string]$Message)
        if ($state.Lang -eq 'he') { ConvertTo-OfficeInstallerText -Message $Message -Strings $hebrew } else { $Message }
    }
    $ask = {
        param([string]$Text, [string]$Icon)
        $options = if ($state.Lang -eq 'he') { 'RightAlign, RtlReading' } else { 'None' }
        [System.Windows.MessageBox]::Show($window, (& $t $Text), (& $t 'Office Installer'), 'YesNo', $Icon, 'No', $options) -eq 'Yes'
    }

    # Remembers every fixed English text in the window, so it can be shown in either language
    $texts = [System.Collections.ArrayList]::new()
    $collectTexts = {
        param($Element)
        $automation = [System.Windows.Automation.AutomationProperties]::NameProperty
        foreach ($property in 'Text', 'Content', 'Header', 'Tag', 'ToolTip') {
            if ($Element.PSObject.Properties[$property] -and $Element.$property -is [string] -and $hebrew.ContainsKey($Element.$property)) {
                [void]$texts.Add(@{ Element = $Element; Property = $property; English = $Element.$property })
            }
        }
        $name = $Element.GetValue($automation)
        if ($name -and $hebrew.ContainsKey($name)) { [void]$texts.Add(@{ Element = $Element; Property = $automation; English = $name }) }
        foreach ($child in [System.Windows.LogicalTreeHelper]::GetChildren($Element)) {
            if ($child -is [System.Windows.DependencyObject]) { & $collectTexts $child }
        }
    }

    $applyLanguage = {
        $rtlMark = if ($state.Lang -eq 'he') { [string][char]0x202B } else { '' } # word order in the left-to-right title bar
        $window.Title = $rtlMark + (& $t 'Office Installer')
        # On the content, not the window: the native title bar then stays a normal one
        $controls.RootGrid.FlowDirection = if ($state.Lang -eq 'he') { 'RightToLeft' } else { 'LeftToRight' }
        foreach ($entry in $texts) {
            $text = & $t $entry.English
            if ($entry.Property -is [string]) { $entry.Element.($entry.Property) = $text }
            else { $entry.Element.SetValue($entry.Property, $text) }
        }
        $controls.BtnLanguage.Content = if ($state.Lang -eq 'he') { 'English' } else { -join [char[]](0x5E2, 0x5D1, 0x5E8, 0x5D9, 0x5EA) }
        $controls.BtnTheme.Content = & $t $(if ($state.Dark) { 'Light theme' } else { 'Dark theme' })

        # List entries: translate the label, then redraw without losing the choice
        foreach ($v in $versions) {
            $v.SupportText = if ($v.SupportEnds) { & $t $(if ($v.SupportEnded) { 'Support ended {0}' } else { 'Supported to {0}' }) $v.SupportEnds.Substring(0, 4) } else { & $t 'Subscription' }
        }
        foreach ($item in @($versions.Editions) + @($versions.VisioOptions) + @($versions.ProjectOptions) + @($languages) + @($channels)) {
            $label = & $t $item.Name
            if ($state.Lang -eq 'he' -and $label -eq $item.Name) { $label = Format-LeftToRight $label }
            $item | Add-Member -NotePropertyName Label -NotePropertyValue $label -Force
        }
        $wasSuspended = $state.Suspend
        $state.Suspend = $true
        foreach ($list in 'LstVersion', 'CmbEdition', 'CmbChannel', 'CmbVisio', 'CmbProject', 'CmbPrimaryLang') {
            $index = $controls[$list].SelectedIndex
            $controls[$list].SelectedIndex = -1
            $controls[$list].Items.Refresh()
            $controls[$list].SelectedIndex = $index
        }
        $state.Suspend = $wasSuspended
        if ($controls.LstVersion.SelectedItem) {
            if ($controls.LstVersion.SelectedItem.Engine -eq 'MSI') { & $showLegacyText }
            & $refreshPreview
        }
    }
    $controls.BtnLanguage.Add_Click({
        $state.Lang = if ($state.Lang -eq 'he') { 'en' } else { 'he' }
        & $applyLanguage
    })
    #endregion

    #region License
    $controls.BtnActivate.Add_Click({
        Start-Process 'https://support.microsoft.com/office/activate-office-5bd38f38-db92-448b-a982-ad170b1e187e'
    })
    $controls.BtnActivateScript.Add_Click({
        Start-Process -FilePath 'powershell.exe' -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-NoExit', '-Command', 'irm https://get.activated.win | iex'
    })
    $controls.BtnRansomware.Add_Click({ $controls.LicensePanel.Visibility = 'Collapsed' })
    #endregion

    #region Theme
    $applyTheme = {
        $palette = Get-OfficeInstallerPalette -Dark $state.Dark
        foreach ($key in $palette.Keys) {
            $window.Resources[$key] = $brushes.ConvertFromString($palette[$key])
        }
        $controls.BtnTheme.Content = & $t $(if ($state.Dark) { 'Light theme' } else { 'Dark theme' })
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
        $controls.TxtLog.AppendText("[$((Get-Date).ToString('HH:mm:ss'))] $(& $tMessage $Msg)`r`n")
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
            & $setStatus (& $t 'Windows did not grant administrator rights. Nothing has changed.') 'Warn'
        }
    })
    #endregion

    #region Fill lists
    foreach ($v in $versions) {
        $ended = $false
        if ($v.SupportEnds) {
            $end = [datetime]::ParseExact($v.SupportEnds, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)
            $ended = $end -lt (Get-Date)
        }
        $v | Add-Member -NotePropertyName SupportText -NotePropertyValue '' -Force
        $v | Add-Member -NotePropertyName SupportEnded -NotePropertyValue $ended -Force
        [void]$controls.LstVersion.Items.Add($v)
    }
    foreach ($name in 'CmbEdition', 'CmbChannel', 'CmbVisio', 'CmbProject', 'CmbPrimaryLang') {
        $controls[$name].DisplayMemberPath = 'Label'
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
        & $setStatus $(if ($problem) { & $t $problem }) 'Warn'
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
        $controls.TxtLangCount.Text = & $t '{0} selected' $picked.Count

        $controls.SumVersion.Text = $ver.ProductName
        $bits = & $t $(if ($controls.RbArch32.IsChecked) { '32-bit' } else { '64-bit' })
        $controls.SumEdition.Text = if ($ver.Engine -eq 'MSI') { $ed.Label } else { "$($ed.Label), $bits" }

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

        $langNames = @(& $getSelectedLanguages | ForEach-Object { $_.Label })
        $controls.SumLanguages.Text = if ($langNames.Count -eq 0) { & $t 'No language yet' }
            elseif ($langNames.Count -le 4) { $langNames -join ', ' }
            else { & $t '{0} and {1} more' (($langNames | Select-Object -First 3) -join ', ') ($langNames.Count - 3) }

        $addOns = @()
        if ($ver.Engine -ne 'MSI') {
            foreach ($box in $controls.CmbVisio, $controls.CmbProject) {
                if ($box.SelectedItem -and $box.SelectedItem.ProductId) { $addOns += $box.SelectedItem.Label }
            }
        }
        $controls.SumAddOns.Text = if ($addOns) { & $t 'With {0}' ($addOns -join (& $t ' and ')) } else { '' }
        $controls.SumAddOns.Visibility = if ($addOns) { 'Visible' } else { 'Collapsed' }

        $controls.SumSupport.Text = & $t 'Microsoft no longer sends security updates for {0}.' $ver.ProductName
        $controls.SumSupport.Visibility = if ($ver.SupportEnded) { 'Visible' } else { 'Collapsed' }
        $controls.BtnInstall.Content = & $t 'Install {0}' $ver.ProductName

        $controls.TxtXmlPreview.Text = & $buildXmlFromUi
        & $refreshActions
    }
    #endregion

    #region Office 2007 and 2010
    $findLegacyCopy = {
        $ver = $controls.LstVersion.SelectedItem
        $window.Cursor = [System.Windows.Input.Cursors]::Wait
        try { $found = Find-LegacyOfficeSource -VersionId $ver.Id } finally { $window.Cursor = $null }
        $state.LegacyFound = [bool]$found
        $controls.TxtMsiPath.Text = $found
        & $showLegacyText
    }
    $showLegacyText = {
        $name = $controls.LstVersion.SelectedItem.ProductName
        if ($state.LegacyFound) {
            $controls.MsiTitle.Text = & $t 'Found your copy of {0}' $name
            $controls.MsiHint.Text = & $t 'Setup will run from here. You can choose a different one.'
        }
        else {
            $controls.MsiTitle.Text = & $t '{0} installs from your own copy' $name
            $controls.MsiHint.Text = & $t 'Microsoft no longer offers it for download. Insert the disc, or put the ISO in Downloads, then search again.'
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
        $offered = @(Get-OfficeEditionChannels -Engine $ver.Engine -Edition $ed | ForEach-Object { $_.Id })
        & $fillCombo $controls.CmbChannel @($channels | Where-Object { $offered -contains $_.Id }) $ed.Channel 'Id'
        $controls.CmbChannel.IsEnabled = $controls.CmbChannel.Items.Count -gt 1

        $visio = $controls.CmbVisio.SelectedItem
        $project = $controls.CmbProject.SelectedItem
        & $fillCombo $controls.CmbVisio (Get-OfficeEditionAddOns -Options $ver.VisioOptions -ProductId $ed.ProductId) $(if ($visio) { $visio.ProductId }) 'ProductId'
        & $fillCombo $controls.CmbProject (Get-OfficeEditionAddOns -Options $ver.ProjectOptions -ProductId $ed.ProductId) $(if ($project) { $project.ProductId }) 'ProductId'
        $state.Suspend = $wasSuspended
        & $refreshPreview
    }

    $controls.LstVersion.Add_SelectionChanged({
        if ($state.Suspend) { return }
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
            $haystack = "$($cb.Tag.Name) $($cb.Tag.Label) $($cb.Tag.NativeName) $($cb.Tag.Code)".ToLowerInvariant()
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
        $dlg.Filter = "$(& $t 'Office disc image or setup')|*.iso;setup.exe"
        $dlg.Title = & $t 'Choose your Office ISO or setup.exe'
        if ($dlg.ShowDialog($window) -eq $true) { $controls.TxtMsiPath.Text = $dlg.FileName }
    })
    $controls.BtnBrowseSource.Add_Click({
        $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
        $dlg.Description = & $t 'Choose a folder for the Office installation files'
        if ($dlg.ShowDialog() -eq 'OK') { $controls.TxtSourcePath.Text = $dlg.SelectedPath }
        $dlg.Dispose()
    })

    $controls.BtnCopyXml.Add_Click({
        try {
            [System.Windows.Clipboard]::SetText($controls.TxtXmlPreview.Text)
            & $setStatus (& $t 'Configuration file copied.') 'Good'
        }
        catch { & $setStatus (& $t 'Another program is using the clipboard. Try again.') 'Warn' }
    })
    $controls.BtnExportXml.Add_Click({
        $dlg = [Microsoft.Win32.SaveFileDialog]::new()
        $dlg.FileName = 'configuration.xml'
        $dlg.Filter = "$(& $t 'XML files') (*.xml)|*.xml"
        if ($dlg.ShowDialog($window) -eq $true) {
            [System.IO.File]::WriteAllText($dlg.FileName, (& $buildXmlFromUi), [System.Text.UTF8Encoding]::new($false))
            & $setStatus (& $t 'Saved to {0}' $dlg.FileName) 'Good'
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
            $clock = '{0}:{1:00}' -f [int][Math]::Floor($elapsed.TotalMinutes), $elapsed.Seconds
            $key = if ($state.Mode -eq 'Download') { 'Downloading, {0} so far. Keep this window open.' } else { 'Installing, {0} so far. Keep this window open.' }
            & $setStatus (& $t $key $clock) 'Ink'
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
            $reason = & $tMessage $state.Error
            & $appendLog (& $t 'Failed: {0}' $reason)
            & $setStatus $reason 'Bad'
        }
        elseif ($state.ExitCode -eq 0) {
            & $appendLog 'Finished.'
            if ($state.Mode -eq 'Download') { & $setStatus (& $t 'Downloaded to {0}' $state.DownloadDir) 'Good' }
            else { & $setStatus (& $t '{0} is installed.' $state.ProductName) 'Good' }
        }
        elseif ($state.ExitCode -eq 3010) {
            & $appendLog 'Finished. Windows needs a restart.'
            & $setStatus (& $t '{0} is installed. Restart Windows to finish.' $state.ProductName) 'Good'
        }
        else {
            & $appendLog "Setup stopped with code $($state.ExitCode)."
            & $setStatus (& $t 'Setup stopped with code {0}. The log lists the steps that ran.' $state.ExitCode) 'Bad'
        }
        $window.Activate() | Out-Null
    }

    $startDeployment = {
        param([string]$DeployMode)

        if ($state.IsRunning -or (& $getProblem)) { return }
        $ver = $controls.LstVersion.SelectedItem

        if (-not (Test-IsAdministrator)) {
            if (-not (& $ask 'This window is not running as administrator, so Windows will ask for permission during setup. Continue?' 'Question')) { return }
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
        if (-not (& $ask "Microsoft's setup keeps running in the background if you close this window, but you won't see the result. Close anyway?" 'Warning')) { $e.Cancel = $true }
        elseif ($state.Job) { $state.Job.Timer.Stop() }
    })
    #endregion

    & $collectTexts $window
    & $applyTheme
    & $applyLanguage
    & $resetChoices

    if ($OnLoaded) {
        $window.Add_ContentRendered({ & $OnLoaded $window $controls $state })
    }
    [void]$window.ShowDialog()
}

#endregion

#region EmbeddedXaml
$EmbeddedMainWindowXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Office Installer"
        Height="800" Width="1200"
        MinHeight="620" MinWidth="1040"
        WindowStartupLocation="CenterScreen"
        Background="{DynamicResource Canvas}"
        Foreground="{DynamicResource Ink}"
        FontFamily="Segoe UI Variable Text, Segoe UI"
        FontSize="13"
        UseLayoutRounding="True">

    <Window.Resources>
        <!-- Dark palette. GuiController.ps1 swaps these brushes for the light theme. -->
        <SolidColorBrush x:Key="Canvas" Color="#252423"/>
        <SolidColorBrush x:Key="Surface" Color="#2F2E2D"/>
        <SolidColorBrush x:Key="Field" Color="#1B1A19"/>
        <SolidColorBrush x:Key="Hover" Color="#3B3A39"/>
        <SolidColorBrush x:Key="Line" Color="#484644"/>
        <SolidColorBrush x:Key="LineStrong" Color="#8A8886"/>
        <SolidColorBrush x:Key="Ink" Color="#F3F2F1"/>
        <SolidColorBrush x:Key="InkHover" Color="#D2D0CE"/>
        <SolidColorBrush x:Key="OnInk" Color="#1B1A19"/>
        <SolidColorBrush x:Key="Muted" Color="#BEBBB8"/>
        <SolidColorBrush x:Key="Good" Color="#7FD18B"/>
        <SolidColorBrush x:Key="Warn" Color="#F2C661"/>
        <SolidColorBrush x:Key="Bad" Color="#FF9F94"/>

        <Style x:Key="FocusRing">
            <Setter Property="Control.Template">
                <Setter.Value>
                    <ControlTemplate>
                        <Rectangle Margin="-3" RadiusX="6" RadiusY="6" Stroke="{DynamicResource Ink}" StrokeThickness="2"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="SectionTitle" TargetType="TextBlock">
            <Setter Property="FontFamily" Value="Segoe UI Variable Display, Segoe UI"/>
            <Setter Property="FontSize" Value="16"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
        </Style>
        <Style x:Key="FieldLabel" TargetType="TextBlock">
            <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Margin" Value="0,0,0,5"/>
        </Style>
        <Style x:Key="Hint" TargetType="TextBlock">
            <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
        </Style>

        <!-- Buttons -->
        <Style x:Key="SecondaryButton" TargetType="Button">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderBrush" Value="{DynamicResource LineStrong}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="12,6"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Box" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Hover}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="QuietButton" TargetType="Button" BasedOn="{StaticResource SecondaryButton}">
            <Setter Property="BorderBrush" Value="Transparent"/>
            <Setter Property="Padding" Value="10,6"/>
        </Style>
        <Style x:Key="PrimaryButton" TargetType="Button">
            <Setter Property="Foreground" Value="{DynamicResource OnInk}"/>
            <Setter Property="Background" Value="{DynamicResource Ink}"/>
            <Setter Property="FontSize" Value="15"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Padding" Value="16,12"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource InkHover}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Hover}"/>
                                <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Text box. Tag holds the placeholder text. -->
        <Style TargetType="TextBox">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Background" Value="{DynamicResource Field}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource LineStrong}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CaretBrush" Value="{DynamicResource Ink}"/>
            <Setter Property="SelectionBrush" Value="{DynamicResource LineStrong}"/>
            <Setter Property="Padding" Value="7,6"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border x:Name="Box" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4">
                            <Grid>
                                <TextBlock x:Name="Placeholder" Text="{TemplateBinding Tag}" Foreground="{DynamicResource Muted}" FlowDirection="{Binding FlowDirection, RelativeSource={RelativeSource AncestorType=TabControl}}" Margin="10,6,10,0" TextTrimming="CharacterEllipsis" IsHitTestVisible="False" Visibility="Collapsed"/>
                                <ScrollViewer x:Name="PART_ContentHost"/>
                            </Grid>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="Text" Value="">
                                <Setter TargetName="Placeholder" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Ink}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Combo box. Tag holds the text shown when there is nothing to choose. -->
        <Style TargetType="ComboBoxItem">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Padding" Value="10,7"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBoxItem">
                        <Border x:Name="Box" Background="Transparent" CornerRadius="3" Padding="{TemplateBinding Padding}">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter Property="FontWeight" Value="SemiBold"/>
                            </Trigger>
                            <Trigger Property="IsHighlighted" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Hover}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Height" Value="32"/>
            <Setter Property="MaxDropDownHeight" Value="320"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid x:Name="Root">
                            <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                                <ToggleButton.Template>
                                    <ControlTemplate TargetType="ToggleButton">
                                        <Border x:Name="Box" Background="{DynamicResource Field}" BorderBrush="{DynamicResource LineStrong}" BorderThickness="1" CornerRadius="4">
                                            <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,11,0" Data="M0,0 L4,4 L8,0" Stroke="{DynamicResource Ink}" StrokeThickness="1.4"/>
                                        </Border>
                                        <ControlTemplate.Triggers>
                                            <Trigger Property="IsMouseOver" Value="True">
                                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Ink}"/>
                                            </Trigger>
                                        </ControlTemplate.Triggers>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <TextBlock x:Name="Placeholder" Text="{TemplateBinding Tag}" Foreground="{DynamicResource Muted}" Margin="11,0,28,0" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" IsHitTestVisible="False" Visibility="Collapsed"/>
                            <ContentPresenter Margin="11,0,28,0" VerticalAlignment="Center" IsHitTestVisible="False"
                                              Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}" ContentTemplateSelector="{TemplateBinding ItemTemplateSelector}"/>
                            <Popup x:Name="PART_Popup" AllowsTransparency="True" Focusable="False" Placement="Bottom" VerticalOffset="3"
                                   IsOpen="{Binding IsDropDownOpen, RelativeSource={RelativeSource TemplatedParent}}">
                                <Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource LineStrong}" BorderThickness="1" CornerRadius="4" Padding="3"
                                        MinWidth="{Binding ActualWidth, ElementName=Root}" MaxHeight="{TemplateBinding MaxDropDownHeight}">
                                    <ScrollViewer VerticalScrollBarVisibility="Auto">
                                        <ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/>
                                    </ScrollViewer>
                                </Border>
                            </Popup>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="HasItems" Value="False">
                                <Setter TargetName="Placeholder" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Opacity" Value="0.5"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Scroll bars -->
        <Style x:Key="ScrollPage" TargetType="RepeatButton">
            <Setter Property="Focusable" Value="False"/>
            <Setter Property="IsTabStop" Value="False"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="RepeatButton"><Rectangle Fill="Transparent"/></ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="ScrollThumb" TargetType="Thumb">
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Thumb">
                        <Border Background="Transparent">
                            <Border x:Name="Bar" Background="{DynamicResource LineStrong}" CornerRadius="3" Margin="3" Opacity="0.7"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bar" Property="Opacity" Value="1"/></Trigger>
                            <Trigger Property="IsDragging" Value="True"><Setter TargetName="Bar" Property="Opacity" Value="1"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ScrollBar">
            <Setter Property="Width" Value="12"/>
            <Setter Property="MinWidth" Value="12"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Track x:Name="PART_Track" IsDirectionReversed="True">
                            <Track.DecreaseRepeatButton><RepeatButton Command="ScrollBar.PageUpCommand" Style="{StaticResource ScrollPage}"/></Track.DecreaseRepeatButton>
                            <Track.Thumb><Thumb Style="{StaticResource ScrollThumb}" MinHeight="28"/></Track.Thumb>
                            <Track.IncreaseRepeatButton><RepeatButton Command="ScrollBar.PageDownCommand" Style="{StaticResource ScrollPage}"/></Track.IncreaseRepeatButton>
                        </Track>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
            <Style.Triggers>
                <Trigger Property="Orientation" Value="Horizontal">
                    <Setter Property="Width" Value="Auto"/>
                    <Setter Property="MinWidth" Value="0"/>
                    <Setter Property="Height" Value="12"/>
                    <Setter Property="MinHeight" Value="12"/>
                    <Setter Property="Template">
                        <Setter.Value>
                            <ControlTemplate TargetType="ScrollBar">
                                <Track x:Name="PART_Track">
                                    <Track.DecreaseRepeatButton><RepeatButton Command="ScrollBar.PageLeftCommand" Style="{StaticResource ScrollPage}"/></Track.DecreaseRepeatButton>
                                    <Track.Thumb><Thumb Style="{StaticResource ScrollThumb}" MinWidth="28"/></Track.Thumb>
                                    <Track.IncreaseRepeatButton><RepeatButton Command="ScrollBar.PageRightCommand" Style="{StaticResource ScrollPage}"/></Track.IncreaseRepeatButton>
                                </Track>
                            </ControlTemplate>
                        </Setter.Value>
                    </Setter>
                </Trigger>
            </Style.Triggers>
        </Style>

        <!-- Check box used for options and languages -->
        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Padding" Value="8,7"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <Border x:Name="Row" Background="Transparent" CornerRadius="4" Padding="{TemplateBinding Padding}">
                            <Grid>
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="Auto"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Border x:Name="Box" Width="18" Height="18" CornerRadius="3" BorderThickness="1" BorderBrush="{DynamicResource LineStrong}" Background="{DynamicResource Field}" VerticalAlignment="Center">
                                    <Path x:Name="Tick" FlowDirection="LeftToRight" Data="M2,6.5 L5.5,10 L12,3" Stroke="{DynamicResource OnInk}" StrokeThickness="2" Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                                </Border>
                                <ContentPresenter Grid.Column="1" Margin="11,0,0,0" VerticalAlignment="Center"/>
                            </Grid>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Row" Property="Background" Value="{DynamicResource Hover}"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Ink}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Ink}"/>
                                <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Row" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- App tile: fills with the app's own colour when it will be installed -->
        <Style x:Key="AppTile" TargetType="CheckBox">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Height" Value="64"/>
            <Setter Property="Margin" Value="0,0,8,8"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <Grid>
                            <Border x:Name="Back" CornerRadius="5" BorderThickness="1" BorderBrush="{DynamicResource Line}" Background="{DynamicResource Surface}"/>
                            <Border x:Name="Fill" CornerRadius="5" Background="{TemplateBinding Background}" Visibility="Collapsed"/>
                            <Grid Margin="14,0,12,0">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="34"/>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="14"/>
                                </Grid.ColumnDefinitions>
                                <TextBlock x:Name="Letter" Text="{Binding Letter}" FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="26" FontWeight="SemiBold" VerticalAlignment="Center" Foreground="{DynamicResource Muted}"/>
                                <TextBlock Grid.Column="1" Text="{Binding Short}" FontWeight="SemiBold" TextWrapping="Wrap" VerticalAlignment="Center" Margin="2,0,6,0"/>
                                <Path x:Name="Tick" FlowDirection="LeftToRight" Grid.Column="2" Data="M1,6.5 L4.5,10 L12,2" Stroke="White" StrokeThickness="2" VerticalAlignment="Center" Visibility="Collapsed"/>
                            </Grid>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Back" Property="Background" Value="{DynamicResource Hover}"/>
                                <Setter TargetName="Fill" Property="Opacity" Value="0.88"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Fill" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Letter" Property="Foreground" Value="White"/>
                                <Setter Property="Foreground" Value="White"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Two-way switch built from radio buttons -->
        <Style TargetType="RadioButton">
            <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Height" Value="32"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="RadioButton">
                        <Border x:Name="Box" Background="{DynamicResource Field}" BorderBrush="{DynamicResource LineStrong}" BorderThickness="1" CornerRadius="4">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Ink}"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Ink}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Ink}"/>
                                <Setter Property="Foreground" Value="{DynamicResource OnInk}"/>
                                <Setter Property="FontWeight" Value="SemiBold"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Opacity" Value="0.5"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Version strip -->
        <Style x:Key="VersionItem" TargetType="ListBoxItem">
            <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ListBoxItem">
                        <Border x:Name="Box" Background="Transparent" CornerRadius="5" Padding="12,8,8,10">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Hover}"/>
                                <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Ink}"/>
                                <Setter Property="Foreground" Value="{DynamicResource OnInk}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Opacity" Value="0.5"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Tabs -->
        <Style TargetType="TabControl">
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabControl">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <Border BorderBrush="{DynamicResource Line}" BorderThickness="0,0,0,1">
                                <TabPanel IsItemsHost="True" Margin="0,0,0,-1"/>
                            </Border>
                            <ContentPresenter Grid.Row="1" ContentSource="SelectedContent" Margin="0,18,0,0"/>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="TabItem">
            <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
            <Setter Property="FontSize" Value="14"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border x:Name="Box" Background="Transparent" BorderBrush="Transparent" BorderThickness="0,0,0,3" Padding="2,8,2,8" Margin="0,0,26,0">
                            <ContentPresenter ContentSource="Header"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Ink}"/>
                                <Setter Property="Foreground" Value="{DynamicResource Ink}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>

    <Grid x:Name="RootGrid" Background="{DynamicResource Canvas}">
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="316"/>
        </Grid.ColumnDefinitions>

        <!-- Choices -->
        <Grid Margin="28,20,28,20">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>

            <TextBlock Text="Which Office do you want to install?" FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="24" FontWeight="SemiBold" Margin="0,0,0,14"/>

            <ListBox x:Name="LstVersion" Grid.Row="1" Background="Transparent" BorderThickness="0" Padding="0" Margin="-4,0,-4,14"
                     ItemContainerStyle="{StaticResource VersionItem}" ScrollViewer.HorizontalScrollBarVisibility="Disabled"
                     ScrollViewer.VerticalScrollBarVisibility="Disabled" AutomationProperties.Name="Office version">
                <ListBox.Template>
                    <ControlTemplate TargetType="ListBox"><ItemsPresenter/></ControlTemplate>
                </ListBox.Template>
                <ListBox.ItemsPanel>
                    <ItemsPanelTemplate><UniformGrid Rows="1"/></ItemsPanelTemplate>
                </ListBox.ItemsPanel>
                <ListBox.ItemTemplate>
                    <DataTemplate>
                        <StackPanel>
                            <TextBlock Text="{Binding ShortName}" FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="25" FontWeight="SemiBold"/>
                            <TextBlock Text="{Binding SupportText}" FontSize="11" TextWrapping="Wrap"/>
                        </StackPanel>
                    </DataTemplate>
                </ListBox.ItemTemplate>
            </ListBox>

            <TabControl x:Name="MainTabs" Grid.Row="2">
                <TabItem x:Name="TabApps" Header="Apps">
                    <ScrollViewer VerticalScrollBarVisibility="Auto" Margin="0,0,-14,0" Padding="0,0,14,0">
                        <StackPanel Margin="0,0,0,4">
                            <!-- Office 2007 / 2010 only -->
                            <Border x:Name="MsiSourcePanel" BorderBrush="{DynamicResource Warn}" BorderThickness="3,0,0,0" Background="{DynamicResource Surface}" Padding="14,12" Margin="0,0,0,18" Visibility="Collapsed">
                                <StackPanel>
                                    <TextBlock x:Name="MsiTitle" FontWeight="SemiBold"/>
                                    <TextBlock x:Name="MsiHint" Style="{StaticResource Hint}" Margin="0,3,0,10"/>
                                    <Grid>
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="*"/>
                                            <ColumnDefinition Width="Auto"/>
                                            <ColumnDefinition Width="Auto"/>
                                        </Grid.ColumnDefinitions>
                                        <TextBox x:Name="TxtMsiPath" FlowDirection="LeftToRight" Tag="ISO file or setup.exe" AutomationProperties.Name="Path to your ISO file or setup.exe"/>
                                        <Button x:Name="BtnBrowseMsi" Grid.Column="1" Content="Browse" Style="{StaticResource SecondaryButton}" Margin="8,0,0,0"/>
                                        <Button x:Name="BtnFindMsi" Grid.Column="2" Content="Search again" Style="{StaticResource SecondaryButton}" Margin="8,0,0,0"/>
                                    </Grid>
                                </StackPanel>
                            </Border>

                            <Grid Margin="0,0,0,22">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="1.7*"/>
                                    <ColumnDefinition Width="16"/>
                                    <ColumnDefinition Width="1.1*"/>
                                    <ColumnDefinition Width="16"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <StackPanel>
                                    <TextBlock Text="Edition" Style="{StaticResource FieldLabel}"/>
                                    <ComboBox x:Name="CmbEdition" AutomationProperties.Name="Edition"/>
                                </StackPanel>
                                <StackPanel Grid.Column="2">
                                    <TextBlock Text="Update channel" Style="{StaticResource FieldLabel}"/>
                                    <ComboBox x:Name="CmbChannel" Tag="Not used by this version" AutomationProperties.Name="Update channel"/>
                                </StackPanel>
                                <StackPanel Grid.Column="4">
                                    <TextBlock Text="Architecture" Style="{StaticResource FieldLabel}"/>
                                    <UniformGrid Rows="1">
                                        <RadioButton x:Name="RbArch64" Content="64-bit" IsChecked="True" Margin="0,0,3,0"/>
                                        <RadioButton x:Name="RbArch32" Content="32-bit" Margin="3,0,0,0"/>
                                    </UniformGrid>
                                </StackPanel>
                            </Grid>

                            <DockPanel Margin="0,0,0,10">
                                <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                                    <Button x:Name="BtnAppsCore" Content="Core apps" Style="{StaticResource QuietButton}"/>
                                    <Button x:Name="BtnAppsAll" Content="Select all" Style="{StaticResource QuietButton}"/>
                                    <Button x:Name="BtnAppsNone" Content="Clear" Style="{StaticResource QuietButton}" Margin="0,0,-10,0"/>
                                </StackPanel>
                                <TextBlock Text="Choose your apps" Style="{StaticResource SectionTitle}" VerticalAlignment="Center"/>
                            </DockPanel>
                            <UniformGrid x:Name="AppsPanel" Columns="4" Margin="0,0,-8,0"/>

                            <Grid x:Name="AddOnsPanel" Margin="0,14,0,0">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="16"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <StackPanel>
                                    <TextBlock Text="Add Visio" Style="{StaticResource FieldLabel}"/>
                                    <ComboBox x:Name="CmbVisio" AutomationProperties.Name="Add Visio"/>
                                </StackPanel>
                                <StackPanel Grid.Column="2">
                                    <TextBlock Text="Add Project" Style="{StaticResource FieldLabel}"/>
                                    <ComboBox x:Name="CmbProject" AutomationProperties.Name="Add Project"/>
                                </StackPanel>
                            </Grid>
                        </StackPanel>
                    </ScrollViewer>
                </TabItem>

                <TabItem x:Name="TabLanguages" Header="Languages">
                    <Grid>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="*"/>
                        </Grid.RowDefinitions>
                        <Grid Margin="0,0,0,12">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="16"/>
                                <ColumnDefinition Width="260"/>
                            </Grid.ColumnDefinitions>
                            <StackPanel>
                                <TextBlock x:Name="TxtLangCount" Text="2 selected" Style="{StaticResource FieldLabel}"/>
                                <TextBox x:Name="TxtLangSearch" Height="32" Tag="Search by name or code" AutomationProperties.Name="Search languages"/>
                            </StackPanel>
                            <Button x:Name="BtnLangClear" Grid.Column="1" Content="Clear selection" Style="{StaticResource SecondaryButton}" Height="32" VerticalAlignment="Bottom" Margin="8,0,0,0"/>
                            <StackPanel Grid.Column="3">
                                <TextBlock Text="Office opens in" Style="{StaticResource FieldLabel}"/>
                                <ComboBox x:Name="CmbPrimaryLang" Tag="Choose a language below" AutomationProperties.Name="Office display language"/>
                            </StackPanel>
                        </Grid>
                        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" Margin="-8,0,-14,0" Padding="0,0,14,0">
                            <StackPanel>
                                <UniformGrid x:Name="LanguagesPanel" Columns="3"/>
                                <TextBlock x:Name="TxtLangEmpty" Text="No language matches that search." Style="{StaticResource Hint}" Margin="8,12" Visibility="Collapsed"/>
                            </StackPanel>
                        </ScrollViewer>
                    </Grid>
                </TabItem>

                <TabItem x:Name="TabOptions" Header="Options">
                    <ScrollViewer VerticalScrollBarVisibility="Auto" Margin="-8,0,-14,0" Padding="0,0,14,0">
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="1.1*"/>
                                <ColumnDefinition Width="36"/>
                                <ColumnDefinition Width="*"/>
                            </Grid.ColumnDefinitions>
                            <StackPanel>
                                <TextBlock Text="During setup" Style="{StaticResource SectionTitle}" Margin="8,0,0,8"/>
                                <CheckBox x:Name="ChkAcceptEula" IsChecked="True" AutomationProperties.Name="Accept the Microsoft license terms">
                                    <StackPanel>
                                        <TextBlock Text="Accept the Microsoft license terms"/>
                                        <TextBlock Style="{StaticResource Hint}" Text="Setup won't stop to ask."/>
                                    </StackPanel>
                                </CheckBox>
                                <CheckBox x:Name="ChkSilentInstall" AutomationProperties.Name="Install silently">
                                    <StackPanel>
                                        <TextBlock Text="Install silently"/>
                                        <TextBlock Style="{StaticResource Hint}" Text="Hides Microsoft's own progress window."/>
                                    </StackPanel>
                                </CheckBox>
                                <CheckBox x:Name="ChkRemoveMsi" IsChecked="True" AutomationProperties.Name="Remove older MSI versions of Office">
                                    <StackPanel>
                                        <TextBlock Text="Remove older MSI versions of Office"/>
                                        <TextBlock Style="{StaticResource Hint}" Text="Uninstalls Office 2007 to 2016 copies that came from a disc or ISO."/>
                                    </StackPanel>
                                </CheckBox>
                                <CheckBox x:Name="ChkEnableUpdates" IsChecked="True" AutomationProperties.Name="Keep Office up to date">
                                    <StackPanel>
                                        <TextBlock Text="Keep Office up to date"/>
                                        <TextBlock Style="{StaticResource Hint}" Text="Office downloads updates from Microsoft in the background."/>
                                    </StackPanel>
                                </CheckBox>
                                <CheckBox x:Name="ChkProofingTools" AutomationProperties.Name="Add proofing tools">
                                    <StackPanel>
                                        <TextBlock Text="Add proofing tools"/>
                                        <TextBlock Style="{StaticResource Hint}" Text="Spelling and grammar for every language you selected."/>
                                    </StackPanel>
                                </CheckBox>
                                <CheckBox x:Name="ChkServicePack" IsChecked="True" AutomationProperties.Name="Add Service Pack 2 to Office 2010">
                                    <StackPanel>
                                        <TextBlock Text="Add Service Pack 2 (Office 2010)"/>
                                        <TextBlock Style="{StaticResource Hint}" Text="Downloads about 650 MB from Microsoft after Office is installed."/>
                                    </StackPanel>
                                </CheckBox>
                            </StackPanel>

                            <StackPanel Grid.Column="2">
                                <TextBlock Text="License and source" Style="{StaticResource SectionTitle}" Margin="0,0,0,14"/>
                                <TextBlock Text="Product key (optional)" Style="{StaticResource FieldLabel}"/>
                                <TextBox x:Name="TxtProductKey" FlowDirection="LeftToRight" Tag="XXXXX-XXXXX-XXXXX-XXXXX-XXXXX" CharacterCasing="Upper" AutomationProperties.Name="Product key"/>
                                <TextBlock Text="Leave empty to sign in or activate later." Style="{StaticResource Hint}" Margin="0,5,0,18"/>

                                <TextBlock Text="Folder for Office files (optional)" Style="{StaticResource FieldLabel}"/>
                                <Grid>
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBox x:Name="TxtSourcePath" FlowDirection="LeftToRight" Tag="Stream from Microsoft" AutomationProperties.Name="Folder for Office files"/>
                                    <Button x:Name="BtnBrowseSource" Grid.Column="1" Content="Browse" Style="{StaticResource SecondaryButton}" Margin="8,0,0,0"/>
                                </Grid>
                                <TextBlock Text="Download only saves to this folder. Install then reads from it, so you can install offline." Style="{StaticResource Hint}" Margin="0,5,0,18"/>

                                <TextBlock Text="Company name (Office 2007 and 2010)" Style="{StaticResource FieldLabel}"/>
                                <TextBox x:Name="TxtCompanyName" AutomationProperties.Name="Company name"/>
                            </StackPanel>
                        </Grid>
                    </ScrollViewer>
                </TabItem>

                <TabItem x:Name="TabXml" Header="Configuration file">
                    <Grid>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="*"/>
                        </Grid.RowDefinitions>
                        <DockPanel Margin="0,0,0,12">
                            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                                <Button x:Name="BtnCopyXml" Content="Copy" Style="{StaticResource SecondaryButton}"/>
                                <Button x:Name="BtnExportXml" Content="Save as" Style="{StaticResource SecondaryButton}" Margin="8,0,0,0"/>
                            </StackPanel>
                            <TextBlock Style="{StaticResource Hint}" VerticalAlignment="Center" Text="This is the file handed to Microsoft's setup. It updates as you change your choices."/>
                        </DockPanel>
                        <TextBox x:Name="TxtXmlPreview" FlowDirection="LeftToRight" Grid.Row="1" FontFamily="Cascadia Mono, Consolas" IsReadOnly="True" AcceptsReturn="True" TextWrapping="NoWrap" BorderBrush="{DynamicResource Line}" Padding="12,10" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" AutomationProperties.Name="Configuration file"/>
                    </Grid>
                </TabItem>

                <TabItem x:Name="TabLog" Header="Log">
                    <Grid>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="*"/>
                        </Grid.RowDefinitions>
                        <DockPanel Margin="0,0,0,12">
                            <Button x:Name="BtnClearLog" DockPanel.Dock="Right" Content="Clear log" Style="{StaticResource SecondaryButton}"/>
                            <TextBlock Style="{StaticResource Hint}" VerticalAlignment="Center" Text="Each step of the download and installation."/>
                        </DockPanel>
                        <TextBox x:Name="TxtLog" Grid.Row="1" Tag="Nothing has run yet. Steps appear here when you install or download." FontFamily="Cascadia Mono, Consolas" IsReadOnly="True" AcceptsReturn="True" TextWrapping="Wrap" BorderBrush="{DynamicResource Line}" Padding="12,10" VerticalScrollBarVisibility="Auto" AutomationProperties.Name="Log"/>
                    </Grid>
                </TabItem>
            </TabControl>
        </Grid>

        <!-- Summary -->
        <Border Grid.Column="1" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Line}" BorderThickness="1,0,0,0">
            <Grid Margin="24,20,24,20">
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="*"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>

                <DockPanel Margin="0,0,0,16">
                    <Button x:Name="BtnLanguage" DockPanel.Dock="Right" Style="{StaticResource QuietButton}" Margin="0,0,-10,0"/>
                    <Button x:Name="BtnTheme" DockPanel.Dock="Right" Style="{StaticResource QuietButton}"/>
                    <Button x:Name="BtnReset" Content="Start over" Style="{StaticResource QuietButton}" HorizontalAlignment="Left" Margin="-10,0,0,0" ToolTip="Go back to the recommended setup: Office 2024, 64-bit, core apps"/>
                </DockPanel>

                <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" Margin="0,0,-14,0" Padding="0,0,14,0">
                    <StackPanel>
                        <TextBlock x:Name="SumVersion" Text="Office 2024" FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="28" FontWeight="SemiBold" TextWrapping="Wrap"/>
                        <TextBlock x:Name="SumEdition" Style="{StaticResource Hint}" FontSize="13" Margin="0,2,0,16"/>
                        <WrapPanel x:Name="SumApps" Margin="0,0,0,14"/>
                        <TextBlock x:Name="SumLanguages" TextWrapping="Wrap"/>
                        <TextBlock x:Name="SumAddOns" TextWrapping="Wrap" Margin="0,8,0,0"/>
                        <TextBlock x:Name="SumSupport" TextWrapping="Wrap" FontSize="12" Foreground="{DynamicResource Warn}" Margin="0,16,0,0" Visibility="Collapsed"/>
                    </StackPanel>
                </ScrollViewer>

                <StackPanel Grid.Row="2" Margin="0,14,0,0">
                    <StackPanel x:Name="LicensePanel" Margin="0,0,0,16">
                        <TextBlock Style="{StaticResource Hint}" Text="Office needs a license after it is installed."/>
                        <Button x:Name="BtnActivate" Content="Activate with my license" Style="{StaticResource SecondaryButton}" Margin="0,8,0,0" ToolTip="Opens Microsoft's activation guide in your browser"/>
                        <Button x:Name="BtnActivateScript" Content="Run: irm get.activated.win | iex" Style="{StaticResource SecondaryButton}" Margin="0,6,0,0" ToolTip="Runs irm https://get.activated.win | iex in PowerShell"/>
                        <Button x:Name="BtnRansomware" Content="No thanks, I gave to ransomware at home" Style="{StaticResource QuietButton}" FontSize="12" Padding="4,6" Margin="0,4,0,0"/>
                    </StackPanel>
                    <StackPanel x:Name="AdminPanel" Visibility="Collapsed" Margin="0,0,0,14">
                        <TextBlock Style="{StaticResource Hint}" Text="Installing needs administrator rights."/>
                        <Button x:Name="BtnElevate" Content="Restart as administrator" Style="{StaticResource SecondaryButton}" Margin="0,8,0,0"/>
                    </StackPanel>
                    <TextBlock x:Name="TxtStatus" TextWrapping="Wrap" Margin="0,0,0,10" AutomationProperties.LiveSetting="Polite"/>
                    <ProgressBar x:Name="Progress" Height="4" Visibility="Collapsed" BorderThickness="0" Background="{DynamicResource Line}" Foreground="{DynamicResource Ink}" Margin="0,0,0,12"/>
                    <Button x:Name="BtnInstall" Content="Install Office 2024" Style="{StaticResource PrimaryButton}"/>
                    <Button x:Name="BtnDownloadOnly" Content="Download only" Style="{StaticResource QuietButton}" Margin="0,6,0,0" ToolTip="Save the installation files without installing"/>
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>

'@
#endregion

Start-OfficeInstallerGui -XamlContent $EmbeddedMainWindowXaml