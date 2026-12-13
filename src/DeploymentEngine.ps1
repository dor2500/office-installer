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
