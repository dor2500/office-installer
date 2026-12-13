# Legacy.Tests.ps1
# Runs the real Office 2007/2010 path end to end against a harmless stand-in for setup.exe, packed in a real ISO.

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'src\DeploymentEngine.ps1')
$script:Passed = 0
$script:Failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) { $script:Passed++; Write-Host "  [PASS] $Message" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  [FAIL] $Message" -ForegroundColor Red }
}

Write-Host 'Running Office 2007/2010 tests...' -ForegroundColor Cyan
$temp = Join-Path ([System.IO.Path]::GetTempPath()) "office-installer-tests-$PID"
$disc = New-Item -ItemType Directory -Path (Join-Path $temp 'disc\x64') -Force | Split-Path -Parent
$library = (New-Item -ItemType Directory -Path (Join-Path $temp 'library') -Force).FullName
$work = (New-Item -ItemType Directory -Path (Join-Path $temp 'work') -Force).FullName

try {
    # A stand-in setup.exe that carries Office 2010 version data and only writes down how it was called
    $source = Join-Path $temp 'setup.cs'
    Set-Content -Path $source -Value @'
using System.IO; using System.Reflection;
[assembly: AssemblyFileVersion("14.0.4755.1000")] [assembly: AssemblyProduct("Microsoft Office 2010")] [assembly: AssemblyTitle("Stand-in")]
class P { static int Main(string[] a) {
  File.WriteAllText(Path.Combine(Path.GetDirectoryName(a[1]), "called.txt"), Assembly.GetExecutingAssembly().Location + "|" + string.Join(" ", a)); return 0; } }
'@
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    & $csc /nologo /platform:x86 "/out:$disc\setup.exe" $source
    & $csc /nologo /platform:x64 "/out:$disc\x64\setup.exe" $source

    Assert-True ((Get-ExeArchitecture "$disc\setup.exe") -eq 'x86' -and (Get-ExeArchitecture "$disc\x64\setup.exe") -eq 'x64') 'Architecture is read from setup.exe'
    Assert-True ((Test-LegacyOfficeSetup "$disc\setup.exe" '2010') -and -not (Test-LegacyOfficeSetup "$disc\setup.exe" '2007')) 'Office 2010 setup is not taken for 2007'
    Assert-True ((Find-LegacyOfficeSource -VersionId '2010' -Folders $temp) -eq "$disc\setup.exe") 'Unpacked folder is found'

    # Build an ISO with the image writer that ships with Windows
    Add-Type -TypeDefinition @'
using System; using System.IO; using System.Runtime.InteropServices; using System.Runtime.InteropServices.ComTypes;
public static class IsoFile { public static void Save(object image, string path, int blockSize, int blocks) {
  var input = (IStream)image; var buffer = new byte[blockSize];
  using (var output = File.Create(path)) while (blocks-- > 0) { input.Read(buffer, blockSize, IntPtr.Zero); output.Write(buffer, 0, blockSize); } } }
'@
    $fs = New-Object -ComObject IMAPI2FS.MsftFileSystemImage
    $fs.FileSystemsToCreate = 3
    $fs.VolumeName = 'OFFICE14'
    $fs.Root.AddTree($disc, $false)
    $result = $fs.CreateResultImage()
    $iso = Join-Path $library 'en_office_professional_plus_2010.iso'
    [IsoFile]::Save($result.ImageStream, $iso, $result.BlockSize, $result.TotalBlocks)

    Assert-True ((Find-LegacyOfficeSource -VersionId '2010' -Folders $library) -eq $iso) 'ISO is found'
    Assert-True (-not (Find-LegacyOfficeSource -VersionId '2007' -Folders $library)) 'A 2010 ISO is not offered for 2007'

    foreach ($case in @(@{ Arch = '64'; Expect = ':\\x64\\setup\.exe' }, @{ Arch = '32'; Expect = ':\\setup\.exe' })) {
        $code = Invoke-OfficeDeployment -Engine MSI -XmlContent '<Configuration Product="ProPlus" />' -MsiSetupPath $iso -WorkDir $work -Architecture $case.Arch
        $called = Get-Content (Join-Path $work 'called.txt') -Raw
        Assert-True ($code -eq 0 -and $called -match $case.Expect -and $called -match '/config .*config\.xml') "ISO is opened and the $($case.Arch)-bit setup runs"
    }
    Assert-True (-not (Get-DiskImage -ImagePath $iso).Attached) 'ISO is closed afterwards'

    # Service Pack 2 is requested with the architecture of the setup that ran
    function Install-Office2010ServicePack { param($Architecture, $WorkDir, $LogCallback) $script:SpArch = $Architecture; return 3010 }
    $code = Invoke-OfficeDeployment -Engine MSI -XmlContent '<Configuration Product="ProPlus" />' -MsiSetupPath "$disc\setup.exe" -WorkDir $work -Architecture '64' -ServicePack $true
    Assert-True ($script:SpArch -eq 'x64' -and $code -eq 3010) 'Service Pack 2 follows, and its restart request is kept'
}
catch { Assert-True $false "Unexpected error: $_ $($_.ScriptStackTrace)" }
finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host "`nSummary: $script:Passed passed, $script:Failed failed." -ForegroundColor Cyan
if ($script:Failed -gt 0) { exit 1 }
