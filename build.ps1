param(
    [string[]]$Klc = @(),
    [string]$Msklc = '',
    [string]$Sfx = '',
    [string]$SevenZip = '',
    [string]$OutDir = "$PSScriptRoot\build",
    # Internal mode: this same script creates MSI packages in 32-bit PowerShell.
    [switch]$PackageOnly,
    [string]$WorkDir
)

$ErrorActionPreference = 'Stop'

# Download and unpack build tools locally. No downloaded installer is executed.
function Get-BuildTools {
    param([string]$Cache, [string]$Msklc, [string]$Sfx, [string]$SevenZip)
    New-Item -ItemType Directory -Force $Cache | Out-Null
    $Cache = (Resolve-Path -LiteralPath $Cache).Path
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    function Download($name, $url, $sha256) {
        $path = Join-Path $Cache $name
        if (!(Test-Path -LiteralPath $path)) {
            Write-Host "Downloading $name"
            # Only a complete, verified download becomes part of the cache.
            Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile "$path.part"
            if ((Get-FileHash -LiteralPath "$path.part" -Algorithm SHA256).Hash -ne $sha256) { throw "SHA256 mismatch for $name" }
            Move-Item -LiteralPath "$path.part" -Destination $path -Force
        }
        if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $sha256) { throw "Cached download is damaged: $path" }
        return $path
    }
    function Extract($tool, $archive, $destination, $format = '') {
        $arguments = @('x', $archive, "-o$destination", '-y')
        if ($format) { $arguments += $format }
        & $tool @arguments | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Cannot extract $archive" }
    }
    # Standalone 7zr unpacks full 7-Zip, which can read MSI/CAB containers.
    $release = 'https://github.com/ip7z/7zip/releases/download/26.06'
    if (!$SevenZip) {
        $SevenZip = Join-Path $Cache '7zip\7z.exe'
        if (!(Test-Path -LiteralPath $SevenZip) -or !(Test-Path -LiteralPath "$Cache\7zip\7z.dll")) {
            $bootstrap = Download '7zr.exe' "$release/7zr.exe" 'E80DB2DAD715A6C5ADABE292D31ED54E11F4E9B99CA349827B50573B175891BC'
            $distribution = Download '7z2606.exe' "$release/7z2606.exe" '5E38F80C3752DE43887E7A99AD10668C14BF64DCC929A636510B54616EA7DEC7'
            Extract $bootstrap $distribution (Join-Path $Cache '7zip')
        }
    }
    if (!(Test-Path -LiteralPath $SevenZip)) { throw "7-Zip not found: $SevenZip" }
    $SevenZip = (Resolve-Path -LiteralPath $SevenZip).Path
    # 7zSD.sfx is the executable header that extracts and launches the installer.
    if (!$Sfx) {
        $Sfx = Join-Path $Cache 'lzma\bin\7zSD.sfx'
        if (!(Test-Path -LiteralPath $Sfx)) {
            $sdk = Download 'lzma2606.7z' "$release/lzma2606.7z" '1D9DA340870B12712E9068BE178A4436FBAD785486B62AED6E2AA88EA1E3BB65'
            Extract $SevenZip $sdk (Join-Path $Cache 'lzma')
        }
    }
    if (!$Msklc) {
        $Msklc = Join-Path $Cache 'msklc'
        if (!(Test-Path -LiteralPath "$Msklc\.extracted") -or !(Test-Path -LiteralPath "$Msklc\MSKLC.exe")) {
            $download = Download 'MSKLC-download.exe' 'https://download.microsoft.com/download/6/f/5/6f5ce43a-e892-4fd1-b9a6-1a0cbb64e6e2/MSKLC.exe' 'CD12A6B08066133DC4AD71BDCACCF1492E3D9A1DE93CF84B7B2824309F0D7255'
            $unpack = Join-Path $Cache 'msklc-unpack'
            Extract $SevenZip $download $unpack
            $msi = Join-Path $unpack 'MSKLC\MSKLC.msi'
            $streams = Join-Path $unpack 'streams'
            Extract $SevenZip $msi $streams '-tCompound'
            # Read MSI tables as data, without running msiexec. CAB files have
            # opaque IDs; these tables restore their original names and folders.
            $installer = New-Object -ComObject WindowsInstaller.Installer
            $database = $installer.OpenDatabase($msi, 0)
            $view = $database.OpenView('SELECT Cabinet FROM Media'); $view.Execute()
            $cabFiles = Join-Path $unpack 'cab'
            while ($record = $view.Fetch()) {
                $cabinet = $record.StringData(1)
                if ($cabinet.StartsWith('#')) { Extract $SevenZip (Join-Path $streams $cabinet.Substring(1)) $cabFiles }
            }
            $view.Close()
            $directories = @{}
            $view = $database.OpenView('SELECT Directory, Directory_Parent, DefaultDir FROM Directory'); $view.Execute()
            while ($record = $view.Fetch()) { $directories[$record.StringData(1)] = @($record.StringData(2), $record.StringData(3)) }
            $view.Close()
            $components = @{}
            $view = $database.OpenView('SELECT Component, Directory_ FROM Component'); $view.Execute()
            while ($record = $view.Fetch()) { $components[$record.StringData(1)] = $record.StringData(2) }
            $view.Close()
            function TargetDirectory($id) {
                if (!$id -or $id -eq 'TARGETDIR') { return $Msklc }
                $entry = $directories[$id]
                $leaf = (($entry[1] -split ':')[0] -split '\|')[-1]
                $parent = TargetDirectory $entry[0]
                if ($leaf -eq '.') { return $parent }
                return Join-Path $parent $leaf
            }
            $view = $database.OpenView('SELECT File, FileName, Component_ FROM File'); $view.Execute()
            while ($record = $view.Fetch()) {
                $directory = TargetDirectory $components[$record.StringData(3)]
                New-Item -ItemType Directory -Force $directory | Out-Null
                $filename = ($record.StringData(2) -split '\|')[-1]
                Copy-Item -LiteralPath (Join-Path $cabFiles $record.StringData(1)) -Destination (Join-Path $directory $filename) -Force
            }
            $view.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($installer) | Out-Null
            Set-Content -LiteralPath "$Msklc\.extracted" -Value 'MSKLC 1.4' -Encoding ASCII
        }
    }
    return @{ Msklc = $Msklc; Sfx = $Sfx; SevenZip = $SevenZip }
}

function Get-KlcVersion([string]$text) {
    if ($text -match '(?m)^VERSION[ \t]+(\d+\.\d+)[ \t]*(?://[^\r\n]*)?\r?$') { return $Matches[1] }
}

# Use MSKLC's own MSI and setup.exe generator under .NET Framework.
# This function packages files only; it never installs a keyboard layout.
function New-LayoutPackage {
    param([string]$Source, [string]$Msklc, [string]$WorkDir)
    Add-Type -AssemblyName System.Windows.Forms
    $text = [IO.File]::ReadAllText($Source)
    function Header($key) {
        if ($text -match ('(?m)^' + $key + '\s+"([^"]*)"')) { return $Matches[1] }
        throw "Missing KLC header: $key"
    }
    if ($text -notmatch '(?m)^KBD\s+(\w{1,8})\s+"([^"]+)"') { throw 'Invalid KBD header' }
    $name = $Matches[1]; $description = $Matches[2]
    $layoutVersion = Get-KlcVersion $text
    $assembly = [Reflection.Assembly]::LoadFile("$Msklc\MSKLC.exe")
    $flags = [Reflection.BindingFlags]'Public,NonPublic,Static,Instance'
    $keyboardType = $assembly.GetType('Microsoft.Globalization.Tools.KeyboardLayoutCreator.Keyboard')
    $builderType = $assembly.GetType('Microsoft.Globalization.Tools.KeyboardLayoutCreator.DoIt')
    $keyboard = [Activator]::CreateInstance($keyboardType, $flags, $null, @([string[]]@(), $false), $null)
    try {
        foreach ($pair in @(@('m_stName', $name), @('m_stDescription', $description), @('m_stCompany', (Header 'COMPANY')))) {
            $keyboardType.GetField($pair[0], $flags).SetValue($keyboard, $pair[1])
        }
        $keyboardType.GetField('m_ci', $flags).SetValue($keyboard, [Globalization.CultureInfo]::GetCultureInfo((Header 'LOCALENAME')))
        $builder = [Activator]::CreateInstance($builderType, $flags, $null, @("$WorkDir\$name-package.log"), $null)
        $builderType.GetProperty('Name', $flags).SetValue($builder, $name, $null)
        $productCode = [Guid]::NewGuid()
        foreach ($arch in @(@('Intel;', '_i386'), @('x64;', '_amd64'))) {
            [IO.Directory]::SetCurrentDirectory($WorkDir)
            $ok = $keyboardType.GetMethod('CreateWindowsInstallerPackage', $flags).Invoke($keyboard, @($builder, $arch[0], $arch[1], $productCode, $false))
            if (!$ok) { throw "MSKLC failed to package $name $($arch[1])" }
            # MSKLC includes Itanium entries in every MSI. Remove their file,
            # component, feature, directory and registration action references.
            $installer = New-Object -ComObject WindowsInstaller.Installer
            $database = $installer.OpenDatabase("$WorkDir\$name\$name$($arch[1]).msi", 1)
            function Execute($sql) {
                $statement = $database.OpenView($sql)
                $statement.Execute()
                $statement.Close()
            }
            if ($layoutVersion) {
                Execute "UPDATE Property SET Value = '$layoutVersion.0' WHERE Property = 'ProductVersion'"
            }
            $view = $database.OpenView("SELECT Component FROM Component WHERE Directory_ = 'SYSTEMFOLDERIA64'")
            $view.Execute()
            $record = $view.Fetch()
            if (!$record) { throw 'MSKLC MSI has no expected IA64 component' }
            $component = $record.StringData(1)
            $view.Close()
            Execute "DELETE FROM File WHERE Component_ = '$component'"
            Execute "DELETE FROM FeatureComponents WHERE Component_ = '$component'"
            Execute "DELETE FROM Component WHERE Component = '$component'"
            Execute "DELETE FROM Condition WHERE Feature_ = 'DefaultFeatureIa64'"
            Execute "DELETE FROM Feature WHERE Feature = 'DefaultFeatureIa64'"
            Execute "DELETE FROM Directory WHERE Directory = 'SYSTEMFOLDERIA64'"
            $view = $database.OpenView('SELECT Action FROM CustomAction'); $view.Execute()
            $actions = @()
            while ($record = $view.Fetch()) {
                if ($record.StringData(1) -like 'SetFilePathIa64.*') { $actions += $record.StringData(1) }
            }
            $view.Close()
            foreach ($action in $actions) {
                Execute "DELETE FROM InstallExecuteSequence WHERE Action = '$action'"
                Execute "DELETE FROM CustomAction WHERE Action = '$action'"
            }
            $database.Commit()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($installer) | Out-Null
        }
        [IO.Directory]::SetCurrentDirectory($WorkDir)
        if (!$keyboardType.GetMethod('SetupBootstrapFile', $flags).Invoke($keyboard, @($builder))) { throw 'MSKLC bootstrap generation failed' }
        # Delete only this build's known temporary file and its empty folder.
        $ia64 = Join-Path $WorkDir "$name\ia64"
        Remove-Item -LiteralPath (Join-Path $ia64 "$name.dll")
        [IO.Directory]::Delete($ia64)
    } finally { $keyboard.Dispose() }
}

# The main process calls itself in this mode for the .NET Framework/MSI step.
if ($PackageOnly) {
    if ($Klc.Count -ne 1 -or !$Msklc -or !$WorkDir) { throw 'Invalid internal packaging arguments' }
    New-LayoutPackage -Source $Klc[0] -Msklc $Msklc -WorkDir $WorkDir
    return
}

# Download missing tools into build/tools; nothing is installed in Windows.
# Explicit tool paths override the locally downloaded copies.
$tools = Get-BuildTools -Cache "$PSScriptRoot\build\tools" -Msklc $Msklc -Sfx $Sfx -SevenZip $SevenZip
$Msklc = $tools.Msklc
$Sfx = $tools.Sfx
$SevenZip = $tools.SevenZip
foreach ($file in @("$Msklc\MSKLC.exe", "$Msklc\bin\i386\kbdutool.exe", $Sfx, $SevenZip)) {
    if (!(Test-Path -LiteralPath $file -PathType Leaf)) { throw "Required file missing: $file. See BUILD.md." }
}
$Msklc = (Resolve-Path -LiteralPath $Msklc).Path
$Sfx = (Resolve-Path -LiteralPath $Sfx).Path
$SevenZip = (Resolve-Path -LiteralPath $SevenZip).Path
if (!$Klc.Count) { $Klc = @(Get-ChildItem -LiteralPath "$PSScriptRoot\layouts" -Filter *.klc | Select-Object -ExpandProperty FullName) }
if (!$Klc.Count) { throw 'No .klc files found.' }
$Klc = @($Klc | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })
New-Item -ItemType Directory -Force $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
# Keep intermediate files and logs in a unique directory; never reuse stale DLLs.
$work = Join-Path $OutDir ('work-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $work | Out-Null
$host32 = "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
if (!(Test-Path -LiteralPath $host32)) { $host32 = "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" }
$bundleNames = 'Install-Yarbur-En.exe', 'Install-Yarbur-Ru.exe'
$bundleVersions = @{}

foreach ($source in $Klc) {
    # The KBD header supplies the DLL name; the original KLC stays unchanged.
    $content = [IO.File]::ReadAllText($source)
    if ($content -notmatch '(?m)^KBD\s+(\w{1,8})\s+"([^"]+)"') { throw "Invalid KBD header: $source" }
    $name = $Matches[1]
    $package = Join-Path $work $name
    # MSKLC's MSI generator requires all four DLLs. Its IA64 entries and DLL
    # are removed by New-LayoutPackage before the final EXE is compressed.
    foreach ($arch in @(@('i386', '-x'), @('amd64', '-m'), @('wow64', '-o'), @('ia64', '-i'))) {
        $dir = Join-Path $package $arch[0]
        New-Item -ItemType Directory -Force $dir | Out-Null
        Push-Location $dir
        try {
            $log = & "$Msklc\bin\i386\kbdutool.exe" -u $arch[1] $source 2>&1
            $code = $LASTEXITCODE
            $log | Set-Content -Encoding UTF8 (Join-Path $work "$name-$($arch[0]).log")
            # KbdUTool can report success even when its compiler failed.
            if ($code -ne 0 -or !(Test-Path -LiteralPath "$name.dll")) { throw "Compilation failed: $name / $($arch[0]). Logs: $work" }
        } finally { Pop-Location }
    }
    & $host32 -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -PackageOnly -Klc $source -Msklc $Msklc -WorkDir $work
    if ($LASTEXITCODE -ne 0) { throw "MSI packaging failed: $name" }

    $archive = Join-Path $work "$name.7z"
    # Compress MSI, DLLs and MSKLC's architecture-selecting setup.exe together.
    Push-Location $package
    try {
        & $SevenZip a -t7z -mx=9 $archive '.\*' | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Compression failed: $name" }
    } finally { Pop-Location }
    $outputName = switch -Regex ($name) {
        '^YarEn\d+$' { 'Install-Yarbur-En.exe'; break }
        '^YarRu\d+$' { 'Install-Yarbur-Ru.exe'; break }
        default { "Install-$name.exe" }
    }
    $output = Join-Path $work $outputName
    # SFX header + UTF-8 launch configuration + archive = standalone installer.
    # At launch, 7-Zip extracts to a temporary directory and runs setup.exe.
    $config = ";!@Install@!UTF-8!`nTitle=`"$name`"`nRunProgram=`"setup.exe`"`n;!@InstallEnd@!`n"
    $stream = [IO.File]::Create($output)
    try {
        foreach ($bytes in @([IO.File]::ReadAllBytes($Sfx), [Text.Encoding]::UTF8.GetBytes($config), [IO.File]::ReadAllBytes($archive))) {
            $stream.Write($bytes, 0, $bytes.Length)
        }
    } finally { $stream.Dispose() }
    & $SevenZip t $output | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Archive verification failed: $output" }
    Copy-Item -LiteralPath $output -Destination $OutDir -Force
    Write-Host "Created $(Join-Path $OutDir $outputName)"
    if ($outputName -in $bundleNames) { $bundleVersions[$outputName] = Get-KlcVersion $content }
}

if ($bundleVersions.Count -eq $bundleNames.Count) {
    $version = $bundleVersions[$bundleNames[0]]
    if (!$version -or $version -ne $bundleVersions[$bundleNames[1]]) {
        throw 'The two Yarbur layouts must have the same KLC VERSION to create the release ZIP.'
    }
    $zipName = "Yarbur_v$version.zip"
    $zip = Join-Path $work $zipName
    $installers = foreach ($fileName in $bundleNames) { Join-Path $work $fileName }
    & $SevenZip a -tzip $zip @installers | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Could not create release ZIP: $zip" }
    & $SevenZip t $zip | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Release ZIP verification failed: $zip" }
    $destination = Join-Path $OutDir $zipName
    Move-Item -LiteralPath $zip -Destination $destination -Force
    Write-Host "Created $destination"
}
