# Use a private product family and current-user paths. Never register a test add-in in Office.
$ErrorActionPreference='Stop'
$repo=(Resolve-Path "$PSScriptRoot\..").Path
if (!$env:WixSdkRoot -and (Test-Path "$repo\Installer\obj\sdk-local\Sdk\Sdk.targets")) {
    $env:WixSdkRoot="$repo\Installer\obj\sdk-local"
}
$id=[guid]::NewGuid().ToString('N')
$family=[guid]::NewGuid().ToString().ToUpperInvariant()
$name="PowerfulPointProbe$id"
$work=Join-Path $PSScriptRoot "bin\$name"
$dest=Join-Path $env:LOCALAPPDATA $name
$key="HKCU:\Software\$name"
[void](New-Item -ItemType Directory -Path $work)
$src=Get-Content -Raw -Encoding UTF8 "$repo\Installer\Package.wxs"
$src=$src.Replace('C94F1154-6049-48BD-8ABD-8932DE5EF5B5',$family).
    Replace('Scope="perMachine"','Scope="perUser"').
    Replace('ProgramFiles64Folder','LocalAppDataFolder').
    Replace('Id="INSTALLFOLDER" Name="PowerfulPoint"',('Id="INSTALLFOLDER" Name="'+$name+'"')).
    Replace('Name="PowerfulPoint 设计工具"',('Name="'+$name+'"')).
    Replace('<RegistryKey Root="HKLM" Key="$(var.AddinKey)">',('<RegistryKey Root="HKCU" Key="Software\'+$name+'\View$(var.bits)">'))
if ($src.Contains('Scope="perMachine"') -or $src.Contains('<RegistryKey Root="HKLM"') -or !$src.Contains($family) -or
    !$src.Contains('LocalAppDataFolder') -or $src.Contains('C94F1154-6049-48BD-8ABD-8932DE5EF5B5')) {throw 'Unsafe test fixture'}
# Per-user MSI components use HKCU key paths instead of file key paths.
foreach($component in 'Addin','Vsto','Manifest','Utilities','License','Notices'){
    $tag='<Component Id="'+$component+'" Guid="*">'
    $marker='<RegistryValue Root="HKCU" Key="Software\'+$name+'" Name="'+$component+'" Type="string" Value="[ProductVersion]" KeyPath="yes" />'
    if ($component -eq 'Addin') {$marker+='<RemoveFolder Id="RemoveProbe" On="uninstall" />'}
    $src=$src.Replace($tag,$tag.Replace('*',[guid]::NewGuid().ToString())+$marker)
}
$src | Set-Content -Encoding UTF8 "$work\Probe.wxs"
Copy-Item "$repo\Installer\NuGet.Config" $work
$proj=Get-Content -Raw "$repo\Installer\PowerfulPoint.Installer.wixproj"
$proj.Replace('$(MSBuildThisFileDirectory)..\PowerfulPoint\bin\Release',"$repo\PowerfulPoint\bin\Release") |
    Set-Content -Encoding UTF8 "$work\Probe.wixproj"
function New-Probe([string]$Version,[string]$Label) {
    # ICE91 concerns per-machine installs only. This test uses a private profile folder.
    & dotnet build Probe.wixproj -p:SuppressIces=ICE91 --nologo -c Release "-p:ProductVersion=$Version" -t:Rebuild | Out-Host
    if ($LASTEXITCODE) {throw 'Fixture build failed'}
    Copy-Item "bin\Release\PowerfulPoint-$Version-x64.msi" "$work\$Label.msi"
}
function Invoke-Probe([string]$Label,[string]$Stage,[int]$Expected=0,[string]$Action='/i') {
    $argsLine="$Action `"$work\$Label.msi`" /qn /norestart /L*v `"$work\$Stage.log`""
    $process=Start-Process -FilePath msiexec.exe -ArgumentList $argsLine -WindowStyle Hidden -PassThru -Wait
    if ($process.ExitCode -ne $Expected){throw "$Stage returned $($process.ExitCode), see $work\$Stage.log"}
    Write-Host "PASS $Stage ($Expected)"
}
function Assert-ProbeVersion([string]$Version) {
    if((Get-ItemPropertyValue -LiteralPath $key -Name Addin) -ne $Version){throw 'Incorrect installed version'}
    foreach($bits in 32,64){
        $registration=Get-ItemProperty "$key\View$bits"
        if ($registration.Manifest -ne "file:///$dest\PowerfulPoint.vsto|vstolocal" -or $registration.LoadBehavior -ne 3){throw 'Bad registration'}
    }
    if (!(Test-Path "$dest\PowerfulPoint.dll")){throw 'Payload missing'}
}
Push-Location $work
try {
    if (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
        New-Probe 1.0.0 running
        Invoke-Probe running hostRunning 1603
        if (!(Select-String -Path "$work\hostRunning.log" -Pattern 'PP_HOST_RUNNING = 1|Adding PP_HOST_RUNNING' -Quiet) -or
            !(Select-String -Path "$work\hostRunning.log" -Pattern 'StopForRunningHost' -Quiet) -or (Test-Path $key)) {
            throw 'PowerPoint guard was not reached'
        }
        # Keep the real PowerPoint session untouched. Simulate an absent host for the upgrade cases.
        $src.Replace('Target="POWERPNT.EXE"','Target="MissingProbeHost.exe"') | Set-Content -Encoding UTF8 "$work\Probe.wxs"
    }
    New-Probe 1.0.0 first
    New-Probe 1.0.1 second
    New-Probe 1.0.1 duplicate
    Invoke-Probe first fresh
    Assert-ProbeVersion '1.0.0'
    Invoke-Probe second upgrade
    Assert-ProbeVersion '1.0.1'
    Invoke-Probe first downgrade 1603
    Invoke-Probe duplicate same 1603
    if (!(Select-String -Path "$work\downgrade.log" -Pattern 'Adding WIX_DOWNGRADE_DETECTED|WIX_DOWNGRADE_DETECTED = \{' -Quiet) -or
        !(Select-String -Path "$work\same.log" -Pattern 'Adding SAMEVERSION|SAMEVERSION = \{' -Quiet)) {throw 'Unexpected rejection cause'}
    Assert-ProbeVersion '1.0.1'
    Invoke-Probe second uninstall 0 '/x'
    if ((Test-Path $dest) -or (Test-Path $key)){throw 'Uninstall left test files or registration'}
} finally {
    if(Test-Path $key) {
        $version=Get-ItemPropertyValue -LiteralPath $key -Name Addin -ErrorAction SilentlyContinue
        if($version -eq '1.0.1'){Invoke-Probe second cleanup 0 '/x'}
        if($version -eq '1.0.0'){Invoke-Probe first cleanup 0 '/x'}
    }
    Pop-Location
}
