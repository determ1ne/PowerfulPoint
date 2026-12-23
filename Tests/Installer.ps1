param([Parameter(Mandatory)][string]$Msi)
$ErrorActionPreference='Stop'
$package=(Resolve-Path -LiteralPath $Msi).Path
$engine=New-Object -ComObject WindowsInstaller.Installer
$db=$engine.OpenDatabase($package,0)
function Read-MsiRows([string]$Query) {
    $view=$db.OpenView($Query)
    [void]$view.Execute()
    try {
        while ($null -ne ($record=$view.Fetch())) {
            $count=$record.GetType().InvokeMember("FieldCount","GetProperty",$null,$record,$null)
            $values=for($i=1;$i -le $count;$i++){$record.StringData($i)}
            ,$values
        }
    } finally {[void]$view.Close()}
}
function Assert-Installer([bool]$Condition,[string]$Label) {
    if (!$Condition) {throw "Failed MSI check: $Label"}
    Write-Host "PASS $Label"
}
$properties=@{}
foreach($row in (Read-MsiRows 'SELECT `Property`,`Value` FROM `Property`')){$properties[$row[0]]=$row[1]}
$version=$properties.ProductVersion
Assert-Installer ($properties.MSIFASTINSTALL -eq '1') 'skip only system restore point creation'
Assert-Installer ($properties.UpgradeCode -eq '{C94F1154-6049-48BD-8ABD-8932DE5EF5B5}' -and $properties.ALLUSERS -eq '1') 'machine install, stable UpgradeCode'
$upgrade=@(Read-MsiRows 'SELECT `VersionMin`,`VersionMax`,`Attributes`,`ActionProperty` FROM `Upgrade`')
$remove=@($upgrade|Where-Object {$_[1] -eq $version -and !([int]$_[2] -band 512) -and !([int]$_[2] -band 2)})
$block=@($upgrade|Where-Object {$_[0] -eq $version -and $_[3] -eq "WIX_DOWNGRADE_DETECTED" -and ([int]$_[2] -band 2)})
$same=@($upgrade|Where-Object {$_[0] -eq $version -and $_[1] -eq $version -and $_[3] -eq 'SAMEVERSION' -and ([int]$_[2] -band 2)})
Assert-Installer ($remove.Count -eq 1 -and $block.Count -eq 1 -and $same.Count -eq 1) "upgrade, duplicate and downgrade detection ($version)"
$sequence=@{}
foreach($row in (Read-MsiRows 'SELECT `Action`,`Sequence` FROM `InstallExecuteSequence`')){$sequence[$row[0]]=[int]$row[1]}
Assert-Installer ($sequence.InstallInitialize -lt $sequence.RemoveExistingProducts -and $sequence.RemoveExistingProducts -lt $sequence.InstallFiles) 'transactional replacement order'
Assert-Installer ($sequence.Wix4CloseApplications_X64 -gt 0 -and
    $sequence.Wix4CloseApplications_X64 -lt $sequence.StopForRunningHost -and
    $sequence.StopForRunningHost -lt $sequence.InstallValidate) 'detect running PowerPoint before validating installation'
$reg=@(Read-MsiRows 'SELECT `Root`,`Key`,`Name`,`Value`,`Component_` FROM `Registry`')
$components=@{}
foreach($row in (Read-MsiRows 'SELECT `Component`,`Attributes` FROM `Component`')){$components[$row[0]]=[int]$row[1]}
foreach($bits in 32,64){
    $c="Office$bits"
    $writes=@{}
    foreach($row in $reg){
        if($row[4] -eq $c -and $row[0] -eq '2' -and $row[1] -eq 'Software\Microsoft\Office\PowerPoint\Addins\PowerfulPoint'){$writes[$row[2]]=$row[3]}
    }
    Assert-Installer (($writes.Count -eq 4) -and ($writes.Manifest -eq 'file:///[INSTALLFOLDER]PowerfulPoint.vsto|vstolocal') -and
        $writes.LoadBehavior -eq '#3' -and ([bool]($components[$c] -band 256) -eq ($bits -eq 64))) "$bits-bit Office registration"
}
$dir=Join-Path $PSScriptRoot "bin\msi-$([guid]::NewGuid().ToString('N'))"
[void](New-Item -ItemType Directory -Path $dir)
$process=Start-Process -FilePath msiexec.exe -ArgumentList "/a `"$package`" /qn TARGETDIR=`"$dir`" /L*v `"$dir\admin.log`"" -Wait -PassThru -WindowStyle Hidden
Assert-Installer ($process.ExitCode -eq 0) "administrative extraction (log in $dir)"
$file=@(Get-ChildItem $dir -Recurse -Filter PowerfulPoint.vsto)
Assert-Installer ($file.Count -eq 1) 'one deployment manifest'
$folder=$file[0].DirectoryName
$manifest=[xml](Get-Content $file[0].FullName -Raw -Encoding UTF8)
Assert-Installer ($manifest.assembly.assemblyIdentity.version -eq "$version.0") 'VSTO version matches MSI'
$fileVersion=(Get-Item "$folder\PowerfulPoint.dll").VersionInfo.FileVersion
Assert-Installer ($fileVersion -eq "$version.0") 'DLL version matches MSI'
Assert-Installer ((Get-FileHash "$folder\LICENSE.txt").Hash -eq (Get-FileHash "$PSScriptRoot\..\LICENSE").Hash) 'project license matches repository'
foreach($name in 'PowerfulPoint.vsto','PowerfulPoint.dll.manifest','PowerfulPoint.dll','Microsoft.Office.Tools.Common.v4.0.Utilities.dll','ThirdPartyNotices.txt'){
    $path=Join-Path $folder $name
    Assert-Installer ((Get-FileHash $path).Hash -eq (Get-FileHash "$PSScriptRoot\..\PowerfulPoint\bin\Release\$name").Hash) "payload $name"
}
