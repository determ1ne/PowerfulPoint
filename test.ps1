param([switch]$Office,[switch]$Clipboard)
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$compiler=& "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe" -latest -products * -find MSBuild\Current\Bin\Roslyn\csc.exe | Select-Object -First 1
$out='Tests\bin'
[void](New-Item $out -ItemType Directory -Force)
$files=@('PowerfulPoint\Core\*.cs','PowerfulPoint\Commands\*.cs','Tests\CoreTests.cs')
if ($Office) {
    $files+=@('PowerfulPoint\PowerPoint\*.cs','Tests\OfficeTests.cs','/define:OFFICE')
    foreach ($dll in Get-ChildItem PowerfulPoint\obj\Debug\Interop*.dll) { $files+="/link:$($dll.FullName)" }
}
# The isolated test build deliberately omits the COM snapshot writer.
if (!$Office) { $files+='/nowarn:0649' }
& $compiler /nologo /langversion:latest /out:$out\Tests.exe @files
if($LASTEXITCODE){exit $LASTEXITCODE}
& "$out\Tests.exe" "$Clipboard"
exit $LASTEXITCODE
