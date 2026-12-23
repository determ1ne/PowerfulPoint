param([ValidateSet('Debug','Release')]$Configuration='Debug',[string]$Thumbprint,[switch]$Publish,[switch]$Register,[switch]$Unregister,[switch]$Msi,[string]$Version)
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$properties=@()
if ($Msi) {
    if ($Publish -or $Register -or $Unregister) {throw 'Run -Msi separately from -Publish, -Register and -Unregister.'}
    $Configuration='Release'
    if (!$Version) {
        $project=[xml](Get-Content -Raw 'PowerfulPoint\PowerfulPoint.csproj')
        $Version=([version]$project.SelectSingleNode("//*[local-name()='ApplicationVersion']").InnerText).ToString(3)
    }
    if ($Version -notmatch '^(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,4})$' -or
        ([version]$Version).Major -gt 255 -or ([version]$Version).Minor -gt 255 -or ([version]$Version).Build -gt 65535) {
        throw 'Specify an MSI version between 0.0.0 and 255.255.65535, for example -Version 1.1.0.'
    }
    $properties+="/p:ApplicationVersion=$Version.0"
} elseif ($Version) {throw '-Version requires -Msi.'}
$msbuild = & "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe" -latest -products * -find MSBuild\Current\Bin\MSBuild.exe | Select-Object -First 1
if (!$msbuild) { throw 'Install Visual Studio with Office developer tools.' }
if ($Unregister) {
    & $msbuild PowerfulPoint\PowerfulPoint.csproj /nologo /v:minimal /t:UnregisterOfficeAddin
    exit $LASTEXITCODE
}
if (!$Thumbprint) {
    $subject='CN=PowerfulPoint Local Development'
    $cert=Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq $subject -and $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date) } | Select-Object -First 1
    if (!$cert) {
        $cert=New-SelfSignedCertificate -Type CodeSigningCert -Subject $subject -CertStoreLocation Cert:\CurrentUser\My -KeyExportPolicy NonExportable -Provider 'Microsoft Enhanced RSA and AES Cryptographic Provider' -KeySpec Signature
    }
    $Thumbprint=$cert.Thumbprint
    "<Project><PropertyGroup><ManifestCertificateThumbprint>$Thumbprint</ManifestCertificateThumbprint></PropertyGroup></Project>" | Set-Content PowerfulPoint\Signing.local.props
}
$target=if ($Publish) {'Publish'} else {'Build'}
& $msbuild PowerfulPoint\PowerfulPoint.csproj /nologo /v:minimal /t:$target /p:Configuration=$Configuration /p:ManifestCertificateThumbprint=$Thumbprint /p:SkipOfficeRegistration=$(!$Register) @properties
if ($LASTEXITCODE) {exit $LASTEXITCODE}
if ($Msi) {
    # Run inside Installer so the SDK resolver uses the project-local NuGet.Config.
    Push-Location Installer
    try {
        $wixOptions=@()
        if (!$env:WixSdkRoot -and (Test-Path 'obj\sdk-local\Sdk\Sdk.targets')) {
            $wixOptions+="-p:WixSdkRoot=$((Resolve-Path 'obj\sdk-local').Path)"
        }
        & dotnet build PowerfulPoint.Installer.wixproj -c Release "-p:ProductVersion=$Version" --nologo @wixOptions
        if ($LASTEXITCODE) {exit $LASTEXITCODE}
        $name="PowerfulPoint-$Version-x64.msi"
        $built=@(Get-ChildItem -Path bin -Filter $name -File -Recurse)
        if ($built.Count -ne 1) {throw "Expected one Release build of $name"}
        [void](New-Item ..\artifacts -ItemType Directory -Force)
        $dllVersion=(Get-Item ..\PowerfulPoint\bin\Release\PowerfulPoint.dll).VersionInfo.FileVersion
        if ($dllVersion -ne "$Version.0") {throw "File version mismatch: $dllVersion"}
        Copy-Item -LiteralPath $built[0].FullName -Destination "..\artifacts\$name" -Force
        Write-Host "MSI: $PSScriptRoot\artifacts\$name"
    } finally {Pop-Location}
}
if ($Publish) {
    $folder="PowerfulPoint\bin\$Configuration\app.publish"
    if (!(Test-Path "$folder\setup.exe") -or !(Test-Path "$folder\PowerfulPoint.vsto")) {throw 'Missing installer'}
    [void](New-Item artifacts -ItemType Directory -Force)
    Compress-Archive -Path "$folder\*" -DestinationPath "artifacts\PowerfulPoint-$Configuration.zip" -Force
}
exit 0
