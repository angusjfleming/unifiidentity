
$ErrorActionPreference = 'Stop'
$toolsDir   = "$(Split-Path -parent $MyInvocation.MyCommand.Definition)"
$url        = 'https://fw-update.ui.com/api/v2/firmware-latest/data?filter=eq~~product~~uid-identity-standard-desktop-app-msi&filter=eq~~platform~~windows&filter=eq~~channel~~release'

$packageArgs = @{
  packageName   = $env:ChocolateyPackageName
  unzipLocation = $toolsDir
  fileType      = 'MSI'
  url           = $url

  softwareName  = 'unifiidentity*'

  checksum      = '7BE8DCF6604D67318308E317728900A7E9C6DDA7DCF136C7398ABEE34F1B6FF2'
  checksumType  = 'sha256'

  silentArgs    = "/qn /norestart /l*v `"$($env:TEMP)\$($packageName).$($env:chocolateyPackageVersion).MsiInstall.log`""
  validExitCodes= @(0, 3010, 1641)
}

Install-ChocolateyPackage @packageArgs


