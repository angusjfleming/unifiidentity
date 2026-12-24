$ErrorActionPreference = 'Stop'

# The MSI UpgradeCode identifies the product across versions. The display name
# does not (it has already changed once) and the product code is different in
# every release, including ones the app installs when it updates itself.
$upgradeCode = '{824BAD86-C56C-4D5F-9697-95BA4A8BE9F4}'

$installer = New-Object -ComObject WindowsInstaller.Installer
[array]$productCodes = $installer.RelatedProducts($upgradeCode) | ForEach-Object { $_ }

if (-not $productCodes) {
  Write-Warning "$env:ChocolateyPackageName has already been uninstalled by other means."
  return
}

foreach ($productCode in $productCodes) {
  $packageArgs = @{
    packageName    = $env:ChocolateyPackageName
    fileType       = 'MSI'
    silentArgs     = "$productCode /qn /norestart"
    validExitCodes = @(0, 3010, 1605, 1614, 1641)
  }
  Uninstall-ChocolateyPackage @packageArgs
}
