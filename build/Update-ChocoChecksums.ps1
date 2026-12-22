
<#
.SYNOPSIS
  Download MSI(s), compute checksum(s), update Chocolatey script checksums (replace-only),
  and update unifiidentity.nuspec version from MSI ProductVersion.

.DESCRIPTION
  - Updates ONLY `checksum` and `checksum64` in tools\chocolateyinstall.ps1.
  - Does NOT modify checksumType fields.
  - PRESERVES formatting (indent, spaces, original quotes, trailing comments).
  - DOES NOT append new lines if the keys are missing (replace-only).
  - Extracts MSI ProductVersion (prefers x64 MSI) and updates ..\unifiidentity.nuspec <version>
    using namespace-aware XPath, with regex fallback.

.PARAMETER ScriptPath
  Path to the Chocolatey install script (e.g., tools\chocolateyinstall.ps1).

.PARAMETER Url
  Download URL for x86 MSI (optional if Url64 is provided).

.PARAMETER Algorithm
  Hash algorithm for checksums: sha256 (default), sha1, sha384, sha512, md5.

.PARAMETER DownloadDir
  Optional directory for downloaded files; defaults to "<repo-root>\downloads".
#>

[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)]
  [string]$ScriptPath,

  [Parameter(Mandatory = $false)]
  [string]$Url,

  [Parameter(Mandatory = $false)]
  [string]$Url64,

  [Parameter(Mandatory = $false)]
  [ValidateSet('sha1','sha256','sha384','sha512','md5')]
  [string]$Algorithm = 'sha256',

  [Parameter(Mandatory = $false)]
  [string]$DownloadDir
)

$ErrorActionPreference = 'Stop'

# --- Resolve paths ---
$scriptFullPath = Resolve-Path -Path $ScriptPath

# If this script is .\build\Update-ChocoChecksums.ps1, repo root is the parent of $PSScriptRoot
$repoRoot   = Split-Path -Parent $PSScriptRoot
$NuspecPath = Join-Path $repoRoot 'unifiidentity.nuspec'

if ([string]::IsNullOrWhiteSpace($DownloadDir)) {
  $DownloadDir = Join-Path $repoRoot 'downloads'
}
if (-not (Test-Path -Path $DownloadDir)) {
  New-Item -ItemType Directory -Path $DownloadDir | Out-Null
}

# --- Algorithm for Get-FileHash ---
$algoUpper = switch ($Algorithm.ToLowerInvariant()) {
  'sha1'   { 'SHA1' }
  'sha256' { 'SHA256' }
  'sha384' { 'SHA384' }
  'sha512' { 'SHA512' }
  'md5'    { 'MD5' }
  default  { throw "Unsupported algorithm: $Algorithm" }
}

function New-DownloadFileName {
  param([Parameter(Mandatory = $true)][string]$Label)
  $ts = Get-Date -Format 'yyyyMMddHHmmssfff'
  Join-Path $DownloadDir ("$Label-$ts.msi")
}

function Invoke-DownloadWithRetry {
  param(
    [Parameter(Mandatory = $true)][string]$SourceUrl,
    [Parameter(Mandatory = $true)][string]$DestinationPath,
    [int]$MaxAttempts = 5,
    [int]$DelaySeconds = 2
  )
  for ($i = 1; $i -le $MaxAttempts; $i++) {
    try {
      Write-Host "Downloading ($i/$MaxAttempts): $SourceUrl"
      Invoke-WebRequest -Uri $SourceUrl -OutFile $DestinationPath -UseBasicParsing
      if (Test-Path $DestinationPath -PathType Leaf) { return $DestinationPath }
      throw "File not found after download: $DestinationPath"
    } catch {
      if ($i -eq $MaxAttempts) { throw }
      Start-Sleep -Seconds $DelaySeconds
    }
  }
}

function Get-FileHashHex {
  param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$Algorithm
  )
  (Get-FileHash -Path $Path -Algorithm $Algorithm).Hash.ToUpperInvariant()
}

# Read MSI ProductVersion via COM
function Get-MsiVersion {
  param([Parameter(Mandatory = $true)][string]$MsiPath)
  if (-not (Test-Path $MsiPath)) { throw "MSI not found: $MsiPath" }

  $installer = $null; $db = $null; $view = $null; $record = $null
  try {
    $installer = New-Object -ComObject WindowsInstaller.Installer
    $db = $installer.OpenDatabase($MsiPath, 0)
    $view = $db.OpenView("SELECT `Value` FROM `Property` WHERE `Property`='ProductVersion'")
    $view.Execute()
    $record = $view.Fetch()
    if ($record) { return $record.StringData(1).Trim() }
    throw "ProductVersion not found in MSI Property table."
  } finally {
    foreach ($obj in @($record, $view, $db, $installer)) {
      if ($obj -ne $null) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }
    }
  }
}

# --- Ensure the source is the latest GA release (channel=release) ---
# If -Url not supplied, resolve via the release-channel API (product/platform pinned).
# If -Url IS supplied, refuse anything that looks like a prerelease/RC build.
$product  = 'uid-identity-standard-desktop-app-msi'
$platform = 'windows'

if ([string]::IsNullOrWhiteSpace($Url)) {
  $apiUri = "https://fw-update.ui.com/api/v2/firmware-latest?filter=eq~~product~~$product&filter=eq~~platform~~$platform&filter=eq~~channel~~release"
  Write-Host "Resolving GA release: $apiUri"
  $fwJson = Invoke-RestMethod -Uri $apiUri
  $fw = $fwJson._embedded.firmware | Select-Object -First 1
  if (-not $fw) { throw "API returned no release for $product ($platform, channel=release)." }
  if ($fw.channel -ne 'release') { throw "Resolved channel '$($fw.channel)' is not 'release'. Aborting." }
  if ($fw.version -match '(?i)(?:^|[-_\s])(rc|beta|alpha|ea|dev|preview|prerelease)(?:[0-9.]|$)') { throw "Resolved version '$($fw.version)' looks non-GA. Aborting." }
  $Url = $fw._links.data.href
  if (-not $Url) { throw "Resolved firmware has no 'data' link." }
  Write-Host "GA URL resolved: $Url ($($fw.version), channel=$($fw.channel))"
} elseif ($Url -match '(?i)(?:^|[-_\s])(rc|beta|alpha|ea|dev|preview|prerelease)(?:[0-9.]|$)') {
  throw "Provided URL looks like a non-GA build: $Url"
}

# --- Download & compute hashes / preferred MSI for version ---
$checksum      = $null
$checksum64    = $null
$msiForVersion = $null

if ($Url) {
  $dst = New-DownloadFileName -Label 'x86'
  $dl  = Invoke-DownloadWithRetry -SourceUrl $Url -DestinationPath $dst
  $checksum = Get-FileHashHex -Path $dl -Algorithm $algoUpper
  if (-not $Url64) { $msiForVersion = $dl }
}
if ($Url64) {
  $dst64 = New-DownloadFileName -Label 'x64'
  $dl64  = Invoke-DownloadWithRetry -SourceUrl $Url64 -DestinationPath $dst64
  $checksum64    = Get-FileHashHex -Path $dl64 -Algorithm $algoUpper
  $msiForVersion = $dl64
}

# --- Only move forward: skip when upstream is not newer than the packaged version ---
# Ubiquiti occasionally pulls a release and the channel rolls back. Rebuilding then
# produces an older (often already-published) version, so leave everything as is;
# the already-published versions keep working because their URLs are pinned.
if ($msiForVersion -and (Test-Path $NuspecPath)) {
  $upstreamVersion = Get-MsiVersion -MsiPath $msiForVersion
  $nuspecText = Get-Content -Path $NuspecPath -Raw
  $m = [regex]::Match($nuspecText, '(?is)<metadata\b[^>]*>.*?<version\b[^>]*>\s*([^<\s]+)\s*</version>')
  if ($m.Success) {
    $packagedVersion = $m.Groups[1].Value
    $up = $null; $cur = $null
    if ([version]::TryParse($upstreamVersion, [ref]$up) -and [version]::TryParse($packagedVersion, [ref]$cur)) {
      if ($up -lt $cur) {
        Write-Warning "Upstream $upstreamVersion is older than packaged $packagedVersion (release rolled back?). No changes made."
        return
      }
      if ($up -eq $cur) {
        $currentScript = Get-Content -Path $scriptFullPath -Raw
        $newChecksum = if ($checksum) { $checksum } else { $checksum64 }
        if ($currentScript -match [regex]::Escape($newChecksum)) {
          Write-Host "Already packaged $packagedVersion with this checksum. No changes made."
          return
        }
        # Same version, different installer: either the last build shipped a wrong
        # checksum or Ubiquiti re-uploaded it. Update and republish; Chocolatey accepts
        # a re-push while the version is still in moderation and rejects it (409) after.
        Write-Warning "Upstream $upstreamVersion has a different checksum from the packaged one. Updating the checksum for a re-push."
      } else {
        Write-Host "Upstream $upstreamVersion is newer than packaged $packagedVersion. Updating."
      }
    }
  }
}

# --- Read the Chocolatey script ---
$content = Get-Content -Path $scriptFullPath -Raw

# Use here-strings for robust regex patterns (no escaping headaches)
$patternChecksum = @'
(?mi)^(?<indent>[ \t]*)\$?checksum(?<sp>[ \t]*)=(?<sp2>[ \t]*)(?<quote>["'])(?<val>[^"']*)(?<quote2>["'])(?<trail>[ \t]*#[^\r\n]*)?(?=\r?$)
'@

$patternChecksum64 = @'
(?mi)^(?<indent>[ \t]*)\$?checksum64(?<sp>[ \t]*)=(?<sp2>[ \t]*)(?<quote>["'])(?<val>[^"']*)(?<quote2>["'])(?<trail>[ \t]*#[^\r\n]*)?(?=\r?$)
'@

function Replace-LineValue {
  param(
    [Parameter(Mandatory = $true)][string]$InContent,
    [Parameter(Mandatory = $true)][string]$Pattern,
    [Parameter(Mandatory = $true)][string]$Name,
    [Parameter(Mandatory = $true)][string]$NewValue
  )

  $opts = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor
          [System.Text.RegularExpressions.RegexOptions]::Multiline

  if ([System.Text.RegularExpressions.Regex]::IsMatch($InContent, $Pattern, $opts)) {
    $evaluator = [System.Text.RegularExpressions.MatchEvaluator]{
      param([System.Text.RegularExpressions.Match]$m)
      $q1 = $m.Groups['quote'].Value
      $q2 = $m.Groups['quote2'].Value
      if ([string]::IsNullOrEmpty($q1)) { $q1 = "'" }
      if ([string]::IsNullOrEmpty($q2)) { $q2 = "'" }
      ($m.Groups['indent'].Value + $Name +
       $m.Groups['sp'].Value     + '=' +
       $m.Groups['sp2'].Value    + $q1 + $NewValue + $q2 +
       $m.Groups['trail'].Value)
    }
    return [System.Text.RegularExpressions.Regex]::Replace($InContent, $Pattern, $evaluator, $opts)
  }

  # Replace-only: do NOT append if not found. Never ship a package whose
  # checksum was not updated for the new installer.
  throw "Line '$Name' not found in $ScriptPath - refusing to continue with a stale checksum."
}

# Pin the install script's $url to the exact build we just hashed.
# The release-channel "firmware-latest" endpoint moves whenever Ubiquiti publishes
# (or pulls) a release, which silently breaks every already-published package
# version with a checksum mismatch. A per-build URL keeps each package installable.
if ($Url) {
  if ($Url -match '(?i)/firmware-latest') {
    throw "Refusing to pin a moving 'firmware-latest' URL into the package: $Url"
  }
  $patternUrl = @'
(?mi)^(?<pre>\s*\$url\s*=\s*)(?<quote>["'])(?<val>[^"']*)\k<quote>
'@
  if ([System.Text.RegularExpressions.Regex]::IsMatch($content, $patternUrl)) {
    $urlEval = [System.Text.RegularExpressions.MatchEvaluator]{
      param([System.Text.RegularExpressions.Match]$m)
      $m.Groups['pre'].Value + $m.Groups['quote'].Value + $Url + $m.Groups['quote'].Value
    }
    $content = [System.Text.RegularExpressions.Regex]::Replace($content, $patternUrl, $urlEval)
    Write-Host "Pinned install URL: $Url"
  } else {
    Write-Host "Line '`$url' not found - install URL not pinned."
  }
}

# Replace-only updates
if ($null -ne $checksum){ $content = Replace-LineValue -InContent $content -Pattern $patternChecksum   -Name 'checksum'   -NewValue $checksum }
if ($null -ne $checksum64) { $content = Replace-LineValue -InContent $content -Pattern $patternChecksum64 -Name 'checksum64' -NewValue $checksum64 }

# Write back Chocolatey script
# -NoNewline keeps the file's own line endings exactly as read, so the
# script does not gain or lose a trailing newline from run to run.
Set-Content -Path $scriptFullPath -Value $content -Encoding UTF8 -NoNewline

# --- Update nuspec <version> from MSI ProductVersion ---
if ($msiForVersion -and (Test-Path $NuspecPath)) {
  $msiVersion = Get-MsiVersion -MsiPath $msiForVersion

  # Namespace-aware XML update (falls back to regex if needed)
  try {
    [xml]$doc = Get-Content -Path $NuspecPath -Raw
    $nsUri = $doc.DocumentElement.NamespaceURI
    $nsMgr = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    if ([string]::IsNullOrWhiteSpace($nsUri)) {
      # Default nuspec schema if DocumentElement has no namespace
      $nsMgr.AddNamespace('n', 'http://schemas.microsoft.com/packaging/2015/06/nuspec.xsd')
    } else {
      $nsMgr.AddNamespace('n', $nsUri)
    }
    $verNode = $doc.SelectSingleNode('/n:package/n:metadata/n:version', $nsMgr)
    if ($verNode -ne $null) {
      $verNode.InnerText = $msiVersion
      $doc.Save($NuspecPath)
    } else {
      throw "version node not found via XML namespace"
    }
  } catch {
    # Regex fallback: update first <version> under <metadata>
    $txt = Get-Content -Path $NuspecPath -Raw

    # Hardened pattern (attributes tolerated; singleline; ignorecase)
    $patternVersion = '(?is)(<metadata\b[^>]*>.*?<version\b[^>]*>)([^<]+)(</version>)'

    if ([System.Text.RegularExpressions.Regex]::IsMatch(
          $txt, $patternVersion,
          [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor
          [System.Text.RegularExpressions.RegexOptions]::Singleline)) {

      $eval = [System.Text.RegularExpressions.MatchEvaluator]{
        param([System.Text.RegularExpressions.Match]$m)
        $m.Groups[1].Value + $msiVersion + $m.Groups[3].Value
      }

      $txt = [System.Text.RegularExpressions.Regex]::Replace(
               $txt, $patternVersion, $eval,
               [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor
               [System.Text.RegularExpressions.RegexOptions]::Singleline)

      Set-Content -Path $NuspecPath -Value $txt -Encoding UTF8
    } else {
      # No angle brackets to avoid parser confusion
      Write-Warning "Could not locate version element in nuspec; no update applied."
    }
  }
} else {
  Write-Host "Skipping nuspec update (no MSI or nuspec missing)."
}

