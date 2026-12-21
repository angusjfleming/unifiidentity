Downloads and installs Unifi Identity using the msi installer directly from their website.
https://community.chocolatey.org/packages/unifi-identity/

## Updates

The `Update and publish Chocolatey package` GitHub Action runs three times a day (and on demand). It resolves the latest GA release, and only when it is newer than the packaged version it pins that exact installer URL and checksum, bumps the nuspec version, commits, and pushes the package to Chocolatey. Needs the `CHOCO_API_KEY` repository secret.
