$ErrorActionPreference='Stop'
$root=(Resolve-Path $env:GITHUB_WORKSPACE).ProviderPath
$source=(Resolve-Path (Join-Path $root "Support/Unified/Install-Windows.cs")).ProviderPath
$out=Join-Path $env:RUNNER_TEMP 'office-tools-addin-candidate'
$csc=Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
$refs="${env:ProgramFiles(x86)}/Reference Assemblies/Microsoft/Framework/.NETFramework/v4.8"
$references=@('mscorlib','System','System.Core') | ForEach-Object { "/reference:$refs/$_.dll" }
$resources=@('OfficeTools.Addin.Word.dll','OfficeTools.Addin.Outlook.dll','OfficeToolsAddinSettings.exe','OfficeToolsAddinSettings.exe.config') | ForEach-Object { "/resource:$out/$_,$_" }
$setup=Join-Path $out 'OfficeToolsAddinSetup.exe'
& $csc /noconfig /nologo /target:exe /platform:x64 /langversion:4 /nostdlib+ /utf8output /codepage:65001 "/out:$setup" @references @resources $source (Join-Path $PSScriptRoot "SettingsLayout.cs")
if($LASTEXITCODE -ne 0){throw 'Setup build failed'}
& $setup self-test
if($LASTEXITCODE -ne 0){throw 'Migration tests failed'}
$package=Join-Path $env:RUNNER_TEMP 'unified-setup-package'
New-Item $package -ItemType Directory -Force | Out-Null
Copy-Item $setup $package
Copy-Item "$root/LICENSE" $package
Copy-Item (Join-Path $root "Support/Unified/SETUP-TEST.md") $package
$hash=(Get-FileHash $setup -Algorithm SHA256).Hash.ToLowerInvariant()
"$hash  OfficeToolsAddinSetup.exe" | Set-Content "$package/SHA256SUMS.txt" -Encoding ASCII
$zip=Join-Path $env:RUNNER_TEMP 'OfficeToolsAddin_1.1.1-beta011_win-x64.zip'
Compress-Archive -Path "$package/*" -DestinationPath $zip -Force
Write-Host "Installer SHA256: $hash"
