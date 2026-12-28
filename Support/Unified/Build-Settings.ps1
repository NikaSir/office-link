param([Parameter(Mandatory=$true)][string]$Output)
$ErrorActionPreference='Stop'
$root=(Resolve-Path "$PSScriptRoot/../..").ProviderPath
$source=Join-Path $PSScriptRoot 'Settings'
$vswhere="${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vs=& $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -property installationPath
if(!$vs){throw 'Visual Studio Build Tools missing'}
$csc=Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
$refs="${env:ProgramFiles(x86)}\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8"
$references=@('mscorlib','System','System.Core','System.Windows.Forms','System.Drawing')|ForEach-Object{"/reference:$refs\$_.dll"}
$sources=@(Get-ChildItem $source -Filter '*.cs'|ForEach-Object{$_.FullName})
$sources+=Join-Path $PSScriptRoot 'AddinSettings.cs'
$sources+=Join-Path $PSScriptRoot 'SettingsLayout.cs'
$sources+=Join-Path $PSScriptRoot 'Tree/ConversationFields.cs'
$sources+=Join-Path $root 'Support/Common/LinkParser.cs'
$exe=Join-Path $Output 'OfficeToolsAddinSettings.exe'
$icon=Join-Path $source 'launcher.ico'
& $csc /nologo /nostdlib+ /noconfig /langversion:7.3 /codepage:65001 /target:winexe /platform:x64 /optimize+ /deterministic+ "/win32manifest:$source\settings.manifest" "/win32icon:$icon" "/resource:$icon,OfficeTools.Icon" "/out:$exe" @references @sources
if($LASTEXITCODE -ne 0){throw 'Settings compilation failed'}
$config=$exe+'.config'
Copy-Item (Join-Path $source 'OfficeToolsAddinSettings.exe.config') $config -Force
$exeHash=(Get-FileHash $exe -Algorithm SHA256).Hash.ToLowerInvariant()
$configHash=(Get-FileHash $config -Algorithm SHA256).Hash.ToLowerInvariant()
@"
namespace OfficeTools.Unified {
    internal static class SettingsCandidatePin {
        internal const string Executable = "$exeHash";
        internal const string Configuration = "$configHash";
    }
}
"@ | Set-Content (Join-Path $Output 'SettingsCandidatePin.cs') -Encoding UTF8
$png=Join-Path $Output 'Settings-Outlook.png'
$p=Start-Process $exe -ArgumentList @('--ui-check', ('"'+$png+'"')) -PassThru -Wait
if($p.ExitCode -ne 0 -or !(Test-Path $png)){if(Test-Path "$png.error.txt"){Get-Content "$png.error.txt"};throw 'Settings UI checks failed'}
