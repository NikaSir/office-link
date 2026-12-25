$ErrorActionPreference = 'Stop'
# Compile-only candidate, no COM or registry changes.
$root = (Resolve-Path "$PSScriptRoot/../..").Path
$out = Join-Path $env:RUNNER_TEMP 'office-tools-addin-candidate'
New-Item $out -ItemType Directory -Force | Out-Null
$csc = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
$vswhere="${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vs=& $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -property installationPath
if(!$vs){throw 'Visual Studio Build Tools missing'}
$roslyn=Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
$refs = "${env:ProgramFiles(x86)}/Reference Assemblies/Microsoft/Framework/.NETFramework/v4.8"
& "$PSScriptRoot/Build-Settings.ps1" $out
$pin = (Resolve-Path (Join-Path $out 'SettingsCandidatePin.cs')).ProviderPath
foreach ($case in @(@('Outlook','Support/Outlook/NikaS.OfficeLinks.cs','NikaS.OfficeLinks'),@('Word','Support/Word/Source/NikaS.WordLinks.cs','NikaS.WordLinks'))) {
    $hostName = $case[0]
    $dll = Join-Path $out "OfficeTools.Addin.$hostName.dll"
    $source = (Resolve-Path (Join-Path $root $case[1])).ProviderPath
    $parser = (Resolve-Path (Join-Path $root "Support/Common/LinkParser.cs")).ProviderPath
    $helper = (Resolve-Path (Join-Path $root "Support/Unified/FileLinks.cs")).ProviderPath
    $modules = (Resolve-Path (Join-Path $root "Support/Unified/ModuleCommands.cs")).ProviderPath
    $settings = (Resolve-Path (Join-Path $root 'Support/Unified/AddinSettings.cs')).ProviderPath
    $tree = @()
    if ($hostName -eq "Outlook") {
        $tree = @(Get-ChildItem "$PSScriptRoot/Tree/*.cs" | ForEach-Object { $_.FullName })
        $tree += @('Brand.cs','NikaSWindow.cs','NikaSPalette.cs','NikaSSettingsControls.cs','DialogPlacement.cs') | ForEach-Object { Join-Path "$PSScriptRoot/Settings" $_ }
        $tree += "/resource:$PSScriptRoot/Settings/launcher.ico,OfficeTools.Icon"
    }
    & $roslyn /noconfig /nologo /target:library /platform:x64 /langversion:7.3 /define:OFFICE_TOOLS_ADDIN,OFFICE_TOOLS_SETTINGS /nostdlib+ /utf8output /codepage:65001 "/out:$dll" "/reference:$refs/mscorlib.dll" "/reference:$refs/System.dll" "/reference:$refs/System.Core.dll" "/reference:$refs/System.Windows.Forms.dll" "/reference:$refs/System.Drawing.dll" "/reference:$refs/Microsoft.CSharp.dll" $source $parser $helper $modules $settings $pin (Join-Path $PSScriptRoot "SettingsLayout.cs") (Join-Path $root "Support/Unified/RibbonIcons.cs") @tree
    if ($LASTEXITCODE -ne 0) { throw 'Candidate build failed' }
    $asm = [Reflection.Assembly]::LoadFile($dll)
    $metadata=[Diagnostics.FileVersionInfo]::GetVersionInfo($dll)
    if($metadata.ProductVersion -ne '1.1.1-beta010' -or $metadata.FileVersion -ne '1.1.1.10'){throw 'Unified candidate version metadata mismatch'}
    $verifySettings=$asm.GetType('OfficeTools.Unified.ModuleCommands',$true).GetMethod('VerifySettingsAt',[Reflection.BindingFlags]'Static,NonPublic')
    $fixtureSettings=Join-Path $out "settings-verification-$hostName"
    New-Item $fixtureSettings -ItemType Directory -Force | Out-Null
    foreach($name in @('OfficeToolsAddinSettings.exe','OfficeToolsAddinSettings.exe.config')){Copy-Item (Join-Path $out $name) $fixtureSettings}
    try {
        $null=$verifySettings.Invoke($null,@([string]$fixtureSettings))
        foreach($name in @('OfficeToolsAddinSettings.exe','OfficeToolsAddinSettings.exe.config')){
            $f=Join-Path $fixtureSettings $name
            $bytes=[IO.File]::ReadAllBytes($f)
            try{
                [IO.File]::WriteAllBytes($f,[byte[]]@(1,2,3))
                $denied=$false;try{$null=$verifySettings.Invoke($null,@([string]$fixtureSettings))}catch{$denied=$true}
                if(!$denied){throw "Tampered settings payload accepted: $name"}
                Remove-Item -LiteralPath $f
                $denied=$false;try{$null=$verifySettings.Invoke($null,@([string]$fixtureSettings))}catch{$denied=$true}
                if(!$denied){throw "Missing settings payload accepted: $name"}
            }finally{[IO.File]::WriteAllBytes($f,$bytes)}
        }
        $null=$verifySettings.Invoke($null,@([string]$fixtureSettings))
    }finally{Remove-Item $fixtureSettings -Recurse -Force}
    $asm.GetType($case[2]+'.Checks',$true).GetMethod('Run').Invoke($null,@())
    $connect = $asm.GetType($case[2]+'.Connect',$true)
    $prog = $connect.GetCustomAttributes([Runtime.InteropServices.ProgIdAttribute],$false)[0].Value
    if ($prog -ne "OfficeTools.Addin.$hostName") { throw 'Unexpected COM identity' }
    if ($hostName -eq "Outlook") {
        $consumer = @($connect.GetInterfaces() | Where-Object { $_.GUID -eq [Guid]"000C033E-0000-0000-C000-000000000046" })
        if ($consumer.Count -ne 1) { throw "Unified Outlook must expose the custom task pane consumer interface" }
        $pane = $asm.GetType("OfficeTools.Unified.Tree.OutlookPaneControl", $true)
        $paneProg = $pane.GetCustomAttributes([Runtime.InteropServices.ProgIdAttribute],$false)[0].Value
        if ($paneProg -ne "OfficeTools.Addin.Outlook.TreePane") { throw "Unified pane needs its own COM identity" }
        if (!$pane.IsSubclassOf([Windows.Forms.UserControl])) { throw "Unified tree must be a hosted control" }
    }
    if ($hostName -eq "Outlook") {
        $test = Join-Path $out "PaneTrialChecks.exe"
        & $csc /nologo /target:exe /platform:x64 /langversion:5 /utf8output /codepage:65001 "/out:$test" "/reference:$dll" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll (Join-Path $root "Support/Unified/PaneTrialChecks.cs")
        if ($LASTEXITCODE -ne 0) { throw "Pane test compile failed" }
        $failed = @()
        foreach ($mode in @("caption","toolbar")) {
            & $test $mode $out
            if ($LASTEXITCODE -ne 0) { $failed += $mode }
        }
        if ($failed.Count -gt 0) { throw ("Pane checks failed: " + ($failed -join ",")) }
    }
    if ($hostName -eq "Outlook") {
        $modulesType = $asm.GetType("OfficeTools.Unified.ModuleCommands",$true)
        $prepare = $modulesType.GetMethod("AgendaStartInfo",[Reflection.BindingFlags]"Static,NonPublic")
        if (!$prepare) { throw "Calendar launch must select the Office Tools local Desktop Runtime before starting the compact executable" }
        $fixture = Join-Path $out "runtime-fixture"
        $local = Join-Path $fixture "Runtime/dotnet/10.0.15-x64"
        $app = Join-Path $fixture "Apps/Office Agenda"
        New-Item $app, (Join-Path $local "host/fxr/10.0.15"), (Join-Path $local "shared/Microsoft.NETCore.App/10.0.15"), (Join-Path $local "shared/Microsoft.WindowsDesktop.App/10.0.15") -ItemType Directory -Force | Out-Null
        $pe = [byte[]]::new(128); $pe[0]=0x4d; $pe[1]=0x5a; $pe[60]=64; $pe[64]=0x50; $pe[65]=0x45; $pe[68]=0x64; $pe[69]=0x86
        foreach($file in @("dotnet.exe","host/fxr/10.0.15/hostfxr.dll","shared/Microsoft.NETCore.App/10.0.15/coreclr.dll","shared/Microsoft.WindowsDesktop.App/10.0.15/System.Windows.Forms.dll")){[IO.File]::WriteAllBytes((Join-Path $local $file),$pe)}
        $start = $prepare.Invoke($null,@([string]$app,[string]$fixture,[string]""))
        if ($start.UseShellExecute -or $start.EnvironmentVariables["DOTNET_ROOT"] -ne $local -or $start.EnvironmentVariables["DOTNET_ROOT_X64"]) { throw "Calendar child must use selected local Runtime and clear inherited overrides" }
        Remove-Item $fixture -Recurse -Force
        $rejected=$false
        try { $null=$prepare.Invoke($null,@([string]$app,[string]$fixture,[string]"")) } catch { $rejected=$true }
        if (!$rejected) { throw "Missing Runtime must fail before launching Agenda" }
    }
    $instance = [Activator]::CreateInstance($connect)
    $ids = if ($hostName -eq 'Word') { @('Microsoft.Word.Document') } else { @('Microsoft.Outlook.Explorer','Microsoft.Outlook.Mail.Compose','Microsoft.Outlook.Mail.Read') }
    foreach ($id in $ids) {
        [xml]$xml = $instance.GetCustomUI($id)
        $buttons = @($xml.SelectNodes("//*[local-name()='button']"))
        $expected = switch ($id) {
            'Microsoft.Word.Document' { @('Paste1CLink','PasteFileLink','PasteFolderLink','OpenSettings') }
            'Microsoft.Outlook.Explorer' { @('Paste1CLink','PasteFileLink','PasteFolderLink','ShowConversation','OpenAgenda','ForwardMessage','OpenSettings') }
            'Microsoft.Outlook.Mail.Compose' { @('Paste1CLink','PasteFileLink','PasteFolderLink','OpenAgenda','OpenSettings') }
            'Microsoft.Outlook.Mail.Read' { @('ShowConversation','OpenAgenda','ForwardMessage','OpenSettings') }
        }
        if ((($buttons | ForEach-Object { $_.onAction }) -join ',') -ne ($expected -join ',')) { throw 'Unexpected commands' }
        if ($xml.DocumentElement.loadImage -ne "LoadImage") { throw "Every Office Tools ribbon must load its own icons" }
        foreach ($b in $buttons) {
            if (!$connect.GetMethod($b.onAction)) { throw "Missing callback" }
            if ($b.id -eq 'OfficeToolsForward') {
                if ($b.imageMso -ne 'Forward' -or $b.HasAttribute('image')) { throw 'Unexpected forward icon' }
                continue
            }
            if ($b.image -ne $b.id -or $b.HasAttribute("imageMso")) { throw "Each command needs its own image: $($b.id)" }
            $picture = $instance.LoadImage($b.image)
            if (!$picture -or ![Runtime.InteropServices.Marshal]::IsComObject($picture)) { throw "Missing COM picture: $($b.id)" }
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($picture)
        }
    }
    $render = $asm.GetType("OfficeTools.Unified.RibbonIcons",$true).GetMethod("Render",[Reflection.BindingFlags]"Static,NonPublic")
    $iconIds = @("OfficeTools1C","OfficeToolsFile","OfficeToolsFolder","OfficeToolsTree","OfficeToolsAgenda","OfficeToolsSettings","TreeExpand","TreeCollapse","TreeRefresh","TreeAttachments","TreeExportMail","TreeExportBranch","TreeExportAll","TreeExportArchive")
    foreach ($size in @(16,20,24,25,30,32,40)) {
        $hashes = @{}
        foreach ($name in $iconIds) {
            $bitmap = $render.Invoke($null,@([string]$name,[int]$size))
            try {
                if ($bitmap.Width -ne $size -or $bitmap.Height -ne $size) { throw "Incorrect image dimensions" }
                $visible = 0; $solid = 0
                $stream = New-Object IO.MemoryStream
                try {
                    for($y=0;$y -lt $size;$y++){for($x=0;$x -lt $size;$x++){if($bitmap.GetPixel($x,$y).A -gt 0){$visible++}; if($bitmap.GetPixel($x,$y).A -ge 230){$solid++}}}
                    if($visible -lt 12 -or $visible -ge $size*$size){throw "Blank or opaque image: $name"}
                    if ($size -eq 32 -and $name -in @("OfficeToolsFile","OfficeToolsFolder","OfficeToolsAgenda","OfficeToolsSettings") -and $solid -gt 360) {throw "Glyph must have lightweight open interior: $name ($solid solid pixels)"}
                    $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
                    $key = [Convert]::ToBase64String($stream.ToArray())
                    if($hashes.ContainsKey($key)){throw "Duplicate command glyph: $name"}
                    $hashes[$key]=$name
                    if ($name -like "TreeExport*" -and ($solid -lt 6 -or $visible -gt $size*$size*0.55)) {throw "Export glyph lacks a strong open outline: $name at $size pixels (solid=$solid visible=$visible)"}
                    if ($hostName -eq "Outlook" -and $name -like "TreeExport*") {$bitmap.Save((Join-Path $out ("Icon-"+$name+"-"+$size+".png")),[Drawing.Imaging.ImageFormat]::Png)}
                    if($hostName -eq "Outlook" -and $size -eq 32){$bitmap.Save((Join-Path $out ("Icon-"+$name+".png")),[Drawing.Imaging.ImageFormat]::Png)}
                } finally {$stream.Dispose()}
            } finally {$bitmap.Dispose()}
        }
    }
    if ($instance.GetCustomUI('unsupported')) { throw 'Unexpected unsupported ribbon' }
    Write-Host "Candidate checks passed: $hostName"
}
