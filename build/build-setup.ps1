# Build dist\TienIchExcel-Setup.exe (self-extracting installer) with IExpress,
# which ships with Windows. Run build.ps1 first so dist\TienIchExcel.xlam exists.
#   powershell -ExecutionPolicy Bypass -File build\build-setup.ps1
$ErrorActionPreference = 'Stop'
$root   = Split-Path -Parent $PSScriptRoot
$xlam   = Join-Path $root 'dist\TienIchExcel.xlam'
$script = Join-Path $root 'installer\install.ps1'
$out    = Join-Path $root 'dist\TienIchExcel-Setup.exe'
$siteDl = Join-Path $root 'site\download'
if (-not (Test-Path $xlam)) { throw 'dist\TienIchExcel.xlam not found: run build.ps1 first.' }

$stage = Join-Path $env:TEMP ('TienIchExcel_setup_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $stage | Out-Null
Copy-Item $xlam $stage
# Windows PowerShell 5.1 needs a BOM to read Vietnamese text in a script
$text = [IO.File]::ReadAllText($script, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $stage 'install.ps1'), $text, (New-Object Text.UTF8Encoding($true)))

$tmpExe = Join-Path $stage 'TienIchExcel-Setup.exe'
$sed = @"
[Version]
Class=IEXPRESS
SEDVersion=3
[Options]
PackagePurpose=InstallApp
ShowInstallProgramWindow=1
HideExtractAnimation=1
UseLongFileName=1
InsideCompressed=0
CAB_FixedSize=0
CAB_ResvCodeSigning=0
RebootMode=N
InstallPrompt=%InstallPrompt%
DisplayLicense=%DisplayLicense%
FinishMessage=%FinishMessage%
TargetName=%TargetName%
FriendlyName=%FriendlyName%
AppLaunched=%AppLaunched%
PostInstallCmd=%PostInstallCmd%
AdminQuietInstCmd=%AdminQuietInstCmd%
UserQuietInstCmd=%UserQuietInstCmd%
SourceFiles=SourceFiles
[Strings]
InstallPrompt=
DisplayLicense=
FinishMessage=
TargetName=$tmpExe
FriendlyName=Tien ich Excel - Cai dat
AppLaunched=powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File install.ps1
PostInstallCmd=<None>
AdminQuietInstCmd=
UserQuietInstCmd=
FILE0="install.ps1"
FILE1="TienIchExcel.xlam"
[SourceFiles]
SourceFiles0=$stage\
[SourceFiles0]
%FILE0%=
%FILE1%=
"@
$sedPath = Join-Path $stage 'setup.sed'
[IO.File]::WriteAllText($sedPath, $sed, [Text.Encoding]::ASCII)

$p = Start-Process -FilePath "$env:WINDIR\System32\iexpress.exe" -ArgumentList '/N', '/Q', $sedPath -Wait -PassThru
if (-not (Test-Path $tmpExe)) { throw "IExpress failed (exit $($p.ExitCode))." }

Copy-Item $tmpExe $out -Force
New-Item -ItemType Directory -Force $siteDl | Out-Null
Copy-Item $tmpExe (Join-Path $siteDl 'TienIchExcel-Setup.exe') -Force
Remove-Item $stage -Recurse -Force
Write-Host "Built: $out ($([math]::Round((Get-Item $out).Length / 1KB)) KB)"
