param([string]$Net35="$PSScriptRoot/net35/build/.NETFramework/v3.5",
      [string]$Tools="$PSScriptRoot/vendor",
      [string]$ISCC="C:\Program Files (x86)\Inno Setup 6\ISCC.exe")
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
if(Test-Path build){throw 'Use a clean working directory without an existing build folder.'}
New-Item -ItemType Directory build,release -Force | Out-Null
$src=Join-Path $PSScriptRoot 'src'
$out=Join-Path $PSScriptRoot 'build'
$refs=$Net35
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refArguments=foreach($name in 'mscorlib','System','System.Drawing','System.Windows.Forms','System.Xml','System.Core','System.Security','WindowsBase') { "/reference:$refs\$name.dll" }
$argsForCompiler=@('/nologo','/noconfig','/nostdlib+','/target:winexe','/platform:anycpu','/optimize+','/warn:4','/codepage:65001',"/win32manifest:$src\app.manifest","/win32icon:$src\app.ico","/resource:$src\logo.jpg,MyD.logo.jpg","/resource:$src\verification.xml,MyD.owner-public.xml","/out:$out\MyD Converter.exe")+$refArguments+@(Get-ChildItem "$src\*.cs" | ForEach-Object FullName)
& "$framework\csc.exe" @argsForCompiler
if($LASTEXITCODE -ne 0) { throw 'Build failed' }
Copy-Item -LiteralPath "$src\MyD Converter.exe.config" -Destination $out -Force
$zipTools=(New-Item -ItemType Directory -Force -Path (Join-Path $out 'ZIP tools')).FullName
foreach($file in '7za.exe','License.txt','readme.txt','7z2606-src.7z'){
    Copy-Item -LiteralPath (Join-Path $Tools $file) -Destination $zipTools
}
& "$framework\csc.exe" /nologo /target:winexe /optimize+ /codepage:65001 "/win32icon:$src\app.ico" "/out:$PSScriptRoot\release\MyD-Office-Check.exe" OfficeCheck.cs
if($LASTEXITCODE){throw 'Office Check failed to compile'}
[IO.Compression.ZipFile]::CreateFromDirectory($out,"$PSScriptRoot\release\MyD-Converter-Portable.zip")
& $ISCC /Qp setup.iss
if($LASTEXITCODE){throw 'Installer build failed'}

