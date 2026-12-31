$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$source = Join-Path $PSScriptRoot 'AcroXml.cs'
$exe = Join-Path $PSScriptRoot 'AcroXml.exe'
& $compiler /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll "/out:$exe" $source
if ($LASTEXITCODE -ne 0) { throw 'AcroXml build failed.' }
Get-Item -LiteralPath $exe
