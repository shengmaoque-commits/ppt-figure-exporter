param([string]$OutputDirectory = $PSScriptRoot)

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$source = Join-Path $PSScriptRoot 'src\PptFigureExporter.cs'
if (!(Test-Path -LiteralPath $compiler)) { throw 'The .NET Framework x64 C# compiler was not found.' }
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$output = Join-Path $OutputDirectory 'PptFigureExporter.exe'
& $compiler /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll "/out:$output" $source
if ($LASTEXITCODE -ne 0) { throw 'Compilation failed.' }
Write-Output $output
