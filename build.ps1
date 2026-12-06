$ErrorActionPreference = 'Stop'

$windowsDirectory = [Environment]::GetFolderPath([Environment+SpecialFolder]::Windows)
$compiler = @(
    (Join-Path $windowsDirectory 'Microsoft.NET\Framework64\v4.0.30319\csc.exe')
    (Join-Path $windowsDirectory 'Microsoft.NET\Framework\v4.0.30319\csc.exe')
) | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1

if (-not $compiler) {
    throw 'The .NET Framework C# compiler was not found. Install .NET Framework 4.8 or 4.8.1.'
}

$outputDirectory = Join-Path $PSScriptRoot 'dist'
$null = [IO.Directory]::CreateDirectory($outputDirectory)
$binary = Join-Path $outputDirectory 'DesktopShortcutGroups.exe'
$icon = Join-Path $PSScriptRoot 'assets\desktop-group.ico'
$license = Join-Path $PSScriptRoot 'LICENSE'
$sources = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs' -File |
    Sort-Object Name | ForEach-Object FullName
$compilerArguments = @(
    '/nologo', '/noconfig', '/utf8output', '/codepage:65001', '/warn:4', '/langversion:5',
    '/target:winexe', '/platform:anycpu', '/optimize+',
    "/win32icon:$icon", "/resource:$license,DesktopShortcutGroups.LICENSE", "/out:$binary",
    '/r:System.dll', '/r:System.Core.dll', '/r:System.Drawing.dll',
    '/r:System.Windows.Forms.dll', '/r:Microsoft.CSharp.dll'
)

& $compiler @compilerArguments @sources
if ($LASTEXITCODE -ne 0) {
    throw "C# compilation failed with exit code $LASTEXITCODE."
}

Get-Item -LiteralPath $binary
