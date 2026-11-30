$ErrorActionPreference = 'Stop'
$compiler = @('Framework64', 'Framework') | ForEach-Object {
    Join-Path $env:WINDIR "Microsoft.NET\$_\v4.0.30319\csc.exe"
} | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $compiler) { throw 'Install .NET Framework 4.5 or later, including csc.exe.' }

Push-Location -LiteralPath $PSScriptRoot
try {
    New-Item -ItemType Directory -Force -Path bin | Out-Null
    $options = @(
        '/nologo', '/target:winexe', '/platform:anycpu', '/optimize+', '/codepage:65001',
        '/out:bin\Payroll.exe', '/resource:assets\template.xlsx,Template.xlsx',
        '/reference:System.Xml.Linq.dll', '/reference:System.IO.Compression.dll',
        '/reference:System.IO.Compression.FileSystem.dll', '/reference:System.Windows.Forms.dll',
        '/reference:System.Drawing.dll', 'src\App.cs', 'src\Ledger.cs', 'src\Output.cs'
    )
    & $compiler @options
    if ($LASTEXITCODE -ne 0) { throw "Compilation failed ($LASTEXITCODE)." }
} finally {
    Pop-Location
}
