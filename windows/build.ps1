$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (!(Test-Path -LiteralPath $compiler)) {
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (!(Test-Path -LiteralPath $compiler)) { throw '.NET Framework C# compiler was not found.' }
# Both looks are embedded; src\Look.cs picks one at startup and can swap them while running.
$folder = Join-Path $PSScriptRoot 'portable'
$src = Join-Path $PSScriptRoot 'src'
$output = Join-Path $folder 'Word Redline.exe'
$framework = Split-Path $compiler
& $compiler /nologo /target:winexe "/out:$output" /reference:System.Web.Extensions.dll "/reference:$framework\WPF\PresentationFramework.dll" "/reference:$framework\WPF\PresentationCore.dll" "/reference:$framework\WPF\WindowsBase.dll" /reference:System.Xaml.dll "/resource:$src\MainWindow.xaml,MainWindow.xaml" "/resource:$src\Theme.xaml,Theme.xaml" "/resource:$src\win11\MainWindow.xaml,win11.MainWindow.xaml" "/resource:$src\win11\Theme.xaml,win11.Theme.xaml" "/resource:$PSScriptRoot\assets\logo.png,logo.png" "/resource:$PSScriptRoot\assets\app.ico,app.ico" "/win32icon:$PSScriptRoot\assets\app.ico" (Join-Path $PSScriptRoot 'src\FluentApp.cs') (Join-Path $PSScriptRoot 'src\Ui.cs') (Join-Path $PSScriptRoot 'src\Look.cs') (Join-Path $PSScriptRoot 'src\Version.cs') (Join-Path $PSScriptRoot 'src\Matching.cs')
if ($LASTEXITCODE -ne 0) { throw 'Build failed. Close Word Redline before rebuilding.' }
$icons = Join-Path $folder 'Icons'
[void][IO.Directory]::CreateDirectory($icons)
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'assets\app.ico') -Destination (Join-Path $icons 'Word Redline.ico') -Force
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'assets\logo.png') -Destination (Join-Path $icons 'Word Redline.png') -Force
Write-Output "Built: $output"
