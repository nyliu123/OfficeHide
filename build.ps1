$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
$cmd = Get-Command MSBuild.exe -ErrorAction SilentlyContinue
if ($cmd) { $msbuild = $cmd.Source } else {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (-not (Test-Path $vswhere)) { throw 'MSBuild.exe not found' }
    $msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\Current\Bin\MSBuild.exe' | Select-Object -First 1
    if (-not $msbuild) { throw 'MSBuild.exe not found' }
}
& $msbuild .\DocxAttachmentManager.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /m /nologo
if ($LASTEXITCODE -ne 0) { throw 'Build failed' }
Write-Host "Output: $PSScriptRoot\bin\Release\OfficeHide.exe"
