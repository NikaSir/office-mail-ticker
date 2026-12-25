$ErrorActionPreference = 'Stop'

$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot 'build/Package-Integrity.ps1')
$compiler = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('ticker-tests-' + [Guid]::NewGuid().ToString('N'))
[void][System.IO.Directory]::CreateDirectory($scratch)
$previousRecoveryPackage = $env:TICKER_PANE_RECOVERY_PACKAGE

try {
    $testExecutable = Join-Path $scratch 'RegressionTests.exe'
    $sources = (Get-ChildItem -LiteralPath (Join-Path $projectRoot 'src') -Filter '*.cs').FullName
    $tests = (Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*Tests.cs').FullName
    $manifest = Join-Path $projectRoot 'src/Ticker.manifest'
    Copy-Item -LiteralPath (Join-Path $projectRoot 'OfficeMailTicker.exe.config') -Destination "$testExecutable.config"
    $arguments = @(
        '/nologo', '/target:exe', '/platform:x64', '/codepage:65001', '/main:RegressionTests',
        "/win32manifest:$manifest",
        "/out:$testExecutable", '/reference:System.dll', '/reference:System.Core.dll',
        '/reference:System.Drawing.dll', '/reference:System.Windows.Forms.dll', '/reference:Microsoft.CSharp.dll', '/reference:System.IO.Compression.dll', '/reference:System.Xml.dll'
    )
    & $compiler @arguments @sources @tests
    if ($LASTEXITCODE -ne 0) { throw "Regression tests failed to compile ($LASTEXITCODE)." }

    # Sign the test worker and test add-in with their own temporary key. Both exercise production verification.
    $fixture = Join-Path $scratch 'RecoveryPackage'
    [void][IO.Directory]::CreateDirectory($fixture)
    foreach ($name in 'Build.cmd', 'src', 'addin') {
        Copy-Item -LiteralPath (Join-Path $projectRoot $name) -Destination $fixture -Recurse
    }
    $fixtureKey = [System.Security.Cryptography.RSACng]::new(3072)
    try {
        $publicKeyPath = Join-Path $scratch 'RecoveryPackagePublicKey.txt'
        Write-PackagePublicKey $publicKeyPath $fixtureKey
        & (Join-Path $fixture 'Build.cmd') --compile $publicKeyPath
        if ($LASTEXITCODE -ne 0) { throw "Recovery fixture failed to compile ($LASTEXITCODE)." }
        Copy-Item -LiteralPath $testExecutable -Destination (Join-Path $fixture 'OfficeMailTicker.exe') -Force
        Copy-Item -LiteralPath "$testExecutable.config" -Destination (Join-Path $fixture 'OfficeMailTicker.exe.config')
        Write-PackageIntegrity $fixture $fixtureKey
    }
    finally { $fixtureKey.Dispose() }

    $env:TICKER_PANE_RECOVERY_PACKAGE = $fixture
    & $testExecutable
    if ($LASTEXITCODE -ne 0) { throw "Regression tests failed ($LASTEXITCODE)." }
}
finally {
    $env:TICKER_PANE_RECOVERY_PACKAGE = $previousRecoveryPackage
    Remove-Item -LiteralPath $scratch -Recurse -Force
}
