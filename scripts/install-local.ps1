<#
.SYNOPSIS
    Packs and installs the Word CLI and MCP tools from this checkout, then installs wordcli-fast.

.DESCRIPTION
    Stops the current wordcli background service before replacing the tools. Build output is staged
    under artifacts\local-install and removed when the script finishes.

.EXAMPLE
    .\scripts\install-local.ps1 -Version 0.1.0-local.1
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $Version
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$packDirectory = Join-Path $repoRoot 'artifacts\local-install\packages'
$nativePublishDirectory = Join-Path $repoRoot 'artifacts\local-install\wordcli-fast'
$projects = @(
    (Join-Path $repoRoot 'src\WordMcp.CLI\WordMcp.CLI.csproj'),
    (Join-Path $repoRoot 'src\WordMcp.McpServer\WordMcp.McpServer.csproj')
)
$nativeProject = Join-Path $repoRoot 'src\WordMcp.CLI.Native\WordMcp.CLI.Native.csproj'

if (Get-Command wordcli -ErrorAction SilentlyContinue) {
    # Older tool versions may not have a service; ignore that command's result.
    $null = & wordcli service stop 2>&1
}

$stagingDirectory = Split-Path -Parent $packDirectory
if (Test-Path $stagingDirectory) {
    Remove-Item $stagingDirectory -Recurse -Force
}
New-Item -ItemType Directory -Path $packDirectory -Force | Out-Null

Push-Location $repoRoot
try {
    foreach ($project in $projects) {
        & dotnet pack $project -c Release -o $packDirectory "-p:Version=$Version" `
            -nr:false -nologo
        if ($LASTEXITCODE -ne 0) {
            throw "dotnet pack failed for '$project' with exit code $LASTEXITCODE."
        }
    }

    foreach ($packageId in @('WordMcp.CLI', 'WordMcp.McpServer')) {
        $installed = & dotnet tool list --global | Select-String -Pattern ("^{0}\s" -f [regex]::Escape($packageId)) -Quiet
        $verb = if ($installed) { 'update' } else { 'install' }
        & dotnet tool $verb --global $packageId --add-source $packDirectory --version $Version
        if ($LASTEXITCODE -ne 0) {
            throw "dotnet tool $verb failed for '$packageId' with exit code $LASTEXITCODE."
        }
    }

    $nativeRuntime = if ([Runtime.InteropServices.RuntimeInformation]::OSArchitecture -eq 'Arm64') {
        'win-arm64'
    } else {
        'win-x64'
    }
    # The launcher targets .NET 10; its own global.json selects that SDK instead of the repository's .NET 9 pin.
    $publishLocation = Get-Location
    Set-Location (Split-Path -Parent $nativeProject)
    try {
        & dotnet publish $nativeProject -c Release -r $nativeRuntime -o $nativePublishDirectory `
            -nr:false -nologo
        if ($LASTEXITCODE -ne 0) {
            throw "Native AOT publish failed with exit code $LASTEXITCODE."
        }
    }
    finally {
        Set-Location $publishLocation
    }

    $managedCliPath = (Get-Command wordcli -ErrorAction Stop).Source
    $toolsDirectory = Split-Path -Parent $managedCliPath
    $managedBaseDirectory = Join-Path $toolsDirectory ".store\wordmcp.cli\$Version\wordmcp.cli\$Version\tools\net9.0\any"
    if (-not (Test-Path (Join-Path $managedBaseDirectory 'wordcli.dll'))) {
        throw "Could not locate the installed CLI files at '$managedBaseDirectory'."
    }

    Copy-Item (Join-Path $nativePublishDirectory 'wordcli-fast.exe') `
        (Join-Path $toolsDirectory 'wordcli-fast.exe') -Force
    Write-Host "Installed WordMcp.CLI and WordMcp.McpServer $Version, plus wordcli-fast, from this checkout."
}
finally {
    Pop-Location
    if (Test-Path $stagingDirectory) {
        Remove-Item $stagingDirectory -Recurse -Force
    }
}
