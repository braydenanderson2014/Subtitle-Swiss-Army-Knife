$ErrorActionPreference = "Stop"
$installerPath = Join-Path $PSScriptRoot "..\install_all_windows.ps1"
$tokens = $null
$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($installerPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
foreach ($name in @("Install-AeneasPackage", "Install-OfficialVideoTool", "Install-OptionalSystemTool")) {
    $definition = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
    }, $true)
    if (-not $definition) { throw "Missing installer function $name" }
    Invoke-Expression $definition.Extent.Text
}

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

$testRoot = Join-Path ([IO.Path]::GetTempPath()) ("subtitle-installer-tests-" + [guid]::NewGuid().ToString("N"))
$originalTemp = $env:TEMP
$originalCew = [Environment]::GetEnvironmentVariable("AENEAS_WITH_CEW", "Process")
New-Item -ItemType Directory -Path $testRoot | Out-Null
try {
    $scriptDir = $testRoot
    $env:TEMP = $testRoot
    $script:installCalls = @()
    $script:prerequisiteExit = 0
    $script:probeExit = 0
    $script:throwBuild = $false
    function Invoke-PipInstall {
        param($PythonExe, $Packages, $ExtraArgs)
        $script:installCalls += @{ python = $PythonExe; packages = $Packages; extra = $ExtraArgs; cew = $env:AENEAS_WITH_CEW }
        if ($Packages -contains "aeneas") {
            if ($script:throwBuild) { throw "Simulated build exception" }
            return 0
        }
        return $script:prerequisiteExit
    }
    function Test-Python {
        $global:LASTEXITCODE = $script:probeExit
        "Simulated dependency probe"
    }

    $env:AENEAS_WITH_CEW = "preserved"
    $exitCode = Install-AeneasPackage -PythonExe "Test-Python" -DisableCew $true
    Assert-True ($exitCode -eq 0 -and $script:installCalls.Count -eq 2) "Aeneas did not install prerequisites before the build."
    Assert-True ($script:installCalls[0].packages -contains "numpy>=1.26,<2") "Missing Aeneas NumPy constraint."
    Assert-True ($script:installCalls[0].packages -contains "setuptools>=65.5,<70" -and $script:installCalls[0].packages -contains "wheel>=0.45,<0.46") "Missing compatible legacy build-tool constraints."
    Assert-True ($script:installCalls[1].extra -contains "--no-build-isolation") "Aeneas build was isolated."
    Assert-True ($script:installCalls[1].python -eq "Test-Python") "Aeneas used a different interpreter."
    Assert-True ($script:installCalls[1].cew -eq "False" -and $env:AENEAS_WITH_CEW -eq "preserved") "CEW environment was not scoped to the build."

    $script:installCalls = @()
    $script:prerequisiteExit = 9
    $exitCode = Install-AeneasPackage -PythonExe "Test-Python" -WarningAction SilentlyContinue
    Assert-True ($exitCode -eq 9 -and $script:installCalls.Count -eq 1) "Failed prerequisites did not prevent the build."
    $script:prerequisiteExit = 0
    $script:installCalls = @()
    $script:probeExit = 3
    $exitCode = Install-AeneasPackage -PythonExe "Test-Python" -WarningAction SilentlyContinue
    Assert-True ($exitCode -eq 3 -and $script:installCalls.Count -eq 1) "Failed dependency probe did not prevent the build."
    $script:probeExit = 0
    $script:throwBuild = $true
    try { $null = Install-AeneasPackage -PythonExe "Test-Python" -DisableCew $true } catch {
        Assert-True ($_.Exception.Message -eq "Simulated build exception") "Unexpected build exception."
    }
    Assert-True ($env:AENEAS_WITH_CEW -eq "preserved") "CEW environment leaked after a build exception."

    $fixture = Join-Path $testRoot "fixture"
    [IO.File]::WriteAllText($fixture, "verified fixture")
    $script:expectedHash = (Get-FileHash $fixture -Algorithm SHA256).Hash
    $script:badHash = $false
    $script:installerExit = 0
    $script:launched = 0
    $script:requests = @()
    function Invoke-RestMethod {
        return @{ assets = @(
            @{ name = "HandBrakeCLI-9.9.9-win-x86_64.zip"; digest = "sha256:$script:expectedHash"; browser_download_url = "https://github.com/HandBrake/HandBrake/releases/download/9.9.9/HandBrakeCLI-9.9.9-win-x86_64.zip" }
            @{ name = "HandBrakeCLI-9.9.9-win-aarch64.zip"; digest = "sha256:$script:expectedHash"; browser_download_url = "https://github.com/HandBrake/HandBrake/releases/download/9.9.9/HandBrakeCLI-9.9.9-win-aarch64.zip" }
        ) }
    }
    function Invoke-WebRequest {
        param($Uri, $OutFile, [switch]$UseBasicParsing)
        $script:requests += [string]$Uri
        if ($OutFile) {
            [IO.File]::WriteAllText($OutFile, $(if ($script:badHash) { "tampered" } else { "verified fixture" }))
        } elseif ([string]$Uri -like "*makemkv-sha-*") {
            return @{ Content = "$script:expectedHash  Setup_MakeMKV_v9.8.7.exe`n" }
        } else {
            return @{ Links = @(@{ href = "https://download.makemkv.com/download/Setup_MakeMKV_v9.8.7.exe" }) }
        }
    }
    function Expand-Archive {
        param($LiteralPath, $DestinationPath, [switch]$Force)
        New-Item -ItemType Directory -Path $DestinationPath -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $DestinationPath "HandBrakeCLI.exe"), "fixture")
    }
    function Test-IsAdministrator { return $false }
    function Start-Process {
        param($FilePath, $ArgumentList, $Verb, [switch]$Wait, [switch]$PassThru)
        Assert-True ($Verb -eq "RunAs" -and $ArgumentList -contains "/S") "MakeMKV did not request elevation for its silent installer."
        $script:launched++
        return @{ ExitCode = $script:installerExit }
    }

    $ok = Install-OfficialVideoTool -PackageId "HandBrake.HandBrake.CLI"
    Assert-True ($ok -and (Test-Path (Join-Path $testRoot "tools\HandBrakeCLI\HandBrakeCLI.exe"))) "HandBrake was not extracted into the detected app-local path."
    $ok = Install-OfficialVideoTool -PackageId "GuinpinSoft.MakeMKV"
    Assert-True ($ok -and $script:launched -eq 1) "MakeMKV official installer did not run."
    Assert-True ($script:requests -contains "https://download.makemkv.com/download/makemkv-sha-9.8.7.txt") "MakeMKV checksum version did not follow the current download link."
    $script:badHash = $true
    $ok = Install-OfficialVideoTool -PackageId "GuinpinSoft.MakeMKV" -WarningAction SilentlyContinue
    Assert-True (-not $ok -and $script:launched -eq 1) "A checksum mismatch allowed execution."
    Assert-True (@(Get-ChildItem $testRoot -Filter "subtitle-*").Count -eq 0) "Downloaded files leaked after failure."
    $script:badHash = $false
    $script:installerExit = 7
    $ok = Install-OfficialVideoTool -PackageId "GuinpinSoft.MakeMKV" -WarningAction SilentlyContinue
    Assert-True (-not $ok) "A failed MakeMKV installer was reported as successful."

    function Test-CommandAvailable { return $true }
    function Install-WithWingetId { return $false }
    function Install-OfficialVideoTool { return $true }
    $result = Install-OptionalSystemTool -DisplayName "HandBrakeCLI" -WingetId "HandBrake.HandBrake.CLI" -Method "winget"
    Assert-True ($result.success -and $result.install_method -eq "portable" -and $result.attempted -contains "official-download") "Explicit winget failure did not use the official fallback."
    $result = Install-OptionalSystemTool -DisplayName "MakeMKV" -WingetId "GuinpinSoft.MakeMKV" -Method "winget"
    Assert-True ($result.success -and $result.install_method -eq "manual") "Official MakeMKV install method was not tracked."
    "PASS: installer parsing, Aeneas prerequisites/isolation/environment, official downloads/checksums/failures, and winget fallback."
} finally {
    $env:TEMP = $originalTemp
    [Environment]::SetEnvironmentVariable("AENEAS_WITH_CEW", $originalCew, "Process")
    Remove-Item -LiteralPath $testRoot -Recurse -Force
}
