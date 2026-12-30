param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

python tools/validate_exams.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$options = @()
if ($env:MOS_BUILD_ROOT) { $options += @("--artifacts-path", $env:MOS_BUILD_ROOT) }
if ($env:MOS_BUILD_VERSION) { $options += "-p:Version=$env:MOS_BUILD_VERSION" }

$timer = [Diagnostics.Stopwatch]::StartNew()
foreach ($project in "MosTrainer", "MosTrainer.Legacy") {
    dotnet build "$project/$project.csproj" -c $Configuration @options
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
Write-Host ("Modern + legacy including restore: {0:N1} s (target < 180 s)" -f $timer.Elapsed.TotalSeconds)
