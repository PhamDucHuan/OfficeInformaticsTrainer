param(
    [switch]$Office
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

python tools/validate_exams.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
python -B tools/Mos2016Import/criteria.py --check
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$projects = @(
    "tools/DesktopStabilityTests/DesktopStabilityTests.csproj",
    "tools/Mos2016GradingTests/Mos2016GradingTests.csproj",
    "tools/MosMockGroupTests/MosMockGroupTests.csproj",
    "tools/MosCriteriaTests/MosCriteriaTests.csproj",
    "tools/ReviewUiTests/ReviewUiTests.csproj"
)

foreach ($project in $projects) {
    Write-Host "Running $project"
    $testArgs = @($root)
    if ($Office -and $project -in @("tools/MosCriteriaTests/MosCriteriaTests.csproj", "tools/Mos2016GradingTests/Mos2016GradingTests.csproj")) {
        $testArgs += "--office"
    }
    if ($env:MOS_BUILD_ROOT) {
        $name = [IO.Path]::GetFileNameWithoutExtension($project)
        dotnet build $project -c Release --artifacts-path $env:MOS_BUILD_ROOT
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
        dotnet "$env:MOS_BUILD_ROOT/bin/$name/release/$name.dll" @testArgs
    } else {
        dotnet run --project $project -- @testArgs
    }
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

python -B tools/test_release.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
