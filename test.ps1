param(
    [switch]$Office
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

python tools/validate_exams.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$projects = @(
    "tools/MosMockGroupTests/MosMockGroupTests.csproj",
    "tools/MosCriteriaTests/MosCriteriaTests.csproj"
)

foreach ($project in $projects) {
    Write-Host "Running $project"
    if ($Office -and $project -eq "tools/MosCriteriaTests/MosCriteriaTests.csproj") {
        dotnet run --project $project -- $root --office
    } else {
        dotnet run --project $project -- $root
    }
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
