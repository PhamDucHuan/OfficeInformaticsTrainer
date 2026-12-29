param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

python tools/validate_exams.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

dotnet restore MosTrainer/MosTrainer.csproj
dotnet build MosTrainer/MosTrainer.csproj -c $Configuration --no-restore
dotnet restore MosTrainer.Legacy/MosTrainer.Legacy.csproj
dotnet build MosTrainer.Legacy/MosTrainer.Legacy.csproj -c $Configuration --no-restore
