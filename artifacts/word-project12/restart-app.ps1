$ErrorActionPreference = 'Stop'
$taskBefore = Get-Content -Encoding UTF8 -LiteralPath 'D:\UNITY\MOS\artifacts\word-project12\user-documents-before.json' -Raw | ConvertFrom-Json
$taskCurrent = @()
try {
    $taskWord = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    for ($taskIndex = 1; $taskIndex -le $taskWord.Documents.Count; $taskIndex++) {
        $taskDoc = $taskWord.Documents.Item($taskIndex)
        $taskPath = [string]$taskDoc.FullName
        if ($taskPath -like '*MOS Trainer*mos-2019-word*') {
            $taskCurrent += [PSCustomObject]@{
                Path = $taskPath
                Saved = [bool]$taskDoc.Saved
                Active = ([string]$taskWord.ActiveDocument.FullName -eq $taskPath)
            }
        }
    }
} catch {
    Write-Output 'The running Word instance is not accessible; its files remain untouched.'
}
$taskCurrent | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath 'D:\UNITY\MOS\artifacts\word-project12\user-documents-after.json' -Encoding UTF8
$taskPreserved = @($taskCurrent | Where-Object { $_.Path -eq $taskBefore.Path -and $_.Saved -eq $taskBefore.Saved }).Count -eq 1
$taskResume = $taskCurrent | Where-Object { $_.Active } | Select-Object -First 1
if (-not $taskResume) { $taskResume = $taskBefore }
$taskArguments = @('--program', 'mos', '--office-version', '2019')
if ($taskResume -and (Test-Path -LiteralPath $taskResume.Path)) {
    $taskMatch = [regex]::Match($taskResume.Path, 'mos-2019-word-practice-\d{2}')
    if ($taskMatch.Success) {
        $taskArguments += @('--resume-exam', $taskMatch.Value, '--resume-document', ('"' + $taskResume.Path + '"'))
    }
}
$taskExe = 'D:\UNITY\MOS\MosTrainer\bin\Debug\net8.0-windows\MosTrainer.exe'
$taskApp = Start-Process -FilePath $taskExe -ArgumentList $taskArguments -WindowStyle Normal -PassThru
$null = $taskApp.WaitForInputIdle(10000)
for ($taskIndex = 0; $taskIndex -lt 20; $taskIndex++) {
    $taskApp.Refresh()
    if ($taskApp.MainWindowTitle) { break }
    Start-Sleep -Milliseconds 200
}
[PSCustomObject]@{
    AppId = $taskApp.Id
    Title = $taskApp.MainWindowTitle
    Responding = $taskApp.Responding
    ExistingWordStatePreserved = $taskPreserved
    ResumePath = $taskResume.Path
} | ConvertTo-Json -Depth 4
