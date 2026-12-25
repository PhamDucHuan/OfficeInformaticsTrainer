$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
public static class MosLiveWordDocuments {
  [DllImport("ole32.dll")] static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable table);
  [DllImport("ole32.dll")] static extern int CreateBindCtx(int reserved, out IBindCtx context);
  public static object[] Read() {
    var result = new List<object>();
    IRunningObjectTable table; IBindCtx context;
    Marshal.ThrowExceptionForHR(GetRunningObjectTable(0, out table));
    Marshal.ThrowExceptionForHR(CreateBindCtx(0, out context));
    IEnumMoniker all; table.EnumRunning(out all); var one = new IMoniker[1];
    while (all.Next(1, one, IntPtr.Zero) == 0) {
      try {
        string name; one[0].GetDisplayName(context, null, out name);
        if (name.IndexOf("MOS Trainer", StringComparison.OrdinalIgnoreCase) < 0 || name.IndexOf("mos-2019-word-", StringComparison.OrdinalIgnoreCase) < 0) continue;
        object doc; table.GetObject(one[0], out doc); if (doc != null) result.Add(doc);
      } catch { }
    }
    return result.ToArray();
  }
}
'@
$taskDocuments = @([MosLiveWordDocuments]::Read())
try {
    $taskWord = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    for ($taskIndex = 1; $taskIndex -le $taskWord.Documents.Count; $taskIndex++) {
        $taskDocuments += $taskWord.Documents.Item($taskIndex)
    }
} catch { }
$taskRows = @()
$taskSeen = @{}
foreach ($taskDoc in $taskDocuments) {
    try {
        $taskPath = [string]$taskDoc.FullName
        if ($taskPath -notlike '*MOS Trainer*mos-2019-word-*' -or $taskSeen.ContainsKey($taskPath)) { continue }
        $taskSeen[$taskPath] = $true
        $taskHash = [Security.Cryptography.SHA256]::Create()
        $taskDigest = [Convert]::ToBase64String($taskHash.ComputeHash([Text.Encoding]::UTF8.GetBytes([string]$taskDoc.Content.Text)))
        $taskHeaders = @()
        for ($taskIndex = 1; $taskIndex -le $taskDoc.Tables.Count; $taskIndex++) {
            $taskHeaders += [int]$taskDoc.Tables.Item($taskIndex).Rows.Item(1).HeadingFormat
        }
        $taskRows += [PSCustomObject]@{Path=$taskPath;Saved=[bool]$taskDoc.Saved;TextHash=$taskDigest;TableHeaders=$taskHeaders}
    } catch { }
}
$taskRows | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath 'D:\UNITY\MOS\artifacts\save-project\user-word-before.json' -Encoding UTF8
$taskRows | ConvertTo-Json -Depth 6
$taskApp = Get-Process -Id 10144 -ErrorAction SilentlyContinue
for ($taskAttempt = 0; $taskApp -and $taskAttempt -lt 3; $taskAttempt++) {
    $taskApp.Refresh()
    if ($taskApp.Path -ne 'D:\UNITY\MOS\MosTrainer\bin\Debug\net8.0-windows\MosTrainer.exe' -or $taskApp.MainWindowTitle -notmatch '^MOS Trainer' -or $taskApp.MainWindowTitle -notmatch '2019|CNTT') {
        throw 'Unexpected app state; nothing was force-closed.'
    }
    Write-Output ('Closing own app window: ' + $taskApp.MainWindowTitle)
    if (-not $taskApp.CloseMainWindow()) { throw 'App did not accept close request.' }
    if ($taskApp.WaitForExit(1000)) { $taskApp = $null; break }
    Start-Sleep -Milliseconds 250
}
if ($taskApp -and -not $taskApp.HasExited) { throw 'App is still open; no process was killed.' }
$taskAfter = @()
foreach ($taskDoc in $taskDocuments) {
    try {
        $taskPath = [string]$taskDoc.FullName
        if ($taskPath -notlike '*MOS Trainer*mos-2019-word-*') { continue }
        $taskHash = [Security.Cryptography.SHA256]::Create()
        $taskDigest = [Convert]::ToBase64String($taskHash.ComputeHash([Text.Encoding]::UTF8.GetBytes([string]$taskDoc.Content.Text)))
        $taskAfter += [PSCustomObject]@{Path=$taskPath;Saved=[bool]$taskDoc.Saved;TextHash=$taskDigest}
    } catch { }
}
$taskAfter | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath 'D:\UNITY\MOS\artifacts\save-project\user-word-after.json' -Encoding UTF8
'MOS Trainer closed for update; Word documents were not saved or closed.'
