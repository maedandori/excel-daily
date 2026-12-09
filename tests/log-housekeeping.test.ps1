$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/update_safety.ps1')
$dir=Join-Path ([IO.Path]::GetTempPath()) ('ed-log-test-'+[guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $dir|Out-Null
try {
 $p=Join-Path $dir 'excel-daily-updater.log'
 $old=('old diagnostic' + [char]10) * 200000
 [IO.File]::WriteAllText($p,$old+'latest diagnostic'+[char]10)
 [IO.File]::WriteAllText((Join-Path $dir 'settings.json'),'preserve')
 Write-ExcelDailyBoundedUpdateLog -Root $dir -Message 'NEW_UPDATE'
 if((Get-Item -LiteralPath $p).Length -gt 2MB){throw 'Updater log limit exceeded'}
 $s=[IO.File]::ReadAllText($p)
 if(!$s.Contains('latest diagnostic') -or !$s.Contains('NEW_UPDATE')){throw 'Recent diagnostics lost'}
 if([IO.File]::ReadAllText((Join-Path $dir 'settings.json')) -ne 'preserve'){throw 'Settings changed'}
 $held=[IO.File]::Open(($p+'.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::Write,[IO.FileShare]::None)
 try {Write-ExcelDailyBoundedUpdateLog -Root $dir -Message 'LOCKED';if([IO.File]::ReadAllText($p) -ne $s){throw 'Concurrent writer ignored lock'}}finally{$held.Dispose()}
 Write-Host 'EXCEL_DAILY_LOG_HOUSEKEEPING_OK'
}finally{Remove-Item -LiteralPath $dir -Force -Recurse}
