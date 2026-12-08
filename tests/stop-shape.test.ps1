$ErrorActionPreference='Stop'
$source=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot '../scripts/update_excel.ps1')
$tokens=$null;$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw ($errors|Out-String)}
foreach($must in @(
 'key=''Stop'';label=''停止''','ExcelDaily managed stop badge',
 'if($kind -eq ''stop'')','api_stop_count=','$script:StopEntries=@()',
 'SetScheduleBadges $sheet $machineCol $emptyRow $e $cfg'
)){
 if(-not $source.Contains($must)){throw "Missing Stop shape contract: $must"}
}
foreach($name in @('MachineId','FindExistingSlot','GetScheduleBadgeLayout')){
 $fn=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name},$true)
 if(!$fn){throw "Function missing: $name"}
 Invoke-Expression $fn.Extent.Text
}
function CellValue($sheet,$column,$row){return [string]$sheet.Cells["$column$row"]}
function ExcelTimeText($sheet,$column,$row){return [string]$sheet.Cells["$column$row"]}
function EventTime($event){return [string]$event.time}
$script:StoredShapes=@{}
$shapes=New-Object PSObject
$shapes|Add-Member -MemberType ScriptMethod -Name Item -Value {
 param($name)
 if($script:StoredShapes.ContainsKey($name)){return $script:StoredShapes[$name]}
 throw "No such shape $name"
}
$sheet=[pscustomobject]@{Name='1班　夜勤 ';Shapes=$shapes;Cells=@{}}
$book=[pscustomobject]@{FullName='C:\excel-daily-test.xlsx'}
$cfg=[pscustomobject]@{columns=[pscustomobject]@{
 mold_machine='AN';mold_time='AO';color_machine='AR';color_time='AS'}}
$stop=[pscustomobject]@{id='5:stop:K0072306:2';kind='stop';machine='5';time='05:00'}
$mold=[pscustomobject]@{id='K0071783';kind='mold';machine='5';time='05:00'}
$now=[datetime]'2026-12-09T04:00:00'
$planned=[datetime]'2026-12-09T05:00:00'
$state=@{}
if((FindExistingSlot $sheet $cfg $stop $state $book 7 2 12 @($stop) $now $planned $false) -ne 0){throw 'Empty stop must be insertable'}
$sheet.Cells['AN9']='5';$sheet.Cells['AO9']='05:00'
if((FindExistingSlot $sheet $cfg $stop $state $book 7 2 12 @($stop) $now $planned $false) -ne -1){throw 'Manual mold row may never be adopted as stop'}
$script:StoredShapes['ExcelDaily_StopBadge_AN_9']=[pscustomobject]@{
 AlternativeText='ExcelDaily managed stop badge';Title=$stop.id+' | 17号機待ち'}
if((FindExistingSlot $sheet $cfg $stop $state $book 7 2 12 @($stop) $now $planned $false) -ne 9){throw 'Managed stop must be reused after ID-state loss'}
if((FindExistingSlot $sheet $cfg $mold $state $book 7 2 12 @($mold) $now $planned $false) -ne 0){throw 'Managed stop must not become an unrelated mold change'}
$sheet.Cells['AN11']='5';$sheet.Cells['AO11']='06:00'
$script:StoredShapes['ExcelDaily_StopBadge_AN_11']=[pscustomobject]@{
 AlternativeText='ExcelDaily managed stop badge';Title='5:stop:OTHER | another stop'}
if((FindExistingSlot $sheet $cfg $stop $state $book 7 2 12 @($stop) $now $planned $false) -ne 9){throw 'Other stop identity must be ignored'}
$script:StoredShapes['ExcelDaily_StopBadge_AN_11'].Title=$stop.id+' | duplicate'
if((FindExistingSlot $sheet $cfg $stop $state $book 7 2 12 @($stop) $now $planned $false) -ne -1){throw 'Duplicate stop identity must fail closed'}
$layout=GetScheduleBadgeLayout 66 24 20 1
if($null -eq $layout -or $layout.width -lt 14){throw 'Full 停止 badge must fit a normal Excel machine cell'}
Write-Output 'EXCEL_STOP_SHAPE_CONTRACT_OK'
