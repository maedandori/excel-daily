$ErrorActionPreference='Stop'
$source=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot '../scripts/update_excel.ps1')
$tokens=$null;$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw ($errors|Out-String)}
foreach($must in @(
 'key=''Stop'';label=''停止''','ExcelDaily managed stop badge',
 'if($kind -eq ''stop'' -or $kind -eq ''sample'')','api_stop_count=','$script:StopEntries=@()',
 'SetScheduleBadges $sheet $machineCol $emptyRow $e $cfg'
)){
 if(-not $source.Contains($must)){throw "Missing Stop shape contract: $must"}
}
foreach($name in @('MachineId','GetScheduleRecoveryIdentity','GetScheduleRecoveryShift','FindRenumberedElapsedSlot','FindExistingSlot','GetScheduleBadgeLayout')){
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

# Sample shapes use the same slot geometry, but never adopt mold/stop rows.
$trial=[pscustomobject]@{id='18:sample:000:2';kind='sample';machine='18';time='20:50'}
$sheet.Cells['AN13']='18';$sheet.Cells['AO13']='20:50'
$trialAt=[datetime]'2026-12-10T20:42:00'
$trialNow=[datetime]'2026-12-10T19:00:00'
if((FindExistingSlot $sheet $cfg $trial @{} $book 7 2 12 @($trial) $trialNow $trialAt $false) -ne -1){throw 'Manual mold cannot be adopted as sample'}
$script:StoredShapes['ExcelDaily_SampleBadge_AN_13']=[pscustomobject]@{
 AlternativeText='ExcelDaily managed sample badge';Title=$trial.id+' | サンプル'}
if((FindExistingSlot $sheet $cfg $trial @{} $book 7 2 12 @($trial) $trialNow $trialAt $false) -ne 13){throw 'Sample stable identity was not recovered'}
$trialMold=[pscustomobject]@{id='normal';kind='mold';machine='18';time='20:50'}
if((FindExistingSlot $sheet $cfg $trialMold @{} $book 7 2 12 @($trialMold) $trialNow $trialAt $false) -ne 0){throw 'Sample must not be adopted as mold'}
$fn=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'TestSampleCancellation'},$true)
if(!$fn){throw 'Missing safe cancellation predicate'}
Invoke-Expression $fn.Extent.Text
$entry=@{machine='18';work_date='2026-12-10';scheduled_at='2026-12-10T20:42:00'}
$scope=@([pscustomobject]@{machine='18';from='2026-12-10 01:00:00';to='2026-12-15 14:47:00'})
if(-not (TestSampleCancellation $entry '2026-12-10' $trial.id @{} $scope $trialNow)){throw 'Covered future cancelled sample should be removable'}
if(TestSampleCancellation $entry '2026-12-09' $trial.id @{} $scope $trialNow){throw 'Wrong work date may not delete sample'}
if(TestSampleCancellation $entry '2026-12-10' $trial.id @{} @() $trialNow){throw 'Missing coverage may not delete sample'}
if(TestSampleCancellation $entry '2026-12-10' $trial.id @{} $scope ([datetime]'2026-12-10T22:00:00')){throw 'Past sample may not be deleted'}
$liveIds=@{};$liveIds[$trial.id]=$true
if(TestSampleCancellation $entry '2026-12-10' $trial.id $liveIds $scope $trialNow){throw 'Live sample may not be deleted'}
foreach($must in @('ExcelDaily managed sample badge','api_sample_count=','added_sample=','$samplePrefix','RemoveCancelledSampleRows','key=''Sample'';label=''サンプル''')){
 if(-not $source.Contains($must)){throw "Missing sample contract: $must"}
}
Write-Output 'EXCEL_SAMPLE_SHAPE_CONTRACT_OK'

# Combined events are ordinary mold rows with an independently identified badge.
$fn=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'GetSampleBadgeId'},$true)
if(!$fn){throw 'Missing combined sample badge resolver'}
Invoke-Expression $fn.Extent.Text
$combined=[pscustomobject]@{id='18:mold:000:2';kind='mold';machine='18';time='20:50';sample_id=$trial.id}
if((GetSampleBadgeId $combined) -ne $trial.id){throw 'Combined mold must keep stable sample badge identity'}
if((GetSampleBadgeId $trial) -ne $trial.id){throw 'Standalone sample identity changed'}
if((GetSampleBadgeId $trialMold) -ne ''){throw 'Normal mold must not render sample badge'}
if((FindExistingSlot $sheet $cfg $combined @{} $book 7 2 12 @($combined) $trialNow $trialAt $false) -ne 13){throw 'Combined mold must reuse exact standalone sample row'}
$sheet.Cells['AN15']='18';$sheet.Cells['AO15']='22:50'
if((FindExistingSlot $sheet $cfg $combined @{} $book 7 2 12 @($combined) $trialNow $trialAt $false) -ne -1){throw 'Ambiguous pre-existing mold/sample rows must remain protected'}
foreach($must in @('GetSampleBadgeId $event','GetSampleBadgeId $e','$sampleIds[[string]$e.sample_id]=$true','$oldSampleKey')){
 if(-not $source.Contains($must)){throw "Missing combined sample contract: $must"}
}
Write-Output 'EXCEL_COMBINED_MOLD_SAMPLE_CONTRACT_OK'
