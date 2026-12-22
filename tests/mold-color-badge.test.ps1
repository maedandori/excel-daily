$ErrorActionPreference='Stop'
$source=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot '../scripts/update_excel.ps1')
foreach($pattern in @('function SetScheduleBadges','color_changed','ExcelDaily managed color badge','ExcelDaily managed drying badge','Shapes.AddShape','Placement=1','HorizontalAlignment=-4131','HorizontalAlignment=-4108','SetScheduleBadges \$sheet \$machineCol \$row','SetScheduleBadges \$sheet \$machineCol \$adopt','SetScheduleBadges \$sheet \$machineCol \$emptyRow')){
 if($source -notmatch $pattern){throw "Missing badge contract: $pattern"}
}
if($source -notmatch 'UpdateDryingTable -sheet'){throw 'Drying table must be written'}
Write-Output 'COLOR_BADGE_CONTRACT_OK'

# Extract the pure planner from the actual production script.
$tokens=$null;$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw ($errors|Out-String)}
$fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'PlanPendingScheduleOrder'},$true)
if(!$fn){throw 'Missing pending schedule planner'}
Invoke-Expression $fn.Extent.Text
$pending=@(
 @{kind='color';row=9;key='10';when=[datetime]'2026-11-25T10:00:00'},
 @{kind='color';row=11;key='11';when=[datetime]'2026-11-25T09:50:00'},
 @{kind='color';row=15;key='13';when=[datetime]'2026-11-25T10:30:00'},
 @{kind='mold';row=9;key='m1';when=[datetime]'2026-11-26T00:10:00'},
 @{kind='mold';row=11;key='m2';when=[datetime]'2026-11-25T23:50:00'}
)
$plan=@(PlanPendingScheduleOrder $pending)
if($plan.Count -ne 5){throw 'Expected five placements'}
$colors=@($plan|Where-Object{$_.item.kind -eq 'color'})
$actualColorOrder=($colors|ForEach-Object{$_.item.key}) -join ','
if($actualColorOrder -ne '11,10,13'){throw "Color order must follow updated time, actual=$actualColorOrder"}
if($colors[0].destination -ne 9 -or $colors[0].item.row -ne 11 -or $colors[1].destination -ne 11 -or $colors[1].item.row -ne 9){throw 'Machines must swap their original rows'}
if((($colors|ForEach-Object{$_.destination}) -join ',') -ne '9,11,15'){throw 'Fixed row 13 must remain untouched'}
$molds=@($plan|Where-Object{$_.item.kind -eq 'mold'})
if((($molds|ForEach-Object{$_.item.key}) -join ',') -ne 'm2,m1'){throw 'Night order must use full date and time'}
$tied=@(PlanPendingScheduleOrder @(
 @{kind='color';row=11;key='b';when=[datetime]'2026-11-25T10:00:00'},
 @{kind='color';row=9;key='a';when=[datetime]'2026-11-25T10:00:00'}
))
if((($tied|ForEach-Object{$_.item.key}) -join ',') -ne 'a,b'){throw 'Equal times must retain row order'}
$duplicates=@(PlanPendingScheduleOrder @(
 @{kind='color';row=9;key='a';when=[datetime]'2026-11-25T10:00:00'},
 @{kind='color';row=9;key='b';when=[datetime]'2026-11-25T09:50:00'}
))
if($duplicates.Count){throw 'Ambiguous row identities must not move'}
Write-Output 'PENDING_ORDER_TESTS_OK'

# Simulate machine-6 with missing/stale metadata, without installed Excel.
foreach($name in @('MachineId','TimeStillPending','GetScheduleRecoveryIdentity','GetScheduleRecoveryShift','FindRenumberedElapsedSlot','FindExistingSlot','SetScheduleRowIdentity','CanAppendScheduleEvent','CanRefreshTrackedTime')){
 $fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
 if(!$fn){throw "Missing $name"}
 Invoke-Expression $fn.Extent.Text
}
function CellValue($sheet,$column,$row){return [string]$sheet["$column$row"]}
function ExcelTimeText($sheet,$column,$row){return [string]$sheet["$column$row"]}
function EventTime($event){return [string]$event.time}
$cfg=[pscustomobject]@{columns=[pscustomobject]@{mold_machine='AN';mold_time='AO';color_machine='AR';color_time='AS';color_before='AU';color_after='AW'}}
$book=[pscustomobject]@{FullName='C:\test.xlsx'}
$sheet=@{Name='day';AN9='06';AO9='10:00'}
$event=[pscustomobject]@{id='new';kind='mold';machine='6';time='9:50'}
$now=[datetime]'2026-11-25T08:00:00'
$when=[datetime]'2026-11-25T09:50:00'
$prefix="$($book.FullName)|$($sheet.Name)|mold|"
$state=@{}
if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne 9){throw 'Machine 6 must reuse untracked existing row'}
$state[$prefix+'old']=@{row=9;scheduled_at='2026-11-25T10:00:00'}
if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne 9){throw 'Machine 6 must reuse stale pending ID'}
SetScheduleRowIdentity $state ($prefix+'new') $prefix 9 '2026-11-25T09:50:00'
if($state.Count -ne 1 -or $state.ContainsKey($prefix+'old') -or $state[$prefix+'new'].row -ne 9){throw 'Stale identity must be replaced'}
$state=@{}
$sheet.AO9='07:00'
if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne -1){throw 'Past unknown row must not cause duplicate append'}
$sheet.AO9='09:50'
if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne 9){throw 'Rounded hour with leading zero must match'}
$other=[pscustomobject]@{id='other';kind='mold';machine='6';time='12:00'}
$state[$prefix+'other']=@{row=9;scheduled_at='2026-11-25T12:00:00'}
if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event,$other) $now $when $false) -ne 0){throw 'Distinct scheduled order remains eligible for a separate row'}
if($source -match 'if \(\$TimeOnly -and -not \$previous\)'){throw 'Time-only must recover missing row identity'}
Write-Output 'ROW_IDENTITY_RECOVERY_TESTS_OK'

# Machine 14: an elapsed 04:00 row is still unfinished and the current
# order was renumbered by MICS, with the new ETA rounded to 07:20.
. (Join-Path $PSScriptRoot '../scripts/round_time.ps1')
function ExcelCell($sheet,$column,$row){
    return [pscustomobject]@{Row=$row;Column=$column;HasFormula=$false}
}
$sheet=@{Name='night';AN9='14';AO9='04:00';AR11='14';AS11='04:00';AU11='白';AW11='黒'}
$now=[datetime]'2026-12-23T06:45:00'
$when=[datetime]'2026-12-23T07:15:00'
foreach($kind in @('mold','color')){
    $row=if($kind -eq 'mold'){9}else{11}
    $timeColumn=if($kind -eq 'mold'){'AO9'}else{'AS11'}
    $prefix="$($book.FullName)|night|$kind|"
    $oldId="14:${kind}:K123:2:TOOL:M14"
    $newId="14:${kind}:K123:5:TOOL:M14"
    $event=[pscustomobject]@{id=$newId;kind=$kind;machine='14';time='07:20';scheduled_at=$when.ToString('s');completed=$false;color_before='白';color_after='黒'}
    $state=@{}
    $state[$prefix+$oldId]=@{row=$row;scheduled_at='2026-12-23T04:00:00'}
    if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne $row){throw "Machine 14 $kind renumbered elapsed row must be reused"}
    $sheet[$timeColumn]='04:10'
    if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne -1){throw 'Manually changed time must remain protected'}
    $sheet[$timeColumn]='04:00'
    $duplicate=[pscustomobject]@{id="14:${kind}:K123:6:TOOL:M14";kind=$kind;machine='14';time='07:25'}
    if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event,$duplicate) $now $when $false) -ne -1){throw 'Repeated order identities must not be guessed'}
    $event.id="14:${kind}:OTHER:5:TOOL:M14"
    if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne -1){throw 'Different elapsed order must remain protected'}
    $event.id=$newId
    $event.completed=$true
    if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now $when $false) -ne -1){throw 'Completed event must remain protected'}
    $event.completed=$false
    if((FindExistingSlot $sheet $cfg $event $state $book 9 2 12 @($event) $now ([datetime]'2026-12-23T08:00:00') $false) -ne -1){throw 'Other shift must not overwrite prior shift'}
    SetScheduleRowIdentity $state ($prefix+$newId) $prefix $row ($when.ToString('s'))
    if($state.Count -ne 1 -or $state.ContainsKey($prefix+$oldId)){throw 'Old identity must be replaced without duplicates'}
}
if($source -notmatch 'if\(TestScheduleRowMarked \$sheet \$machineCol \$timeCol \$adopt\)'){throw 'Recovered row must still honor completion marks'}
if((GetScheduleRecoveryShift ([datetime]'2026-12-22T23:50:00')) -ne (GetScheduleRecoveryShift ([datetime]'2026-12-23T07:15:00'))){throw 'Night shift crosses midnight'}
if((GetScheduleRecoveryShift ([datetime]'2026-12-23T09:00:00')) -ne (GetScheduleRecoveryShift ([datetime]'2026-12-23T18:30:00'))){throw 'Same daytime shift'}
Write-Output 'RENUMBERED_ELAPSED_ROW_TESTS_OK'


# Verify badge geometry for one, two and three tags, including narrow cells.
$fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'GetScheduleBadgeLayout'},$true)
if(!$fn){throw 'Missing vertical badge layout'}
Invoke-Expression $fn.Extent.Text
foreach($n in 1..3){
 $layout=GetScheduleBadgeLayout 55 32 20 $n
 if($null -eq $layout){throw "Layout missing for $n badges"}
 if($layout.left -lt 20 -or $layout.left+$layout.width -gt 55){throw 'Machine number must stay visible'}
 if($layout.top -lt 0 -or $layout.top+($n-1)*$layout.step+$layout.height -gt 32){throw 'Badges must fit in row'}
 if($layout.step -le $layout.height){throw 'Vertical badges overlap'}
 if($layout.width -ne 33){throw 'Multiple badges must use the same full right-column width'}
}
if($null -ne (GetScheduleBadgeLayout 24 32 20 2)){throw 'Insufficient width must not overlap machine number'}
if($null -ne (GetScheduleBadgeLayout 55 12 20 3)){throw 'Insufficient height must not overlap adjacent rows'}
if($source -notmatch '\$top\+=\$layout\.step'){throw 'Badge rendering must advance vertically'}
if($source -match '\$left\+=\$width\+1'){throw 'Horizontal stacking must be removed'}
Write-Output 'VERTICAL_BADGE_LAYOUT_TESTS_OK'

# A resize / combined badge layout failure must not delete the active drying
# shape. A worker explicitly saying drying_required=false still removes it.
& {
    foreach($name in @('SetScheduleBadges','GetSampleBadgeId')){
        $fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
        if(!$fn){throw "Missing $name"}
        Invoke-Expression $fn.Extent.Text
    }
    $TimeOnly=$false
    $badge=[pscustomobject]@{AlternativeText='ExcelDaily managed drying badge';Deleted=$false}
    $badge|Add-Member ScriptMethod Delete {$this.Deleted=$true}
    $shapes=[pscustomobject]@{Badge=$badge}
    $shapes|Add-Member ScriptMethod Item {param($name) if($name -eq 'ExcelDaily_DryingBadge_AN_9'){return $this.Badge};throw 'Missing'}
    $sheet=[pscustomobject]@{Shapes=$shapes}
    $cell=[pscustomobject]@{MergeCells=$false;Width=18;Height=10;Font=[pscustomobject]@{Size=10};HorizontalAlignment=-4131}
    function ExcelCell($sheet,$col,$row){return $cell}
    function GetScheduleDryingBadge($event,$cfg,$entries){
        if($event.drying_required){return @{key='Drying';marker='ExcelDaily managed drying badge';label='乾燥';short='乾'}}
    }
    $event=[pscustomobject]@{kind='mold';machine='14';drying_required=$true}
    SetScheduleBadges $sheet 'AN' 9 $event $cfg
    if($badge.Deleted -or $cell.HorizontalAlignment -ne -4131){throw 'Active drying badge must survive failed layout'}
    $event.drying_required=$false
    SetScheduleBadges $sheet 'AN' 9 $event $cfg
    if(!$badge.Deleted){throw 'Explicitly obsolete managed drying badge must still be removed'}
}
Write-Output 'DRYING_BADGE_LAYOUT_RECOVERY_TESTS_OK'


# Regression from company screenshot: 23:20 (finished), 03:30, 04:50, 04:00.
foreach($name in @('VisibleScheduleDate','GetVisiblePendingSchedule')){
 $fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
 if(!$fn){throw "Missing $name"}
 Invoke-Expression $fn.Extent.Text
}
function GetScheduleRowMarkInfo($sheet,$machineCol,$timeCol,$row){return [pscustomobject]@{marked=($row -eq 15);unsafe=($row -eq 15);shapes=@()}}
$sheet=@{Name='night';AR7='11';AS7='23:20';AR9='10';AS9='03:30';AR11='13';AS11='04:50';AR13='19';AS13='04:00';AR15='8';AS15='05:00'}
$state=@{}
$nightDate=[datetime]'2026-11-24'
$now=[datetime]'2026-11-25T01:32:00'
$visible=@(GetVisiblePendingSchedule $sheet $cfg $state $book 7 2 12 $nightDate 'night' $now @())
if($visible.Count -ne 4){throw "Expected four safely movable rows, got $($visible.Count)"}
$plan=@(PlanPendingScheduleOrder $visible)
$sequence=($plan|ForEach-Object{$sheet["AR$($_.item.row)"]}) -join ','
if($sequence -ne '11,10,19,13'){throw "Visible sheet order incorrect: $sequence"}
if((($plan|ForEach-Object{$_.destination}) -join ',') -ne '7,9,11,13'){throw 'Ambiguous marked row must remain fixed'}
if((VisibleScheduleDate '23:20' $nightDate 'night') -ne [datetime]'2026-11-24T23:20:00'){throw 'Night evening date wrong'}
if((VisibleScheduleDate '04:00' $nightDate 'night') -ne [datetime]'2026-11-25T04:00:00'){throw 'Night morning date wrong'}
if($source -notmatch '(?m)^MovePendingScheduleOrder \$sheet \$cfg \$state \$visiblePending'){throw 'Both refresh modes must sort visible rows'}
Write-Output 'VISIBLE_SCHEDULE_ORDER_TESTS_OK'

# Historical data is allowed only in the full data refresh, never in time-only.
$history=[pscustomobject]@{history_replay=$true;carryover=$false}
if(-not (CanAppendScheduleEvent $history $true $false)){throw 'Missing historical machine 6 must be recoverable'}
if(CanAppendScheduleEvent $history $true $true){throw 'Time-only must never append historical rows'}
if(CanAppendScheduleEvent ([pscustomobject]@{history_replay=$false}) $true $false){throw 'Unmarked legacy past event must remain protected'}
if(CanAppendScheduleEvent ([pscustomobject]@{history_replay=$true;carryover=$true}) $true $false){throw 'Do not replay cross-shift historical rows'}
if(-not (CanAppendScheduleEvent ([pscustomobject]@{}) $false $false)){throw 'Future event must remain eligible'}

# A delayed next order is still pending even if its previous tracked time passed.
$etaNow=[datetime]'2026-11-27T07:20:00'
$etaOld=@{scheduled_at='2026-11-27T07:04:00'}
$eta=[pscustomobject]@{scheduled_at='2026-11-27T08:44:00';forecast_source='cycle';completed=$false;history_replay=$false}
if(-not (CanRefreshTrackedTime $eta $false $false $true $etaOld $etaNow)){throw 'Live ETA must refresh tracked pending row after old time passes'}
if(-not (CanRefreshTrackedTime $eta $true $false $true $etaOld $etaNow)){throw 'Elapsed uncompleted tracked event must refresh time'}
$eta.completed=$true
if(CanRefreshTrackedTime $eta $false $false $true $etaOld $etaNow){throw 'Completed event must remain protected'}
$eta.completed=$false
$eta.forecast_source=''
if(-not (CanRefreshTrackedTime $eta $false $false $true $etaOld $etaNow)){throw 'Uncompleted tracked MICS event must refresh time'}
if(CanAppendScheduleEvent $eta $false $true){throw 'Time refresh must never add rows'}
if(-not $source.Contains("'&time_only=1'")){throw 'Time-only request must identify the refresh mode'}

# The reported screenshot: all times have elapsed, but position must still sort.
function GetScheduleRowMarkInfo($sheet,$machineCol,$timeCol,$row){return [pscustomobject]@{marked=($row -ne 13);unsafe=$false;shapes=@()}}
$sheet=@{Name='night';AN7='8';AO7='01:00';AN9='6';AO9='18:40';AN11='14';AO11='21:30';AN13='13';AO13='00:20'}
$nightDate=[datetime]'2026-11-26'
$now=[datetime]'2026-11-27T03:00:00'
$visible=@(GetVisiblePendingSchedule $sheet $cfg @{} $book 7 2 12 $nightDate 'night' $now @())
$plan=@(PlanPendingScheduleOrder $visible)
$actual=($plan|ForEach-Object{$sheet["AN$($_.item.row)"]}) -join ','
if($actual -ne '6,14,13,8'){throw "Chronological night order incorrect: $actual"}
if($source -notmatch '\$range\.Font\.Strikethrough=\$v\.strike' -or $source -notmatch '\$mark\.shape\.Top=\[single\]\$mark\.targetTop'){throw 'Completion marks must travel with the event'}
if($source -notmatch 'if\(TestScheduleRowMarked \$sheet \$machineCol \$timeCol \$row\)'){throw 'Tracked marked rows must retain actual time'}
Write-Output 'ELAPSED_ORDER_TESTS_OK'

# Regression: machine IDs and time serials must keep their numeric VARIANT type.
$fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'SetScheduleRawValue'},$true)
if(!$fn){throw 'Missing typed Excel value writer'}
Invoke-Expression $fn.Extent.Text
Add-Type -TypeDefinition @'
public sealed class ExcelDailyValue2Probe {
 public object Value2 { get; set; }
}
'@
$probe=New-Object ExcelDailyValue2Probe
foreach($value in @([double]6,[double](3.5/24),[double](23.5/24),'色替え','06','=1+1',$true)){
 SetScheduleRawValue $probe $value
 if($probe.Value2.GetType() -ne $value.GetType() -or $probe.Value2 -cne $value){throw 'Value2 type/value was changed'}
}
SetScheduleRawValue $probe $null
if($null -ne $probe.Value2){throw 'Null Value2 must stay null'}
if(([regex]::Matches($source,'SetScheduleRawValue \$cell \$v\.value')).Count -ne 2){throw 'Sort and rollback must both use the typed writer'}
if($source -match '\$cell\.Value2=\$v\.value'){throw 'Unsafe scalar assignment remains'}
if($source -match "\.InvokeMember\('Value2'"){throw 'Failed reflection setter was reintroduced'}
if($source -notmatch 'attemptedCells\.ContainsKey'){throw 'Rollback must skip untouched cells'}
Write-Output 'TYPED_VALUE2_TESTS_OK'

# Optional real Excel smoke test on Windows PowerShell 5.1 with Excel installed.
if($env:EXCEL_DAILY_TEST_COM -eq '1'){
 $app=$null;$wb=$null
 try{
  $app=New-Object -ComObject Excel.Application
  $app.DisplayAlerts=$false
  $wb=$app.Workbooks.Add()
  $ws=$wb.Worksheets.Item(1)
  $ws.Range('A1:B1').Merge()
  $cell=$ws.Range('A1')
  $cell.NumberFormat='hh:mm'
  $serial=[double](3.5/24)
  SetScheduleRawValue $cell $serial
  if($cell.Value2 -isnot [double] -or [Math]::Abs($cell.Value2-$serial) -gt 1e-10){throw 'Excel time serial not preserved'}
  SetScheduleRawValue ($ws.Range('C1')) ([double]6)
  if($ws.Range('C1').Value2 -isnot [double] -or $ws.Range('C1').Value2 -ne 6){throw 'Excel machine ID not preserved'}
  SetScheduleRawValue ($ws.Range('D1')) '06'
  if($ws.Range('D1').Value2 -isnot [string] -or $ws.Range('D1').Value2 -cne '06'){throw 'Literal text not preserved'}
  SetScheduleRawValue ($ws.Range('D1')) '=1+1'
  if($ws.Range('D1').HasFormula -or $ws.Range('D1').Value2 -cne '=1+1'){throw 'Formula-like text must stay text'}
  SetScheduleRawValue $cell $null
  if($null -ne $cell.Value2){throw 'Merged-cell value not cleared'}
  Write-Output 'REAL_EXCEL_COM_TESTS_OK'
 }finally{
  if($null -ne $wb){$wb.Close($false)}
  if($null -ne $app){$app.Quit()}
 }
}


# Regression: the prior-shift machine 5 appears last after being appended.
# Excel can store its time as a full OLE date serial while displaying 19:00.
$fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'ExcelTimeText'},$true)
if(!$fn){throw 'Missing Excel time reader'}
Invoke-Expression $fn.Extent.Text
function ExcelCell($sheet,$column,$row){return $sheet["$column$row"]}
function GetScheduleRowMarkInfo($sheet,$machineCol,$timeCol,$row){return [pscustomobject]@{marked=$false;unsafe=$false;shapes=@()}}
function ClockCell($value,[string]$display){return [pscustomobject]@{Value2=$value;Text=$display}}
$nightDate=[datetime]'2026-12-11'
$sheet=@{
 Name='night';AN7='10';AN9='15';AN11='5';AN13='13';AN15='16';
 AO7=(ClockCell ([double](21.0/24+10.0/1440)) '21:10');
 AO9=(ClockCell '22:10' '22:10');
 AO11=(ClockCell (($nightDate.AddHours(19)).ToOADate()) '19:00');
 AO13=(ClockCell ([double](23.0/24+50.0/1440)) '23:50');
 AO15=(ClockCell (($nightDate.AddDays(1).AddHours(1).AddMinutes(10)).ToOADate()) '1:10');
 AR7='13';AR9='5';AS7=(ClockCell '20:40' '20:40');AS9=(ClockCell ([double](1.0/24+10.0/1440)) '1:10')
}
$script:SortSkippedCount=0
$visible=@(GetVisiblePendingSchedule $sheet $cfg @{} $book 7 2 12 $nightDate 'night' ($nightDate.AddHours(19)) @())
$plan=@(PlanPendingScheduleOrder $visible)
$moldOrder=($plan|Where-Object{$_.item.kind -eq 'mold'}|ForEach-Object{$sheet["AN$($_.item.row)"]}) -join ','
if($moldOrder -ne '5,10,15,13,16'){throw "Shift handover sort regression: $moldOrder"}
$colorOrder=($plan|Where-Object{$_.item.kind -eq 'color'}|ForEach-Object{$sheet["AR$($_.item.row)"]}) -join ','
if($colorOrder -ne '13,5'){throw "Night color order regression: $colorOrder"}
if($script:SortSkippedCount -ne 0){throw 'Recognized clocks must not be skipped'}
$sheet.AO11=ClockCell 19 '19'
if((ExcelTimeText $sheet 'AO' 11) -ne ''){throw 'Ordinary number must not be read as a clock'}
$sheet.AO11=ClockCell (($nightDate.AddHours(7).AddMinutes(30)).ToOADate()) '7:30'
$sheet.AO7=ClockCell '09:20' '09:20'
$sheet.AO9=ClockCell ([double](10.0/24)) '10:00'
$sheet.Remove('AN13');$sheet.Remove('AN15')
$visible=@(GetVisiblePendingSchedule $sheet $cfg @{} $book 7 2 12 $nightDate 'day' ($nightDate.AddHours(8)) @())
$plan=@(PlanPendingScheduleOrder $visible)
$dayOrder=($plan|Where-Object{$_.item.kind -eq 'mold'}|ForEach-Object{$sheet["AN$($_.item.row)"]}) -join ','
if($dayOrder -ne '5,10,15'){throw "Day handover order regression: $dayOrder"}
$sheet.AO11=ClockCell 19 '19'
$script:SortSkippedCount=0
$visible=@(GetVisiblePendingSchedule $sheet $cfg @{} $book 7 2 12 $nightDate 'day' ($nightDate.AddHours(8)) @())
if($script:SortSkippedCount -ne 1){throw 'Unreadable time must be counted rather than silently omitted'}
Write-Output 'SHIFT_HANDOVER_ORDER_TESTS_OK'
