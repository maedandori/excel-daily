$ErrorActionPreference='Stop'
$source=Join-Path $PSScriptRoot '..\scripts\drying.ps1'
$tokens=$null;$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseFile((Resolve-Path $source).Path,[ref]$tokens,[ref]$errors)
if($errors.Count){foreach($parseError in $errors){Write-Output ('PARSER_ERROR: '+$parseError.Message+' TEXT='+$parseError.Extent.Text+' LINE='+$parseError.Extent.StartLineNumber)};throw 'Drying script parsing failed on Windows PowerShell 5.1'}
$fn=$ast.Find({param($x) $x -is [Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq 'DryingTimeFromConfig'},$true)
if(!$fn){throw 'Missing DryingTimeFromConfig'}
 . $source
$cfg=Get-Content (Join-Path $PSScriptRoot '..\settings.json') -Raw -Encoding UTF8|ConvertFrom-Json
foreach($pair in @(@('ABS','3-5h'),@('AS','3-4h'),@('H-50','3h'),@('PS-TH21','3h'),@('PC','4-8h'),@('ナイロン','6h'))){
 if((DryingTimeFromConfig $cfg @($pair[0])) -ne $pair[1]){throw "Incorrect factory duration: $($pair[0])"}
}
$cfg.drying.time_by_material.ABS=''
if((DryingTimeFromConfig $cfg @('ABS')) -ne '3-5h'){throw 'Existing blank configuration must receive factory default'}
if((DryingTimeFromConfig $cfg @('UNKNOWN')) -ne '要確認'){throw 'Unknown resin cannot use assumed hours'}
$detail=@(GetDryingPreparationDetail $cfg @('ABS','PC') '2026-12-01T02:00:00')
if($detail.Count -ne 2 -or $detail[0] -notmatch '80℃.*11/30 21:00' -or $detail[1] -notmatch '120℃.*11/30 18:00'){throw 'Incorrect previous-day preparation time'}
if(@(GetDryingPreparationDetail $cfg @('PC') 'invalid').Count){throw 'Invalid production timestamp cannot create preparation time'}
$cfg.drying.time_by_material.ABS='2h'
if((DryingTimeFromConfig $cfg @('ABS')) -ne '2h'){throw 'Configured duration not written'}
$cfg.drying.time_by_material.PC='3h'
if((DryingTimeFromConfig $cfg @('ABS','PC')) -ne '要確認'){throw 'Conflicting grades must require confirmation'}
$cfg.drying.time_by_material.PC='2h'
if((DryingTimeFromConfig $cfg @('ABS','PC')) -ne '2h'){throw 'Equal grade durations can be applied'}
$main=Get-Content (Join-Path $PSScriptRoot '..\scripts\update_excel.ps1') -Raw -Encoding UTF8
if($main -notmatch 'SetScheduleBadges' -or $main -notmatch 'DryingEntries' -or $main -notmatch 'UpdateDryingTable'){throw 'Drying badges and table updates must both run'}
$agent=Get-Content (Join-Path $PSScriptRoot '..\src\main.rs') -Raw -Encoding UTF8
if($agent -notmatch 'include_str!\("\.\./scripts/drying\.ps1"\)'){throw 'Auto-update EXE must embed drying.ps1; legacy updater only replaces EXE and XLL'}
Write-Output 'DRYING_TESTS_OK'

$fn=$ast.Find({param($x) $x -is [Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq 'GetDryingMaterialsForEvent'},$true)
if(!$fn){throw 'Missing drying identity matcher'}
Invoke-Expression $fn.Extent.Text
$e=[pscustomobject]@{id='13:mold:ORD1:1:TOOL1:MOLD1';kind='mold';shift='day';machine='13';scheduled_at='2026-11-25T10:00:00'}
$entries=@(
 [pscustomobject]@{id='13:drying:ORD2:1:PART2:TOOL1:MOLD1';machine='13';shift='day';scheduled_at=$e.scheduled_at;materials=@('ABS')},
 [pscustomobject]@{id='13:drying:ORD1:1:PART1:TOOL1:MOLD1';machine='13';shift='day';scheduled_at=$e.scheduled_at;materials=@('PC','AS')},
 [pscustomobject]@{id='13:drying:ORD1:1:PART1:TOOL1:MOLD1';machine='13';shift='night';scheduled_at=$e.scheduled_at;materials=@('ナイロン')}
)
$result=@(GetDryingMaterialsForEvent $e $entries)
if(($result -join ',') -ne 'PC,AS'){throw 'Drying must match the exact order, not only the machine/time'}
$e.id='13:color:ORD1:1:TOOL1:MOLD1';$e.kind='color'
if((@(GetDryingMaterialsForEvent $e $entries) -join ',') -ne 'PC,AS'){throw 'Color changes must also get drying badges'}
$e.scheduled_at='2026-11-25T11:00:00'
if(@(GetDryingMaterialsForEvent $e $entries).Count -ne 0){throw 'Different schedule time must not get a badge'}
Write-Output 'DRYING_IDENTITY_TESTS_OK'

$fn=$ast.Find({param($x) $x -is [Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq 'GetScheduleDryingBadge'},$true)
if(!$fn){throw 'Missing API-driven drying badge planner'}
Invoke-Expression $fn.Extent.Text
$cfg.drying.enabled=$true
$event=[pscustomobject]@{kind='mold';drying_required=$true;drying_materials=@()}
$tag=GetScheduleDryingBadge $event $cfg @()
if($null -eq $tag -or $tag.label -ne '乾燥' -or $tag.detail -ne '乾燥'){throw 'Alias alone must produce one drying badge'}
$event.kind='color'
if($null -eq (GetScheduleDryingBadge $event $cfg @())){throw 'Color change must support alias badge'}
$event.drying_required=$false
$event.drying_materials=@('ABS')
if($null -ne (GetScheduleDryingBadge $event $cfg @())){throw 'Explicit false must remove the badge, even with stale materials'}
$event.drying_required=$true
$tag=GetScheduleDryingBadge $event $cfg @()
if($tag.detail -ne '乾燥: ABS'){throw 'Keep real material detail'}
$event.kind='stamp'
if($null -ne (GetScheduleDryingBadge $event $cfg @())){throw 'Stamp-only cannot add drying badge'}
$event.kind='mold'
$cfg.drying.enabled=$false
if($null -ne (GetScheduleDryingBadge $event $cfg @())){throw 'Respect disabled drying setting'}
$cfg.drying.enabled=$true
$legacy=[pscustomobject]@{kind='mold';drying_materials=@('PC')}
if($null -eq (GetScheduleDryingBadge $legacy $cfg @())){throw 'Legacy Worker material detection must keep working'}
$legacy.drying_materials=@()
if($null -ne (GetScheduleDryingBadge $legacy $cfg @())){throw 'Empty legacy materials must not create a badge'}
if($main -notmatch 'GetScheduleDryingBadge \$event \$cfg'){throw 'Badge renderer must use API decision'}
Write-Output 'DRYING_ALIAS_BADGE_TESTS_OK'

# Alias-only records have no known drying duration, but must enter the table.
$fn=$ast.Find({param($x) $x -is [Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq 'TestDryingEntryMaterials'},$true)
if(!$fn){throw 'Missing drying table material validation'}
Invoke-Expression $fn.Extent.Text
$alias=[pscustomobject]@{materials=@();drying_required=$true}
if(!(TestDryingEntryMaterials $alias)){throw 'Alias-only mold/color record must enter drying table'}
if((DryingTimeFromConfig $cfg @()) -ne '要確認'){throw 'Unknown resin must require confirmation'}
$alias.drying_required=$false
if(TestDryingEntryMaterials $alias){throw 'Empty resin without positive decision must be rejected'}
$alias.drying_required='true'
if(TestDryingEntryMaterials $alias){throw 'String is not an explicit boolean decision'}
$alias.drying_required=$true
$alias.materials=$null
if(TestDryingEntryMaterials $alias){throw 'Missing resin array must be rejected'}
$alias.materials=@('ABS')
if(!(TestDryingEntryMaterials $alias)){throw 'Existing resin records must remain valid'}
$old=[pscustomobject]@{materials=@('PC')}
if(!(TestDryingEntryMaterials $old)){throw 'Legacy nonempty resin array must remain valid'}
if($ast.Extent.Text -notmatch 'TestDryingEntryMaterials \$e'){throw 'Table must use new validation'}
Write-Output 'DRYING_ALIAS_TABLE_TESTS_OK'

# Separation contract: a malformed drying row is rejected before Excel is opened.
foreach($name in @('GetValidatedDryingEntries','TestDryingBoundsOverlap','TestDryingLayoutIsolation')){
 $fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
 if(!$fn){throw "Missing $name"}
 Invoke-Expression $fn.Extent.Text
}
function EventTime($e){return [string]$e.time}
$valid=[pscustomobject]@{id='14:drying:ORD';machine='14';shift='day';scheduled_at='2026-11-30T18:30:00';time='18:30';materials=@();drying_required=$true}
if(@(GetValidatedDryingEntries @($valid) 'day').Count -ne 1){throw 'Alias drying validation failed'}
$valid.materials=$null
$rejected=$false
try{$null=GetValidatedDryingEntries @($valid) 'day'}catch{$rejected=$true}
if(!$rejected){throw 'Invalid drying feed must be rejected before writing'}
$a=@{top=9;bottom=10;left=40;right=42}
$b=@{top=10;bottom=11;left=42;right=44}
$c=@{top=9;bottom=10;left=43;right=44}
if(!(TestDryingBoundsOverlap $a $b)){throw 'Merged-cell overlap not detected'}
if(TestDryingBoundsOverlap $a $c){throw 'Adjacent table falsely rejected'}
# Mock actual merged range geometry. No installed Office required.
$script:bounds=@{AN9=$a;AO9=@{top=9;bottom=10;left=43;right=43};AR9=@{top=9;bottom=10;left=44;right=44};AS9=@{top=9;bottom=10;left=45;right=45};AU9=@{top=9;bottom=10;left=46;right=46};AW9=@{top=9;bottom=10;left=47;right=47};AY9=@{top=9;bottom=10;left=51;right=51};AZ9=@{top=9;bottom=10;left=52;right=52};BA9=@{top=9;bottom=10;left=53;right=53}}
function GetDryingCellBounds($sheet,$column,$row){return $script:bounds["$column$row"]}
$layout=@{machine='AY';start='AZ';duration='BA';rows=@(9)}
if(!(TestDryingLayoutIsolation $null $cfg $layout 9 2 1)){throw 'Independent drying table must remain writable'}
$script:bounds.AY9=$b
if(TestDryingLayoutIsolation $null $cfg $layout 9 2 1){throw 'Drying must not touch a merged schedule cell'}
# Scope this assertion to the schedule execution path, not the isolated staff export function.
$scheduleStart=$main.IndexOf('$events = @(FetchEvents $cfg $baseDir $Shift $DateOffset)')
if($scheduleStart -lt 0){throw 'Schedule execution path missing'}
$scheduleMain=$main.Substring($scheduleStart)
$dryingValidation=$scheduleMain.IndexOf('GetValidatedDryingEntries @($script:DryingEntries)')
$scheduleExcel=$scheduleMain.IndexOf('GetActiveObject("Excel.Application")')
if($dryingValidation -lt 0 -or $scheduleExcel -lt 0 -or $dryingValidation -gt $scheduleExcel){throw 'Drying must be prevalidated before opening Excel'}
if($main.IndexOf('MovePendingScheduleOrder $sheet $cfg $state $visiblePending') -gt $main.IndexOf('UpdateDryingTable -sheet')){throw 'Finish mold/color sorting before drying'}
foreach($field in @('api_mold_count','api_color_count','api_drying_count','added_mold','added_color','added_drying','skipped_mold','skipped_color','drying_status')){
 if(!$main.Contains($field)){throw "Missing independent diagnostic $field"}
}
Write-Output 'DRYING_ISOLATION_TESTS_OK'
