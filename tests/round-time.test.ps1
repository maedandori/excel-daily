$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/round_time.ps1')
$cases=@(@('5:01','5:10'),@('5:10','5:10'),@('5:59','6:00'),@('5:00','5:00'),@('5:51','6:00'),@('0:01','0:10'),@('23:59','0:00'),@('23:50','23:50'),@('19:09','19:10'))
foreach($case in $cases){$actual=RoundEventTimeUp $case[0];if($actual -cne $case[1]){throw "Expected $($case[0]) -> $($case[1]); got $actual"}}
foreach($bad in @('25:00','5:60','abc')){$fail=$false;try{$null=RoundEventTimeUp $bad}catch{$fail=$true};if(!$fail){throw "Expected invalid time: $bad"}}
Write-Output 'PASS: Excel Daily time rounding'

# Raw Worker ETA is rounded once for Excel display. Rounding an exact
# ten-minute boundary again must never add another ten minutes.
foreach($case in @(@('08:05','8:10'),@('08:10','8:10'),@('15:02','15:10'),@('18:59','19:00'),@('23:59','0:00'),@('07:29','7:30'),@('08:30','8:30'))){
 $actual=RoundEventTimeUp $case[0]
 if($actual -cne $case[1]){throw "Worker ETA regression: $($case[0]) -> $actual"}
 if((RoundEventTimeUp $actual) -cne $actual){throw "Rounded ETA must remain unchanged: $actual"}
}
# Extract actual Excel adapter without running COM or modifying a workbook.
$source=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot '../scripts/update_excel.ps1')
$tokens=$null;$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw ($errors|Out-String)}
$fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'EventTime'},$true)
if(!$fn){throw 'Missing EventTime adapter'}
Invoke-Expression $fn.Extent.Text
$event=[pscustomobject]@{id='fixture';time='08:05';scheduled_at='2026-12-15T08:05:00';planned_at='2026-12-15 08:00:00';forecast_source='cycle'}
if((EventTime $event) -cne '8:10'){throw 'Worker 08:05 must display 08:10, never 08:20'}
if($event.time -ne '08:05' -or $event.scheduled_at -ne '2026-12-15T08:05:00'){throw 'EventTime must not mutate source event'}
Write-Output 'PASS: Worker ETA adapter and rounding idempotency'
