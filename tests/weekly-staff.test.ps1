$ErrorActionPreference='Stop'
$ast=[System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path (Join-Path $PSScriptRoot '..\scripts\update_excel.ps1')).Path,[ref]$null,[ref]$null)
foreach($name in @('ResolveStaffShift','CurrentStaffWeek','NewStaffMatrix')){
 $f=$ast.Find({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name},$true)
 if(!$f){throw "Missing $name"}
 Invoke-Expression $f.Extent.Text
}
if((ResolveStaffShift '1班　昼勤') -ne 'day' -or (ResolveStaffShift '1班　夜勤 ') -ne 'night'){throw 'sheet routing failed'}
function MustFail([scriptblock]$f){$failed=$false;try{& $f | Out-Null}catch{$failed=$true};if(!$failed){throw 'Expected rejection'}}
MustFail {ResolveStaffShift '2班　昼勤'}
if((CurrentStaffWeek ([datetime]'2026-12-13T22:29:59')) -ne '2026-12-07'){throw 'week before boundary'}
if((CurrentStaffWeek ([datetime]'2026-12-13T22:30:00')) -ne '2026-12-14'){throw 'week boundary'}
$r=[pscustomobject]@{ok=$true;group='A';shift='day';week_start='2026-12-14';staff=@([pscustomobject]@{name='田中';machines=@(8,15,5)})}
$m=NewStaffMatrix $r 'day' '2026-12-14'
if($m.GetLength(0) -ne 12 -or $m.GetLength(1) -ne 7 -or $m[0,0] -ne '田中' -or $m[0,1] -ne 15 -or $m[0,2] -ne 8 -or $m[0,3] -ne 5 -or $null -ne $m[11,6]){throw 'matrix mismatch'}
MustFail {NewStaffMatrix $r 'night' '2026-12-14'}
MustFail {NewStaffMatrix $r 'day' '2026-12-07'}
$r.staff[0].machines=@(15,8,19,14,5,17,13)
MustFail {NewStaffMatrix $r 'day' '2026-12-14'}
$r.staff=@()
MustFail {NewStaffMatrix $r 'day' '2026-12-14'}
$r.staff=$null
MustFail {NewStaffMatrix $r 'day' '2026-12-14'}
Write-Output 'WEEKLY_STAFF_TESTS_OK'

# The dedicated staff command must validate before Excel COM access.
$staffUpdate=$ast.Find({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'UpdateWeeklyStaff'},$true)
if(!$staffUpdate){throw 'Staff update function missing'}
$source=$staffUpdate.Extent.Text
$validate=$source.IndexOf('NewStaffMatrix $response $shift $week')
$open=$source.IndexOf('GetActiveObject("Excel.Application")')
if($validate -lt 0 -or $open -lt 0 -or $validate -gt $open){throw 'Staff response must be validated before opening Excel'}
