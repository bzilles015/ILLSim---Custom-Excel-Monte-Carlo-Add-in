param([Parameter(Mandatory)][string]$AddIn)
$ErrorActionPreference='Stop'
$root=Join-Path $env:TEMP ('ILLSimMixed_'+[guid]::NewGuid().ToString('N'))
$script:checks=0
function Confirm-Setup([scriptblock]$call) {
    try { $message = & $call; if ($message) {throw $message} }
    catch { if ($_.Exception.Message -notmatch "Parameter 'ptr'") {throw} }
}
function Confirm-Mixed($ok,$name) {
    if (-not $ok) {throw "Failed $name"}
    "PASS  $name"
    $script:checks++
}
$xl=New-Object -ComObject Excel.Application
try {
    $xl.Visible=$false
    $xl.DisplayAlerts=$false
    $ai=$xl.Workbooks.Open((Resolve-Path $AddIn).Path)
    $tag="'"+$ai.Name+"'!"
    [void]$xl.Run($tag+'SetSettingsRoot',$root)
    [void]$xl.Run($tag+'SaveSetting','Sampling','LHS')
    [void]$xl.Run($tag+'SaveSetting','Seed','12345')
    $model=$xl.Workbooks.Add()
    $m=$model.Worksheets(1)
    $m.Name='Mixed'
    $specs=@(
        @('Normal',10,2,0,''),@('Lognormal',10,1,0,''),
        @('Triangular',0,2,10,''),@('PERT',0,2,10,''),
        @('Uniform',0,10,0,''),@('Discrete',0,0,0,'-3:0.25;1:0.75'),
        @('Bernoulli',0.25,0,0,''),@('Binomial',20,0.2,0,''),
        @('Poisson',2,0,0,''),@('Beta',2,6,0,'')
    )
    for ($i=0;$i -lt 10;$i++) {
        $argsIn=$specs[$i]
        $m.Cells.Item($i+1,1).Value2=$argsIn[0]
        $inputCell=$m.Cells.Item($i+1,2)
        $inputCell.Value2=[double]($i+1)
        Confirm-Setup { $xl.Run($tag+'Setup_AddInput',$inputCell,$argsIn[0],$argsIn[1],$argsIn[2],$argsIn[3],$argsIn[4]) }
    }
    Confirm-Setup { $xl.Run($tag+'Corr_Set',$model,'Mixed!B1','Mixed!B2',0.65) }
    $formulas=@('=SUM(B1:B10)','=IF(B7=1,NA(),B6)','=0','=NA()','=B7')
    for ($i=0;$i -lt $formulas.Count;$i++) {
        $out=$m.Cells.Item(12+$i,2)
        $out.Formula=$formulas[$i]
        Confirm-Setup { $xl.Run($tag+'Setup_AddOutput',$out,"Metric $i") }
    }
    Confirm-Mixed (($xl.Run($tag+'Setup_InputCount',$model) -eq 10) -and ($xl.Run($tag+'Setup_OutputCount',$model) -eq 5)) 'All ten distributions and five outputs registered'
    Confirm-Mixed ($xl.Run($tag+'Corr_Count',$model) -eq 1) 'One correlated pair configured'
    $ok=$xl.Run($tag+'Sim_Run',5000)
    Confirm-Mixed $ok 'Mixed model finished'
    $b=$xl.ActiveWorkbook
    $s=$b.Worksheets('Summary')
    $s.Activate()
    $s.Range('P5:P9').Value2=0
    $xl.Calculate()
    Confirm-Mixed ([math]::Abs($s.Range('E5').Value2 - 38.5) -lt 0.05) 'Aggregate mean matches analytic expectation of 38.5 within 0.05'
    Confirm-Mixed (($s.Range('C6').Value2 -eq 3750) -and ($s.Range('D6').Value2 -eq 1250)) 'Exactly 25% invalid outcomes excluded under Latin Hypercube'
    Confirm-Mixed (($s.Range('Q7').Value2 -eq 1) -and ($s.Range('R7').Value2 -eq 0) -and ($s.Range('S7').Text -eq '')) 'Constant outcome handles all ties'
    Confirm-Mixed (($s.Range('C8').Value2 -eq 0) -and ($s.Range('D8').Value2 -eq 5000) -and ($s.Range('Q8').Text -eq '') -and ($s.Range('S8').Text -eq '')) 'All-error output handled in actual run'
    Confirm-Mixed (($s.Range('Q9').Value2 -eq 0.75) -and ($s.Range('R9').Value2 -eq 0.25)) 'Binary output reproduces expected event probability'
    Confirm-Mixed ($m.Range('B12').Value2 -eq 55) 'Base formula restored'
    [void]$s.Range('P6').Select()
    [void]$xl.Run($tag+'Explore_Dashboard')
    $db=$xl.ActiveWorkbook
    $d=$db.Worksheets('Decision')
    Confirm-Mixed ([math]::Abs($d.Range('B5').Value2 - $s.Range('Q6').Value2) -lt 1e-10) 'Mixed dashboard and Summary agree on valid trials'
    Confirm-Mixed (([math]::Abs($d.Range('D5').Value2 - 3) -lt 1e-8) -and ([math]::Abs($d.Range('E5').Value2 - 1) -lt 1e-8)) 'Correct conditional gap and excess with missing trials'
    Confirm-Mixed (([math]::Abs($d.Range('C20').Value2 + 3) -lt 1e-8) -and ([math]::Abs($d.Range('D20').Value2 - 1) -lt 1e-8)) 'Reverse grouping recovers the exact input states'
    $db.Close($false)
    $b.Close($false)
    $model.Close($false)
    "$script:checks mixed model checks passed"
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    $ini=Join-Path $root 'settings.ini'
    if (Test-Path -LiteralPath $ini) {Remove-Item -LiteralPath $ini}
    if ((Test-Path -LiteralPath $root) -and -not (Get-ChildItem -LiteralPath $root -Force)) {Remove-Item -LiteralPath $root}
}
