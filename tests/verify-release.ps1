param([Parameter(Mandatory)][string]$AddIn,[Parameter(Mandatory)][string]$Folder)
$ErrorActionPreference = 'Stop'
$AddIn = (Resolve-Path $AddIn).Path
$Folder = (Resolve-Path $Folder).Path
foreach ($filename in 'Distribution comparison.xlsx','Launch plan.xlsx','Decision example.xlsx','Scenario comparison.xlsx') {
    if (Test-Path -LiteralPath (Join-Path $Folder $filename)) { throw "Choose a folder without an existing $filename" }
}
$root = Join-Path $env:TEMP ('ILLSimVerify_'+[guid]::NewGuid().ToString('N'))
$script:checks = 0
function Confirm-Result($ok,$name) {
    if (-not $ok) { throw $name }
    "PASS  $name"
    $script:checks++
}
$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $ai = $xl.Workbooks.Open($AddIn)
    $tag = "'" + $ai.Name + "'!"
    [void]$xl.Run($tag+'SetSettingsRoot',$root)
    [void]$xl.Run($tag+'SaveSetting','Seed','12345')
    $prj = $ai.VBProject
    Confirm-Result (-not (@($prj.VBComponents | ForEach-Object Name) -contains 'modSelfTest')) 'Test module excluded from release'
    Confirm-Result ($ai.Worksheets('_Info').Range('A2').Value2 -like '*0.9.1') 'Correct release version'
    [void]$xl.Run($tag+'SimCmd','Demo')
    $model = $xl.ActiveWorkbook
    $plan = $model.Worksheets('Launch plan')
    Confirm-Result ($plan.Range('B11').Value2 -eq 5800) 'Ribbon command builds launch model'
    $model.SaveAs((Join-Path $Folder 'Launch plan.xlsx'),51)
    $model.Close($false)
    $model = $xl.Workbooks.Open((Join-Path $Folder 'Launch plan.xlsx'))
    $plan = $model.Worksheets('Launch plan')
    Confirm-Result ($xl.Run($tag+'Setup_InputCount',$model) -eq 3) 'Setup survives save and reopen'
    $ok = $xl.Run($tag+'Sim_Run',1000)
    Confirm-Result $ok 'Production simulation completes on reopened example'
    $results = $xl.ActiveWorkbook
    $s = $results.Worksheets('Summary')
    $s.Activate()
    $s.Range('P5').Value2 = 0
    [void]$s.Range('P5').Select()
    $xl.Calculate()
    $odds = $s.Range('Q5').Value2
    [void]$xl.Run($tag+'SimCmd','Dashboard')
    $db = $xl.ActiveWorkbook
    Confirm-Result ($db.Worksheets('Decision').Range('B5').Value2 -eq $odds -or [math]::Abs($db.Worksheets('Decision').Range('B5').Value2-$odds) -lt 1e-10) 'Ribbon dashboard matches target'
    $db.SaveAs((Join-Path $Folder 'Decision example.xlsx'),51)
    $db.Close($false)
    $results.Activate()
    $s.Activate()
    [void]$s.Range('P5').Select()
    [void]$xl.Run($tag+'Explore_Save','Current plan')
    $history = $xl.ActiveWorkbook
    $results.Close($false)
    $model.Activate()
    $plan.Activate()
    $plan.Range('B8').Value2 = 40000
    [void]$xl.Run($tag+'SaveSetting','ResultsTarget','This')
    # Excel may finish activating the chart window after the source workbook closes.
    for ($attempt=0;$attempt -lt 10;$attempt++) {
        Start-Sleep -Milliseconds 250
        $model.Activate()
        $plan.Activate()
        [void]$plan.Range('B8').Select()
        Start-Sleep -Milliseconds 100
        if ($xl.ActiveWorkbook.FullName -eq $model.FullName) {break}
    }
    Confirm-Result ($xl.ActiveWorkbook.FullName -eq $model.FullName) "Launch plan active before in-place run ($($xl.ActiveWorkbook.Name))"
    Confirm-Result ($xl.Run($tag+'Setup_InputCount',$model) -eq 3) 'Launch plan setup intact'
    $ok = $xl.Run($tag+'Sim_Run',1000)
    Confirm-Result $ok 'In-model run succeeds'
    $s = $model.Worksheets('ILLSim Summary')
    $s.Activate()
    $s.Range('P5').Value2 = 0
    [void]$s.Range('P5').Select()
    [void]$xl.Run($tag+'Explore_Save','Fixed costs +5,000')
    $comp = $history.Worksheets('Scenarios')
    Confirm-Result ([math]::Abs($comp.Range('C7').Value2 + 5000) -lt 1e-7) 'Two scenario snapshots retain correct difference'
    $curves=$history.Worksheets('Forecast curves')
    Confirm-Result ($curves.ChartObjects(1).Chart.SeriesCollection().Count -eq 2) 'Two overlaid forecast curves'
    Confirm-Result ($null -eq $history.LinkSources(1)) 'Independent forecast comparison'
    foreach ($row in 5..11) {
        Confirm-Result ([math]::Abs($curves.Cells.Item($row,3).Value2-$curves.Cells.Item($row,2).Value2+5000) -lt 1e-6) "Same fixed cost difference at curve row $row"
    }
    $history.SaveAs((Join-Path $Folder 'Scenario comparison.xlsx'),51)
    $history.Close($false)
    $model.Activate()
    $model.SaveAs((Join-Path $root 'saved.xlsx'),51)
    $model.Close($false)
    $model = $xl.Workbooks.Open((Join-Path $root 'saved.xlsx'))
    $ok = $xl.Run($tag+'Sim_Run',250)
    Confirm-Result ($ok -and $model.Worksheets('ILLSim Summary').Range('C5').Value2 -eq 250) 'Ownership markers survive XLSX save, reopen and rerun'
    $plan = $model.Worksheets('Launch plan')
    $plan.Range('B6').Formula = '=40+40'
    $plan.Range('B5').Value2 = 777
    $count = $xl.Run($tag+'Setup_RestoreInputs',$model)
    Confirm-Result ($count -eq 2 -and $plan.Range('B6').HasFormula -and $plan.Range('B5').Value2 -eq 1200) 'Recovery preserves new formula and counts writes'
    $model.Close($false)
    $db = $xl.Workbooks.Open((Join-Path $Folder 'Decision example.xlsx'))
    $d = $db.Worksheets('Decision')
    $d.Range('A5').Value2 = -10000000
    $xl.Calculate()
    Confirm-Result ($d.Range('B5').Value2 -eq 0 -and $d.Range('C5').Value2 -eq 1) 'Saved example recalculates with model closed'
    Confirm-Result ($null -eq $db.LinkSources(1)) 'No external workbook links'
    $d.Range('A5').Value2 = 0
    $xl.Calculate()
    "Example odds at or below break-even: $odds. Mean: $($d.Range('A10').Value2)."
    $db.Close($false)
    $samples=$xl.Workbooks.Add()
    $w=$samples.Worksheets(1)
    foreach ($case in 'Uniform','Normal','Lognormal','Bernoulli') {
        $region=$w.Range('A1:A999')
        $region.Formula = switch($case) {
            'Uniform' {'=ROW()/1000'}
            'Normal' {'=NORMINV(ROW()/1000,0,1)'}
            'Lognormal' {'=EXP(NORMINV(ROW()/1000,0,0.6))'}
            'Bernoulli' {'=IF(ROW()>500,1,0)'}
        }
        $xl.Calculate()
        [void]$region.Select()
        [void]$xl.Run($tag+'Explore_Profile')
        $fbook=$xl.ActiveWorkbook
        $fit=$fbook.Worksheets('Compare fits')
        Confirm-Result ($fit.Range('A5').Value2 -eq $case) "Fitted $case from 999 samples (got $($fit.Range('A5').Value2))"
        Confirm-Result ($fit.ChartObjects(1).Chart.SeriesCollection().Count -eq 2) 'Observed and fitted series present'
        if ($case -eq 'Lognormal') {
            $fbook.SaveAs((Join-Path $Folder 'Distribution comparison.xlsx'),51)
        }
        $fbook.Close($false)
        $samples.Activate()
    }
    $samples.Close($false)
    "$script:checks release checks passed"
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    if (Test-Path -LiteralPath $root) {
        foreach ($leaf in 'settings.ini','saved.xlsx') {
            $path = Join-Path $root $leaf
            if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
        }
        if (-not (Get-ChildItem -LiteralPath $root -Force)) { Remove-Item -LiteralPath $root }
    }
}
