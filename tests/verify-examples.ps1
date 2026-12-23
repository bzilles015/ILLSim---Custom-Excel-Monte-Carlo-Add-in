param([Parameter(Mandatory)][string]$AddIn,[Parameter(Mandatory)][string]$Examples)
$ErrorActionPreference='Stop'
$files = @(Get-ChildItem -LiteralPath $Examples -Filter '*.xlsx' | Where-Object Name -Match '^0[0-5] ' | Sort-Object Name)
if ($files.Count -ne 6) { throw 'Expected six original example models' }
$xl=New-Object -ComObject Excel.Application
try {
    $xl.Visible=$false
    $xl.DisplayAlerts=$false
    $ai=$xl.Workbooks.Open((Resolve-Path $AddIn).Path)
    $tag="'"+$ai.Name+"'!"
    $root=Join-Path $env:TEMP ('ILLSimCompat_'+[guid]::NewGuid().ToString('N'))
    [void]$xl.Run($tag+'SetSettingsRoot',$root)
    $xl.AutomationSecurity=3
    foreach ($file in $files) {
        $model=$xl.Workbooks.Open($file.FullName,0,$true)
        $ni=$xl.Run($tag+'Setup_InputCount',$model)
        $no=$xl.Run($tag+'Setup_OutputCount',$model)
        if ($ni -lt 1 -or $no -lt 1) {throw "Setup missing $file"}
        for ($attempt=0;$attempt -lt 10;$attempt++) {
            $model.Activate()
            Start-Sleep -Milliseconds 250
            if ($xl.ActiveWorkbook.FullName -eq $model.FullName) {break}
        }
        if ($xl.ActiveWorkbook.FullName -ne $model.FullName) {throw "Model failed to activate $file"}
        $ok=$xl.Run($tag+'Sim_Run',1000)
        if (-not $ok) {throw "Run failed $file"}
        $rb=$xl.Workbooks.Item($xl.Run($tag+'Sim_LastResultsName'))
        if ($rb.Worksheets('Run Log').Range('B5').Value2 -ne $model.Name) {throw "Report belongs to another workbook"}
        $rb.Activate()
        $summary=$rb.Worksheets('Summary')
        $summary.Activate()
        for ($j=5;$j -lt 5+$no;$j++) {
            if ($summary.Cells.Item($j,3).Value2 -ne 1000 -or $summary.Cells.Item($j,4).Value2 -ne 0) {throw "Invalid trials in $file row $j. Name $($summary.Cells.Item($j,1).Text) valid $($summary.Cells.Item($j,3).Text) errors $($summary.Cells.Item($j,4).Text)"}
            $summary.Cells.Item($j,16).Value2=$summary.Cells.Item($j,11).Value2
        }
        $xl.Calculate()
        [void]$summary.Range('A5').Select()
        [void]$xl.Run($tag+'Explore_Dashboard')
        $dashboard=$xl.ActiveWorkbook
        $sheet=$dashboard.Worksheets('Decision')
        if ([math]::Abs($sheet.Range('B5').Value2-$summary.Range('Q5').Value2) -gt 1e-9) {throw "Bad dashboard $file"}
        if ($sheet.Range('B5').Text.StartsWith('#')) {throw "Formula error $file"}
        "PASS  $($file.Name)  $ni inputs, $no outputs, 1000 trials, matching dashboard"
        $dashboard.Close($false)
        $rb.Close($false)
        $model.Close($false)
    }
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
