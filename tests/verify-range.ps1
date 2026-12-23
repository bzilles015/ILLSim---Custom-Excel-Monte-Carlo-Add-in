param([Parameter(Mandatory)][string]$AddIn,[string]$ExportExample)
$ErrorActionPreference='Stop'
$script:n=0
function Check-Range($ok,$description) {
    if (-not $ok) { throw "Failed $description" }
    "PASS  $description"
    $script:n++
}
$xl=New-Object -ComObject Excel.Application
try {
    $xl.Visible=$false
    $xl.DisplayAlerts=$false
    $ai=$xl.Workbooks.Open((Resolve-Path $AddIn).Path)
    $tag="'"+$ai.Name+"'!"
    $root=Join-Path $env:TEMP ('ILLSimInterval_'+[guid]::NewGuid().ToString('N'))
    [void]$xl.Run($tag+'SetSettingsRoot',$root)
    [void]$xl.Run($tag+'Explore_Demo')
    $model=$xl.ActiveWorkbook
    Check-Range ($xl.Run($tag+'Sim_Run',1000)) 'Demo run'
    $report=$xl.ActiveWorkbook
    $s=$report.Worksheets('Summary')
    $s.Activate()
    [void]$s.Range('A6').Select()
    [void]$xl.Run($tag+'Explore_Range')
    $book=$xl.ActiveWorkbook
    $d=$book.Worksheets('Range Explorer')
    Check-Range ($d.Range('A1').Text -match 'Revenue') 'Selected output'
    Check-Range ($d.ChartObjects().Count -eq 1 -and $d.ChartObjects(1).Chart.SeriesCollection().Count -eq 3) 'Three-way probability chart'
    Check-Range ([math]::Abs($d.Range('D5').Value2 - 0.8) -lt 1e-6) 'P10 to P90'
    Check-Range ([math]::Abs($d.Range('B19').Value2 - $s.Range('N6').Value2) -lt 1e-6) 'P95 matches Summary'
    Check-Range ($null -eq $book.LinkSources(1)) 'No external links'
    if ($ExportExample) {
        if (Test-Path -LiteralPath $ExportExample) {throw "Choose a new filename"}
        $book.SaveAs([IO.Path]::GetFullPath($ExportExample),51)
    }
    $report.Close($false)
    $model.Close($false)
    $t=$book.Worksheets('Trials')
    [void]$t.Range('A2:A1001').ClearContents()
    $t.Range('A2').Value2=-3
    $t.Range('A3:A4').Value2=0
    $t.Range('A5').Value2=7
    $d.Range('A5:B5').Value2=0
    $xl.Calculate()
    Check-Range ($d.Range('D5').Value2 -eq 0.5 -and $d.Range('F5').Value2 -eq 2) 'Ties inside, blanks excluded'
    Check-Range ($d.Range('C5').Value2 -eq 0.25 -and $d.Range('E5').Value2 -eq 0.25) 'Both tails correct'
    $d.Range('A5').Value2=2
    $xl.Calculate()
    Check-Range ($d.Range('D5').Text -eq '' -and $d.Range('A6').Value2 -match 'Lower limit') 'Reversed limits'
    $d.Range('A14').Value2=1
    $d.Range('A19').Value2=0.5
    $xl.Calculate()
    Check-Range ($d.Range('B14').Value2 -eq -3 -and $d.Range('C14').Value2 -eq 7 -and $d.Range('D14').Value2 -eq 1) 'Full range'
    Check-Range ($d.Range('B19').Value2 -eq 0 -and $d.Range('C19').Value2 -eq 0.75) 'Actual coverage with tied median'
    $book.Close($false)
    "$script:n range checks passed"
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
