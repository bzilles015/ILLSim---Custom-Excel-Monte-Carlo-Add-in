# ILLSim regression tests - runs a DEV build of the add-in in a hidden Excel instance.
# Usage:  pwsh -File tests\million.ps1            (builds the dev add-in first)
# Never touches your open workbooks or %APPDATA%\ILLSim (settings go to a temp folder).
param([string]$AddIn)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (-not $AddIn) {
    $stage = Join-Path $env:TEMP 'illsim_stage'; New-Item -ItemType Directory -Force $stage | Out-Null
    $AddIn = "$stage\ILLSim_dev_" + [guid]::NewGuid().ToString("N").Substring(0,6) + ".xlam"
    & pwsh -NoProfile -File "$root\build.ps1" -Dev -Out $AddIn | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Test build failed" }
}
$AddIn = (Resolve-Path $AddIn).Path
$script:pass = 0; $script:fail = 0
function Check($name, $cond, $detail = '') {
    if ($cond) { $script:pass++; "PASS  $name" } else { $script:fail++; "FAIL  $name  $detail" }
}
function Near($a, $b, $tol) { [math]::Abs($a - $b) -le $tol }


# --- package: ribbon + icons ----------------------------------------------
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($AddIn)
$names = $zip.Entries.FullName; $zip.Dispose()
Check 'ribbon XML is in the package' ($names -contains 'customUI/customUI14.xml')
Check 'ribbon icons are in the package' (($names | Where-Object { $_ -like 'customUI/images/*.png' }).Count -ge 15)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
Add-Type -Namespace W -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xlPid = 0; [void][W.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$dog = Start-Job { param($p) Start-Sleep 5400; Stop-Process -Id $p -Force -EA SilentlyContinue } -ArgumentList $xlPid

$ai = $xl.Workbooks.Open($AddIn)
$tag = "'" + $ai.Name + "'!"
function RunM {
    param($m)
    $t = $tag + $m
    try { switch ($args.Count) {
        0 { $xl.Run($t) }
        1 { $xl.Run($t, $args[0]) }
        2 { $xl.Run($t, $args[0], $args[1]) }
        3 { $xl.Run($t, $args[0], $args[1], $args[2]) }
        4 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3]) }
        5 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4]) }
        6 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4], $args[5]) }
        7 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4], $args[5], $args[6]) }
        10 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4], $args[5], $args[6], $args[7], $args[8], $args[9]) }
        default { throw "RunM: unsupported arg count $($args.Count)" }
    } }
    catch { if ($_.Exception.Message -match "Parameter 'ptr'") { '' } else { throw } }      # a VBA empty string cannot cross COM
}
$tmpRoot = Join-Path $env:TEMP ("illsim_test_" + [guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    [void]$xl.Run($tag + 'SetSettingsRoot', $tmpRoot)
    [void]$xl.Run($tag + 'ST_SetSilent', $true)
    # --- compile ---------------------------------------------------------------
    $vbe = $xl.VBE; $vbe.ActiveVBProject = $ai.VBProject
    $ctl = $vbe.CommandBars.FindControl(1, 578)
    if ($ctl.Enabled) { $ctl.Execute() }
    $ctl = $vbe.CommandBars.FindControl(1, 578)
    Check 'VBA compiles (Debug > Compile)' (-not $ctl.Enabled)


    $bench = $xl.Workbooks.Add()
    $sh = $bench.Worksheets(1)
    $sh.Range('B1').Value2 = 50
    $sh.Range('B2').Formula = '=B1*2'
    [void](RunM 'Setup_AddInput' $sh.Range('B1') 'Uniform' 0 100 0)
    [void](RunM 'Setup_AddOutput' $sh.Range('B2'))
    "Starting one million Excel iterations at $(Get-Date -Format T)"
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $ok = $xl.Run($tag+'Sim_Run',1000000)
    $watch.Stop()
    "1,000,000 complete workbook iterations in $($watch.Elapsed.TotalSeconds) seconds"
    $br = $xl.ActiveWorkbook
    $bs = $br.Worksheets('Summary')
    $bd = $br.Worksheets('Raw Data')
    Check 'Entire 1000000-trial run was retained' ($ok -and ($bd.Range('A1000001').Value2 -eq 1000000) -and ($br.Worksheets('Run Log').Range('B14').Value2 -eq 1000000))
    Check 'Final trial inputs and output agree' (Near $bd.Range('C1000001').Value2 ($bd.Range('B1000001').Value2*2) 1e-8)
    Check 'Summary and all exported trials have same mean' (Near $bs.Range('E5').Value2 $xl.WorksheetFunction.Average($bd.Range('C2:C1000001')) 1e-7)
    Check 'Input restored' ($sh.Range('B1').Value2 -eq 50)
    Check 'Uniform doubling gives expected mean' (Near $bs.Range('E5').Value2 100 0.4)
    $bs.Activate()
    $bs.Range('P5').Value2 = 100
    [void]$bs.Range('P5').Select()
    $xl.Calculate()
    [void]$xl.Run($tag+'Explore_Dashboard')
    $book = $xl.ActiveWorkbook
    $d = $book.Worksheets('Decision')
    Check 'Full dashboard mean agrees' (Near $d.Range('C28').Value2 $bs.Range('E5').Value2 1e-7)
    Check 'Full dashboard odds agree' (Near $d.Range('B5').Value2 $bs.Range('Q5').Value2 1e-10)
    Check 'Full dashboard has final trial' (Near $book.Worksheets('Trials').Range('A1000001').Value2 $bd.Range('C1000001').Value2 1e-8)
    $book.Close($false)
    $bs.Range('P5').Value2 = 201
    $bd.Range('C1000001').Value2 = 222
    $xl.Calculate()
    Check 'Final row contributes to target odds' (Near $bs.Range('R5').Value2 (1/1000000) 1e-12)
    Check 'Final row contributes to average excess' (Near $bs.Range('S5').Value2 21 1e-7)
    $br.Close($false)
    $bench.Close($false)
}
finally {
    $dog | Stop-Job -EA SilentlyContinue; $dog | Remove-Job -Force -EA SilentlyContinue
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    if ($xlPid) { Wait-Process -Id $xlPid -Timeout 20 -EA SilentlyContinue }
    Remove-Item $tmpRoot -Recurse -Force -EA SilentlyContinue
}
"`n$script:pass passed, $script:fail failed"
if ($script:fail -gt 0) { exit 1 }
