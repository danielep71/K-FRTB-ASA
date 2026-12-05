# Diagnostic for #427, on a branch that is never merged: times AddNavigationBars, sheet by
# sheet and call by call, in workbooks that reach Excel in different ways.
param([int]$Rounds = 2)
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent $PSScriptRoot
$tpl = Join-Path $repo 'src\workbook\FRTB_Template.xlsx'
$work = Join-Path ([System.IO.Path]::GetTempPath()) ('frtb-diag427-' + [guid]::NewGuid().ToString('N'))
$modDir = Join-Path $work 'mods'
New-Item -ItemType Directory -Path $modDir -Force | Out-Null
$enc = [System.Text.Encoding]::GetEncoding(1252)
$mods = @(Get-ChildItem (Join-Path $repo 'src\modules') -Filter '*.bas' | Sort-Object Name) +
        @(Get-ChildItem (Join-Path $repo 'tests\modules') -Filter '*.bas' | Sort-Object Name)
foreach ($m in $mods) {
    $text = [System.IO.File]::ReadAllText($m.FullName, $enc)
    $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
    [System.IO.File]::WriteAllText((Join-Path $modDir $m.Name), $text, $enc)
}

function Secs([scriptblock]$b) {
    $sw = [System.Diagnostics.Stopwatch]::StartNew(); & $b | Out-Null; $sw.Stop()
    return [math]::Round($sw.Elapsed.TotalSeconds, 2)
}
function New-Excel {
    $x = New-Object -ComObject Excel.Application
    $x.Visible = $false; $x.DisplayAlerts = $false
    return $x
}
function Close-Excel($x, $wb) {
    if ($wb -ne $null) { try { $wb.Close($false) } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    if ($x -ne $null) { try { $x.Quit() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 3
}
function Import-Modules($wb) {
    foreach ($m in $mods) { [void]$wb.VBProject.VBComponents.Import((Join-Path $modDir $m.Name)) }
}
function Prefix($wb) { return "'" + $wb.Name + "'!" }
function Nav($x, $wb, $case, $round, $pass) {
    $p = Prefix $wb
    $s = Secs { $x.Run($p + 'AddNavigationBars') }
    $log = [string]$x.Run($p + 'DiagTake')
    $sheets = @($log.Split(';') | Where-Object { $_ })
    $add = 0; $slow = 0; $n = 0
    foreach ($row in $sheets) {
        $f = $row.Split('|')
        $n += [int]$f[3]; $add += [double]$f[4]; $slow += [int]$f[6]
        Write-Host ("DIAGS {0} r{1} p{2} {3}" -f $case, $round, $pass, $row)
    }
    Write-Host ("DIAG  {0,-18} r{1} p{2} nav={3}s sheets={4} adds={5} addsum={6:0}ms slow={7}" -f $case, $round, $pass, $s, $sheets.Count, $n, $add, $slow)
}
function Copy-Template($name) {
    $path = Join-Path $work $name
    Copy-Item -LiteralPath $tpl -Destination $path -Force
    return $path
}

# Environment
$x = New-Excel
try {
    $exe = Join-Path $x.Path 'EXCEL.EXE'
    $os = Get-CimInstance Win32_OperatingSystem
    Write-Host ("ENV excel version={0} build={1} file={2} bits={3}" -f $x.Version, $x.Build, (Get-Item $exe).VersionInfo.ProductVersion, $(if ($exe -match 'x86') { 32 } else { 64 }))
    Write-Host ("ENV os={0} version={1} build={2}" -f $os.Caption, $os.Version, $os.BuildNumber)
    Write-Host ("ENV template sha256={0}" -f (Get-FileHash -LiteralPath $tpl -Algorithm SHA256).Hash.Substring(0, 16))
    $addins = @(); foreach ($a in $x.AddIns) { try { if ($a.Installed) { $addins += $a.Name } } catch {} }
    $com = @(); foreach ($c in $x.COMAddIns) { try { if ($c.Connect) { $com += $c.ProgId } } catch {} }
    Write-Host ("ENV addins=[{0}] comaddins=[{1}]" -f ($addins -join ','), ($com -join ','))
} finally { Close-Excel $x $null }

$cases = @('template', 'template-nofinish', 'source', 'excel-template', 'template-resaved', 'template-nonotes')
for ($round = 1; $round -le $Rounds; $round++) {
    $order = if ($round % 2 -eq 1) { $cases } else { $cases[($cases.Count - 1)..0] }
    foreach ($case in $order) {
        $x = $null; $wb = $null
        try {
            switch ($case) {
                'template' {
                    $x = New-Excel
                    $o = Secs { $script:wb = $x.Workbooks.Open((Copy-Template "t-$round.xlsx")) }; $wb = $script:wb
                    $i = Secs { Import-Modules $wb }
                    $f = Secs { $x.Run((Prefix $wb) + 'FinishWorkbook') }
                    Write-Host ("DIAG  {0,-18} r{1} open={2}s import={3}s finish={4}s" -f $case, $round, $o, $i, $f)
                }
                'template-nofinish' {
                    $x = New-Excel
                    $o = Secs { $script:wb = $x.Workbooks.Open((Copy-Template "n-$round.xlsx")) }; $wb = $script:wb
                    $i = Secs { Import-Modules $wb }
                    Write-Host ("DIAG  {0,-18} r{1} open={2}s import={3}s" -f $case, $round, $o, $i)
                }
                'source' {
                    $x = New-Excel
                    $wb = $x.Workbooks.Add()
                    $i = Secs { Import-Modules $wb }
                    $b = Secs { $x.Run((Prefix $wb) + 'BuildWorkbook') }
                    Write-Host ("DIAG  {0,-18} r{1} import={2}s build={3}s" -f $case, $round, $i, $b)
                }
                'excel-template' {
                    $x = New-Excel
                    $wb = $x.Workbooks.Add()
                    Import-Modules $wb
                    $x.Run((Prefix $wb) + 'BuildWorkbook')
                    $x.Run((Prefix $wb) + 'RemoveSheetShapes')
                    $x.DisplayAlerts = $false
                    $saved = Join-Path $work "x-$round.xlsx"
                    $wb.SaveAs($saved, 51)
                    Close-Excel $x $wb; $x = $null; $wb = $null
                    $x = New-Excel
                    $o = Secs { $script:wb = $x.Workbooks.Open($saved) }; $wb = $script:wb
                    $i = Secs { Import-Modules $wb }
                    $f = Secs { $x.Run((Prefix $wb) + 'FinishWorkbook') }
                    Write-Host ("DIAG  {0,-18} r{1} open={2}s import={3}s finish={4}s" -f $case, $round, $o, $i, $f)
                }
                'template-resaved' {
                    $x = New-Excel
                    $wb = $x.Workbooks.Open((Copy-Template "r0-$round.xlsx"))
                    $saved = Join-Path $work "r-$round.xlsx"
                    $wb.SaveAs($saved, 51)
                    Close-Excel $x $wb; $x = $null; $wb = $null
                    $x = New-Excel
                    $o = Secs { $script:wb = $x.Workbooks.Open($saved) }; $wb = $script:wb
                    $i = Secs { Import-Modules $wb }
                    $f = Secs { $x.Run((Prefix $wb) + 'FinishWorkbook') }
                    Write-Host ("DIAG  {0,-18} r{1} open={2}s import={3}s finish={4}s" -f $case, $round, $o, $i, $f)
                }
                'template-nonotes' {
                    $x = New-Excel
                    $wb = $x.Workbooks.Open((Copy-Template "c-$round.xlsx"))
                    $left = 0
                    foreach ($ws in $wb.Worksheets) {
                        try { if ($ws.ProtectContents) { $ws.Unprotect('') } } catch {}
                        try { [void]$ws.Cells.ClearComments() } catch {}
                        $left += $ws.Comments.Count
                    }
                    Import-Modules $wb
                    $f = Secs { $x.Run((Prefix $wb) + 'FinishWorkbook') }
                    Write-Host ("DIAG  {0,-18} r{1} notes-left={2} finish={3}s" -f $case, $round, $left, $f)
                }
            }
            Nav $x $wb $case $round 1
            Nav $x $wb $case $round 2
        } catch {
            Write-Host ("DIAG  {0,-18} r{1} ERROR {2}" -f $case, $round, $_.Exception.Message)
        } finally {
            Close-Excel $x $wb
        }
    }
}
Remove-Item -Recurse -Force $work -ErrorAction SilentlyContinue
Write-Host 'DIAG done'
