<#
.SYNOPSIS
    Runs every Excel check of K-FRTB-ASA on one commit, unattended, and writes
    a summary and a zipped bundle (#274).

.DESCRIPTION
    For the branch or commit given, on the Windows host with desktop Excel:
    1. refuses a checkout with changes to tracked files, fetches the branch
       and checks its commit out (detached);
    2. checks "Trust access to the VBA project object model"; when it is off
       it asks, and turns it on for your Windows user only when you answer Y.
       It also asks once whether to run the Trust Center error check below,
       unless a group policy sets the access: that check then cannot run.
       Nothing else is asked: the rest runs unattended;
    3. runs tools\Record-FRTB-ExcelRun.ps1: both builds, both compiles, the
       regression and both round trips, written to the evidence bundle
       test-results\excel-run-SHORTSHA and validated;
    4. opens a copy of the development workbook with its macros enabled for
       that Excel session only (AutomationSecurity Low; the Trust Center is
       not changed) and runs TEST_Acceptance.Test_RunAcceptanceInExcel_Silent:
       the sample run, the state after a failed run and after Clear outputs
       (#85), numeric text with a comma and with a point, the frozen panes,
       the autofilters, the Control descriptions (#203), the values Excel
       displays, the absence of dates, the view of every sheet (#206) and the
       invalid-row variant (#28). It writes acceptance.txt, and pictures of
       the sheets after a failed run, after Clear outputs and after the
       sample run. Then it takes a picture of every sheet, after Clear
       outputs and after a sample run, into the folder sheets (#316), and
       checks the cover (#611): a copy of the production workbook opens on
       Cover with its notice hidden and stays saved, before and after a save,
       and the saved file opened without macros shows the notice; cover.png
       is its picture;
    5. builds the workbook from source with the regression test, and the
       template from source, and records the SHA-256 of that template and of
       the committed one, with their differences (tools\compare_templates.py);
       then the ribbon tab (#353) and the CSV import (#529): in a copy of the
       development workbook, the example files of docs\csv\examples are
       staged, validated and committed after Clear inputs, a run must give the
       sample total, and the templates the workbook writes must equal
       docs\csv\templates; then the flow of a user as one sequence (#600), from
       the sample run to Clear portfolio data, with the workbook checked after
       each command;
    6. when you answered Y in step 2, checks the build's Trust Center error
       path: it turns the VBA project access off for one build and restores
       your setting as it was. When a group policy sets the access, it reports
       the check as not run;
    7. checks the synchronization (#72) on copies of both workbooks: Production
       and Development from the checkout, each followed by a compile and a
       run (and the regression for Development), with the workbook's
       calculation mode kept, and the regression test and its buttons in
       Development only (#597); a folder of downloaded modules; the failure path
       while the workbook is open in another Excel; and both launchers;
    8. writes summary.txt, zips the folder test-results\excel-check-SHORTSHA-
       TIME, copies the summary to the clipboard and shows the zip in Explorer.

    Each Excel this script starts is its own instance: your open workbooks
    and add-ins are not touched. A watchdog closes the Excel instances started
    by automation during the run after -TimeoutMinutes, so a dialog nobody
    answers cannot hang the run. When the run ends, also after a failure, the
    Excel instances it started that are still open are forced to close. An
    Excel you open yourself is never closed.
    For the run, Microsoft Print to PDF is the default printer, so Excel does
    not wait on a slow printer when it sets page setup; your default printer
    is restored at the end, also when the run fails. Without Microsoft Print
    to PDF the default printer is not changed. The script never pushes and
    changes no other Excel or Windows setting.
    Exit codes: 0 every check passed, 1 a check failed, 2 the run could not
    start (local changes, no Git or Python, the VBA project access refused).

.PARAMETER Branch
    The branch of origin to check out. Default: release/v0.5.0.

.PARAMETER Commit
    An exact commit to check instead of the head of -Branch.

.PARAMETER TimeoutMinutes
    The watchdog limit for the whole run. Default: 60.

.PARAMETER TrustCenterCheck
    Run the Trust Center error check without asking.

.PARAMETER Quick
    The quick profile: one development build with the regression test, then
    the acceptance checks. It leaves out the production build, the round
    trips, the pictures, the build from source and as a template, the ribbon
    tab, the CSV import, the Trust Center check and the synchronization, which
    the summary lists as NOT_RUN.
    It asks nothing: with the VBA project access off it stops with exit code 2.
    It is for a change to the workbook's sheets, not evidence: record a full
    run before an integration.

.PARAMETER Smoke
    The smoke profile: the quick profile with the acceptance checks that take
    most of the time left out (NUMERIC_TEXT, DATA_VALIDATION, KEY_HIGHLIGHTS,
    about 70 of the 100 seconds of the sixteen). It asks nothing, is not
    evidence, and lists the checks it left out as one ACCEPTANCE_LEFT_OUT line.
    It is for every change as it is made; the quick and full profiles are for
    before a merge and before an integration.

.PARAMETER Checks
    Only these acceptance checks, separated by commas, for example
    DATA_VALIDATION,KEY_HIGHLIGHTS. It is the quick profile with a list, for a
    change to the area those checks read. A name that is not a check is a FAIL.

.PARAMETER NoPrompt
    Ask nothing: the VBA project access must already be on, and the Trust
    Center error check runs only with -TrustCenterCheck.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tools\Check-FRTB-Excel.ps1

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tools\Check-FRTB-Excel.ps1 -Branch fix/123-slug
#>
[CmdletBinding()]
param(
    [string]$Branch = 'release/v0.5.0',
    [string]$Commit,
    [int]$TimeoutMinutes = 60,
    [switch]$TrustCenterCheck,
    [switch]$Quick,
    [switch]$Smoke,
    [ValidatePattern('^[A-Z_]+(,[A-Z_]+)*$')]
    [string]$Checks = '',
    [switch]$NoPrompt
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

# The smoke profile and a list of checks are the quick profile with fewer acceptance checks
$subset = if ($Checks) { $Checks } elseif ($Smoke) { 'SMOKE' } else { '' }
if ($subset) { $Quick = [switch]$true }

$msoAutomationSecurityLow = 1
$msoAutomationSecurityForceDisable = 3
$xlScreen = 1
$xlBitmap = 2
$sheetPictureRows = 60
$sheetPictureColumns = 26
$pictureAttempts = 4
$amountTolerance = 0.01
$script:results = New-Object System.Collections.Generic.List[object]
# Instances that had not ended ten seconds after Quit, until they end (#571)
$script:lateQuits = New-Object System.Collections.Generic.List[object]
# Each Excel the script started and each collection of Close-Excel, with its time
$script:comEvents = New-Object System.Collections.Generic.List[object]

function Get-Timestamp {
    $now = [DateTimeOffset]::Now
    return $now.ToString('yyyy-MM-ddTHH:mm:ss') + $now.ToString('zzz')
}

function Write-Log {
    param([string]$Text)
    $line = '{0}  {1}' -f (Get-Date).ToString('HH:mm:ss'), $Text
    Write-Host $line
    if ($script:logPath) { Add-Content -Path $script:logPath -Value $line -Encoding UTF8 }
}

function Add-Result {
    # One line of the summary: a check, PASS, FAIL or NOT_RUN, and a detail
    param([string]$Name, [string]$Result, [string]$Detail)
    $script:results.Add([pscustomobject]@{ Name = $Name; Result = $Result; Detail = $Detail })
    Write-Log ('{0,-28} {1,-8} {2}' -f $Name, $Result, $Detail)
}

function Stop-NotStarted {
    param([string]$Reason)
    Write-Host ''
    Write-Host "NOT STARTED: $Reason"
    exit 2
}

function Release-Com {
    # Every reference the wrapper holds, not one: the same sheet read twice
    # is one wrapper that counts two (#514)
    param($Object)
    if ($null -ne $Object) {
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object) } catch { }
    }
}

function Get-ComProperty {
    param($Object, [string]$Name, [object[]]$Arguments = @())
    return ,([System.__ComObject].InvokeMember($Name, [System.Reflection.BindingFlags]::GetProperty,
                                               $null, $Object, $Arguments))
}

function Set-ComProperty {
    param($Object, [string]$Name, $Value)
    [void][System.__ComObject].InvokeMember($Name, [System.Reflection.BindingFlags]::SetProperty,
                                            $null, $Object, @($Value))
}

function Invoke-ComMethod {
    param($Object, [string]$Name, [object[]]$Arguments = @())
    return ,([System.__ComObject].InvokeMember($Name, [System.Reflection.BindingFlags]::InvokeMethod,
                                               $null, $Object, $Arguments))
}

function Get-SecurityKey {
    param([string]$Version)
    return "HKCU:\Software\Microsoft\Office\$Version\Excel\Security"
}

function Get-VbaAccess {
    # The value Excel uses: a policy, when set, wins over the user's setting
    param([string]$Version)
    foreach ($root in @('HKCU:\Software\Policies\Microsoft\Office', 'HKCU:\Software\Microsoft\Office')) {
        $item = Get-ItemProperty -LiteralPath "$root\$Version\Excel\Security" -Name 'AccessVBOM' -ErrorAction SilentlyContinue
        if ($null -ne $item) {
            return [pscustomobject]@{ Value = [int]$item.AccessVBOM; Policy = ($root -like '*Policies*') }
        }
    }
    return [pscustomobject]@{ Value = 0; Policy = $false }
}

function Set-VbaAccess {
    param([string]$Version, [int]$Value)
    $key = Get-SecurityKey $Version
    if (-not (Test-Path -LiteralPath $key)) { [void](New-Item -Path $key -Force) }
    Set-ItemProperty -LiteralPath $key -Name 'AccessVBOM' -Value $Value -Type DWord
}

function Get-UserVbaAccess {
    # The user's own setting, or $null when it is absent; a policy is not read
    param([string]$Version)
    $item = Get-ItemProperty -LiteralPath (Get-SecurityKey $Version) -Name 'AccessVBOM' -ErrorAction SilentlyContinue
    if ($null -eq $item) { return $null }
    return [int]$item.AccessVBOM
}

function Restore-UserVbaAccess {
    # Puts the user's setting back as Get-UserVbaAccess found it, absent included
    param([string]$Version, $Value)
    if ($null -eq $Value) {
        Remove-ItemProperty -LiteralPath (Get-SecurityKey $Version) -Name 'AccessVBOM' -ErrorAction SilentlyContinue
    } else {
        Set-VbaAccess $Version ([int]$Value)
    }
}

function Get-DefaultPrinterName {
    $printer = Get-CimInstance -ClassName Win32_Printer -Filter 'Default = TRUE' -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($null -eq $printer) { return $null }
    return [string]$printer.Name
}

function ConvertTo-WqlLiteral {
    # A WQL string literal escapes every backslash and quote with a backslash,
    # so a shared printer \\server\queue is written \\\\server\\queue (#304)
    param([string]$Text)
    return $Text.Replace('\', '\\').Replace("'", "\'")
}

function Set-DefaultPrinter {
    # True when the printer exists and Windows made it the default
    param([string]$Name)
    $wql = ConvertTo-WqlLiteral $Name
    $printer = Get-CimInstance -ClassName Win32_Printer -Filter "Name = '$wql'" -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($null -eq $printer) { return $false }
    $result = Invoke-CimMethod -InputObject $printer -MethodName SetDefaultPrinter -ErrorAction SilentlyContinue
    return ($null -ne $result -and $result.ReturnValue -eq 0)
}

function Read-YesNo {
    param([string]$Question)
    if ($NoPrompt) { return $false }
    $answer = Read-Host "$Question [Y/N]"
    return ($answer -match '^\s*(y|yes|s|si)\s*$')
}

function Invoke-Tool {
    # Runs a PowerShell tool of the checkout in its own process, writes its
    # output to a log of the bundle and returns the exit code
    param([string]$LogName, [string[]]$Arguments)
    $logFile = Join-Path $script:bundle $LogName
    # A native tool's standard error is output here, not a terminating error
    $ErrorActionPreference = 'Continue'
    # The tool's output is shown as it runs and kept in the log
    $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass @Arguments 2>&1 |
        ForEach-Object { $line = [string]$_; Write-Host "   $line"; $line }
    $code = $LASTEXITCODE
    $output | Set-Content -Path $logFile -Encoding UTF8
    Add-Content -Path $logFile -Value "EXIT=$code" -Encoding UTF8
    return $code
}

function New-Excel {
    # A new Excel instance; Low enables the macros of the workbooks it opens
    # for this instance only, ForceDisable runs none
    param([int]$Security)
    $null = Write-LateQuits
    $script:comEvents.Add([pscustomobject]@{ What = 'Excel started'; At = Get-Date })
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = $Security
    $excel.Visible = $true
    return $excel
}

function Get-ExcelProcessId {
    # The process of an Excel instance, from its main window; 0 when unknown
    param($Excel)
    if ($null -eq $Excel) { return 0 }
    try {
        if (-not ('KFrtbAsa.ExcelWindow' -as [type])) {
            Add-Type -Namespace KFrtbAsa -Name ExcelWindow -MemberDefinition `
                '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);'
        }
        $processId = [uint32]0
        [void][KFrtbAsa.ExcelWindow]::GetWindowThreadProcessId([IntPtr][long]$Excel.Hwnd, [ref]$processId)
        return [int]$processId
    } catch {
        return 0
    }
}

function Write-LateQuits {
    # An instance that had not ended ten seconds after Quit: when it ended,
    # by its Exited event, and what the script did last before that, to find
    # what kept it alive (#571). A diagnostic only: it never stops the check
    try {
        foreach ($late in $script:lateQuits.ToArray()) {
            $process = $late.Process
            if (-not $process.HasExited) { $late.Seen = Get-Date; continue }
            $event = @(Get-Event -SourceIdentifier $late.Source -ErrorAction SilentlyContinue) | Select-Object -First 1
            # Only what happened between the Quit and the exit can have ended it;
            # without the exit event, the exit is known only to have come before now
            if ($null -ne $event) {
                $exit = $event.TimeGenerated
                $ended = 'at ' + $exit.ToString('HH:mm:ss.fff') + (' ({0:0.0} s after Quit)' -f ($exit - $late.Quit).TotalSeconds)
            } else {
                $exit = Get-Date
                $ended = 'between ' + $late.Seen.ToString('HH:mm:ss.fff') + ' and ' + $exit.ToString('HH:mm:ss.fff')
            }
            $before = 'none'
            foreach ($com in $script:comEvents) {
                if ($com.At -gt $late.Quit -and $com.At -le $exit) { $before = $com.What + ' at ' + $com.At.ToString('HH:mm:ss.fff') }
            }
            Write-Log "EXCEL_QUIT_LATE=$($late.Stage), process $($process.Id) ended $ended; Quit at $($late.Quit.ToString('HH:mm:ss.fff')); last COM event of the script before the exit: $before"
            Unregister-Event -SourceIdentifier $late.Source -ErrorAction SilentlyContinue
            Remove-Event -SourceIdentifier $late.Source -ErrorAction SilentlyContinue
            [void]$script:lateQuits.Remove($late)
        }
    } catch {
        Write-Log "EXCEL_QUIT_LATE=not followed further: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))"
        $script:lateQuits.Clear()
    }
}

function Close-Excel {
    # Close the workbook and quit Excel. The process ends only once nothing
    # holds a COM object of it: a sheet or a cell that a variable of this
    # script still held kept the instance open after Quit (#514). Only one
    # Excel at a time runs inside this script, so every COM object a script
    # variable holds is of the one that closes, and all are released. An
    # instance still running ten seconds later is logged with its stage and
    # followed until it ends (#571); the end of the run closes it (#509)
    param($Excel, $Workbook, [string]$Stage)
    $null = Write-LateQuits
    $processId = Get-ExcelProcessId $Excel
    if ($null -ne $Workbook) { try { $Workbook.Close($false) } catch { } }
    if ($null -ne $Excel) { try { $Excel.Quit() } catch { } }
    $quitAt = Get-Date
    Release-Com $Workbook
    Release-Com $Excel
    foreach ($variable in @(Get-Variable -Scope Script | Where-Object { $_.Value -is [System.__ComObject] })) {
        Release-Com $variable.Value
        $variable.Value = $null
    }
    # Twice: a wrapper whose finalizer runs in the first pass is collected in the second
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    $script:comEvents.Add([pscustomobject]@{ What = "collection after $Stage"; At = Get-Date })
    if ($processId -gt 0) {
        $process = Get-Process -Id $processId -ErrorAction SilentlyContinue
        if ($null -ne $process -and -not $process.WaitForExit(10000)) {
            Write-Log "EXCEL_NOT_QUIT=$Stage, process $processId still running ten seconds after Quit"
            $source = "K-FRTB-ASA-ExcelExited-$processId"
            try {
                $process.EnableRaisingEvents = $true
                [void](Register-ObjectEvent -InputObject $process -EventName Exited -SourceIdentifier $source)
            } catch { }
            $script:lateQuits.Add([pscustomobject]@{ Stage = $Stage; Process = $process; Quit = $quitAt; Seen = Get-Date; Source = $source })
        }
    }
}

function Invoke-Macro {
    # Application.Run of a macro of that workbook, with up to two arguments
    param($Excel, $Workbook, [string]$Macro, [object[]]$Arguments = @())
    $name = "'" + $Workbook.Name + "'!" + $Macro
    switch ($Arguments.Count) {
        0 { return $Excel.Run($name) }
        1 { return $Excel.Run($name, $Arguments[0]) }
        2 { return $Excel.Run($name, $Arguments[0], $Arguments[1]) }
        default { throw "Invoke-Macro takes at most two arguments, not $($Arguments.Count)" }
    }
}

function Test-ProjectCompiles {
    # Debug > Compile VBAProject through the VBA editor's own command (ID 578):
    # Excel disables it after a compile that found no error
    param($Excel)
    $vbe = Get-ComProperty $Excel 'VBE'
    $bars = Get-ComProperty $vbe 'CommandBars'
    $control = Invoke-ComMethod $bars 'FindControl' @(1, 578)
    if ($null -eq $control) { $control = Invoke-ComMethod $bars 'FindControl' @([System.Reflection.Missing]::Value, 578) }
    if ($null -eq $control) { return $false }
    if ([bool](Get-ComProperty $control 'Enabled')) { [void](Invoke-ComMethod $control 'Execute') }
    return -not [bool](Get-ComProperty $control 'Enabled')
}

function Get-AutomationExcelIds {
    # The process IDs of the Excel instances started through COM, which have
    # /automation on their command line; an Excel opened by hand has not
    @(Get-CimInstance -ClassName Win32_Process -Filter "Name = 'EXCEL.EXE'" -ErrorAction SilentlyContinue |
        Where-Object { [string]$_.CommandLine -match '(?i)[/-]automation\b' } |
        ForEach-Object { [int]$_.ProcessId })
}

function Stop-TimedOutLauncher {
    # A launcher past its limit: end its whole process tree (cmd.exe, the
    # powershell.exe it runs) and the Excel instances started by automation
    # since the launcher began, then wait for them to go (#279). An Excel
    # opened by hand, or running before the launcher, is never touched
    param($Process, [int[]]$ExcelBefore)
    # taskkill reports a tree that already ended on standard error: not an error here
    $ErrorActionPreference = 'Continue'
    & taskkill.exe /PID $Process.Id /T /F 2>&1 | Out-Null
    $stray = @(Get-AutomationExcelIds | Where-Object { $ExcelBefore -notcontains $_ })
    foreach ($id in $stray) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    try { [void]$Process.WaitForExit(30000) } catch { }
    foreach ($id in $stray) { Wait-Process -Id $id -Timeout 30 -ErrorAction SilentlyContinue }
}

function Stop-ExcelLeftOpen {
    # The end of the run: force the Excel instances started by automation
    # since the run began to close, and wait for them to go (#509). The run
    # has saved and closed its workbooks by then, so an instance that is
    # still open is one that did not quit. An Excel opened by hand, or
    # running before the run, is never touched. Returns how many it closed
    param([int[]]$ExcelBefore)
    # An instance that was just told to quit has ten seconds to go by itself
    $patience = (Get-Date).AddSeconds(10)
    do {
        $left = @(Get-AutomationExcelIds | Where-Object { $ExcelBefore -notcontains $_ })
        if ($left.Count -eq 0) { return 0 }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $patience)
    foreach ($id in $left) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    foreach ($id in $left) { Wait-Process -Id $id -Timeout 30 -ErrorAction SilentlyContinue }
    return $left.Count
}

function Assert-TimeLeft {
    # No stage starts after the time limit: the watchdog closes the Excel
    # instances still running, and the stages left are reported as not run
    if ((Get-Date) -ge $script:deadline) {
        throw "the $TimeoutMinutes-minute limit was reached; the remaining checks did not run"
    }
}

function Find-TagRow {
    # The row of a tagged table, as CORE_Input.FindTagRow finds it; that
    # module is private to the VBA project, so Application.Run cannot call it
    param($Sheet, [string]$Tag)
    for ($r = 1; $r -le 400; $r++) {
        if (([string]$Sheet.Cells.Item($r, 3).Value2).Trim().ToUpperInvariant().StartsWith("[$Tag]")) { return $r }
    }
    throw "$($Sheet.Name) has no [$Tag] table"
}

function Get-ExpectedTotal {
    # The sample's TOTAL on Test_Expected, written there from the reference
    param($Workbook)
    $ws = $Workbook.Worksheets.Item('Test_Expected')
    for ($r = 6; $r -le 120; $r++) {
        if ([string]$ws.Cells.Item($r, 3).Value2 -eq 'TOTAL') { return [double]$ws.Cells.Item($r, 4).Value2 }
    }
    throw 'Test_Expected has no TOTAL row'
}

function Get-StagingStatuses {
    # The status in D8 of the staging sheet of each kind, as one text: the single status
    # when all of them have it, else each sheet with its status
    param($Workbook, [string[]]$Kinds)
    $statuses = @($Kinds | ForEach-Object { [string]$Workbook.Worksheets.Item("Import_$_").Range('D8').Value2 })
    if (@($statuses | Select-Object -Unique).Count -eq 1) { return $statuses[0] }
    return (@(for ($i = 0; $i -lt $Kinds.Count; $i++) { "Import_$($Kinds[$i])=$($statuses[$i])" }) -join ', ')
}

function Export-SheetPicture {
    # Best effort: a picture of the top of a sheet, as Excel shows it.
    # Chart.Paste right after CopyPicture sometimes pastes nothing, and the
    # empty chart would export as a blank picture: copy and paste again until
    # the chart holds the picture, and never count a blank one (#324)
    param($Workbook, [string]$Sheet, [string]$Address, [string]$Path)
    $chartObject = $null
    try {
        $ws = $Workbook.Worksheets.Item($Sheet)
        [void]$ws.Activate()
        # The sheets are protected without a password (#349); the chart needs the
        # protection lifted, and the next command protects the sheet again.
        if ($ws.ProtectContents) { [void]$ws.Unprotect('') }
        $range = $ws.Range($Address)
        # Right of the range, so the copies never picture the chart itself
        $chartObject = $ws.ChartObjects().Add([double]$range.Left + [double]$range.Width + 20, [double]$range.Top,
                                              [double]$range.Width + 4, [double]$range.Height + 4)
        for ($attempt = 1; $attempt -le $pictureAttempts; $attempt++) {
            try {
                [void]$range.CopyPicture($xlScreen, $xlBitmap)
                [void]$chartObject.Activate()
                [void]$chartObject.Chart.Paste()
            } catch {
                Write-Log "   picture of $Sheet, attempt $($attempt): $($_.Exception.Message)"
            }
            if ([int]$chartObject.Chart.Shapes.Count -gt 0) { break }
            Start-Sleep -Milliseconds 500
        }
        if ([int]$chartObject.Chart.Shapes.Count -eq 0) {
            Write-Log "   picture of $Sheet not taken: the chart stayed empty after $pictureAttempts attempts"
            return $false
        }
        [void]$chartObject.Chart.Export($Path)
        return $true
    } catch {
        Write-Log "   picture of $Sheet not taken: $($_.Exception.Message)"
        return $false
    } finally {
        if ($null -ne $chartObject) { try { [void]$chartObject.Delete() } catch { } }
    }
}

function Test-LogMentions {
    # True when the log holds the text, whatever line breaks the console put
    # inside it: a child PowerShell wraps its error messages at the window
    # width (#324)
    param([string]$Path, [string]$Text)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    $content = (Get-Content -LiteralPath $Path -Raw) -replace '\s+', ' '
    return $content.Contains(($Text -replace '\s+', ' '))
}

function ConvertTo-ColumnName {
    # 1 -> A, 26 -> Z, 27 -> AA
    param([int]$Number)
    $name = ''
    while ($Number -gt 0) {
        $rest = ($Number - 1) % 26
        $name = [string][char](65 + $rest) + $name
        $Number = [int][Math]::Floor(($Number - 1) / 26)
    }
    return $name
}

function Get-RibbonIds {
    # The id of every control and container of a custom UI part, sorted
    param([string]$XmlText)
    $document = New-Object System.Xml.XmlDocument
    $document.LoadXml($XmlText)
    $ids = @()
    foreach ($node in $document.SelectNodes('//*[@id]')) { $ids += [string]$node.GetAttribute('id') }
    return @($ids | Sort-Object)
}

function Get-RibbonImageCount {
    # How many distinct icons a custom UI part names with an image attribute
    param([string]$XmlText)
    $document = New-Object System.Xml.XmlDocument
    $document.LoadXml($XmlText)
    $names = @()
    foreach ($node in $document.SelectNodes('//*[@image]')) { $names += [string]$node.GetAttribute('image') }
    return @($names | Sort-Object -Unique).Count
}

function Get-RibbonPart {
    # What a saved workbook carries of the ribbon: the ids of the custom UI
    # part that a relationship of the package of the right type points to,
    # whether such a relationship points to a part that exists, and whether
    # the VBA project is still there
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $ids = @()
    $relationship = $false
    $project = $false
    $images = 0
    $archive = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $project = ($null -ne $archive.GetEntry('xl/vbaProject.bin'))
        $rels = $archive.GetEntry('_rels/.rels')
        if ($null -ne $rels) {
            $reader = New-Object System.IO.StreamReader($rels.Open())
            try { $relsText = $reader.ReadToEnd() } finally { $reader.Dispose() }
            $document = New-Object System.Xml.XmlDocument
            $document.LoadXml($relsText)
            foreach ($node in $document.SelectNodes('//*[local-name()=''Relationship'']')) {
                if ([string]$node.GetAttribute('Type') -notmatch '/ui/extensibility$') { continue }
                # A target is relative to the package root, with or without a leading slash
                $target = ([string]$node.GetAttribute('Target')).TrimStart('/')
                $entry = $archive.GetEntry($target)
                if ($null -eq $entry) { continue }
                $reader = New-Object System.IO.StreamReader($entry.Open())
                try { $ids = Get-RibbonIds $reader.ReadToEnd() } finally { $reader.Dispose() }
                $relationship = $true
                # The icons: relationships of the part of the image type whose target is a part of the package
                $partRels = $archive.GetEntry(($target -replace '/([^/]+)$', '/_rels/$1.rels'))
                if ($null -ne $partRels) {
                    $reader = New-Object System.IO.StreamReader($partRels.Open())
                    try { $partRelsText = $reader.ReadToEnd() } finally { $reader.Dispose() }
                    $partRelsDocument = New-Object System.Xml.XmlDocument
                    $partRelsDocument.LoadXml($partRelsText)
                    $folder = ($target -replace '/[^/]+$', '')
                    foreach ($rel in $partRelsDocument.SelectNodes('//*[local-name()=''Relationship'']')) {
                        if ([string]$rel.GetAttribute('Type') -notmatch '/relationships/image$') { continue }
                        $imageTarget = [string]$rel.GetAttribute('Target')
                        $imagePath = if ($imageTarget.StartsWith('/')) { $imageTarget.TrimStart('/') } else { "$folder/$imageTarget" }
                        if ($null -ne $archive.GetEntry($imagePath)) { $images++ }
                    }
                }
                break
            }
        }
    } finally { $archive.Dispose() }
    return [pscustomobject]@{ Ids = @($ids); Relationship = $relationship; Project = $project; Images = $images }
}

function Test-RibbonPart {
    # True when the workbook carries the part of the source, its relationship
    # and its VBA project; the detail says what was found
    param([string]$Path, [string[]]$SourceIds, [int]$SourceImages)
    $found = Get-RibbonPart $Path
    $same = ($found.Ids.Count -gt 0) -and ((@($found.Ids) -join ',') -eq (@($SourceIds) -join ','))
    $detail = "controls $($found.Ids.Count) of $($SourceIds.Count); icons $($found.Images) of $SourceImages; relationship to the part: $($found.Relationship); VBA project: $($found.Project)"
    return [pscustomobject]@{ Ok = ($same -and $found.Relationship -and $found.Project -and ($found.Images -eq $SourceImages)); Detail = $detail }
}

function Get-PictureAddress {
    # From A1 to the last used cell of a sheet, at most $sheetPictureRows rows
    # and $sheetPictureColumns columns
    param($Sheet)
    $used = $Sheet.UsedRange
    $lastRow = [Math]::Min([int]$used.Row + [int]$used.Rows.Count - 1, $sheetPictureRows)
    $lastColumn = [Math]::Min([int]$used.Column + [int]$used.Columns.Count - 1, $sheetPictureColumns)
    return 'A1:' + (ConvertTo-ColumnName $lastColumn) + $lastRow
}

# ------------------------------------------------------------------ start
foreach ($tool in @('git', 'python')) {
    if ($null -eq (Get-Command $tool -ErrorAction SilentlyContinue)) { Stop-NotStarted "$tool is not on PATH." }
}
$changes = & git status --porcelain --untracked-files=no
if ($changes) { Stop-NotStarted "the checkout has local changes; commit or stash them first:`n$($changes -join "`n")" }

Write-Host "== Checking out $(if ($Commit) { $Commit } else { "origin/$Branch" })"
& git fetch origin $Branch
if ($LASTEXITCODE -ne 0) { Stop-NotStarted "git fetch origin $Branch failed." }
$target = if ($Commit) { $Commit } else { "origin/$Branch" }
$sha = (& git rev-parse --verify "$target^{commit}").Trim()
if ($LASTEXITCODE -ne 0 -or -not $sha) { Stop-NotStarted "$target is not a commit." }
& git -c advice.detachedHead=false switch --detach $sha
if ($LASTEXITCODE -ne 0) { Stop-NotStarted "git switch --detach $sha failed." }
$short = $sha.Substring(0, 7)

$profileName = if ($Checks) { "$short-checks" } elseif ($Smoke) { "$short-smoke" } elseif ($Quick) { "$short-quick" } else { $short }
$script:bundle = Join-Path $repoRoot ("test-results\excel-check-$profileName-" + (Get-Date -Format 'yyyyMMdd-HHmmss'))
[void](New-Item -ItemType Directory -Path $script:bundle -Force)
$script:logPath = Join-Path $script:bundle 'check.log'
Write-Log "CANDIDATE=$sha"
Write-Log "BRANCH=$Branch"
Write-Log "PROFILE=$(if ($Checks) { 'checks' } elseif ($Smoke) { 'smoke' } elseif ($Quick) { 'quick' } else { 'full' })"
Write-Log "START=$(Get-Timestamp)"

# The Excel version tells which registry key holds the VBA project access.
# Excel that cannot start is a check that could not start: exit 2, not 1
try {
    $probe = New-Object -ComObject Excel.Application
    $excelVersion = [string]$probe.Version
    Write-Log "EXCEL=$excelVersion $([string]$probe.Build)"
    Close-Excel $probe $null 'EXCEL_VERSION'
} catch {
    Stop-NotStarted "Excel could not be started: $($_.Exception.Message)"
}

$access = Get-VbaAccess $excelVersion
$trustChange = ''
if ($access.Value -ne 1) {
    if ($access.Policy) { Stop-NotStarted 'a group policy turns the VBA project access off.' }
    if ($Quick) {
        Stop-NotStarted 'Trust access to the VBA project object model is off (File > Options > Trust Center > Trust Center Settings > Macro Settings). The quick profile asks nothing: turn it on, or run the full check once, which offers to.'
    }
    if (-not (Read-YesNo "Trust access to the VBA project object model is off. Turn it on for your Windows user?")) {
        Stop-NotStarted 'Trust access to the VBA project object model is off (File > Options > Trust Center > Trust Center Settings > Macro Settings).'
    }
    Set-VbaAccess $excelVersion 1
    $trustChange = 'VBA project access turned on by tools\Check-FRTB-Excel.ps1 at the operator''s request'
    Write-Log 'TRUST_CHANGE=VBA project access turned on'
}
$runTrustCheck = [bool]$TrustCenterCheck
if ($access.Policy) {
    # Only the user's setting can be turned off; the policy would keep the access on
    Write-Log 'TRUST_CHECK=not run: a group policy sets the VBA project access'
} elseif (-not $runTrustCheck -and -not $Quick) {
    $runTrustCheck = Read-YesNo 'Also check the build''s Trust Center error path? It turns the VBA project access off for one build and back on.'
}
Write-Host ''
Write-Host 'The rest runs unattended. Do not use the Excel windows that open.'
Write-Host ''

# Watchdog: once the limit passes, it closes the Excel instances started by
# automation during this run. Excel started through COM, by this script or by
# the tools it runs, has /automation on its command line; an Excel the
# operator opens has not, so it is never closed. It keeps closing them until
# the run stops it, and the run starts no new stage after the limit (#274)
$excelBefore = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$script:deadline = (Get-Date).AddMinutes($TimeoutMinutes)
$watchdog = Start-Job -ArgumentList @($excelBefore, $script:deadline.ToString('o')) -ScriptBlock {
    param($before, $deadlineText)
    $limit = [DateTime]::Parse($deadlineText, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
    while ((Get-Date) -lt $limit) { Start-Sleep -Seconds 5 }
    while ($true) {
        Get-CimInstance -ClassName Win32_Process -Filter "Name = 'EXCEL.EXE'" -ErrorAction SilentlyContinue |
            Where-Object { ($before -notcontains $_.ProcessId) -and ([string]$_.CommandLine -match '(?i)[/-]automation\b') } |
            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        Start-Sleep -Seconds 5
    }
}

$development = Join-Path $repoRoot "dist\K-FRTB-ASA-development.xlsm"
$production = Join-Path $repoRoot "dist\K-FRTB-ASA-production.xlsm"

# Excel queries the default printer whenever a workbook sets its page setup;
# a slow printer shows "Waiting for printer connection" in every build. The
# run uses Microsoft Print to PDF, which answers at once, and puts the
# operator's default printer back in the finally block below (#304). The log
# names no printer of the operator.
$pdfPrinter = 'Microsoft Print to PDF'
$printerBefore = Get-DefaultPrinterName
$printerChanged = $false

try {
    if ($printerBefore -eq $pdfPrinter) {
        Write-Log "PRINTER=$pdfPrinter is already the default printer"
    } elseif (Set-DefaultPrinter $pdfPrinter) {
        $printerChanged = $true
        Write-Log "PRINTER=$pdfPrinter is the default printer for this run"
    } else {
        Write-Log "PRINTER=default printer unchanged: $pdfPrinter is not installed"
    }

    # -------------------------------------------------------- 1. recorded run
    Assert-TimeLeft
    if ($Quick) {
        Assert-TimeLeft
        Write-Host '== Development build with the regression test (quick profile)'
        $code = Invoke-Tool 'build-development.log' @('-File', 'tools\Build-Workbook.ps1', '-RunTests',
                                                     '-OutputPath', $development, '-Force')
        Add-Result 'BUILD_DEVELOPMENT' $(if ($code -eq 0) { 'PASS' } else { 'FAIL' }) "exit code $code; regression through -RunTests"
        if (-not (Test-Path -LiteralPath $development)) { throw 'the development build left no workbook in dist\' }
    } else {
        Write-Host '== Recorded run (builds, compiles, regression, round trips)'
        $recordArgs = @('-File', 'tools\Record-FRTB-ExcelRun.ps1')
        if ($trustChange) { $recordArgs += @('-TrustChange', $trustChange) }
        $code = Invoke-Tool 'record.log' $recordArgs
        $recordBundle = Join-Path $repoRoot "test-results\excel-run-$short"
        if ($code -eq 0) {
            Add-Result 'RECORDED_RUN' 'PASS' "bundle test-results\excel-run-$short validated"
        } else {
            Add-Result 'RECORDED_RUN' 'FAIL' "exit code $code; see record.log and $recordBundle"
        }
        if (-not (Test-Path -LiteralPath $development) -or -not (Test-Path -LiteralPath $production)) {
            throw 'the recorded run did not leave both workbooks in dist\'
        }
    }

    # ------------------------------------------------------ 2. acceptance
    Assert-TimeLeft
    Write-Host '== Acceptance checks in Excel'
    $copy = Join-Path $script:bundle 'acceptance.xlsm'
    Copy-Item -LiteralPath $development -Destination $copy -Force
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($copy)
        if ($subset) {
            [void](Invoke-Macro $excel $workbook 'TEST_Acceptance.Test_RunAcceptanceSubset_Silent' @($subset))
        } else {
            [void](Invoke-Macro $excel $workbook 'TEST_Acceptance.Test_RunAcceptanceInExcel_Silent')
        }
        $ws = $workbook.Worksheets.Item('Acceptance')
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add([string]$ws.Range('C2').Value2)
        $seconds = New-Object System.Collections.Generic.List[string]
        for ($r = 5; $r -le 40; $r++) {
            $name = [string]$ws.Cells.Item($r, 3).Value2
            if (-not $name) { break }
            $result = [string]$ws.Cells.Item($r, 4).Value2
            $detail = [string]$ws.Cells.Item($r, 5).Value2
            $lines.Add("$name=$result | $detail")
            $seconds.Add(('{0}={1}' -f $name, [string]$ws.Cells.Item($r, 6).Value2))
            $summaryResult = if ($result -eq 'SKIPPED') { 'FAIL' } else { $result }
            Add-Result "ACCEPTANCE_$name" $summaryResult $detail
        }
        $lines | Set-Content -Path (Join-Path $script:bundle 'acceptance.txt') -Encoding UTF8
        # The seconds of each check, to see which ones the quick profile can leave out
        Write-Log ('ACCEPTANCE_SECONDS           ' + ($seconds -join ' '))
        [void](Export-SheetPicture $workbook 'Acceptance' 'B2:E14' (Join-Path $script:bundle 'acceptance.png'))
    } catch {
        Add-Result 'ACCEPTANCE' 'FAIL' "stopped: $($_.Exception.Message)"
    } finally {
        Close-Excel $excel $workbook 'ACCEPTANCE'
    }

    # The full profile only: the pictures, the builds, the Trust Center check and the synchronization
    if ($Quick) {
        Add-Result 'NOT_RUN_IN_QUICK' 'NOT_RUN' 'production build, round trips, pictures, cover, builds from source and as a template, ribbon tab, CSV import, user flow, Trust Center check, synchronization'
    }
    if (-not $Quick) {
    # Pictures of the states #85 and #203 are about, for the record
    Assert-TimeLeft
    Write-Host '== Pictures'
    $copy = Join-Path $script:bundle 'pictures.xlsm'
    Copy-Item -LiteralPath $development -Destination $copy -Force
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($copy)
        [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent')
        [void](Export-SheetPicture $workbook 'Results' 'A1:H30' (Join-Path $script:bundle 'results.png'))
        [void](Export-SheetPicture $workbook 'Control' 'A1:G16' (Join-Path $script:bundle 'control.png'))
        $girr = $workbook.Worksheets.Item('P_GIRR')
        $tagRow = Find-TagRow $girr 'GIRR_RW'
        $cell = $girr.Cells.Item($tagRow + 2, 4)
        $saved = $cell.Value2
        [void]$cell.ClearContents()
        [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent')
        [void](Export-SheetPicture $workbook 'Results' 'A1:H12' (Join-Path $script:bundle 'failed-results.png'))
        [void](Export-SheetPicture $workbook 'Out_Summary' 'A1:F10' (Join-Path $script:bundle 'failed-out-summary.png'))
        [void](Export-SheetPicture $workbook 'Log' 'A1:F12' (Join-Path $script:bundle 'failed-log.png'))
        $cell.Value2 = $saved
        [void](Invoke-Macro $excel $workbook 'M_Main.ClearOutputs')
        [void](Export-SheetPicture $workbook 'Results' 'A1:H12' (Join-Path $script:bundle 'cleared-results.png'))
        Add-Result 'PICTURES' 'PASS' 'results, control, failed-results, failed-out-summary, failed-log, cleared-results'
    } catch {
        Add-Result 'PICTURES' 'FAIL' "stopped: $($_.Exception.Message)"
    } finally {
        Close-Excel $excel $workbook 'PICTURES'
    }

    # Every sheet, before and after a sample run, for the review of #206.
    # The development workbook is saved with results, so Clear outputs first.
    Assert-TimeLeft
    Write-Host '== Sheet pictures'
    $copy = Join-Path $script:bundle 'sheets.xlsm'
    $sheetFolder = Join-Path $script:bundle 'sheets'
    [void](New-Item -ItemType Directory -Path $sheetFolder -Force)
    Copy-Item -LiteralPath $development -Destination $copy -Force
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($copy)
        $wanted = 0; $taken = 0
        foreach ($stage in @('before', 'after')) {
            if ($stage -eq 'before') { [void](Invoke-Macro $excel $workbook 'M_Main.ClearOutputs') }
            if ($stage -eq 'after') { [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent') }
            foreach ($sheet in @($workbook.Worksheets)) {
                $wanted++
                $name = [string]$sheet.Name
                $picture = Join-Path $sheetFolder ("$stage-$name.png")
                if (Export-SheetPicture $workbook $name (Get-PictureAddress $sheet) $picture) { $taken++ }
            }
        }
        $status = if ($wanted -gt 0 -and $taken -eq $wanted) { 'PASS' } else { 'FAIL' }
        Add-Result 'SHEET_PICTURES' $status "$taken of $wanted pictures in sheets, before and after a sample run"
    } catch {
        Add-Result 'SHEET_PICTURES' 'FAIL' "stopped: $($_.Exception.Message)"
    } finally {
        Close-Excel $excel $workbook 'SHEET_PICTURES'
    }

    # The cover (#611): with macros, the workbook opens on Cover with the notice hidden and
    # stays saved, also after a save; the file it saved shows the notice without macros
    Assert-TimeLeft
    Write-Host '== Cover'
    $copy = Join-Path $script:bundle 'cover.xlsm'
    Copy-Item -LiteralPath $production -Destination $copy -Force
    $coverProblems = New-Object System.Collections.Generic.List[string]
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($copy)
        if ([string]$workbook.ActiveSheet.Name -ne 'Cover') { $coverProblems.Add("opens on $([string]$workbook.ActiveSheet.Name)") }
        if (-not [bool]$workbook.Saved) { $coverProblems.Add('asks to be saved after the open') }
        $notice = [string]$workbook.Worksheets.Item('Cover').Range('C40').Text
        if ($notice) { $coverProblems.Add("shows the notice with macros: $notice") }
        [void]$workbook.Save()
        if (-not [bool]$workbook.Saved) { $coverProblems.Add('asks to be saved after a save') }
        $notice = [string]$workbook.Worksheets.Item('Cover').Range('C40').Text
        if ($notice) { $coverProblems.Add("shows the notice after a save: $notice") }
        if (-not (Export-SheetPicture $workbook 'Cover' 'A1:GI86' (Join-Path $script:bundle 'cover.png'))) {
            $coverProblems.Add('no picture')
        }
    } catch {
        $coverProblems.Add("stopped with macros: $($_.Exception.Message)")
    } finally {
        Close-Excel $excel $workbook 'COVER'
    }
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityForceDisable
        $workbook = $excel.Workbooks.Open($copy, 0, $true)
        if ([string]$workbook.ActiveSheet.Name -ne 'Cover') { $coverProblems.Add("opens without macros on $([string]$workbook.ActiveSheet.Name)") }
        $notice = [string]$workbook.Worksheets.Item('Cover').Range('C40').Text
        if ($notice -notlike 'Macros are disabled*') { $coverProblems.Add("shows no notice without macros: '$notice'") }
    } catch {
        $coverProblems.Add("stopped without macros: $($_.Exception.Message)")
    } finally {
        Close-Excel $excel $workbook 'COVER_WITHOUT_MACROS'
    }
    if ($coverProblems.Count -eq 0) {
        Add-Result 'COVER' 'PASS' 'opens on Cover, notice hidden with macros and shown without, saved after the open and after a save; cover.png'
    } else {
        Add-Result 'COVER' 'FAIL' ($coverProblems -join '; ')
    }

    # ------------------------------------------------------------ 3. builds
    Assert-TimeLeft
    Write-Host '== Build from source with the regression test'
    $code = Invoke-Tool 'build-from-source.log' @('-File', 'tools\Build-Workbook.ps1', '-FromSource', '-RunTests',
                                                 '-OutputPath', (Join-Path $script:bundle 'from-source.xlsm'), '-Force')
    Add-Result 'BUILD_FROM_SOURCE' $(if ($code -eq 0) { 'PASS' } else { 'FAIL' }) "exit code $code"

    Assert-TimeLeft
    Write-Host '== Template built by Excel'
    $excelTemplate = Join-Path $script:bundle 'FRTB_Template-excel.xlsx'
    $code = Invoke-Tool 'build-template.log' @('-File', 'tools\Build-Workbook.ps1', '-Template',
                                              '-OutputPath', $excelTemplate, '-Force')
    if ($code -eq 0 -and (Test-Path -LiteralPath $excelTemplate)) {
        $committed = Join-Path $repoRoot 'src\workbook\FRTB_Template.xlsx'
        $hashes = "excel=$((Get-FileHash -Algorithm SHA256 $excelTemplate).Hash.ToLowerInvariant()) " +
                  "committed=$((Get-FileHash -Algorithm SHA256 $committed).Hash.ToLowerInvariant())"
        $ErrorActionPreference = 'Continue'
        & python tools\compare_templates.py $committed $excelTemplate 2>&1 |
            ForEach-Object { [string]$_ } | Set-Content -Path (Join-Path $script:bundle 'template-differences.txt') -Encoding UTF8
        $ErrorActionPreference = 'Stop'
        Add-Result 'BUILD_TEMPLATE' 'PASS' "$hashes; differences in template-differences.txt"
    } else {
        Add-Result 'BUILD_TEMPLATE' 'FAIL' "exit code $code"
    }

    # ------------------------------------------------------ 3b. ribbon tab
    # Build with -Ribbon: the part is in the file, Excel opens it and keeps it
    # when it saves, the callbacks of the tab do their work, the VBA exports
    # and synchronizes with the part present (#353). That the tab shows and
    # that a click runs a command needs a person at the screen.
    Assert-TimeLeft
    Write-Host '== Ribbon tab: build with -Ribbon'
    $ribbonSource = [System.IO.File]::ReadAllText((Join-Path $repoRoot 'src\ribbon\customUI14.xml'))
    $ribbonIds = @(Get-RibbonIds $ribbonSource)
    $ribbonImages = Get-RibbonImageCount $ribbonSource
    $ribbonBook = Join-Path $script:bundle 'ribbon.xlsm'
    $code = Invoke-Tool 'build-ribbon.log' @('-File', 'tools\Build-Workbook.ps1', '-Ribbon', '-RunTests',
                                            '-OutputPath', $ribbonBook, '-Force')
    $ribbonBuilt = $false
    if ($code -eq 0 -and (Test-Path -LiteralPath $ribbonBook)) {
        $check = Test-RibbonPart $ribbonBook $ribbonIds $ribbonImages
        $ribbonBuilt = $check.Ok
        Add-Result 'BUILD_RIBBON' $(if ($check.Ok) { 'PASS' } else { 'FAIL' }) "exit code $code; regression through -RunTests; $($check.Detail)"
    } else {
        Add-Result 'BUILD_RIBBON' 'FAIL' "exit code $code"
    }

    if ($ribbonBuilt) {
        Assert-TimeLeft
        Write-Host '== Ribbon tab: open, callbacks, save'
        $copy = Join-Path $script:bundle 'ribbon-open.xlsm'
        $savedCopy = Join-Path $script:bundle 'ribbon-saved.xlsm'
        Copy-Item -LiteralPath $ribbonBook -Destination $copy -Force
        $excel = $null; $workbook = $null
        $callbacksOk = $false
        try {
            $excel = New-Excel $msoAutomationSecurityLow
            $workbook = $excel.Workbooks.Open($copy)
            # The callbacks ignore their control: the workbook stands in for it
            $shownAtOpen = [bool](Invoke-Macro $excel $workbook 'M_Setup.NavigationVisible')
            [void](Invoke-Macro $excel $workbook 'M_Main.Ribbon_ToggleNav' @($workbook, $false))
            $hidden = -not [bool](Invoke-Macro $excel $workbook 'M_Setup.NavigationVisible')
            [void](Invoke-Macro $excel $workbook 'M_Main.Ribbon_ToggleNav' @($workbook, $true))
            $shownAgain = [bool](Invoke-Macro $excel $workbook 'M_Setup.NavigationVisible')
            [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent')
            $resultsSheet = $workbook.Worksheets.Item('Results')
            $afterRun = [string]$resultsSheet.Range('C6').Value2
            $sampleTotal = [double](Invoke-Macro $excel $workbook 'M_Main.OutSummaryValue' @('TOTAL'))
            [void](Invoke-Macro $excel $workbook 'M_Main.Ribbon_Clear' @($workbook))
            $afterClear = [string]$resultsSheet.Range('C6').Value2
            $cleared = ($afterClear -ne '') -and ($afterClear -ne $afterRun)
            $callbacksOk = $shownAtOpen -and $hidden -and $shownAgain -and $cleared
            Add-Result 'RIBBON_CALLBACKS' $(if ($callbacksOk) { 'PASS' } else { 'FAIL' }) `
                       "bar shown at open: $shownAtOpen; hidden by the toggle: $hidden; shown again: $shownAgain; Clear outputs changed Results: $cleared"
            # The commands of #346 and #516, through the procedures their callbacks call; Load sample data,
            # Clear inputs and Reset parameters ask first, so a person clicks them, and the checks run their macros
            try {
                [void](Invoke-Macro $excel $workbook 'M_Main.ValidateInputs_Silent')
                $logSheet = $workbook.Worksheets.Item('Log')
                $codes = New-Object System.Collections.Generic.List[string]
                for ($r = 6; $r -le 400; $r++) {
                    if (-not [string]$logSheet.Cells.Item($r, 3).Value2) { break }
                    $codes.Add([string]$logSheet.Cells.Item($r, 8).Value2)
                }
                $validated = $codes.Contains('RUN-VALIDATION-FINISHED') -and ([string]$resultsSheet.Range('C6').Value2 -eq $afterClear)
                $exportPath = Join-Path $script:bundle 'ribbon-results-export.xlsx'
                $exportedTo = [string](Invoke-Macro $excel $workbook 'M_Main.ExportResultsTo' @($exportPath))
                $exported = ($exportedTo -eq $exportPath) -and (Test-Path -LiteralPath $exportPath)
                [void](Invoke-Macro $excel $workbook 'M_Main.GoToSheet' @('P_COM'))
                $wentTo = [string]$excel.ActiveSheet.Name
                # Clear inputs (#516), through the macro its confirmation runs: the six input sheets keep
                # their headers and no row, Results has no figures, and the sample and its total come back
                [void](Invoke-Macro $excel $workbook 'M_Main.ClearInputs')
                $emptied = $true
                foreach ($inputName in 'In_Delta', 'In_Vega', 'In_Curvature', 'In_DRC', 'In_DRC_SEC', 'In_RRAO') {
                    $inputSheet = $workbook.Worksheets.Item($inputName)
                    if (([string]$inputSheet.Range('C5').Value2 -ne 'ID') -or ([string]$inputSheet.Range('C6').Value2 -ne '') -or
                        ([string]$inputSheet.Range('D6').Value2 -ne '')) { $emptied = $false }
                }
                $noFigures = ([string]$resultsSheet.Range('C6').Value2 -eq $afterClear)
                [void](Invoke-Macro $excel $workbook 'M_Setup.LoadSampleData')
                [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent')
                $totalBack = [double](Invoke-Macro $excel $workbook 'M_Main.OutSummaryValue' @('TOTAL'))
                $sampleBack = ($sampleTotal -gt 0) -and ([math]::Abs($totalBack - $sampleTotal) -lt 0.005)
                $clearedInputs = $emptied -and $noFigures -and $sampleBack
                Add-Result 'RIBBON_COMMANDS' $(if ($validated -and $exported -and $wentTo -eq 'P_COM' -and $clearedInputs) { 'PASS' } else { 'FAIL' }) `
                           "Validate inputs logged its end and left Results: $validated; Export results wrote the file: $exported; Go to opened: $wentTo; Clear inputs left no row: $emptied, and no figures: $noFigures; the sample total came back: $sampleBack"
            } catch {
                Add-Result 'RIBBON_COMMANDS' 'FAIL' "stopped: $($_.Exception.Message)"
            }
            $workbook.SaveAs($savedCopy, 52)
        } catch {
            Add-Result 'RIBBON_CALLBACKS' 'FAIL' "stopped: $($_.Exception.Message)"
        } finally {
            Close-Excel $excel $workbook 'RIBBON_CALLBACKS'
        }
        if (Test-Path -LiteralPath $savedCopy) {
            $check = Test-RibbonPart $savedCopy $ribbonIds $ribbonImages
            Add-Result 'RIBBON_KEPT_BY_EXCEL' $(if ($check.Ok) { 'PASS' } else { 'FAIL' }) "after Excel opened and saved the workbook; $($check.Detail)"
        } else {
            Add-Result 'RIBBON_KEPT_BY_EXCEL' 'FAIL' 'Excel left no saved copy'
        }

        Assert-TimeLeft
        Write-Host '== Ribbon tab: export and comparison'
        $export = Join-Path $script:bundle 'ribbon-export'
        $code = Invoke-Tool 'ribbon-export.log' @('-File', 'tools\Export-FRTB-VBA.ps1', '-WorkbookPath', $ribbonBook, '-OutDir', $export)
        $exported = ($code -eq 0)
        $compareLog = Join-Path $script:bundle 'ribbon-round-trip.log'
        $ErrorActionPreference = 'Continue'
        $compareOutput = & python tools\compare_vba_export.py --export $export --mode development --candidate-sha $sha --workbook $ribbonBook 2>&1 |
            ForEach-Object { [string]$_ }
        $compareCode = $LASTEXITCODE
        $ErrorActionPreference = 'Stop'
        $compareOutput | Set-Content -Path $compareLog -Encoding UTF8
        $resultLine = @($compareOutput | Where-Object { $_ -match '^RESULT=' }) | Select-Object -First 1
        # A comparison that stopped before its result says why in its last line
        if (-not $resultLine) { $resultLine = @($compareOutput) | Select-Object -Last 1 }
        Add-Result 'RIBBON_ROUND_TRIP' $(if ($exported -and $compareCode -eq 0) { 'PASS' } else { 'FAIL' }) "export exit code $code; $resultLine"

        Assert-TimeLeft
        Write-Host '== Ribbon tab: synchronization'
        $syncCopy = Join-Path $script:bundle 'ribbon-sync.xlsm'
        Copy-Item -LiteralPath $ribbonBook -Destination $syncCopy -Force
        $code = Invoke-Tool 'ribbon-sync.log' @('-File', 'tools\Sync-FRTB-VBA.ps1', '-WorkbookPath', $syncCopy,
                                               '-RepoRoot', $repoRoot, '-Mode', 'Development')
        $check = Test-RibbonPart $syncCopy $ribbonIds $ribbonImages
        Add-Result 'RIBBON_SYNC' $(if ($code -eq 0 -and $check.Ok) { 'PASS' } else { 'FAIL' }) "exit code $code; $($check.Detail)"
    }
    Add-Result 'RIBBON_TAB_SHOWN' 'NOT_RUN' 'the tab on the screen and a click on each command need a person: see docs/ribbon.md'

    # ------------------------------------------------------ 3c. CSV import
    # The three steps of the CSV import (#526, #527, #528) on the example files of docs\csv\examples, through
    # the procedures the ribbon and the buttons of the staging sheets call (#529): after Clear inputs, each file
    # is staged, the staged rows are validated and committed, and a run must give the total of the sample. The
    # statuses the commands are enabled by are read on each staging sheet. Then the workbook writes the blank
    # template of each kind, which must be the file of docs\csv\templates byte for byte. The file dialogs and
    # the confirmation of the commit need a person.
    Assert-TimeLeft
    Write-Host '== CSV import: the example files'
    $copy = Join-Path $script:bundle 'csv-import.xlsm'
    Copy-Item -LiteralPath $development -Destination $copy -Force
    $csvKinds = @('Delta', 'Vega', 'Curvature', 'DRC', 'DRC_SEC', 'RRAO')
    $templateOut = Join-Path $script:bundle 'csv-templates'
    [void](New-Item -ItemType Directory -Path $templateOut -Force)
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($copy)
        $expectedTotal = Get-ExpectedTotal $workbook
        [void](Invoke-Macro $excel $workbook 'M_Main.ClearInputs')
        $imported = 0
        $outcomes = New-Object System.Collections.Generic.List[string]
        foreach ($kind in $csvKinds) {
            $file = Join-Path $repoRoot "docs\csv\examples\K-FRTB-ASA_$($kind)_example.csv"
            $outcome = [string](Invoke-Macro $excel $workbook 'M_Main.ImportCsv_Silent' @($kind, $file))
            if ($outcome.StartsWith('RESULT=LOADED;') -and $outcome.EndsWith('findings=0')) { $imported++ } else { $outcomes.Add("$($kind): $outcome") }
        }
        $afterImport = Get-StagingStatuses $workbook $csvKinds
        $validation = [string](Invoke-Macro $excel $workbook 'M_Main.ValidateStaging_Silent')
        $afterValidation = Get-StagingStatuses $workbook $csvKinds
        $commit = [string](Invoke-Macro $excel $workbook 'M_Main.CommitStaging_Silent')
        $afterCommit = Get-StagingStatuses $workbook $csvKinds
        [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent')
        $total = [double](Invoke-Macro $excel $workbook 'M_Main.OutSummaryValue' @('TOTAL'))
        $totalFound = ($expectedTotal -gt 0) -and ([math]::Abs($total - $expectedTotal) -lt $amountTolerance)
        $stepsOk = ($imported -eq $csvKinds.Count) -and ($afterImport -eq 'LOADED') -and
                   $validation.StartsWith('RESULT=VALID;') -and ($afterValidation -eq 'VALID') -and
                   $commit.StartsWith('RESULT=COMMITTED;') -and ($afterCommit -eq 'COMMITTED')
        $detail = "imported $imported of $($csvKinds.Count) without a finding; statuses after the import: $afterImport; " +
                  "validation: $validation, then $afterValidation; commit: $commit, then $afterCommit; " +
                  ('total {0:N2} against the sample total {1:N2}' -f $total, $expectedTotal)
        if ($outcomes.Count -gt 0) { $detail += '; ' + ($outcomes -join '; ') }
        Add-Result 'CSV_IMPORT' $(if ($stepsOk -and $totalFound) { 'PASS' } else { 'FAIL' }) $detail
        try {
            $sameTemplates = 0
            $differences = New-Object System.Collections.Generic.List[string]
            foreach ($kind in $csvKinds) {
                $name = "K-FRTB-ASA_$($kind)_template.csv"
                $written = Join-Path $templateOut $name
                $outcome = [string](Invoke-Macro $excel $workbook 'M_Main.WriteCsvTemplate_Silent' @($kind, $written))
                $committed = Join-Path $repoRoot "docs\csv\templates\$name"
                if ($outcome.StartsWith('RESULT=WRITTEN;') -and (Test-Path -LiteralPath $written) -and
                    ([Convert]::ToBase64String([System.IO.File]::ReadAllBytes($written)) -eq
                     [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($committed)))) {
                    $sameTemplates++
                } else {
                    $differences.Add("$($kind): $outcome")
                }
            }
            $detail = "$sameTemplates of $($csvKinds.Count) templates written by the workbook equal docs\csv\templates"
            if ($differences.Count -gt 0) { $detail += '; ' + ($differences -join '; ') }
            Add-Result 'CSV_TEMPLATES' $(if ($sameTemplates -eq $csvKinds.Count) { 'PASS' } else { 'FAIL' }) $detail
        } catch {
            Add-Result 'CSV_TEMPLATES' 'FAIL' "stopped: $($_.Exception.Message)"
        }
    } catch {
        Add-Result 'CSV_IMPORT' 'FAIL' "stopped: $($_.Exception.Message)"
    } finally {
        Close-Excel $excel $workbook 'CSV_IMPORT'
    }
    Add-Result 'CSV_IMPORT_DIALOGS' 'NOT_RUN' 'the file dialogs, the confirmation of the commit and the enabled state of the commands on the screen need a person: see docs/ribbon.md'

    # ------------------------------------------------------- 3d. user flow
    # The flow of a user as one sequence (#600): load the sample and run, change a parameter and run,
    # restore the delivered values, import, validate and commit the example files and run, change an
    # input, a run that fails, a commit that is refused, run, export the results and clear the
    # portfolio data. After each command the workbook is checked: the state of the outputs and the
    # status on Cover, PARAMETERS, the commands not busy, the application settings and the protection.
    # The questions the ribbon asks first and the file dialogs need a person.
    Assert-TimeLeft
    Write-Host '== User flow'
    $copy = Join-Path $script:bundle 'user-flow.xlsm'
    Copy-Item -LiteralPath $development -Destination $copy -Force
    $excel = $null; $workbook = $null
    try {
        $excel = New-Excel $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($copy)
        $examples = Join-Path $repoRoot 'docs\csv\examples'
        $outcome = [string](Invoke-Macro $excel $workbook 'TEST_Acceptance.Test_UserFlowInExcel_Silent' @($examples))
        Add-Result 'USER_FLOW' $(if ($outcome.StartsWith('PASS: ')) { 'PASS' } else { 'FAIL' }) $outcome
    } catch {
        Add-Result 'USER_FLOW' 'FAIL' "stopped: $($_.Exception.Message)"
    } finally {
        Close-Excel $excel $workbook 'USER_FLOW'
    }

    # ------------------------------------------------- 4. Trust Center path
    if ($access.Policy) {
        Add-Result 'TRUST_CENTER_ERROR' 'NOT_RUN' `
                   'a group policy sets the VBA project access; the error path cannot be tested without changing the policy'
    } elseif ($runTrustCheck) {
        Assert-TimeLeft
        Write-Host '== Trust Center error path'
        $before = Get-UserVbaAccess $excelVersion
        try {
            Set-VbaAccess $excelVersion 0
            $code = Invoke-Tool 'build-trust-center.log' @('-File', 'tools\Build-Workbook.ps1',
                                                          '-OutputPath', (Join-Path $script:bundle 'trust-test.xlsm'), '-Force')
        } finally {
            Restore-UserVbaAccess $excelVersion $before
        }
        $restored = if ($null -eq $before) { 'absent' } else { $before }
        $named = Test-LogMentions (Join-Path $script:bundle 'build-trust-center.log') `
                                  'Trust access to the VBA project object model'
        $ok = ($code -ne 0) -and $named
        Add-Result 'TRUST_CENTER_ERROR' $(if ($ok) { 'PASS' } else { 'FAIL' }) `
                   "exit code $code; message names the setting: $named; your setting restored to $restored"
    } else {
        Add-Result 'TRUST_CENTER_ERROR' 'NOT_RUN' 'not requested'
    }

    # ------------------------------------------------- 5. synchronization
    $syncDir = Join-Path $script:bundle 'sync'
    [void](New-Item -ItemType Directory -Path $syncDir -Force)
    foreach ($mode in @('Production', 'Development')) {
        Assert-TimeLeft
        Write-Host "== Synchronization: $mode"
        $source = if ($mode -eq 'Production') { $production } else { $development }
        $copy = Join-Path $syncDir "sync-$($mode.ToLowerInvariant()).xlsm"
        Copy-Item -LiteralPath $source -Destination $copy -Force
        $excel = $null; $workbook = $null
        try {
            $excel = New-Excel $msoAutomationSecurityForceDisable
            $workbook = $excel.Workbooks.Open($copy, 0, $true)
            $calculationBefore = [int]$excel.Calculation
        } finally { Close-Excel $excel $workbook "SYNC_$($mode.ToUpperInvariant()) (calculation mode before)" }
        $code = Invoke-Tool "sync-$($mode.ToLowerInvariant()).log" @('-File', 'tools\Sync-FRTB-VBA.ps1',
                            '-WorkbookPath', $copy, '-RepoRoot', $repoRoot, '-Mode', $mode)
        $excel = $null; $workbook = $null
        try {
            $excel = New-Excel $msoAutomationSecurityLow
            $workbook = $excel.Workbooks.Open($copy)
            $calculationAfter = [int]$excel.Calculation
            $compiled = Test-ProjectCompiles $excel
            [void](Invoke-Macro $excel $workbook 'M_Main.RunFRTB_Silent')
            $total = [double](Invoke-Macro $excel $workbook 'M_Main.OutSummaryValue' @('TOTAL'))
            $expected = Get-ExpectedTotal $workbook
            $detail = "exit code $code; compiled: $compiled; total $([math]::Round($total, 2)) (expected $([math]::Round($expected, 2))); calculation mode $calculationBefore -> $calculationAfter"
            $ok = ($code -eq 0) -and $compiled -and ([math]::Abs($total - $expected) -le $amountTolerance) -and ($calculationBefore -eq $calculationAfter)
            if ($mode -eq 'Development') {
                [void](Invoke-Macro $excel $workbook 'TEST_Regression.Test_RunRegression_Silent')
                $regression = [string]$workbook.Worksheets.Item('Test_Expected').Range('C3').Value2
                $detail += "; $regression"
                $ok = $ok -and ($regression -like 'Result: PASS*')
            }
            Add-Result "SYNC_$($mode.ToUpperInvariant())" $(if ($ok) { 'PASS' } else { 'FAIL' }) $detail
            # The regression test is in the development workbook only: a production workbook has
            # no button for it and its command explains instead of raising an error (#597)
            $available = [bool](Invoke-Macro $excel $workbook 'M_Main.RegressionTestAvailable')
            $testButtons = 0
            foreach ($sheetName in @('Control', 'Test_Expected')) {
                foreach ($shape in $workbook.Worksheets.Item($sheetName).Shapes) {
                    $action = ''
                    try { $action = [string]$shape.OnAction } catch { $action = '' }
                    if ($action -like '*Test_RunRegression') { $testButtons++ }
                }
            }
            $wanted = if ($mode -eq 'Production') { 0 } else { 2 }
            $commandOk = ($available -eq ($mode -ne 'Production')) -and ($testButtons -eq $wanted)
            Add-Result "REGRESSION_COMMAND_$($mode.ToUpperInvariant())" $(if ($commandOk) { 'PASS' } else { 'FAIL' }) `
                "regression test available: $available; buttons of the regression test on Control and Test_Expected: $testButtons (expected $wanted)"
        } catch {
            Add-Result "SYNC_$($mode.ToUpperInvariant())" 'FAIL' "exit code $code; check stopped: $($_.Exception.Message)"
        } finally { Close-Excel $excel $workbook "SYNC_$($mode.ToUpperInvariant())" }
    }

    Assert-TimeLeft
    Write-Host '== Synchronization from a folder'
    $folder = Join-Path $syncDir 'downloads'
    [void](New-Item -ItemType Directory -Path $folder -Force)
    Copy-Item -LiteralPath (Join-Path $repoRoot 'src\modules\CORE_Config.bas') -Destination $folder
    $copy = Join-Path $syncDir 'sync-development.xlsm'
    $code = Invoke-Tool 'sync-folder.log' @('-File', 'tools\Sync-FRTB-VBA.ps1', '-WorkbookPath', $copy,
                                           '-RepoRoot', $repoRoot, '-SourceDir', $folder, '-Force')
    $replaced = Select-String -Path (Join-Path $script:bundle 'sync-folder.log') -Pattern 'CORE_Config\s+replaced' -Quiet
    Add-Result 'SYNC_FOLDER' $(if ($code -eq 0 -and $replaced) { 'PASS' } else { 'FAIL' }) "exit code $code; CORE_Config replaced: $replaced"

    Assert-TimeLeft
    Write-Host '== Synchronization failure path (workbook open in another Excel)'
    $locker = $null; $locked = $null
    try {
        $locker = New-Excel $msoAutomationSecurityForceDisable
        $locked = $locker.Workbooks.Open($copy)
        $stamp = (Get-Item -LiteralPath $copy).LastWriteTimeUtc
        $code = Invoke-Tool 'sync-failure.log' @('-File', 'tools\Sync-FRTB-VBA.ps1', '-WorkbookPath', $copy,
                                                '-RepoRoot', $repoRoot, '-Mode', 'Development')
    } finally { Close-Excel $locker $locked 'SYNC_FAILURE' }
    $safety = @(Get-ChildItem -LiteralPath $syncDir -Filter 'sync-development.pre-vba-sync.*.xlsm' -ErrorAction SilentlyContinue)
    $unchanged = ((Get-Item -LiteralPath $copy).LastWriteTimeUtc -eq $stamp)
    $ok = ($code -eq 1) -and ($safety.Count -ge 1) -and $unchanged
    Add-Result 'SYNC_FAILURE' $(if ($ok) { 'PASS' } else { 'FAIL' }) "exit code $code; safety copy kept: $($safety.Count -ge 1); workbook unchanged: $unchanged"
    $safety | Remove-Item -Force -ErrorAction SilentlyContinue

    Assert-TimeLeft
    Write-Host '== Synchronization launchers'
    # Each launcher prints its own success line
    foreach ($launcher in @(@{ Name = 'Sync-FRTB-VBA.cmd'; Answers = "D`r`n`r`n"; Success = 'SUCCESS: VBA synchronized.' },
                            @{ Name = 'Sync-FRTB-VBA-Downloads.cmd'; Answers = "$folder`r`nY`r`n`r`n";
                               Success = 'SUCCESS: modules imported from the folder.' })) {
        $answers = Join-Path $syncDir ($launcher.Name + '.answers.txt')
        [System.IO.File]::WriteAllText($answers, $launcher.Answers)
        $logFile = Join-Path $script:bundle ($launcher.Name + '.log')
        # cmd /c drops the outer quotes of its command line, so the launcher
        # and the workbook keep theirs
        $command = "`"`"$(Join-Path $repoRoot "tools\$($launcher.Name)")`" `"$copy`"`""
        $excelBeforeLauncher = Get-AutomationExcelIds
        $process = Start-Process -FilePath 'cmd.exe' -PassThru -NoNewWindow -ArgumentList @('/c', $command) `
                                 -RedirectStandardInput $answers -RedirectStandardOutput $logFile
        # A Process from Start-Process keeps its exit code only when its
        # handle is read while it runs; without it ExitCode is empty (#297)
        $null = $process.Handle
        if (-not $process.WaitForExit(180000)) {
            Stop-TimedOutLauncher $process $excelBeforeLauncher
            Add-Result "LAUNCHER_$($launcher.Name)" 'FAIL' 'no answer after 3 minutes; its processes were stopped'
            continue
        }
        $process.WaitForExit()      # the redirected output is complete
        $succeeded = Select-String -Path $logFile -Pattern $launcher.Success -SimpleMatch -Quiet
        Add-Result "LAUNCHER_$($launcher.Name)" $(if ($process.ExitCode -eq 0 -and $succeeded) { 'PASS' } else { 'FAIL' }) `
                   "exit code $($process.ExitCode)"
    }
    } # end of the full profile
} catch {
    Add-Result 'RUN' 'FAIL' "stopped at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"
} finally {
    if ($printerChanged) {
        if ($printerBefore -and (Set-DefaultPrinter $printerBefore)) {
            Write-Log 'PRINTER=your default printer is restored'
        } else {
            Write-Log 'PRINTER=your default printer could not be restored; set it again in Windows Settings'
        }
    }
    Stop-Job $watchdog -ErrorAction SilentlyContinue
    Remove-Job $watchdog -Force -ErrorAction SilentlyContinue
    # No Excel of the run outlives it (#509)
    $null = Write-LateQuits
    foreach ($late in $script:lateQuits.ToArray()) {
        Write-Log "EXCEL_QUIT_LATE=$($late.Stage), process $($late.Process.Id) still running at the end of the run"
    }
    try {
        $closedAtEnd = Stop-ExcelLeftOpen $excelBefore
        if ($closedAtEnd -gt 0) { Write-Log "EXCEL_LEFT_OPEN=$closedAtEnd, closed at the end of the run" }
    } catch {
        Write-Log "EXCEL_LEFT_OPEN=not checked: $($_.Exception.Message)"
    }
}

# --------------------------------------------------------------- summary
Write-Log "FINISH=$(Get-Timestamp)"
$failed = @($script:results | Where-Object { $_.Result -eq 'FAIL' })
$verdict = if ($failed.Count -eq 0) { 'RESULT=PASS' } else { "RESULT=FAIL ($($failed.Count) failed)" }
$summary = New-Object System.Collections.Generic.List[string]
$summary.Add("K-FRTB-ASA Excel check$(if ($Checks) { ' (selected checks, not evidence)' } elseif ($Smoke) { ' (smoke profile, not evidence)' } elseif ($Quick) { ' (quick profile, not evidence)' }), $Branch at $sha")
$summary.Add("Excel $excelVersion; $(Get-Timestamp)")
foreach ($item in $script:results) { $summary.Add(('{0,-28} {1,-8} {2}' -f $item.Name, $item.Result, $item.Detail)) }
$summary.Add($verdict)
$summaryPath = Join-Path $script:bundle 'summary.txt'
$summary | Set-Content -Path $summaryPath -Encoding UTF8
Get-ChildItem -LiteralPath $script:bundle -Filter '*.xlsm' -Recurse | Remove-Item -Force -ErrorAction SilentlyContinue
$zip = "$($script:bundle).zip"
Compress-Archive -Path (Join-Path $script:bundle '*') -DestinationPath $zip -Force
try { $summary -join "`r`n" | Set-Clipboard } catch { }
Write-Host ''
$summary | ForEach-Object { Write-Host $_ }
Write-Host ''
Write-Host "Bundle: $zip (the summary is on the clipboard)"
if (-not $Quick) { Write-Host "Recorded evidence: test-results\excel-run-$short and test-results\excel-run-$short-validation" }
try { Start-Process explorer.exe -ArgumentList "/select,`"$zip`"" } catch { }
if ($failed.Count -eq 0) { exit 0 } else { exit 1 }
