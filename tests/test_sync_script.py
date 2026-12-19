"""Offline tests of tools/Sync-FRTB-VBA.ps1: the functions that need no Excel.

The functions are loaded from the script's syntax tree and run in PowerShell
7 (pwsh, or the executable named by the PWSH environment variable); the
tests are skipped where it is not installed. Nothing here starts Excel or
touches a workbook.
"""

import json
import os
import shutil
import subprocess
import time
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPT = REPO_ROOT / "tools" / "Sync-FRTB-VBA.ps1"
PWSH = os.environ.get("PWSH") or shutil.which("pwsh")

# Defines every function of the script, and the $NewModulePattern it uses,
# without running the script body.
LOADER = r"""
$ErrorActionPreference = 'Stop'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($env:SYNC_SCRIPT, [ref]$null, [ref]$null)
foreach ($f in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
    . ([scriptblock]::Create($f.Extent.Text))
}
foreach ($a in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $false)) {
    if ($a.Left.Extent.Text -eq '$NewModulePattern') { . ([scriptblock]::Create($a.Extent.Text)) }
}
"""

needs_pwsh = pytest.mark.skipif(not PWSH, reason="PowerShell 7 (pwsh) is not installed")


def run_pwsh(tmp_path, body, script=SCRIPT):
    """Run body after the loader; body writes a JSON result to $env:RESULT."""
    result = tmp_path / "result.json"
    completed = subprocess.run(
        [str(PWSH), "-NoProfile", "-NonInteractive", "-Command", LOADER + body],
        env={**os.environ, "SYNC_SCRIPT": str(script), "RESULT": str(result)},
        capture_output=True,
        text=True,
        timeout=120,
        check=False,
    )
    assert completed.returncode == 0, completed.stderr + completed.stdout
    return json.loads(result.read_text(encoding="utf-8-sig"))


def module(name, body="Option Explicit\r\n"):
    return f'Attribute VB_Name = "{name}"\r\n{body}'.encode("cp1252")


@needs_pwsh
def test_script_parses_without_errors(tmp_path):
    errors = run_pwsh(
        tmp_path,
        "$e = $null; $t = $null\n"
        "[void][System.Management.Automation.Language.Parser]::ParseFile($env:SYNC_SCRIPT, [ref]$t, [ref]$e)\n"
        "ConvertTo-Json -InputObject @($e | ForEach-Object { $_.ToString() }) | Set-Content -LiteralPath $env:RESULT",
    )
    assert errors == []


@needs_pwsh
@pytest.mark.parametrize(
    ("content", "name", "problem"),
    [
        (module("CORE_SBM"), "CORE_SBM", ""),
        (b"Option Explicit\r\n", "", "no Attribute VB_Name line"),
        (module("CORE_SBM") + b'Attribute VB_Name = "CORE_SBM"\r\n', "", "several Attribute VB_Name lines"),
        (b"Attribute VB_Name = CORE_SBM\r\n", "", "malformed Attribute VB_Name line"),
        (module("1CORE"), "", "is not a valid VBA name"),
    ],
)
def test_declared_name_is_the_only_identity(tmp_path, content, name, problem):
    source = tmp_path / "CORE_SBM.bas"
    source.write_bytes(content)
    declared = run_pwsh(
        tmp_path,
        f"Get-DeclaredVbaName -SourcePath '{source}' | ConvertTo-Json | Set-Content -LiteralPath $env:RESULT",
    )
    assert declared["Name"] == name
    assert problem in declared["Problem"]
    assert bool(declared["Problem"]) == bool(problem)


@needs_pwsh
def test_folder_selection_takes_repository_and_new_modules_only(tmp_path):
    folder = tmp_path / "downloads"
    folder.mkdir()
    (folder / "CORE_SBM.bas").write_bytes(module("CORE_SBM", "' older\r\n"))
    newer = folder / "CORE_SBM (1).bas"
    newer.write_bytes(module("CORE_SBM", "' newer\r\n"))
    stamp = time.time()
    os.utime(folder / "CORE_SBM.bas", (stamp - 60, stamp - 60))
    os.utime(newer, (stamp, stamp))
    (folder / "renamed.bas").write_bytes(module("CORE_Util"))
    (folder / "TEST_New.bas").write_bytes(module("TEST_New"))
    (folder / "Helper.bas").write_bytes(module("Helper"))
    (folder / "M_Main.bas").write_bytes(b"Option Explicit\r\n")
    (folder / "notes.txt").write_text("not a module")

    found = run_pwsh(
        tmp_path,
        "$names = @{ 'core_sbm' = 'x'; 'core_util' = 'x'; 'm_main' = 'x' }\n"
        f"$r = Select-FolderModules -FolderPath '{folder}' -RepositoryNames $names\n"
        "@{ Selection = @($r.Selection | ForEach-Object { @{ Name = $_.Name; File = $_.File.Name; IsNew = $_.IsNew } });"
        " Ignored = @($r.Ignored) } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $env:RESULT",
    )
    selection = {item["Name"]: item for item in found["Selection"]}
    assert set(selection) == {"CORE_SBM", "CORE_Util", "TEST_New"}
    assert selection["CORE_SBM"]["File"] == "CORE_SBM (1).bas"
    assert selection["CORE_Util"]["File"] == "renamed.bas"
    assert selection["TEST_New"]["IsNew"] is True
    assert selection["CORE_SBM"]["IsNew"] is False
    ignored = " | ".join(found["Ignored"])
    assert "CORE_SBM.bas (older copy of 'CORE_SBM')" in ignored
    assert "Helper.bas (VB_Name 'Helper' is not a repository module)" in ignored
    assert "M_Main.bas (no Attribute VB_Name line" in ignored
    assert "notes.txt" not in ignored


@needs_pwsh
def test_copy_converts_line_endings_and_keeps_cp1252_bytes(tmp_path):
    source = tmp_path / "in.bas"
    target = tmp_path / "out.bas"
    source.write_bytes(b'Attribute VB_Name = "M_X"\n\' caf\xe9\rlast\r\n')
    run_pwsh(
        tmp_path,
        f"Copy-WithCrlf -SourcePath '{source}' -TargetPath '{target}'\n"
        "'{}' | Set-Content -LiteralPath $env:RESULT",
    )
    assert target.read_bytes() == b'Attribute VB_Name = "M_X"\r\n\' caf\xe9\r\nlast\r\n'


@needs_pwsh
def test_mode_answers(tmp_path):
    answers = ["p", "PROD", " production ", "d", "Dev", "development", "", "x", "pd"]
    modes = run_pwsh(
        tmp_path,
        "$a = " + json.dumps(answers).replace("[", "@(").replace("]", ")") + "\n"
        "ConvertTo-Json -InputObject @($a | ForEach-Object { [string](ConvertTo-SyncMode -Answer $_) })"
        " | Set-Content -LiteralPath $env:RESULT",
    )
    assert modes == ["Production"] * 3 + ["Development"] * 3 + [""] * 3


@needs_pwsh
def test_repository_modules_match_the_build_sets(tmp_path):
    sets = run_pwsh(
        tmp_path,
        f"$p = @(Get-RepositoryModules -RepoPath '{REPO_ROOT}' -SyncMode Production | ForEach-Object Name)\n"
        f"$d = @(Get-RepositoryModules -RepoPath '{REPO_ROOT}' -SyncMode Development | ForEach-Object Name)\n"
        "@{ Production = $p; Development = $d } | ConvertTo-Json | Set-Content -LiteralPath $env:RESULT",
    )
    production = sorted(path.stem for path in (REPO_ROOT / "src" / "modules").glob("*.bas"))
    tests = sorted(path.stem for path in (REPO_ROOT / "tests" / "modules").glob("*.bas"))
    assert sets["Production"] == production
    assert sets["Development"] == production + tests


@needs_pwsh
def test_repository_modules_reject_a_duplicate_name(tmp_path):
    for folder in ("src/modules", "tests/modules"):
        (tmp_path / folder).mkdir(parents=True)
    (tmp_path / "src/modules/CORE_A.bas").write_bytes(module("CORE_A"))
    (tmp_path / "tests/modules/TEST_A.bas").write_bytes(module("CORE_A"))
    outcome = run_pwsh(
        tmp_path,
        f"try {{ Get-RepositoryModules -RepoPath '{tmp_path}' -SyncMode Development | Out-Null; $m = '' }}"
        " catch { $m = $_.Exception.Message }\n"
        "ConvertTo-Json -InputObject $m | Set-Content -LiteralPath $env:RESULT",
    )
    assert "Duplicate module name 'CORE_A'" in outcome


@needs_pwsh
def test_a_workbook_listed_among_the_running_objects_is_found_in_any_letter_case(tmp_path):
    found = run_pwsh(
        tmp_path,
        "$path = 'C:\\FRTB\\K-FRTB-ASA.xlsm'\n"
        "$r = [ordered]@{\n"
        "  same = Test-WorkbookListed -Names @('!{00024500-0000-0000-C000-000000000046}', $path) -FullPath $path\n"
        "  case = Test-WorkbookListed -Names @('c:\\frtb\\k-frtb-asa.XLSM') -FullPath $path\n"
        "  other = Test-WorkbookListed -Names @('C:\\FRTB\\K-FRTB-ASA (2).xlsm') -FullPath $path\n"
        "  none = Test-WorkbookListed -Names @() -FullPath $path\n"
        "  null = Test-WorkbookListed -Names $null -FullPath $path\n"
        "}\n"
        "ConvertTo-Json -InputObject $r | Set-Content -LiteralPath $env:RESULT",
    )
    assert found == {"same": True, "case": True, "other": False, "none": False, "null": False}


def test_a_workbook_open_in_another_excel_stops_the_synchronization_before_excel_starts():
    text = SCRIPT.read_text(encoding="ascii")
    body = text.split("\ntry {", 1)[1]
    # After the safety copy, so the failure keeps it, and before this script starts its own Excel
    backup = body.index("Copy-Item -LiteralPath $workbookFullPath -Destination $backupPath")
    listed = body.index("Test-WorkbookListed -Names $runningObjects -FullPath $workbookFullPath")
    started = body.index("$excel = New-Object -ComObject Excel.Application")
    assert backup < listed < started
    assert "throw 'The workbook is open in another Excel instance." in body
    # A session whose running objects cannot be read falls back to the read-only open
    reading = body.split("$runningObjects = @()", 1)[1].split("if (Test-WorkbookListed", 1)[0]
    assert "$runningObjects = Get-RunningObjectNames" in reading and "Write-Warning" in reading
    assert "if ($workbook.ReadOnly)" in body
    # The table is read through ole32, as Excel registers each open workbook under its path
    functions = text.split("function Get-RunningObjectNames", 1)[1].split("function Resolve-FullPath", 1)[0]
    assert "GetRunningObjectTable" in functions and "GetDisplayName" in functions
    assert "OrdinalIgnoreCase" in functions


def test_launchers_call_existing_scripts():
    for launcher, script in [
        ("Sync-FRTB-VBA.cmd", "Sync-FRTB-VBA.ps1"),
        ("Sync-FRTB-VBA-Downloads.cmd", "Sync-FRTB-VBA.ps1"),
        ("Build-Workbook.cmd", "Build-Workbook.ps1"),
        ("Verify-FRTB-Branch.cmd", "Check-FRTB-Excel.ps1"),
    ]:
        text = (REPO_ROOT / "tools" / launcher).read_text(encoding="ascii")
        assert f"%~dp0{script}" in text
        assert (REPO_ROOT / "tools" / script).is_file()


def test_launchers_never_echo_a_path_directly():
    # A path may contain & | < > or parentheses; expanded into an echo line
    # with %VAR%, cmd.exe would run the rest as a command. Paths go through
    # the :echovar helper, which inserts the value with delayed expansion.
    path_variables = ("SCRIPT", "WORKBOOK", "SOURCE", "REPO_ROOT", "OUTPUT", "DEFAULT_SOURCE", "BUILD_SCRIPT", "FRESH",
                      "BRANCH", "MODE", "BACKUP", "SELF_COPY")
    launchers = ("Sync-FRTB-VBA.cmd", "Sync-FRTB-VBA-Downloads.cmd", "Build-Workbook.cmd", "Verify-FRTB-Branch.cmd",
                 "Update-Workbook-ASA.cmd")
    for launcher in launchers:
        lines = (REPO_ROOT / "tools" / launcher).read_text(encoding="ascii").splitlines()
        for line in lines:
            if line.strip().lower().startswith("echo"):
                assert not any(f"%{name}%" in line for name in path_variables), (launcher, line)
        assert "setlocal EnableDelayedExpansion" in lines and "echo(  !%~1!" in lines, launcher


def test_the_update_launcher_updates_the_checkout_and_builds_a_development_workbook():
    raw = (REPO_ROOT / "tools" / "Update-Workbook-ASA.cmd").read_bytes()
    assert raw.count(b"\r\n") == raw.count(b"\n")
    text = raw.decode("ascii")
    # The rest runs from a copy, started without CALL, because git switch can rewrite this file
    assert 'if "%~1"=="--from-copy" goto :main' in text
    assert '"%SELF_COPY%" --from-copy "%~dp0." %*' in text and 'call "%SELF_COPY%"' not in text
    # The copy finds the checkout from its argument, not from its own folder
    main = text.split("\n:main", 1)[1]
    assert "%~dp0" not in main
    assert 'set "SCRIPT=%REPO_ROOT%\\tools\\Build-Workbook.ps1"' in main
    assert (REPO_ROOT / "tools" / "Build-Workbook.ps1").is_file()
    # The branch comes from the argument or a question, main by default, without quotes
    assert 'set "BRANCH=%~3"' in main and 'set "DEFAULT_BRANCH=main"' in main and 'set /p "BRANCH=' in main
    assert 'set "BRANCH=%BRANCH:"=%"' in main
    # Local changes stop it before git changes anything, then fetch, switch and a fast-forward pull
    order = [main.index(step) for step in (
        "git status --porcelain --untracked-files=no", "git fetch origin", 'git switch "%BRANCH%"',
        'git pull --ff-only origin "%BRANCH%"', "call :backup",
        '-File "%SCRIPT%" -RunTests -Force')]
    assert order == sorted(order)
    assert main.count("if errorlevel 1 goto :gitfail") == 3
    # The existing workbook is copied before -Force overwrites it, and a failed copy stops the build
    backup = main.split("\n:backup", 1)[1].split("\n:gitfail", 1)[0]
    assert 'copy /y "%OUTPUT%" "%BACKUP%"' in backup and "K-FRTB-ASA-before-%STAMP%.xlsm" in backup
    assert "call :backup\r\n    if errorlevel 1 goto :fail" in main
    for line in ('if "%RC%"=="0"', "exit /b %RC%"):
        assert line in main


def test_the_sync_launcher_builds_a_development_workbook_without_one_and_asks_the_mode_with_one():
    text = (REPO_ROOT / "tools" / "Sync-FRTB-VBA.cmd").read_text(encoding="ascii")
    # Without a workbook: a development workbook from the template, in the ignored test-results folder
    assert "if not defined WORKBOOK goto :fresh" in text
    assert 'set "FRESH=%REPO_ROOT%\\test-results\\K-FRTB-ASA-Development.xlsm"' in text
    # The directory is not changed, so a relative workbook path stays the caller's
    assert "cd /d" not in text
    assert '-File "%BUILD_SCRIPT%" -OutputPath "%FRESH%" -Force' in text
    assert "-Production" not in text.split(":fresh", 1)[1]
    # With one: the mode comes from the second argument or from a question, and goes to the script
    assert 'set "MODE=%~2"' in text and 'set /p "MODE=' in text
    assert 'set "MODE=%MODE:"=%"' in text
    for mode in ("Production", "Development"):
        assert f'set "MODE_ARG=-Mode {mode}"' in text
    assert '-RepoRoot "%REPO_ROOT%" %MODE_ARG%' in text
    # A mode that is neither stops before anything is changed
    assert "CANCELLED: the mode must be P or D" in text


# A workbook as Set-WorkbookModuleCode sees it: sheets with their code names and the
# components of the VBA project, each code module keeping its text.
FAKE_WORKBOOK = r"""
function New-Module([string]$text) {
    $m = [pscustomobject]@{ Text = $text }
    $m | Add-Member ScriptProperty CountOfLines { if ($this.Text) { @($this.Text -split "`r`n").Count } else { 0 } }
    $m | Add-Member ScriptMethod DeleteLines { param($start, $count) $this.Text = '' }
    $m | Add-Member ScriptMethod AddFromString { param($code) $this.Text = $this.Text + $code }
    $m
}
function New-Component([string]$name, [int]$type, [string]$text) {
    [pscustomobject]@{ Name = $name; Type = $type; CodeModule = (New-Module $text) }
}
function New-Workbook([string]$codeName, [string]$bookModule) {
    $components = @(
        (New-Component $bookModule 100 "Option Explicit`r`nSub Old()`r`nEnd Sub"),
        (New-Component 'Sheet1' 100 'Option Explicit'),
        (New-Component 'M_Main' 1 'Option Explicit')
    )
    [pscustomobject]@{
        CodeName = $codeName
        Sheets = @([pscustomobject]@{ CodeName = 'Sheet1' })
        VBProject = [pscustomobject]@{ VBComponents = $components }
    }
}
"""


@needs_pwsh
@pytest.mark.parametrize(("code_name", "module"), [("ThisWorkbook", "ThisWorkbook"),
                                                    ("QuestaCartellaDiLavoro", "QuestaCartellaDiLavoro"),
                                                    ("", "DieseArbeitsmappe")],
                         ids=["english", "localized", "code name not yet set"])
def test_the_workbook_module_gets_the_code_whatever_its_name(tmp_path, code_name, module):
    result = run_pwsh(
        tmp_path,
        FAKE_WORKBOOK
        + f"$book = New-Workbook '{code_name}' '{module}'\n"
        "$name = Set-WorkbookModuleCode -Workbook $book -Code \"Option Explicit`r`nPrivate Sub Workbook_SheetActivate(ByVal Sh As Object)`r`nEnd Sub\"\n"
        "$texts = @($book.VBProject.VBComponents | ForEach-Object { $_.CodeModule.Text })\n"
        "ConvertTo-Json -InputObject @{ name = $name; texts = $texts } | Set-Content -LiteralPath $env:RESULT",
    )
    assert result["name"] == module
    assert result["texts"] == ["Option Explicit\r\nPrivate Sub Workbook_SheetActivate(ByVal Sh As Object)\r\nEnd Sub",
                               "Option Explicit", "Option Explicit"]


@needs_pwsh
def test_a_workbook_module_that_cannot_be_found_stops(tmp_path):
    result = run_pwsh(
        tmp_path,
        FAKE_WORKBOOK
        + "$book = New-Workbook 'Missing' 'ThisWorkbook'\n"
        "try { Set-WorkbookModuleCode -Workbook $book -Code 'x' | Out-Null; $m = '' } catch { $m = $_.Exception.Message }\n"
        "ConvertTo-Json -InputObject @{ message = $m } | Set-Content -LiteralPath $env:RESULT",
    )
    assert "Cannot find the workbook module" in result["message"]


EXPORT_SCRIPT = REPO_ROOT / "tools" / "Export-FRTB-VBA.ps1"


@needs_pwsh
@pytest.mark.parametrize(("code_name", "module", "expected"),
                         [("ThisWorkbook", "ThisWorkbook", "ThisWorkbook"),
                          ("QuestaCartellaDiLavoro", "QuestaCartellaDiLavoro", "QuestaCartellaDiLavoro"),
                          ("", "DieseArbeitsmappe", "DieseArbeitsmappe"),
                          ("Missing", "ThisWorkbook", None)],
                         ids=["english", "localized", "code name not yet set", "not found"])
def test_the_export_names_the_workbook_module_it_finds(tmp_path, code_name, module, expected):
    # The comparison requires the workbook code in this module and nowhere else (#596)
    result = run_pwsh(
        tmp_path,
        FAKE_WORKBOOK
        + f"$book = New-Workbook '{code_name}' '{module}'\n"
        "$name = Get-WorkbookModuleName -Workbook $book 3>$null\n"
        "ConvertTo-Json -InputObject @{ name = $name } | Set-Content -LiteralPath $env:RESULT",
        script=EXPORT_SCRIPT,
    )
    assert result["name"] == expected


def function_text(path, name):
    text = path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    start = text.index(f"function {name} {{")
    return text[start:text.index("\n}\n", start) + 3]


def test_the_build_and_the_synchronization_write_the_workbook_module_the_same_way():
    build = REPO_ROOT / "tools" / "Build-Workbook.ps1"
    assert function_text(build, "Set-WorkbookModuleCode") == function_text(SCRIPT, "Set-WorkbookModuleCode")
    for path in (build, SCRIPT):
        text = path.read_text(encoding="utf-8-sig")
        assert "src\\document\\ThisWorkbook.cls" in text
        assert "Set-WorkbookModuleCode -Workbook $workbook -Code ([System.IO.File]::ReadAllText(" in text
    # A partial synchronization (-SourceDir) leaves it: its code calls M_Main, which the
    # selection may not bring
    sync = SCRIPT.read_text(encoding="utf-8-sig")
    guard = sync.index("if ([string]::IsNullOrWhiteSpace($SourceDir)) {\n        $workbookCodePath")
    assert guard < sync.index("Set-WorkbookModuleCode -Workbook $workbook") < sync.index("The workbook module is left as it is")
    # The build writes it after every macro it runs, so that no event runs during the build
    text = build.read_text(encoding="utf-8-sig")
    assert text.index("Set-WorkbookModuleCode -Workbook $workbook") > text.index("Test_RunRegression_Silent")


def test_the_workbook_module_code_calls_a_public_macro_of_m_main():
    code = (REPO_ROOT / "src" / "document" / "ThisWorkbook.cls").read_bytes()
    assert code.isascii() and b"\r\n" in code and b"\n" not in code.replace(b"\r\n", b"")
    text = code.decode("ascii")
    assert "Private Sub Workbook_SheetActivate(ByVal Sh As Object)" in text
    assert "M_Main.OutputSheetShown Sh.Name" in text
    main = (REPO_ROOT / "src" / "modules" / "M_Main.bas").read_text(encoding="cp1252")
    assert "Public Sub OutputSheetShown(ByVal sheetName As String)" in main
