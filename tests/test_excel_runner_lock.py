"""The Excel runner lock of the host, which every Excel job there takes.

Two parts. The workflows: every job on the Excel runner takes the lock right
after its checkout and releases it in a last step that always runs. The
script tools/ExcelRunnerLock.ps1: taking, waiting, taking over an abandoned
lock, refusing another job's lock, the wait for an Excel that is already
open, and the forced close of every Excel at the end of a job that found the
host free of it.

The script cases need PowerShell (pwsh) but neither a runner nor Excel: the
owner of a lock is a process the test starts, and "Excel" is the name of
another one. GitHub's Ubuntu runners have pwsh; without it they are skipped.
The cases that close "Excel" give a process of their own a name nothing else
has, which they can do on Linux only.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "tools" / "ExcelRunnerLock.ps1"
WORKFLOWS = sorted((ROOT / ".github" / "workflows").glob("*.yml"))
PWSH = shutil.which("pwsh")

ACQUIRE = r"powershell -NoProfile -ExecutionPolicy Bypass -File tools\ExcelRunnerLock.ps1 -Acquire"
RELEASE = r"powershell -NoProfile -ExecutionPolicy Bypass -File tools\ExcelRunnerLock.ps1 -Release"
MAX_WAIT_MINUTES = 100          # 90 for the lock and 10 for an open Excel


def excel_jobs(text: str) -> dict[str, str]:
    """The jobs of a workflow that run on the Excel runner, by name."""
    body = text[text.index("\njobs:\n") + len("\njobs:\n"):]
    parts = re.split(r"^  ([A-Za-z0-9_-]+):[ \t]*$", body, flags=re.MULTILINE)
    jobs = dict(zip(parts[1::2], parts[2::2]))
    return {name: job for name, job in jobs.items()
            if re.search(r"^\s+(runs-on: \[self-hosted|- self-hosted)", job, re.MULTILINE)}


def steps(job: str) -> list[str]:
    """The steps of a job, each as its own text, comments dropped."""
    lines = [line for line in job[job.index("    steps:\n"):].split("\n")[1:]
             if not line.strip().startswith("#")]
    return [s for s in re.split(r"^      - ", "\n".join(lines), flags=re.MULTILINE) if s.strip()]


def problems(text: str) -> list[str]:
    """Every way the Excel jobs of a workflow break the lock rule."""
    found = []
    for name, job in excel_jobs(text).items():
        all_steps = steps(job)
        if len(all_steps) < 3 or "actions/checkout@" not in all_steps[0]:
            found.append(f"{name}: the first step is not the checkout")
            continue
        if ACQUIRE not in all_steps[1]:
            found.append(f"{name}: the lock is not taken right after the checkout")
        last = all_steps[-1]
        if RELEASE not in last:
            found.append(f"{name}: the last step does not release the lock")
        elif not re.search(r"^\s*if: always\(\)$", last, re.MULTILINE):
            found.append(f"{name}: the release step does not always run")
        if sum(ACQUIRE in s for s in all_steps) != 1 or sum(RELEASE in s for s in all_steps) != 1:
            found.append(f"{name}: the lock is not taken and released exactly once")
        timeout = re.search(r"^    timeout-minutes: (.*)$", job, re.MULTILINE)
        numbers = [int(n) for n in re.findall(r"\b\d+\b", timeout.group(1))] if timeout else []
        if not numbers or min(numbers[-2:]) <= MAX_WAIT_MINUTES:
            found.append(f"{name}: the timeout leaves no time after the longest wait for the lock")
    return found


class WorkflowTests(unittest.TestCase):
    def test_every_excel_job_takes_and_releases_the_lock(self) -> None:
        seen = 0
        for path in WORKFLOWS:
            text = path.read_text(encoding="utf-8")
            seen += len(excel_jobs(text))
            self.assertEqual(problems(text), [], path.name)
        self.assertGreaterEqual(seen, 1, "the Excel job was not found")

    def test_the_rule_catches_each_omission(self) -> None:
        good = (ROOT / ".github" / "workflows" / "excel-check.yml").read_text(encoding="utf-8")
        self.assertEqual(problems(good), [])
        mutations = {
            "not taken": good.replace(ACQUIRE, "echo no lock"),
            "not released": good.replace(RELEASE, "echo no release"),
            "release may be skipped": good.replace("        if: always()\n        shell: cmd\n        run: " + RELEASE,
                                                   "        shell: cmd\n        run: " + RELEASE),
            "short timeout": re.sub(r"(self-hosted, windows, excel\]\n(?:    #.*\n)*    timeout-minutes: )\d+",
                                    r"\g<1>100", good),
        }
        for label, text in mutations.items():
            with self.subTest(label):
                self.assertNotEqual(text, good)
                self.assertNotEqual(problems(text), [])


def run(directory: str, *arguments: str, timeout: int = 120,
        excel: str = "no-such-process") -> subprocess.CompletedProcess[str]:
    environment = dict(os.environ, GITHUB_REPOSITORY="owner/repository", GITHUB_RUN_ID="42", GITHUB_JOB="job")
    return subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-LockDirectory", directory,
                           "-PollSeconds", "1", "-ExcelProcessName", excel, *arguments],
                          capture_output=True, text=True, timeout=timeout, env=environment)


# A process that takes the name given as its argument (prctl PR_SET_NAME) and sleeps.
STAND_IN = ("import ctypes, sys, time; ctypes.CDLL(None).prctl(15, sys.argv[1].encode(), 0, 0, 0); "
            "print('ready', flush=True); time.sleep(300)")


@unittest.skipIf(PWSH is None, "pwsh is not on PATH; the lock script cases are skipped")
class ScriptTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.mkdtemp(prefix="excel-runner-lock-")
        self.addCleanup(shutil.rmtree, self.directory, ignore_errors=True)
        self.lock = Path(self.directory, "excel.lock")
        self.me = str(os.getpid())

    def other(self) -> subprocess.Popen[bytes]:
        """A live process to hold a lock, as another job's Runner.Worker would."""
        process = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(300)"])
        self.addCleanup(process.wait)
        self.addCleanup(process.kill)
        return process

    def stand_in(self, name: str) -> subprocess.Popen[str]:
        """A live process with that name, as an Excel the job left open."""
        process = subprocess.Popen([sys.executable, "-c", STAND_IN, name], stdout=subprocess.PIPE, text=True)
        self.addCleanup(process.kill)
        assert process.stdout is not None
        self.addCleanup(process.stdout.close)
        self.assertEqual(process.stdout.readline().strip(), "ready")
        # Reap it as soon as it ends: a process nobody waited for still has its name.
        threading.Thread(target=process.wait, daemon=True).start()
        return process

    def gone(self, process: subprocess.Popen[str]) -> bool:
        try:
            process.wait(timeout=10)
        except subprocess.TimeoutExpired:
            return False
        return True

    def test_takes_and_releases(self) -> None:
        taken = run(self.directory, "-Acquire", "-OwnerProcessId", self.me)
        self.assertEqual(taken.returncode, 0, taken.stdout + taken.stderr)
        holder = json.loads(self.lock.read_text(encoding="utf-8"))
        self.assertEqual((holder["pid"], holder["repository"], holder["run_id"], holder["excel_free"]),
                         (os.getpid(), "owner/repository", "42", True))
        again = run(self.directory, "-Acquire", "-OwnerProcessId", self.me)
        self.assertEqual(again.returncode, 0, again.stdout)
        self.assertIn("already held by this job", again.stdout)
        released = run(self.directory, "-Release", "-OwnerProcessId", self.me)
        self.assertEqual(released.returncode, 0)
        self.assertFalse(self.lock.exists(), released.stdout)

    def test_a_held_lock_is_neither_taken_nor_released_by_another_job(self) -> None:
        holder = self.other()
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", str(holder.pid)).returncode, 0)
        before = self.lock.read_text(encoding="utf-8")
        refused = run(self.directory, "-Acquire", "-OwnerProcessId", self.me, "-WaitMinutes", "0")
        self.assertEqual(refused.returncode, 1, refused.stdout)
        self.assertIn("owner/repository run 42", refused.stdout)
        released = run(self.directory, "-Release", "-OwnerProcessId", self.me)
        self.assertEqual(released.returncode, 0)
        self.assertIn("not released", released.stdout)
        self.assertEqual(self.lock.read_text(encoding="utf-8"), before)

    def test_waits_for_the_holder_and_takes_over_when_its_process_is_gone(self) -> None:
        holder = self.other()
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", str(holder.pid)).returncode, 0)
        environment = dict(os.environ, GITHUB_REPOSITORY="owner/second", GITHUB_RUN_ID="43")
        waiting = subprocess.Popen(
            [str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-LockDirectory", self.directory,
             "-PollSeconds", "1", "-ExcelProcessName", "no-such-process", "-Acquire",
             "-OwnerProcessId", self.me, "-WaitMinutes", "2"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=environment)
        time.sleep(5)
        self.assertIsNone(waiting.poll(), "the second job did not wait")
        holder.kill()
        holder.wait()
        output, errors = waiting.communicate(timeout=60)
        self.assertEqual(waiting.returncode, 0, output + errors)
        self.assertIn("Waiting for the Excel runner lock", output)
        self.assertIn("taken over", output)
        self.assertEqual(json.loads(self.lock.read_text(encoding="utf-8"))["repository"], "owner/second")

    def test_an_unreadable_lock_is_taken_over(self) -> None:
        self.lock.write_text("not a lock", encoding="utf-8")
        taken = run(self.directory, "-Acquire", "-OwnerProcessId", self.me)
        self.assertEqual(taken.returncode, 0, taken.stdout + taken.stderr)
        self.assertEqual(json.loads(self.lock.read_text(encoding="utf-8"))["pid"], os.getpid())

    def test_an_open_excel_fails_the_job_and_frees_the_lock(self) -> None:
        name = "pwsh"       # a process that is certainly running: the script itself
        failed = subprocess.run(
            [str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-LockDirectory", self.directory,
             "-PollSeconds", "1", "-ExcelProcessName", name, "-Acquire", "-OwnerProcessId", self.me,
             "-ExcelWaitMinutes", "0"], capture_output=True, text=True, timeout=120)
        self.assertEqual(failed.returncode, 1, failed.stdout + failed.stderr)
        self.assertIn("Excel is open on the runner", failed.stdout)
        self.assertFalse(self.lock.exists(), failed.stdout)

    @unittest.skipUnless(sys.platform == "linux", "the stand-in for Excel takes its name with prctl")
    def test_the_release_closes_every_excel_the_job_left_open(self) -> None:
        name = "xl" + uuid.uuid4().hex[:10]
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", self.me).returncode, 0)
        left_open = [self.stand_in(name), self.stand_in(name)]
        released = run(self.directory, "-Release", "-OwnerProcessId", self.me, excel=name)
        self.assertEqual(released.returncode, 0, released.stdout + released.stderr)
        self.assertIn("Excel processes left open at the end of the job: 2; forced to close.", released.stdout)
        self.assertNotIn("still open", released.stdout)
        self.assertTrue(all(self.gone(process) for process in left_open), released.stdout)
        self.assertFalse(self.lock.exists(), released.stdout)

    @unittest.skipUnless(sys.platform == "linux", "the stand-in for Excel takes its name with prctl")
    def test_a_job_that_did_not_find_the_host_free_of_excel_closes_none(self) -> None:
        name = "xl" + uuid.uuid4().hex[:10]
        not_mine = self.stand_in(name)
        # No lock: the job failed while it waited for the lock or for an open Excel.
        self.assertIn("nothing to release", run(self.directory, "-Release", "-OwnerProcessId", self.me, excel=name).stdout)
        # Another job's lock.
        holder = self.other()
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", str(holder.pid)).returncode, 0)
        self.assertIn("not released", run(self.directory, "-Release", "-OwnerProcessId", self.me, excel=name).stdout)
        self.assertEqual(run(self.directory, "-Release", "-OwnerProcessId", str(holder.pid)).returncode, 0)
        # Its own lock, taken but cancelled before the open Excel closed: the lock does not say excel_free.
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", self.me).returncode, 0)
        record = json.loads(self.lock.read_text(encoding="utf-8"))
        del record["excel_free"]
        self.lock.write_text(json.dumps(record), encoding="utf-8")
        released = run(self.directory, "-Release", "-OwnerProcessId", self.me, excel=name)
        self.assertEqual(released.returncode, 0, released.stdout + released.stderr)
        self.assertNotIn("forced to close", released.stdout)
        self.assertFalse(self.lock.exists(), released.stdout)
        self.assertIsNone(not_mine.poll(), "an Excel that is not the job's was closed")

    def test_one_mode_is_required(self) -> None:
        self.assertEqual(run(self.directory, "-OwnerProcessId", self.me).returncode, 2)
        self.assertEqual(run(self.directory, "-Acquire", "-Release", "-OwnerProcessId", self.me).returncode, 2)


if __name__ == "__main__":
    unittest.main()
