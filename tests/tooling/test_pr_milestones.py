# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Exercise the trusted workflow implementation offline; no live mutations."""

import contextlib
import copy
import io
import json
import os
import re
import sys
import tempfile
import unittest
import unittest.mock
from datetime import datetime, timezone
from email.message import Message
from pathlib import Path
from typing import Any, Callable
from urllib.error import HTTPError

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import check_repository as checker

ROOT = Path(__file__).resolve().parents[2]
WORKFLOW = ROOT / ".github/workflows/pr-milestones.yml"
DENIED = "Resource not accessible by integration"


def workflow() -> Any:
    return checker.load_yaml(WORKFLOW.read_text())


def script(job: str) -> dict[str, Any]:
    """Run the inline script of a job as a module and return its namespace."""
    shell = workflow()["jobs"][job]["steps"][0]["run"]
    assert shell.startswith("python3 - <<'PY'\n") and shell.endswith("\nPY\n")
    namespace: dict[str, Any] = {"__name__": "fixture"}
    # Trusted: the script under test, from this repository.
    exec(compile(shell.split("\n", 1)[1].rsplit("\nPY", 1)[0], str(WORKFLOW), "exec"), namespace)
    return namespace


def http_error(code: int, body: str, headers: dict[str, str] | None = None) -> HTTPError:
    message = Message()
    for name, value in (headers or {}).items():
        message[name] = value
    return HTTPError("https://api.github.com/repos/o/r/issues/6", code, "refused", message,
                     io.BytesIO(json.dumps({"message": body}).encode()))


class FakeGitHub:
    """The issues and pulls endpoints of one repository, in memory."""

    def __init__(self, pulls: list[dict[str, Any]], issues: list[dict[str, Any]] | None = None, *,
                 read_only: bool = False, sticky: bool = False, unpersisted: bool = False,
                 refuse: tuple[int, str, dict[str, str]] | None = None) -> None:
        self.items = {pull["number"]: dict(pull, pull_request={}) for pull in pulls}
        self.items.update({issue["number"]: dict(issue) for issue in issues or []})
        self.patches: list[int] = []
        self.requests: list[tuple[str, str]] = []
        # Every PATCH is refused: with the 403 of a read-only token, or with the
        # given (status, message, headers).
        self.refuse = refuse or ((403, DENIED, {}) if read_only else None)
        self.sticky = sticky  # a PATCH succeeds but the milestone stays
        # A PATCH whose response reports the change, which a later read does not show.
        self.unpersisted = unpersisted

    def __call__(self, method: str, path: str, data: Any = None) -> Any:
        self.requests.append((method, path))
        if path.startswith("/repos/o/r/pulls?"):
            match = re.search(r"[?&]page=(\d+)", path)
            assert match, path
            page = int(match.group(1))
            pulls = [item for item in self.items.values() if "pull_request" in item]
            return pulls[(page - 1) * 100:page * 100]
        number = int(path.rsplit("/", 1)[1])
        if method == "PATCH":
            if self.refuse:
                raise http_error(*self.refuse)
            self.patches.append(number)
            if self.unpersisted:
                return dict(self.items[number], milestone=data["milestone"])
            if not self.sticky:
                self.items[number]["milestone"] = data["milestone"]
        return dict(self.items[number])


# The pull request events below hold the payload parts the script reads.
def fork_event(number: int = 6) -> dict[str, Any]:
    return {"number": number, "pull_request": {"head": {"repo": {"full_name": "fork/r"}}},
            "sender": {"login": "someone"}}


def bot_event(number: int = 6) -> dict[str, Any]:
    return {"number": number, "pull_request": {"head": {"repo": {"full_name": "o/r"}}},
            "sender": {"login": "dependabot[bot]"}}


def own_event(number: int = 6) -> dict[str, Any]:
    return {"number": number, "pull_request": {"head": {"repo": {"full_name": "o/r"}}},
            "sender": {"login": "someone"}}


SCAN: dict[str, Any] = {"schedule": "17 3 * * *"}


class PrMilestoneTests(unittest.TestCase):
    def reconcile(self) -> Callable[..., Any]:
        """The script's reconcile, with its per-PR lines kept out of the test log."""
        reconcile = script("reconcile")["reconcile"]

        def quiet(*args: Any) -> Any:
            with contextlib.redirect_stdout(io.StringIO()):
                return reconcile(*args)
        return quiet

    def run_job(self, api: Any, event: dict[str, Any]) -> tuple[str, str]:
        """Run the job's logic; return the job summary and what it printed."""
        published: list[str] = []
        with unittest.mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            script("reconcile")["run"](api, "o/r", event, published.append)
        return "".join(published), out.getvalue()

    def test_pull_request_event_clears_only_that_pull_request(self) -> None:
        api = FakeGitHub([{"number": 1, "milestone": {"title": "v1"}}, {"number": 2, "milestone": {"title": "v1"}}])
        self.reconcile()(api, "o/r", own_event(1))
        self.assertEqual(api.patches, [1])
        self.assertIsNotNone(api.items[2]["milestone"])

    def test_scan_clears_every_pull_request_and_never_touches_issues(self) -> None:
        pulls = [{"number": n, "milestone": {"title": "v1"} if n % 2 else None} for n in range(1, 151)]
        api = FakeGitHub(pulls, issues=[{"number": 500, "milestone": {"title": "v1"}}])
        self.reconcile()(api, "o/r", SCAN)
        self.assertEqual(api.patches, list(range(1, 151, 2)))
        self.assertIsNotNone(api.items[500]["milestone"])
        self.assertTrue(all("state=all&sort=created&direction=asc" in path
                            for _, path in api.requests if "/pulls?" in path))

    def test_an_issue_number_is_refused(self) -> None:
        api = FakeGitHub([], issues=[{"number": 7, "milestone": {"title": "v1"}}])
        with self.assertRaisesRegex(ValueError, "Refusing to change an issue"):
            self.reconcile()(api, "o/r", own_event(7))
        self.assertEqual(api.patches, [])

    def test_a_pull_request_without_a_milestone_is_left_alone(self) -> None:
        api = FakeGitHub([{"number": 3, "milestone": None}])
        self.assertEqual(self.reconcile()(api, "o/r", own_event(3)), [])
        self.assertEqual(api.requests, [("GET", "/repos/o/r/issues/3")])

    def test_a_removal_is_read_back_after_the_change(self) -> None:
        # The PATCH response alone does not prove the new state (#330)
        api = FakeGitHub([{"number": 8, "milestone": {"title": "v1"}}])
        self.assertEqual(self.reconcile()(api, "o/r", own_event(8)), [(8, "v1")])
        self.assertEqual(api.requests, [("GET", "/repos/o/r/issues/8"), ("PATCH", "/repos/o/r/issues/8"),
                                        ("GET", "/repos/o/r/issues/8")])

    def test_a_milestone_that_survives_the_change_fails(self) -> None:
        api = FakeGitHub([{"number": 4, "milestone": {"title": "v1"}}], sticky=True)
        with self.assertRaisesRegex(ValueError, "PR #4 still has a milestone"):
            self.reconcile()(api, "o/r", own_event(4))

    def test_a_change_the_response_reports_but_github_does_not_keep_fails(self) -> None:
        api = FakeGitHub([{"number": 9, "milestone": {"title": "v1"}}], unpersisted=True)
        published: list[str] = []
        with self.assertRaisesRegex(ValueError, "PR #9 still has a milestone after the change"):
            with contextlib.redirect_stdout(io.StringIO()):
                script("reconcile")["run"](api, "o/r", own_event(9), published.append)
        self.assertEqual(published, [], "no removal may be recorded")

    def test_the_summary_lists_each_removal_with_its_scope_as_data(self) -> None:
        api = FakeGitHub([{"number": 1, "milestone": {"title": "v1 | first\nrelease \\ a"}},
                          {"number": 2, "milestone": None},
                          {"number": 3, "milestone": {"title": "v2"}}])
        summary, printed = self.run_job(api, SCAN)
        self.assertEqual(api.patches, [1, 3])
        self.assertIn("Scope: every pull request.", summary)
        self.assertIn("| #1 | v1 \\| first release \\\\ a |", summary)
        self.assertIn("| #3 | v2 |", summary)
        self.assertEqual(summary.count("\n| #"), 2)
        self.assertIn("Removed 2 pull request milestone(s); scope: every pull request", printed)

    def test_a_run_with_nothing_to_remove_says_so(self) -> None:
        summary, _ = self.run_job(FakeGitHub([{"number": 5, "milestone": None}]), own_event(5))
        self.assertIn("Scope: pull request #5.", summary)
        self.assertIn("nothing was removed", summary)

    def test_a_fork_pull_request_is_left_to_the_daily_scan(self) -> None:
        api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}], read_only=True)
        summary, printed = self.run_job(api, fork_event())
        self.assertIn("::notice title=Milestone left to the daily scan::", printed)
        self.assertNotIn("::error", printed)
        self.assertIn("HTTP 403", summary)
        self.assertIn("daily scan or a manual run", summary)
        self.assertIsNotNone(api.items[6]["milestone"])

    def test_a_dependabot_pull_request_is_left_to_the_daily_scan(self) -> None:
        api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}], read_only=True)
        summary, printed = self.run_job(api, bot_event())
        self.assertIn("::notice title=Milestone left to the daily scan::", printed)
        self.assertIn("daily scan or a manual run", summary)

    def test_the_same_refusal_on_a_pull_request_of_the_repository_fails(self) -> None:
        # A write token was expected: a changed policy or permission, not a fork.
        api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}], read_only=True)
        published: list[str] = []
        with unittest.mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            with self.assertRaises(HTTPError):
                script("reconcile")["run"](api, "o/r", own_event(), published.append)
        self.assertIn("::error title=Milestone change failed (authorization failure)::", out.getvalue())
        self.assertIn(DENIED, out.getvalue())
        self.assertEqual(published, [], "a failure is never published as a deferral")

    def test_only_the_read_only_token_refusal_is_expected(self) -> None:
        refusals: list[tuple[int, str, dict[str, str]]] = [
            (403, "Must have admin rights", {}), (401, "Bad credentials", {}), (401, DENIED, {}),
            (404, "Not Found", {}), (500, "Server Error", {}), (403, "API rate limit exceeded", {})]
        for refuse in refusals:
            with self.subTest(refuse=refuse):
                api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}], refuse=refuse)
                with self.assertRaises(HTTPError):
                    self.run_job(api, fork_event())

    def test_a_rate_limit_is_told_from_an_authorization_failure(self) -> None:
        cases: list[tuple[tuple[int, str, dict[str, str]], str]] = [
            ((403, "API rate limit exceeded for installation", {}), "rate limit"),
            ((403, "Forbidden", {"X-RateLimit-Remaining": "0"}), "rate limit"),
            ((429, "Too many requests", {}), "rate limit"),
            ((403, "Forbidden", {}), "authorization failure"),
            ((401, "Bad credentials", {}), "authorization failure"),
            ((500, "Server Error", {}), "request failure")]
        for refuse, kind in cases:
            with self.subTest(refuse=refuse):
                api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}], refuse=refuse)
                with unittest.mock.patch("sys.stdout", new_callable=io.StringIO) as out:
                    with self.assertRaises(HTTPError):
                        script("reconcile")["run"](api, "o/r", own_event(), lambda text: None)
                self.assertIn(f"Milestone change failed ({kind})", out.getvalue())

    def test_the_failure_annotation_is_one_line(self) -> None:
        api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}],
                         refuse=(500, "first\n::set-output name=x::y", {}))
        with unittest.mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            with self.assertRaises(HTTPError):
                script("reconcile")["run"](api, "o/r", own_event(), lambda text: None)
        lines = out.getvalue().splitlines()
        self.assertEqual(len(lines), 1, lines)
        self.assertTrue(lines[0].startswith("::error "), lines)

    def test_an_error_body_that_cannot_be_read_still_fails_with_the_status(self) -> None:
        api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}])

        def broken(method: str, path: str, data: Any = None) -> Any:
            if method == "PATCH":
                raise HTTPError(path, 403, "refused", Message(), None)
            return api(method, path, data)
        with unittest.mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            with self.assertRaises(HTTPError):
                script("reconcile")["run"](broken, "o/r", own_event(), lambda text: None)
        self.assertIn("HTTP 403", out.getvalue())

    def test_a_read_only_token_fails_a_scan(self) -> None:
        api = FakeGitHub([{"number": 6, "milestone": {"title": "v1"}}], read_only=True)
        events: list[dict[str, Any]] = [SCAN, {"inputs": {}}, {"ref": "refs/heads/main"}]
        for event in events:
            with self.subTest(event=event):
                with self.assertRaises(HTTPError):
                    self.run_job(api, event)

    def test_a_scan_covers_closed_and_merged_pull_requests_and_is_idempotent(self) -> None:
        pulls = [{"number": 1, "state": "open", "milestone": {"title": "v1"}},
                 {"number": 2, "state": "closed", "milestone": {"title": "v1"}},
                 {"number": 3, "state": "closed", "merged_at": "2026-01-01T00:00:00Z", "milestone": {"title": "v2"}},
                 {"number": 4, "state": "open", "milestone": None}]
        api = FakeGitHub(pulls)
        summary, _ = self.run_job(api, SCAN)
        self.assertEqual(api.patches, [1, 2, 3])
        self.assertIn("| #3 | v2 |", summary)
        again, _ = self.run_job(api, SCAN)
        self.assertEqual(api.patches, [1, 2, 3], "a second scan changes nothing")
        self.assertIn("nothing was removed", again)

    def test_a_scan_reads_every_page(self) -> None:
        pulls: list[dict[str, Any]] = [{"number": n, "milestone": None} for n in range(1, 251)]
        pulls[-1]["milestone"] = {"title": "v1"}
        api = FakeGitHub(pulls)
        self.run_job(api, SCAN)
        self.assertEqual(len([path for _, path in api.requests if path.startswith("/repos/o/r/pulls?")]), 3)
        self.assertEqual(api.patches, [250])

    def test_failures_are_not_reported_as_success(self) -> None:
        def failing(*args: Any) -> Any:
            raise OSError("API unavailable")

        with self.assertRaisesRegex(OSError, "API unavailable"):
            self.reconcile()(failing, "o/r", SCAN)
        with self.assertRaisesRegex(ValueError, "Malformed PR collection"):
            self.reconcile()(lambda *args: {}, "o/r", SCAN)
        with self.assertRaisesRegex(ValueError, "pagination exceeded 100 pages"):
            self.reconcile()(lambda *args: [{"number": 1, "milestone": None}] * 100, "o/r", SCAN)


class FakeRuns:
    """The two reads of the watch job: the workflow, then its scheduled runs."""

    def __init__(self, runs: list[dict[str, Any]], **workflow: Any) -> None:
        self.workflow = dict({"state": "active", "created_at": "2026-01-01T00:00:00Z"}, **workflow)
        self.runs = runs
        self.requests: list[tuple[str, str]] = []

    def __call__(self, method: str, path: str) -> Any:
        self.requests.append((method, path))
        if "/runs?" in path:
            return {"workflow_runs": self.runs}
        return self.workflow


def scheduled_run(created_at: str, conclusion: str | None = "success", status: str = "completed",
                  number: int = 1) -> dict[str, Any]:
    return {"created_at": created_at, "status": status, "conclusion": conclusion,
            "html_url": f"https://github.com/o/r/actions/runs/{number}"}


class MilestoneWatchTests(unittest.TestCase):
    NOW = datetime(2026, 12, 18, 12, 0, tzinfo=timezone.utc)

    def check(self, runs: list[dict[str, Any]], **workflow: Any) -> tuple[tuple[list[str], list[str]], FakeRuns]:
        api = FakeRuns(runs, **workflow)
        return script("watch")["check"](api, "o/r", "pr-milestones.yml", self.NOW), api

    def test_a_recent_successful_run_passes(self) -> None:
        (problems, facts), api = self.check([scheduled_run("2026-12-18T03:20:00Z")])
        self.assertEqual(problems, [])
        self.assertIn("2026-12-18T03:20:00Z", facts[0])
        self.assertEqual(api.requests[1][1], "/repos/o/r/actions/workflows/pr-milestones.yml/runs?event=schedule&per_page=20")

    def test_a_late_or_dropped_run_is_tolerated(self) -> None:
        # Late by hours, started 40 hours after the previous one, or one dropped day.
        for created in ("2026-12-17T05:30:00Z", "2026-12-16T20:00:00Z", "2026-12-16T03:20:00Z"):
            with self.subTest(created=created):
                (problems, _), _ = self.check([scheduled_run(created)])
                self.assertEqual(problems, [])

    def test_three_missing_days_fail(self) -> None:
        (problems, _), _ = self.check([scheduled_run("2026-12-14T03:20:00Z", number=7)])
        self.assertEqual(len(problems), 1)
        self.assertIn("more than 72 hours ago", problems[0])
        self.assertIn("actions/runs/7", problems[0])

    def test_no_scheduled_run_fails_only_in_an_old_workflow(self) -> None:
        (problems, _), _ = self.check([])
        self.assertEqual(len(problems), 1)
        self.assertIn("No scheduled run exists", problems[0])
        (problems, facts), _ = self.check([], created_at="2026-12-18T01:00:00Z")
        self.assertEqual(problems, [])
        self.assertIn("No scheduled run yet", facts[0])

    def test_an_unsuccessful_run_fails_with_its_conclusion(self) -> None:
        for conclusion in ("failure", "cancelled", "timed_out"):
            with self.subTest(conclusion=conclusion):
                (problems, _), _ = self.check([scheduled_run("2026-12-18T03:20:00Z", conclusion, number=9)])
                self.assertEqual(len(problems), 1)
                self.assertIn(f"ended {conclusion}", problems[0])
                self.assertIn("actions/runs/9", problems[0])
        (problems, _), _ = self.check([scheduled_run("2026-12-10T03:20:00Z", "failure")])
        self.assertEqual(len(problems), 2, "a stale and unsuccessful run reports both")

    def test_a_run_in_progress_is_judged_by_the_last_finished_one(self) -> None:
        runs = [scheduled_run("2026-12-18T03:20:00Z", None, "in_progress", 2),
                scheduled_run("2026-12-17T03:20:00Z", "success", "completed", 1)]
        (problems, _), _ = self.check(runs)
        self.assertEqual(problems, [])
        runs[1] = scheduled_run("2026-12-17T03:20:00Z", "failure", "completed", 1)
        (problems, _), _ = self.check(runs)
        self.assertEqual(len(problems), 1)

    def test_the_newest_run_counts_whatever_the_order_of_the_list(self) -> None:
        runs = [scheduled_run("2026-12-10T03:20:00Z", "failure", number=1),
                scheduled_run("2026-12-18T03:20:00Z", "success", number=2)]
        (problems, _), _ = self.check(runs)
        self.assertEqual(problems, [])

    def test_a_disabled_workflow_fails(self) -> None:
        for state in ("disabled_inactivity", "disabled_manually"):
            with self.subTest(state=state):
                (problems, _), api = self.check([scheduled_run("2026-12-18T03:20:00Z")], state=state)
                self.assertEqual(len(problems), 1)
                self.assertIn(state, problems[0])
                self.assertEqual(len(api.requests), 1, "no run is read for a disabled workflow")

    def test_main_names_the_workflow_from_its_reference_and_exits_nonzero_on_a_problem(self) -> None:
        namespace = script("watch")
        calls: list[str] = []

        def urlopen(request: Any, timeout: float) -> io.BytesIO:
            # A BytesIO is a context manager, as the real response is.
            calls.append(request.full_url)
            if "/runs?" in request.full_url:
                return io.BytesIO(json.dumps({"workflow_runs": []}).encode())
            return io.BytesIO(json.dumps({"state": "active", "created_at": "2020-01-01T00:00:00Z"}).encode())
        namespace["urlopen"] = urlopen
        with tempfile.TemporaryDirectory() as directory:
            summary = Path(directory) / "summary.md"
            env = {"GITHUB_REPOSITORY": "o/r", "GH_TOKEN": "token", "GITHUB_API_URL": "https://api.example",
                   "GITHUB_STEP_SUMMARY": str(summary),
                   "GITHUB_WORKFLOW_REF": "o/r/.github/workflows/pr-milestones.yml@refs/pull/7/merge"}
            with unittest.mock.patch.dict(os.environ, env), \
                    unittest.mock.patch("sys.stdout", new_callable=io.StringIO) as out:
                with self.assertRaises(SystemExit) as raised:
                    namespace["main"]()
            text = summary.read_text(encoding="utf-8")
        self.assertEqual(raised.exception.code, 1)
        self.assertEqual(calls[0], "https://api.example/repos/o/r/actions/workflows/pr-milestones.yml")
        self.assertIn("::error title=Scheduled scan is not healthy::", out.getvalue())
        self.assertIn("No scheduled run exists", text)


class MilestoneControlTests(unittest.TestCase):
    def test_the_workflow_follows_the_standard(self) -> None:
        document = workflow()
        checker.validate_milestone_workflow(document)
        checker.validate_workflow(document, "pr-milestones.yml")
        self.assertEqual(document["on"]["schedule"], [{"cron": "17 3 * * *"}])
        self.assertEqual(document["concurrency"]["cancel-in-progress"], False)
        text = WORKFLOW.read_text(encoding="utf-8")
        self.assertNotIn("actions/checkout", text)
        self.assertNotIn("secrets.", text)

    def test_no_workflow_is_started_by_pull_request_target(self) -> None:
        # GitHub blocks the event by default in a public repository, so such a
        # workflow ends in startup_failure with no job (#470, #604).
        for path in sorted((ROOT / ".github/workflows").glob("*.yml")):
            with self.subTest(workflow=path.name):
                self.assertNotIn("pull_request_target", checker.load_yaml(path.read_text())["on"])
        document = workflow()
        document["on"]["pull_request_target"] = document["on"].pop("pull_request")
        with self.assertRaisesRegex(ValueError, "must not start on pull_request_target"):
            checker.validate_workflow(document, "pr-milestones.yml")

    def test_control_cannot_drift_from_the_standard(self) -> None:
        same_repository = "github.event.pull_request.head.repo.full_name == github.repository"
        mutations: dict[str, Callable[[Any], None]] = {
            "checkout": lambda d: d["jobs"]["reconcile"]["steps"].append({"uses": "actions/checkout@" + "a" * 40}),
            "interpolation": lambda d: d["jobs"]["reconcile"]["steps"][0].update(
                run=d["jobs"]["reconcile"]["steps"][0]["run"] + "${{ github.event.pull_request.title }}"),
            "secret": lambda d: d["jobs"]["watch"]["steps"][0]["env"].update(TOKEN="${{ secrets.TOKEN }}"),
            "permissions": lambda d: d["jobs"]["reconcile"]["permissions"].update(contents="write"),
            "issue_write": lambda d: d["jobs"]["reconcile"].update(permissions={"issues": "write"}),
            "watch_write": lambda d: d["jobs"]["watch"].update(permissions={"actions": "write"}),
            "top_permissions": lambda d: d.update(permissions={"contents": "read"}),
            "target": lambda d: d["on"].update(pull_request_target=d["on"].pop("pull_request")),
            "branches": lambda d: d["on"]["pull_request"].update(branches=["main"]),
            "push_any_branch": lambda d: d["on"]["push"].pop("branches"),
            "no_schedule": lambda d: d["on"].pop("schedule"),
            "schedule": lambda d: d["on"].update(schedule=[{"cron": "0 3 * * *"}]),
            "no_dispatch": lambda d: d["on"].pop("workflow_dispatch"),
            "no_watch": lambda d: d["jobs"].pop("watch"),
            "condition": lambda d: d["jobs"]["reconcile"].pop("if"),
            "forks": lambda d: d["jobs"]["reconcile"].update(
                **{"if": d["jobs"]["reconcile"]["if"].replace(" && " + same_repository, "")}),
            "watch_forks": lambda d: d["jobs"]["watch"].update(
                **{"if": d["jobs"]["watch"]["if"].replace(" && " + same_repository, "")}),
            "any_ref": lambda d: d["jobs"]["reconcile"].update(**{"if": "github.event_name != 'pull_request'"}),
            "shared_group": lambda d: d["concurrency"].update(group="pr-milestones"),
            "cancel": lambda d: d["concurrency"].update({"cancel-in-progress": True}),
        }
        for name, mutate in mutations.items():
            with self.subTest(mutation=name):
                document = copy.deepcopy(workflow())
                mutate(document)
                with self.assertRaises(ValueError):
                    checker.validate_milestone_workflow(document)
