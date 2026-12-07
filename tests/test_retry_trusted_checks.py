from __future__ import annotations

import copy
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from tools.retry_trusted_checks import REPOSITORY, main, rejection_reason


class RetryTrustedChecksTests(unittest.TestCase):
    def setUp(self) -> None:
        self.run = {
            "path": ".github/workflows/codeql.yml",
            "name": "CodeQL",
            "event": "pull_request",
            "status": "completed",
            "conclusion": "action_required",
            "run_attempt": 1,
            "actor": {"login": "smokydastona"},
            "head_repository": {"full_name": REPOSITORY},
            "head_branch": "change",
            "head_sha": "abc123",
        }
        self.pr = {
            "state": "open",
            "user": {"login": "smokydastona"},
            "author_association": "OWNER",
            "base": {"ref": "main", "repo": {"full_name": REPOSITORY}},
            "head": {"ref": "change", "sha": "abc123", "repo": {"full_name": REPOSITORY}},
            "changed_files": 1,
        }
        self.files = [{"filename": "README.md"}]

    def test_owner_pr_check_can_be_retried(self) -> None:
        self.assertIsNone(rejection_reason(self.run, self.pr, self.files, REPOSITORY))

    def test_owner_pr_push_check_can_be_retried(self) -> None:
        self.run.update(
            event="push", name="Workbook source consistency",
            path=".github/workflows/workbook-consistency.yml",
        )
        self.assertIsNone(rejection_reason(self.run, self.pr, self.files, REPOSITORY))

    def test_untrusted_or_stale_runs_are_rejected(self) -> None:
        cases = (
            ("fork", {"head_repository": {"full_name": "other/repo"}}, {}, self.files),
            ("other actor", {"actor": {"login": "other"}}, {}, self.files),
            ("repeat retry", {"run_attempt": 2}, {}, self.files),
            ("desktop", {"name": "Excel Integration Tests", "path": ".github/workflows/excel-integration.yml"}, {}, self.files),
            ("stale commit", {}, {"head": {**self.pr["head"], "sha": "different"}}, self.files),
            ("other author", {}, {"user": {"login": "other"}}, self.files),
            ("fork head", {}, {"head": {**self.pr["head"], "repo": {"full_name": "other/repo"}}}, self.files),
            ("workflow change", {}, {}, [{"filename": ".github/workflows/codeql.yml"}]),
            ("workflow rename", {}, {}, [{"filename": "other", "previous_filename": ".github/workflows/codeql.yml"}]),
            ("local action change", {}, {}, [{"filename": ".github/actions/action.yml"}]),
            ("incomplete file list", {}, {"changed_files": 2}, self.files),
        )
        for label, run_change, pr_change, files in cases:
            with self.subTest(label=label):
                run = copy.deepcopy(self.run)
                pr = copy.deepcopy(self.pr)
                run.update(run_change)
                pr.update(pr_change)
                self.assertIsNotNone(rejection_reason(run, pr, files, REPOSITORY))

    def test_changed_trusted_workflow_is_rejected(self) -> None:
        with patch("tools.retry_trusted_checks.hashlib.sha256") as digest:
            digest.return_value.hexdigest.return_value = "different"
            self.assertEqual(
                rejection_reason(self.run, self.pr, self.files, REPOSITORY),
                "trusted workflow has changed and needs review",
            )

    def test_other_repository_is_rejected(self) -> None:
        self.assertIsNotNone(rejection_reason(self.run, self.pr, self.files, "other/repo"))

    def test_handler_only_retries_after_all_checks_pass(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            event = Path(directory) / "event.json"
            event.write_text(json.dumps({"workflow_run": {"id": 123}}), encoding="utf-8")
            environment = {
                "GITHUB_EVENT_PATH": str(event), "GITHUB_REPOSITORY": REPOSITORY,
                "GITHUB_REF": "refs/heads/main", "GITHUB_EVENT_NAME": "workflow_run",
            }
            with patch.dict("os.environ", environment), patch(
                "tools.retry_trusted_checks.api",
                side_effect=[self.run, [{"number": 7}], self.pr, [self.files], None],
            ) as api:
                self.assertEqual(main(), 0)
                self.assertEqual(
                    api.call_args.args,
                    ("--method", "POST", f"repos/{REPOSITORY}/actions/runs/123/rerun"),
                )
            with patch.dict("os.environ", environment), patch(
                "tools.retry_trusted_checks.api",
                side_effect=[self.run, [{"number": 7}], self.pr, [[{"filename": ".github/workflows/codeql.yml"}]]],
            ) as api:
                self.assertEqual(main(), 0)
                self.assertEqual(api.call_count, 4)

    def test_scheduled_scan_checks_discovered_runs(self) -> None:
        environment = {
            "GITHUB_REPOSITORY": REPOSITORY, "GITHUB_REF": "refs/heads/main",
            "GITHUB_EVENT_NAME": "schedule",
        }
        with patch.dict("os.environ", environment), patch(
            "tools.retry_trusted_checks.api",
            return_value=[{"workflow_runs": [{"id": 123}]}],
        ), patch("tools.retry_trusted_checks.retry_run") as retry:
            self.assertEqual(main(), 0)
            retry.assert_called_once_with(123, REPOSITORY)


if __name__ == "__main__":
    unittest.main()
