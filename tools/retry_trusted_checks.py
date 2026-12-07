#!/usr/bin/env python3
"""Retry eligible first-attempt checks without executing pull-request code here."""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
from datetime import datetime, timedelta, timezone
from pathlib import Path

REPOSITORY = "smokydastona/temp-contest"
OWNER = "smokydastona"
ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS = {
    ".github/workflows/workbook-consistency.yml": (
        "Workbook source consistency",
        "b424082d256cbdb1750b8ea8162e911b23224623a2fd7dcef9eb4bf54a5bf1f4",
    ),
    ".github/workflows/codeql.yml": (
        "CodeQL",
        "3aeff3eae923bf017ced4f8207af727e092da05d40967acb0272def3cf67758a",
    ),
    ".github/workflows/gitleaks.yml": (
        "Gitleaks",
        "b9ff10a03b069672d74060b26d9d008df5a4d65376f598d15a13a86f1f740609",
    ),
    ".github/workflows/dependency-review.yml": (
        "Dependency Review",
        "cd87ea2e33493a4e77e53c32f90bd6a345159704e2a99e9a027d51197336373c",
    ),
}


def rejection_reason(run: dict, pr: dict, files: list[dict], repository: str) -> str | None:
    if repository != REPOSITORY:
        return "unexpected repository"
    workflow = WORKFLOWS.get(run.get("path"))
    if not workflow or run.get("name") != workflow[0]:
        return "workflow is not allowlisted"
    if (
        run.get("event") not in {"pull_request", "push"}
        or (run.get("event") == "push" and run.get("path") != ".github/workflows/workbook-consistency.yml")
        or run.get("status") != "completed"
        or run.get("conclusion") != "action_required"
        or run.get("run_attempt") != 1
        or (run.get("actor") or {}).get("login") != OWNER
        or (run.get("head_repository") or {}).get("full_name") != REPOSITORY
    ):
        return "run is not an eligible first-attempt owner PR check"
    if (
        pr.get("state") != "open"
        or (pr.get("user") or {}).get("login") != OWNER
        or pr.get("author_association") != "OWNER"
        or (pr.get("base") or {}).get("ref") != "main"
        or ((pr.get("base") or {}).get("repo") or {}).get("full_name") != REPOSITORY
        or ((pr.get("head") or {}).get("repo") or {}).get("full_name") != REPOSITORY
        or (pr.get("head") or {}).get("ref") != run.get("head_branch")
        or (pr.get("head") or {}).get("sha") != run.get("head_sha")
    ):
        return "PR is not the current owner-authored same-repository head"
    count = pr.get("changed_files")
    if not isinstance(count, int) or count > 3000 or count != len(files):
        return "PR file list is incomplete"
    for file in files:
        for path in (file.get("filename"), file.get("previous_filename")):
            if path and (path.startswith(".github/workflows/") or path.startswith(".github/actions/")):
                return "PR changes workflow or local action files"
        if not isinstance(file.get("filename"), str):
            return "PR file list contains an invalid path"
    if hashlib.sha256((ROOT / run["path"]).read_bytes()).hexdigest() != workflow[1]:
        return "trusted workflow has changed and needs review"
    return None


def api(*args: str) -> object:
    result = subprocess.run(
        ["gh", "api", *args], check=True, capture_output=True, text=True,
    )
    return json.loads(result.stdout) if result.stdout else None


def retry_run(run_id: int, repository: str) -> None:
    if not isinstance(run_id, int) or isinstance(run_id, bool) or run_id < 1:
        raise ValueError("Invalid workflow run ID.")
    run = api(f"repos/{repository}/actions/runs/{run_id}")
    if not isinstance(run, dict):
        raise ValueError("Unexpected workflow run response.")
    if (
        run.get("path") not in WORKFLOWS
        or run.get("status") != "completed"
        or run.get("conclusion") != "action_required"
        or run.get("run_attempt") != 1
        or run.get("event") not in {"pull_request", "push"}
        or (run.get("actor") or {}).get("login") != OWNER
        or (run.get("head_repository") or {}).get("full_name") != REPOSITORY
    ):
        print(f"Skipped run {run_id}: not an eligible held check.")
        return
    branch = run.get("head_branch")
    if not isinstance(branch, str) or not branch:
        print("Skipped: missing head branch.")
        return
    prs = api(
        "--method", "GET", f"repos/{repository}/pulls",
        "-f", "state=open", "-f", f"head={OWNER}:{branch}", "-f", "base=main",
    )
    if not isinstance(prs, list) or len(prs) != 1:
        print("Skipped: expected one open PR for the head branch.")
        return
    number = prs[0].get("number")
    if not isinstance(number, int) or isinstance(number, bool) or number < 1:
        raise ValueError("Invalid pull request number.")
    pr = api(f"repos/{repository}/pulls/{number}")
    pages = api("--paginate", "--slurp", f"repos/{repository}/pulls/{number}/files?per_page=100")
    if not isinstance(pr, dict) or not isinstance(pages, list) or not all(isinstance(p, list) for p in pages):
        raise ValueError("Unexpected pull request response.")
    files = [file for page in pages for file in page]
    reason = rejection_reason(run, pr, files, repository)
    if reason:
        print(f"Skipped: {reason}.")
        return
    api("--method", "POST", f"repos/{repository}/actions/runs/{run_id}/rerun")
    print(f"Requested one retry of workflow run {run_id}.")


def main() -> int:
    repository = os.environ["GITHUB_REPOSITORY"]
    if repository != REPOSITORY or os.environ["GITHUB_REF"] != "refs/heads/main":
        print("Skipped: unexpected repository or ref.")
        return 0
    event_name = os.environ["GITHUB_EVENT_NAME"]
    if event_name == "workflow_run":
        event = json.loads(Path(os.environ["GITHUB_EVENT_PATH"]).read_text(encoding="utf-8"))
        retry_run(event["workflow_run"]["id"], repository)
    elif event_name in {"schedule", "workflow_dispatch"}:
        since = (datetime.now(timezone.utc) - timedelta(days=1)).date().isoformat()
        pages = api(
            "--method", "GET", "--paginate", "--slurp",
            f"repos/{repository}/actions/runs", "-f", "status=action_required",
            "-f", "per_page=100", "-f", f"created=>={since}",
        )
        if not isinstance(pages, list) or not all(
            isinstance(page, dict) and isinstance(page.get("workflow_runs"), list) for page in pages
        ):
            raise ValueError("Unexpected workflow run list response.")
        if pages and pages[0].get("total_count", 0) > 1000:
            raise ValueError("Too many held runs for a complete bounded scan.")
        for page in pages:
            for run in page["workflow_runs"]:
                retry_run(run["id"], repository)
    else:
        raise ValueError(f"Unsupported trigger: {event_name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
