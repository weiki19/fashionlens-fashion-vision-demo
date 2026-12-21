"""Run the fast suite and optionally the real-model smoke test; save evidence."""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def git_state() -> dict[str, object]:
    try:
        commit = subprocess.run(
            ["git", "rev-parse", "HEAD"],
            cwd=ROOT,
            check=True,
            capture_output=True,
            text=True,
        ).stdout.strip()
        dirty = bool(
            subprocess.run(
                ["git", "status", "--porcelain"],
                cwd=ROOT,
                check=True,
                capture_output=True,
                text=True,
            ).stdout.strip()
        )
        return {"commit": commit, "dirty": dirty}
    except (OSError, subprocess.CalledProcessError):
        return {"commit": "unknown", "dirty": None}


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--with-integration", action="store_true")
    args = parser.parse_args()

    work = ROOT / "work"
    work.mkdir(exist_ok=True)
    junit = work / "pytest-results.xml"
    test_run = subprocess.run(
        [sys.executable, "-m", "pytest", f"--junitxml={junit}"],
        cwd=ROOT,
        text=True,
    )
    if not junit.is_file():
        raise RuntimeError("pytest did not produce a JUnit report")
    suite = ET.parse(junit).getroot().find("testsuite")
    if suite is None:
        raise RuntimeError("JUnit report has no testsuite element")

    verification: dict[str, object] = {
        "schema_version": 1,
        "recorded_at_utc": datetime.now(timezone.utc).isoformat(),
        "git": git_state(),
        "unit_tests": {
            "command": "python -m pytest --junitxml=work/pytest-results.xml",
            "tests": int(suite.attrib["tests"]),
            "passed": int(suite.attrib["tests"])
            - int(suite.attrib.get("failures", 0))
            - int(suite.attrib.get("errors", 0))
            - int(suite.attrib.get("skipped", 0)),
            "failures": int(suite.attrib.get("failures", 0)),
            "errors": int(suite.attrib.get("errors", 0)),
            "skipped": int(suite.attrib.get("skipped", 0)),
            "time_seconds": float(suite.attrib.get("time", 0.0)),
            "status": "passed" if test_run.returncode == 0 else "failed",
        },
    }

    if args.with_integration:
        integration = subprocess.run(
            [sys.executable, str(ROOT / "scripts" / "verify_inference.py")],
            cwd=ROOT,
            capture_output=True,
            text=True,
        )
        try:
            payload = json.loads(integration.stdout.strip().splitlines()[-1])
        except (json.JSONDecodeError, IndexError):
            payload = {
                "status": "failed",
                "stdout": integration.stdout[-2000:],
                "stderr": integration.stderr[-2000:],
            }
        verification["integration"] = payload
        if integration.returncode != 0 and payload.get("status") == "passed":
            payload["status"] = "failed"

    output = ROOT / "results" / "verification.json"
    output.write_text(
        json.dumps(verification, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    print(f"Wrote {output}")
    unit_ok = verification["unit_tests"]["status"] == "passed"
    integration_ok = (
        not args.with_integration
        or verification.get("integration", {}).get("status") == "passed"
    )
    return 0 if unit_ok and integration_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
