"""Stop hook: lint and unit tests before Claude finishes, when code changed.

Exit 0 lets Claude stop, exit 2 sends it back with what failed (stderr).
Nothing runs when the code is the same as at the last pass, so a turn that
only answers a question costs nothing. Unit tests that already passed on this
code in a run of the suite are not repeated: `tests/suite_record.py` notes such
a run. The full suite and the live Office
tests are not run here: see CLAUDE.md, GitHub's Tests workflow and the
verify skill.
"""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2])
MAX_BLOCKS = 3
LIMIT = 150  # seconds for one check; the hook's own timeout is longer
CHECKS = (
    ("lint", ["ruff", "check", "."]),
    ("unit tests", ["pytest", "tests/unit", "-n", "auto", "-m", "not live", "--timeout=90"]),
)


def code_digest() -> str:
    files = [ROOT / "pyproject.toml"]
    for folder in ("src", "tests", "scripts"):
        files += sorted((ROOT / folder).rglob("*.py"))
    digest = hashlib.sha256()
    for path in files:
        digest.update(path.relative_to(ROOT).as_posix().encode())
        digest.update(hashlib.sha256(path.read_bytes()).digest())
    return digest.hexdigest()


def state_path() -> Path:
    """Inside the git folder, so it is never committed and each worktree has its own."""
    out = subprocess.run(
        ["git", "rev-parse", "--git-path", "claude-stop-check.json"],
        cwd=ROOT, capture_output=True, text=True, check=True,
    ).stdout.strip()
    return ROOT / out


def first_failure(tests_passed: bool) -> str:
    env = {k: v for k, v in os.environ.items() if k != "VBAAE_LIVE_OFFICE"}
    env["PYTHONPATH"] = str(ROOT / "src")
    env["PYTHONIOENCODING"] = "utf-8"
    for name, args in CHECKS[:1] if tests_passed else CHECKS:
        try:
            done = subprocess.run(
                [sys.executable, "-m", *args], cwd=ROOT, env=env, timeout=LIMIT,
                stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                encoding="utf-8", errors="replace", check=False,
            )
        except subprocess.TimeoutExpired:
            return f"{name}: no result after {LIMIT} s"
        if done.returncode:
            return f"{name} failed:\n" + "\n".join(done.stdout.splitlines()[-60:])
    return ""


def main() -> int:
    if sys.platform != "win32":  # the program and its tests are Windows-only
        return 0
    try:
        session = json.load(sys.stdin).get("session_id", "")
    except ValueError:
        session = ""
    path = state_path()
    try:
        state = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        state = {}
    digest = code_digest()
    if state.get("passed") == digest:
        return 0

    blocks = state.get("blocks", 0) if state.get("session") == session else 0
    known = bool(blocks) and state.get("failed") == digest
    failure = "" if known else first_failure(state.get("tests_passed") == digest)
    if not known and not failure:
        path.write_text(json.dumps({"passed": digest}), encoding="utf-8")
        return 0
    if known or blocks >= MAX_BLOCKS:
        # Sent back already and nothing changed since, or often enough: let the
        # user see it. The next change to the code starts a new round.
        state["blocks"] = 0
        path.write_text(json.dumps(state), encoding="utf-8")
        print(json.dumps({"systemMessage": "Stop check: lint or unit tests still fail."}))
        return 0
    state.update(session=session, blocks=blocks + 1, failed=digest)
    path.write_text(json.dumps(state), encoding="utf-8")
    print(failure, file=sys.stderr)
    print(
        "Fix the cause, not the test. If the failure is not yours to fix or needs the "
        "user's decision, say so plainly and stop again.",
        file=sys.stderr,
    )
    return 2


if __name__ == "__main__":
    sys.exit(main())
