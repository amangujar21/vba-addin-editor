"""Note when all unit tests pass, so the Stop hook need not run them again.

The hook (`.claude/hooks/stop_check.py`) compares a digest of the code. It is
taken when the run starts: code edited during a run was not what was tested.
"""

from __future__ import annotations

import importlib.util
import json
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
HOOK = ROOT / ".claude" / "hooks" / "stop_check.py"


def load_hook():
    spec = importlib.util.spec_from_file_location("stop_check", HOOK)
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def runs_all_unit_tests(config) -> bool:
    """Whether this run leaves out no unit test. False when unsure."""
    option = config.option
    narrowed = ("keyword", "deselect", "ignore", "ignore_glob", "lf", "collectonly", "stepwise")
    if any(getattr(option, name, None) for name in narrowed):
        return False
    if getattr(option, "markexpr", "") not in ("", "not live"):
        return False
    whole = {ROOT, ROOT / "tests", ROOT / "tests" / "unit"}
    return any((config.invocation_params.dir / arg).resolve() in whole for arg in config.args)


class SuiteRecord:
    def __init__(self, hook):
        self.hook = hook
        self.digest = hook.code_digest()

    def pytest_sessionfinish(self, exitstatus):
        if exitstatus != 0 or self.hook.code_digest() != self.digest:
            return
        try:
            path = self.hook.state_path()
            state = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
            state["tests_passed"] = self.digest
            path.write_text(json.dumps(state), encoding="utf-8")
        except (OSError, ValueError, subprocess.SubprocessError):
            pass  # not a git checkout, or no git: the hook just runs the tests


def register(config) -> None:
    if hasattr(config, "workerinput") or not HOOK.exists() or not runs_all_unit_tests(config):
        return
    config.pluginmanager.register(SuiteRecord(load_hook()), "suite-record")
