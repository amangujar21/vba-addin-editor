"""The Stop hook may skip unit tests only after a run that left none out."""

from types import SimpleNamespace

import pytest
import suite_record


def _config(*args, **options):
    return SimpleNamespace(
        args=list(args), option=SimpleNamespace(**options),
        invocation_params=SimpleNamespace(dir=suite_record.ROOT),
    )


@pytest.mark.parametrize("args, options, whole", [
    (("tests",), {"markexpr": "not live"}, True),
    (("tests/unit",), {}, True),
    (("tests/integration",), {}, False),
    (("tests/unit/test_domain.py",), {}, False),
    (("tests",), {"keyword": "ribbon"}, False),
    (("tests",), {"markexpr": "live"}, False),
    (("tests",), {"deselect": ["tests/unit/test_domain.py"]}, False),
    (("tests",), {"collectonly": True}, False),
])
def test_only_a_whole_run_counts(args, options, whole):
    assert suite_record.runs_all_unit_tests(_config(*args, **options)) is whole


@pytest.mark.parametrize("exitstatus, edited, noted", [
    (0, False, True), (1, False, False), (0, True, False),
])
def test_only_a_pass_on_unchanged_code_is_noted(tmp_path, exitstatus, edited, noted):
    digests = iter(["one", "two" if edited else "one"])
    path = tmp_path / "state.json"
    hook = SimpleNamespace(code_digest=lambda: next(digests), state_path=lambda: path)
    suite_record.SuiteRecord(hook).pytest_sessionfinish(exitstatus)
    assert path.exists() is noted
