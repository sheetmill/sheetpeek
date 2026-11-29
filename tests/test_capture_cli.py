"""The capture scripts' command lines: nothing runs without an explicit action.

A script that can drive Excel parses its arguments with ``argparse`` (``capture/cli.py``):
``--help`` prints its usage and exits 0, and a missing action or an unknown argument exits 2,
in both cases before anything reaches Excel. The scripts' actions are replaced here by
recorders, so no test drives Excel, builds a workbook or writes a capture.
"""

import importlib
import inspect
import re
from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
# job.py writes and reads job files for the Windows machine and never drives Excel.
SCRIPTS = sorted(
    "capture." + ".".join(p.relative_to(ROOT / "capture").with_suffix("").parts)
    for p in (ROOT / "capture").rglob("*.py")
    if re.search(r"^def main\(", p.read_text(encoding="utf-8"), re.M) and p.name != "job.py"
)
ACTIONS = ("build", "run", "read", "write", "export")


def _script(name):
    try:
        return importlib.import_module(name)
    except ModuleNotFoundError as e:  # a capture-group package such as pdfminer.six
        pytest.skip(f"{name} needs {e.name}")


@pytest.fixture
def calls(monkeypatch, request):
    """The script, with each action replaced by a recorder of its arguments."""
    module = _script(request.param)
    made = []
    defaults = {}
    for action in ACTIONS:
        if hasattr(module, action):
            signature = inspect.signature(getattr(module, action))
            defaults[action] = {
                n: p.default for n, p in signature.parameters.items() if p.default is not p.empty
            }

            def record(*a, _name=action, _signature=signature, **k):
                bound = _signature.bind(*a, **k)
                bound.apply_defaults()
                made.append((_name, bound.arguments))
                return []

            monkeypatch.setattr(module, action, record)
    return module, made, defaults


def test_every_script_with_a_main_is_checked():
    assert len(SCRIPTS) >= 50
    assert "capture.screen.__main__" in SCRIPTS
    assert "capture.cf_rules" in SCRIPTS


@pytest.mark.parametrize("calls", SCRIPTS, indirect=True)
def test_help_prints_the_usage_and_runs_nothing(calls, capsys):
    module, made, _ = calls
    with pytest.raises(SystemExit) as raised:
        module.main(["--help"])
    assert raised.value.code == 0
    assert "usage:" in capsys.readouterr().out
    assert made == []


@pytest.mark.parametrize("calls", SCRIPTS, indirect=True)
@pytest.mark.parametrize(
    "argv", [[], ["--bogus"], ["bogus"], ["run", "bogus"], ["read", "x", "y", "z"]]
)
def test_no_action_or_an_unknown_argument_is_an_error(calls, argv, capsys):
    module, made, _ = calls
    with pytest.raises(SystemExit) as raised:
        module.main(argv)
    assert raised.value.code == 2
    assert "error:" in capsys.readouterr().err
    assert made == []


@pytest.mark.parametrize("calls", SCRIPTS, indirect=True)
def test_run_and_read_reach_the_script_s_own_functions(calls):
    module, made, defaults = calls
    for argv in (["run"], ["read"]):
        made.clear()
        refused = None
        try:
            module.main(argv)
        except SystemExit as raised:  # an action the script does not have, or groups required
            refused = raised.code
        if refused is not None:
            assert refused == 2
            assert made == []
            continue
        assert made, argv
        if module.__name__ == "capture.layout" and argv == ["run"]:
            assert [n for n, _ in made] == ["build", "export", "write"]
        elif module.__name__ == "capture.pdf_probe":
            want = ["build", "export", "read"] if argv == ["run"] else ["read"]
            assert [n for n, _ in made] == want
        elif module.__name__ == "capture.layout":
            assert made == [("write", {"version": "unknown", "captured": None})]
        else:  # the action called with its defaults, as a bare action always did
            name = "run" if argv == ["run"] else "write"
            assert made == [(name, defaults[name])], argv


@pytest.mark.parametrize(
    ("argv", "groups"),
    [(["run"], []), (["run", "a", "b"], ["a", "b"]), (["run", "light"], ["light"])],
)
def test_groups_are_checked_by_name(argv, groups):
    actions = {"run": cli.groups(("a", "b"), alone=("light",))}
    assert cli.parse(argv, None, actions).groups == groups


@pytest.mark.parametrize(
    "argv", [["run", "c"], ["run", "light", "a"], ["run", "a", "light"], ["build"]]
)
def test_an_unknown_group_or_a_variant_with_groups_is_an_error(argv):
    actions = {"run": cli.groups(("a", "b"), alone=("light",))}
    with pytest.raises(SystemExit) as raised:
        cli.parse(argv, None, actions)
    assert raised.value.code == 2


def test_required_groups_refuse_none():
    with pytest.raises(SystemExit):
        cli.parse(["run"], None, {"run": cli.groups(("a",), required=True)})


def test_a_group_run_passes_its_groups():
    module = _script("capture.diagonals")
    made = []
    original = module.run
    try:
        module.run = lambda *a, **k: made.append(a)
        module.main(["run", "large"])
    finally:
        module.run = original
    assert made == [(("large",),)]
