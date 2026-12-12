import json
import subprocess
from pathlib import Path

from helpers import add_slide, new_prs, run_cli, save, tb

import archforge
from archforge import cli, reporters


def test_loaded_version_matches_cli_reports_and_baseline(tmp_path, monkeypatch):
    import importlib.metadata
    monkeypatch.setattr(importlib.metadata, "version", lambda name: "0.0.0")
    assert cli._pkg_version() == reporters._tool_version() == archforge.__version__
    prs = new_prs()
    tb(add_slide(prs), 1, 1, 4, 1, "Title", size=24)
    deck = save(prs, tmp_path, "version.pptx")
    baseline = tmp_path / "version.json"
    result = run_cli(["lint", deck, "--timeout", "60", "--json"])
    assert result.returncode == 0, result.stderr
    assert json.loads(result.stdout)["tool"]["version"] == archforge.__version__
    result = run_cli(["lint", deck, "--write-baseline", str(baseline)])
    assert result.returncode == 0, result.stderr
    assert json.loads(baseline.read_text(encoding="utf8"))["tool_version"] == archforge.__version__


def test_timeout_uses_only_named_settings(monkeypatch):
    parent_only = ("ARCHFORGE_TOKEN", "PYTHON_PRIVATE", "LC_PRIVATE")
    for name in parent_only:
        monkeypatch.setenv(name, "parent-only")
    monkeypatch.setenv("PYTHONPATH", "unrelated-directory")
    monkeypatch.setenv("ARCHFORGE_LANG", "ko")
    monkeypatch.delenv("_ARCHFORGE_TIMEOUT_CHILD", raising=False)

    def check_child(cmd, env, timeout):
        assert not set(parent_only).intersection(env)
        assert env["ARCHFORGE_LANG"] == "ko"
        assert Path(env["PYTHONPATH"]) == Path(archforge.__file__).resolve().parents[1]
        assert timeout == 5 and cmd[-1] == "--version"
        raise subprocess.TimeoutExpired(cmd, timeout)

    monkeypatch.setattr(subprocess, "call", check_child)
    assert cli._timeout_reexec(["--timeout", "5", "--version"]) == 124
