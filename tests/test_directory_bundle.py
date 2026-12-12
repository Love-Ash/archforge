"""Check both the source policy and the generated skills-only directory."""
import importlib.util
import json
import os
from pathlib import Path
import sys

import pytest


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "make_directory_plugin.py"


@pytest.fixture
def bundle(tmp_path, monkeypatch):
    if not SCRIPT.is_file():
        pytest.skip("directory build script missing in this distribution")
    spec = importlib.util.spec_from_file_location("make_directory_plugin", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    module.PLUGIN = tmp_path / "plugins" / "archforge"
    monkeypatch.setattr(sys, "argv", [str(SCRIPT)])
    return module


def test_reject_extra_presentation_and_stale_skill(bundle):
    bundle.main()
    expected = bundle.files(bundle.ROOT)
    assert bundle.check(bundle.PLUGIN, expected) == []
    (bundle.PLUGIN / bundle.SKILL).write_text("changed", encoding="utf8")
    assert "stale file: " + bundle.SKILL in bundle.check(bundle.PLUGIN, expected)
    (bundle.PLUGIN / "sample.pptx").write_bytes(b"example")
    assert any("sample.pptx" in err for err in bundle.check(bundle.PLUGIN, expected))


@pytest.mark.parametrize("key", ["hooks", "mcpServers", "commands", "agents", "skills"])
def test_matching_manifest_still_rejects_new_fields(bundle, key):
    bundle.main()
    expected = bundle.files(bundle.ROOT)
    manifest = json.loads(expected[bundle.MANIFEST])
    manifest[key] = {}
    expected[bundle.MANIFEST] = json.dumps(manifest)
    (bundle.PLUGIN / bundle.MANIFEST).write_text(expected[bundle.MANIFEST], encoding="utf8")
    assert any(key in issue for issue in bundle.check(bundle.PLUGIN, expected))


@pytest.mark.parametrize("instruction", [
    "Run " + " ".join(("pip", "install", "archforge")),
    "Fetch the package before linting.",
    "Use curl to get the executable.",
    "Read docs/rules/W15.md before continuing.",
    "Open examples/broken.pptx.",
    "See [diagram](assets/chart.png).",
])
def test_matching_skill_cannot_restore_external_dependencies(bundle, instruction):
    bundle.main()
    expected = bundle.files(bundle.ROOT)
    expected[bundle.SKILL] += "\n" + instruction
    (bundle.PLUGIN / bundle.SKILL).write_text(expected[bundle.SKILL], encoding="utf8")
    assert any("skill" in issue for issue in bundle.check(bundle.PLUGIN, expected))


@pytest.mark.parametrize("kind", ["symlink", "directory", "hardlink"])
def test_build_refuses_link_before_writing(bundle, tmp_path, kind):
    target = tmp_path / "outside"
    path = bundle.PLUGIN / bundle.SKILL
    if kind == "directory":
        target.mkdir()
        path = path.parent
    else:
        target.write_bytes(b"unchanged")
    path.parent.mkdir(parents=True)
    try:
        if kind == "hardlink":
            os.link(target, path)
        else:
            path.symlink_to(target, target_is_directory=kind == "directory")
    except OSError as exc:
        pytest.skip(f"{kind} unavailable on this filesystem: {exc}")
    with pytest.raises(SystemExit, match="linked"):
        bundle.main()
    assert not (bundle.PLUGIN / bundle.MANIFEST).exists()
    if kind == "directory":
        assert not list(target.iterdir())
    else:
        assert target.read_bytes() == b"unchanged"
