"""Delivery is a CLI policy. The same deck stays advisory with ordinary full lint."""
import json
import xml.etree.ElementTree as ET

import pytest
from helpers import add_slide, new_prs, png, rect, run_cli, save, tb
from pptx.dml.color import RGBColor
from pptx.util import Inches

from archforge.cli import _delivery_blocker
from archforge.findings import Finding


def _overlap(p, layer=None):
    s = add_slide(p)
    tb(s, 2, 2, 7, 1, "Operating margin", size=32)
    other = tb(s, 2, 2, 7, 1, "Quarterly growth", size=32)
    if layer:
        other.name = layer


def _delivery_deck(tmp_path):
    p = new_prs()
    _overlap(p)
    _overlap(p, "!!echo-title")

    s = add_slide(p)
    tb(s, 12.8, 3, 3, 0.5, "off canvas text", size=18)
    s.shapes.add_picture(png(tmp_path, "clipped.png"), Inches(12), Inches(1),
                         Inches(2), Inches(1))

    s = add_slide(p)
    light = tb(s, 1, 2, 5, 1, "Pale on white", size=20, color="F2F2F2")
    light.fill.solid()
    light.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")

    s = add_slide(p)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string("111318")
    tb(s, 1, 2, 5, 1, "Dark on dark", size=20, color="262930").name = "!!layer-mark"
    return save(p, tmp_path, "blocked.pptx")


def test_capped_layer_pairs_cannot_hide_body_overlap(tmp_path):
    p = new_prs()
    slide = add_slide(p)
    for y in (1, 3, 5):
        tb(slide, 1, y, 7, 1, "Operating margin", size=32)
        other = tb(slide, 1 if y < 5 else 1.3, y, 7, 1, "Quarterly growth", size=32)
        if y < 5:
            other.name = f"!!layer-{y}"
    deck = save(p, tmp_path, "layered.pptx")
    result = run_cli(["lint", deck, "--delivery", "--json"])
    assert result.returncode == 1, result.stderr
    doc = json.loads(result.stdout)
    assert [f["code"] for f in doc["errors"]] == ["W15"]
    assert len([f for f in doc["warnings"] if f["code"] == "W15"]) == 1


def test_delivery_thresholds():
    assert not _delivery_blocker(Finding(1, "W15", "w15", (59.99,)))
    assert _delivery_blocker(Finding(1, "W15", "w15", (60.0,)))
    for code in ("W19", "W20"):
        for ratio, blocked in [(2.99, True), (3.0, False)]:
            f = Finding(1, code, code.lower(), data={"contrast_ratio": ratio})
            assert _delivery_blocker(f) is blocked
    assert not _delivery_blocker(Finding(1, "W17", "w17", (50.0,)))
    assert not _delivery_blocker(Finding(1, "W6", "w6", (4,)))


@pytest.mark.parametrize("prefix", ["!!layer", "!!echo", "!!ghost", "!!watermark"])
def test_layer_names_exempt_either_side_of_w15_only(prefix):
    shape = {"shape_name": prefix + "-title"}
    for loc in (shape, {"related": shape}):
        assert not _delivery_blocker(Finding(1, "W15", "w15", (100,), loc=loc))
        assert _delivery_blocker(Finding(1, "W16", "w16", (1.3,), loc=loc))
        assert _delivery_blocker(Finding(1, "W20", "w20_bg", loc=loc, data={"contrast_ratio": 1.1}))


def test_delivery_severity_and_reports(tmp_path):
    deck = _delivery_deck(tmp_path)
    ordinary = run_cli(["lint", deck, "--profile", "full", "--json"])
    assert ordinary.returncode == 0, ordinary.stderr
    base = json.loads(ordinary.stdout)
    assert "delivery" not in base["summary"]["policy"]
    assert "delivery_blockers" not in base["summary"]
    assert {"W15", "W16", "W19", "W20"} <= {f["code"] for f in base["warnings"]}

    sarif, junit = tmp_path / "out.sarif", tmp_path / "out.xml"
    run = run_cli(["lint", deck, "--delivery", "--json", "--schema", "2",
                   "--sarif", str(sarif), "--junit", str(junit)], lang="en")
    assert run.returncode == 1, run.stderr
    doc = json.loads(run.stdout)
    summary = doc["summary"]
    assert summary["profile"] == "full" and not summary["pass"]
    assert summary["delivery_blockers"] == summary["error_count"] == 5
    assert summary["policy"] == doc["invocation"]["policy"]
    assert summary["policy"]["delivery"]
    assert [(f["page"], f["code"]) for f in doc["findings"] if f["severity"] == "error"] == [
        (1, "W15"), (3, "W16"), (3, "W16"), (4, "W19"), (5, "W20")]
    assert any(f["code"] == "W15" and f["page"] == 2 and f["severity"] == "warning"
               for f in doc["findings"])
    results = json.loads(sarif.read_text(encoding="utf-8"))["runs"][0]["results"]
    assert [(r["ruleId"], r["level"]) for r in results] == [
        (f["code"], f["severity"]) for f in doc["findings"]]
    failed = {tc.get("name").split()[0]: tc for tc in ET.parse(junit).iter("testcase")
              if tc.find("failure") is not None}
    assert set(failed) == {"W15", "W16", "W19", "W20"}
    assert "p01" in failed["W15"].findtext("failure")
    assert "p02" not in failed["W15"].findtext("failure")
    assert "p02" in failed["W15"].findtext("system-out")


def test_delivery_scan_respects_intentional_bleed(tmp_path):
    p = new_prs()
    _overlap(p, "!!watermark-number")
    s = add_slide(p)
    rect(s, 12.5, 1, 3, 2, "223344")
    s.shapes.add_picture(png(tmp_path, "bleed.png"), 0, 0, Inches(14), Inches(8))
    s.shapes.add_picture(png(tmp_path, "chart.png", opaque_box=(0.1, 0.1, 0.5, 0.5)),
                         Inches(9), Inches(4), Inches(5), Inches(3.6))
    allowed = save(p, tmp_path, "allowed.pptx")
    ok = run_cli([allowed, "--delivery", "--json"])
    assert ok.returncode == 0, ok.stderr
    report = json.loads(ok.stdout)
    assert report["summary"]["pass"] and report["summary"]["delivery_blockers"] == 0
    assert any(f["code"] == "W15" for f in report["warnings"])
    assert not any(f["code"] == "W16" for f in report["warnings"])

    scan = run_cli(["scan", allowed, _delivery_deck(tmp_path), "--delivery", "--json"])
    assert scan.returncode == 1, scan.stderr
    batch = json.loads(scan.stdout)
    assert [d["status"] for d in batch["files"]] == ["pass", "fail"]
    assert not batch["summary"]["pass"] and batch["summary"]["failed_files"] == 1
    assert batch["summary"]["delivery_blockers"] == 5
    assert all(d["summary"]["policy"]["delivery"] for d in batch["files"])
    assert len(batch["files"][1]["errors"]) == 5


@pytest.mark.parametrize("args", [
    ["--profile", "core"], ["--profile", "editorial"], ["--skip", "W6,w19"],
    ["--baseline", "prior.json"], ["--write-baseline", "baseline.json"],
])
def test_delivery_rejects_conflicting_flags(tmp_path, args):
    p = new_prs()
    add_slide(p)
    deck = save(p, tmp_path, "sample.pptx")
    result = run_cli([deck, "--delivery"] + args)
    assert result.returncode == 2 and "--delivery" in result.stderr


def test_delivery_config_conflicts_stay_per_file(tmp_path):
    decks = []
    for i, cfg in enumerate([{"profile": "core"}, {"skip": ["W16"]},
                             {"severity": {"W20": "off"}}, {"baseline": "prior.json"},
                             {"profile": "full", "skip": ["W6"]}]):
        folder = tmp_path / str(i)
        folder.mkdir()
        (folder / ".archforge.json").write_text(json.dumps(cfg), encoding="utf-8")
        p = new_prs()
        add_slide(p)
        decks.append(save(p, folder, "sample.pptx"))
    scan = run_cli(["scan", *decks, "--delivery", "--json", "--schema", "2"])
    assert scan.returncode == 1, scan.stderr
    doc = json.loads(scan.stdout)
    assert [d["status"] for d in doc["files"]] == ["error"] * 4 + ["pass"]
    assert all("--delivery" in d["error"] for d in doc["files"][:4])
    assert doc["summary"]["error_files"] == 4
