import json
from pathlib import Path
from zipfile import ZipFile

from helpers import add_slide, new_prs, run_cli, save
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI

from archforge.sharing import inspect_sharing


def test_share_check_private_text_and_external_targets_stay_out_of_output(tmp_path):
    p = new_prs()
    first, second = add_slide(p), add_slide(p)
    first.notes_slide.notes_text_frame.text = "private-note"
    second._element.set("show", "0")
    comment = Part(PackURI("/ppt/comments/comment1.xml"),
                   "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
                   second.part.package, b"<comments>private-review</comments>")
    second.part.relate_to(comment, RT.COMMENTS)
    attachment = Part(PackURI("/ppt/embeddings/private-file.bin"),
                      "application/octet-stream", second.part.package, b"private-payload")
    second.part.relate_to(attachment, RT.OLE_OBJECT)
    second.part.relate_to("https://private-host.invalid/image", RT.IMAGE, is_external=True)
    deck = save(p, tmp_path, "private-example.pptx")
    before = Path(deck).read_bytes()
    result = run_cli(["share-check", deck, "--json"])
    assert result.returncode == 1, result.stderr
    assert "private-" not in result.stdout + result.stderr
    doc = json.loads(result.stdout)
    assert doc["summary"] == {"pass": False, "review_pages": [1, 2]}
    assert doc["pages"] == {"speaker_notes": [1], "hidden_slides": [2], "comments": [2],
                            "embedded_objects": [2], "linked_resources": [2]}
    assert not doc["unassigned_parts"]
    report = run_cli(["share-check", deck], lang="ko")
    assert "발표자 노트: 1" in report.stdout and "private-" not in report.stdout + report.stderr
    assert Path(deck).read_bytes() == before


def test_empty_notes_and_ordinary_links_are_allowed(tmp_path):
    p = new_prs()
    slide = add_slide(p)
    slide.notes_slide.notes_text_frame.text = "  "
    slide.part.relate_to("https://example.org", RT.HYPERLINK, is_external=True)
    deck = save(p, tmp_path, "plain.pptx")
    result = run_cli(["share-check", deck, "--json"])
    assert result.returncode == 0 and json.loads(result.stdout)["summary"]["pass"]
    with ZipFile(deck, "a") as archive:
        archive.writestr("ppt/embeddings/private-orphan.bin", b"unattached")
    report = inspect_sharing(deck)
    assert not report["summary"]["pass"] and report["summary"]["review_pages"] == []
    assert report["unassigned_parts"] == {"embedded_objects": 1}


def test_unreadable_deck_fails_without_content(tmp_path):
    bad = tmp_path / "private-file.pptx"
    bad.write_bytes(b"private-bad")
    result = run_cli(["share-check", str(bad), "--json"])
    assert result.returncode == 2 and result.stderr
    assert "private-" not in result.stdout + result.stderr
