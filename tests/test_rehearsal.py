import json

from helpers import add_slide, new_prs, run_cli, save, tb
from lxml import etree

from archforge.rehearsal import inspect_deck


def test_rehearsal_is_read_only_and_keeps_slide_numbers(tmp_path):
    prs = new_prs()
    add_slide(prs)._element.set("show", "false")
    cover = add_slide(prs)
    tb(cover, 1, 1, 2, 1, "Cover").name = "!!title"
    body = add_slide(prs)
    tb(body, 1, 1, 2, 1, "Body").name = "!!title"
    handled = add_slide(prs)
    handled.notes_slide.notes_text_frame.text = "Not for the audience"
    handled._element.append(etree.fromstring(
        b'<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'))
    path = save(prs, tmp_path, "notes.pptx")
    original = (tmp_path / "notes.pptx").read_bytes()
    assert inspect_deck(path)["summary"]["pass"]
    r = run_cli(["rehearse", path, "--require-notes", "--require-transitions", "--json"])
    assert r.returncode == 1, r.stderr
    doc = json.loads(r.stdout)
    assert doc["hidden_pages"] == [1]
    assert doc["missing_notes"] == doc["missing_transitions"] == [3]
    assert doc["slides"][-1]["transition"] == "none"
    assert "Not for the audience" not in r.stdout
    assert doc["summary"]["failures"] == ["missing_notes", "missing_transitions"]
    assert (tmp_path / "notes.pptx").read_bytes() == original


def test_rehearsal_handles_morph_choice_and_group_names(tmp_path):
    prs = new_prs()
    cover = add_slide(prs)
    group = cover.shapes.add_group_shape()
    for y in (1, 2):
        tb(group, 1, y, 2, 1, "Label").name = "!!label"
    for ms in (800, 1200):
        slide = add_slide(prs)
        slide._element.append(etree.fromstring((
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
            'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">'
            f'<mc:Choice Requires="p159"><p:transition p14:dur="{ms}"><p159:morph/>'
            '</p:transition></mc:Choice><mc:Fallback><p:transition><p:fade/></p:transition>'
            '</mc:Fallback></mc:AlternateContent>').encode()))
    doc = inspect_deck(save(prs, tmp_path, "morph.pptx"), uniform_duration=True)
    assert doc["slides"][1]["transition"] == "morph"
    assert doc["pages_by_duration_ms"] == {"800": [2], "1200": [3]}
    assert doc["duplicate_morph_names"] == [1]
    assert doc["summary"]["failures"] == ["duplicate_morph_names", "mixed_duration"]


def test_rehearsal_rejects_invalid_input(tmp_path):
    path = tmp_path / "invalid.pptx"
    path.write_bytes(b"invalid")
    result = run_cli(["rehearse", str(path)])
    assert result.returncode == 2 and "Traceback" not in result.stderr
