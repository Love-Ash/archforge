"""Read-only inventory of content worth reviewing before external sharing."""
import argparse
import json
import sys
from zipfile import BadZipFile, ZipFile

from lxml.etree import XMLSyntaxError
from pptx import Presentation
from pptx.exc import PackageNotFoundError

if __package__:
    from .lint import _zip_preflight
    from .messages import get_lang
    from .reporters import _tool_version
else:
    from lint import _zip_preflight
    from messages import get_lang
    from reporters import _tool_version

_LABELS = {
    "speaker_notes": "발표자 노트",
    "hidden_slides": "숨긴 슬라이드",
    "comments": "댓글",
    "embedded_objects": "포함된 개체",
    "linked_resources": "외부 자료 연결",
}
_FOLDERS = {"comments": "ppt/comments/", "embedded_objects": "ppt/embeddings/"}


def inspect_sharing(path):
    """Return page numbers and counts only. Never resolve external targets."""
    _zip_preflight(path)
    with ZipFile(path) as archive:
        parts = {key: {name for name in archive.namelist() if name.lower().startswith(prefix)
                       and not name.endswith("/") and "/_rels/" not in name.lower()}
                 for key, prefix in _FOLDERS.items()}

    deck = Presentation(path)
    pages = {key: [] for key in _LABELS}
    for page, slide in enumerate(deck.slides, 1):
        found = set()
        if slide._element.get("show") in {"false", "0", "off"}:
            found.add("hidden_slides")
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        if notes and notes.text.strip():
            found.add("speaker_notes")
        for rel in slide.part.rels.values():
            kind = rel.reltype.rsplit("/", 1)[-1].lower()
            if rel.is_external:
                if kind != "hyperlink":
                    found.add("linked_resources")
                continue
            name = str(rel.target_part.partname).lstrip("/")
            for key, prefix in _FOLDERS.items():
                if name.lower().startswith(prefix):
                    found.add(key)
                    parts[key].discard(name)
            if kind in {"comments", "comment", "threadedcomment", "threadedcomments"}:
                found.add("comments")
            elif kind in {"oleobject", "package"}:
                found.add("embedded_objects")
        for key in found:
            pages[key].append(page)

    unassigned = {key: len(names) for key, names in parts.items() if names}
    affected = sorted({n for group in pages.values() for n in group})
    return {"tool": {"name": "archforge", "version": _tool_version()},
            "pages": pages, "unassigned_parts": unassigned,
            "summary": {"pass": not (affected or unassigned), "review_pages": affected}}


def sharing_main(argv):
    ko = get_lang() == "ko"
    parser = argparse.ArgumentParser(prog="archforge share-check",
                                     description="외부 공유 전 검토할 항목 찾기" if ko else
                                     "Locate content worth reviewing before sharing.")
    parser.add_argument("pptx")
    parser.add_argument("--lang", choices=("en", "ko"))
    parser.add_argument("--json", action="store_true")
    opts = parser.parse_args(argv)
    try:
        report = inspect_sharing(opts.pptx)
    except (OSError, ValueError, KeyError, IndexError, AttributeError, TypeError,
            BadZipFile, PackageNotFoundError, XMLSyntaxError):
        print("프레젠테이션을 읽을 수 없습니다." if ko else "Cannot read presentation.",
              file=sys.stderr)
        return 2
    ok = report["summary"]["pass"]
    if opts.json:
        print(json.dumps(report, indent=2))
    else:
        print("PASS" if ok else ("검토 필요" if ko else "REVIEW"))
        for key, pages in report["pages"].items():
            label = _LABELS[key] if ko else key.replace("_", " ")
            if pages:
                print(f"{label}: {', '.join(map(str, pages))}")
            count = report["unassigned_parts"].get(key)
            if count:
                msg = "위치 미확인" if ko else "unassigned parts"
                print(f"{label} ({msg}): {count}")
    return 0 if ok else 1
