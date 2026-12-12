"""Read presentation cues without rendering the deck or returning speaker text."""
import argparse
import json
import sys
from collections import Counter
from zipfile import BadZipFile

from lxml.etree import QName, XMLSyntaxError
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from pptx.oxml.ns import qn

if __package__:
    from .lint import _zip_preflight
    from .messages import get_lang
    from .reporters import _tool_version
else:
    from lint import _zip_preflight
    from messages import get_lang
    from reporters import _tool_version

_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_DUR = "{http://schemas.microsoft.com/office/powerpoint/2010/main}dur"


def _transition(slide):
    root = slide._element
    tr = root.find(qn("p:transition"))
    if tr is None:
        for alt in root.findall(_MC + "AlternateContent"):
            tr = next((t for branch in alt for t in branch.findall(qn("p:transition"))), None)
            if tr is not None:
                break
    if tr is None:
        return None, None
    mode = next((QName(k).localname for k in tr if isinstance(k.tag, str)
                 and QName(k).localname not in ("sndAc", "extLst")), "none")
    raw = tr.get(_DUR)
    if mode == "none" or raw is None:
        return mode, None
    if not raw.isascii() or not raw.isdecimal():
        raise ValueError("invalid transition duration")
    return mode, int(raw)


def _morph_names(shapes):
    for shape in shapes:
        if (shape.name or "").startswith("!!"):
            yield shape.name
        if hasattr(shape, "shapes"):
            yield from _morph_names(shape.shapes)


def inspect_deck(path, *, require_notes=False, require_transitions=False, uniform_duration=False):
    _zip_preflight(path)
    deck = Presentation(path)
    hidden, visible, duplicates, missing_notes, missing_transitions = [], [], [], [], []
    timings = {}
    for page, slide in enumerate(deck.slides, 1):
        if slide._element.get("show") in {"false", "0", "off"}:
            hidden.append(page)
            continue
        names = Counter(_morph_names(slide.shapes))
        if any(n > 1 for n in names.values()):
            duplicates.append(page)
        mode, ms = _transition(slide)
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        has_notes = bool(notes and notes.text.strip())
        if visible:
            if not has_notes:
                missing_notes.append(page)
            if mode is None:
                missing_transitions.append(page)
            if ms is not None:
                timings.setdefault(str(ms), []).append(page)
        visible.append({"page": page, "has_notes": has_notes, "transition": mode,
                        "duration_ms": ms})

    failures = []
    if not visible:
        failures.append("no_visible_slides")
    if duplicates:
        failures.append("duplicate_morph_names")
    if require_notes and missing_notes:
        failures.append("missing_notes")
    if require_transitions and missing_transitions:
        failures.append("missing_transitions")
    if uniform_duration and len(timings) > 1:
        failures.append("mixed_duration")
    return {"tool": {"name": "archforge", "version": _tool_version()},
            "slides": visible, "hidden_pages": hidden, "duplicate_morph_names": duplicates,
            "missing_notes": missing_notes, "missing_transitions": missing_transitions,
            "pages_by_duration_ms": timings,
            "summary": {"pass": not failures, "failures": failures}}


def rehearse_main(argv):
    ko = get_lang() == "ko"
    parser = argparse.ArgumentParser(prog="archforge rehearse",
                                     description="발표자 노트와 슬라이드 전환 검사" if ko else
                                     "Check speaker notes, transitions and Morph names.")
    parser.add_argument("pptx")
    parser.add_argument("--require-notes", action="store_true",
                        help="본문 노트 누락 시 실패" if ko else "Fail on missing body notes")
    parser.add_argument("--require-transitions", action="store_true",
                        help="본문 전환 누락 시 실패" if ko else "Fail on missing body transitions")
    parser.add_argument("--uniform-duration", action="store_true",
                        help="지정한 전환 시간이 섞이면 실패" if ko else "Fail on mixed explicit durations")
    parser.add_argument("--lang", choices=("en", "ko"))
    parser.add_argument("--json", action="store_true")
    opts = parser.parse_args(argv)
    try:
        doc = inspect_deck(opts.pptx, require_notes=opts.require_notes,
                           require_transitions=opts.require_transitions,
                           uniform_duration=opts.uniform_duration)
    except (OSError, ValueError, KeyError, IndexError, AttributeError, TypeError,
            BadZipFile, PackageNotFoundError, XMLSyntaxError):
        print("프레젠테이션을 읽을 수 없습니다." if ko else "Cannot read presentation.", file=sys.stderr)
        return 2
    ok = doc["summary"]["pass"]
    if opts.json:
        print(json.dumps(doc, ensure_ascii=False, indent=2))
    else:
        print("PASS" if ok else "FAIL")
        for key, label in (("hidden_pages", "숨긴 슬라이드"),
                           ("duplicate_morph_names", "중복 Morph 이름"),
                           ("missing_notes", "본문 노트 누락"),
                           ("missing_transitions", "본문 전환 누락")):
            pages = ", ".join(map(str, doc[key])) or "-"
            print(f"{label if ko else key.replace('_', ' ')}: {pages}")
        for ms, pages in doc["pages_by_duration_ms"].items():
            print(f"{ms} ms: {', '.join(map(str, pages))}")
        if not ok:
            print(", ".join(doc["summary"]["failures"]))
    return 0 if ok else 1
