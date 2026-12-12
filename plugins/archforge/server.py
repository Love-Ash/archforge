"""Local PowerPoint checks and copy-only repair over MCP stdio."""

import asyncio
import hashlib
import hmac
import io
import math
import os
import secrets
import threading
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

# Keep optional telemetry plugins from instrumenting tool arguments.
os.environ["PYDANTIC_DISABLE_PLUGINS"] = "__all__"

from jsonschema import Draft202012Validator
from mcp import types
from mcp.server.lowlevel import Server
from mcp.server.stdio import stdio_server
from pptx import Presentation

import archforge
from archforge.cli import _delivery_blocker
from archforge.fixes import DEFAULT_EA, _fix_e1, _fix_e2_text, _fix_e4
from archforge.geometry import collect_frames
from archforge.inline import iter_inline_items
from archforge.lint import _zip_preflight
from archforge.rehearsal import inspect_deck as rehearsal
from archforge.sharing import inspect_sharing

server = Server("archforge", version="1.1.0")
DECK_LOCK = threading.Lock()
SESSION_KEY = secrets.token_bytes(32)
MAX_BYTES = 128 * 1024**2
PAGE_SIZE = 40
RULES = ("E1", "E2", "E4")
PATH = {
    "type": "string",
    "minLength": 1,
    "maxLength": 4096,
    "description": "Absolute path to the single local .pptx selected by the user.",
}


def tool(name, title, description, fields=None, required=()):
    read_only = name != "repair_deck"
    return types.Tool(
        name=name,
        title=title,
        description=description,
        annotations=types.ToolAnnotations(
            title=title,
            readOnlyHint=read_only,
            destructiveHint=False,
            idempotentHint=read_only,
            openWorldHint=False,
        ),
        inputSchema={
            "type": "object",
            "properties": {"path": PATH, **(fields or {})},
            "required": ["path", *required],
            "additionalProperties": False,
        },
    )


TOOLS = [
    tool(
        "inspect_deck",
        "Inspect a presentation",
        "Check layout, contrast and typography. Returns slide numbers, metrics and a repair ID. "
        "Use delivery for stricter severity and offset for the next findings.",
        {
            "delivery": {"type": "boolean", "default": False},
            "offset": {"type": "integer", "minimum": 0, "default": 0},
        },
    ),
    tool(
        "check_sharing",
        "Review a deck before sharing",
        "Locate speaker notes, hidden slides, comments, embedded objects and linked resources. "
        "Returns page numbers and counts. Does not follow links.",
    ),
    tool(
        "check_rehearsal",
        "Check presentation cues",
        "Find missing presenter notes, transitions, mixed durations and duplicate Morph names. "
        "Excludes hidden slides and exempts the cover from notes and transitions.",
    ),
    tool(
        "repair_deck",
        "Save a repaired PowerPoint copy",
        "Only on explicit request, apply selected rules to the inspected deck and check the result. "
        "E1 sets the East Asian font, E4 removes excess tracking, E2 edits punctuation. "
        "Creates a sibling .fixed.pptx and never replaces a file.",
        {
            "repair_id": {"type": "string", "pattern": "^[01][0-9a-f]{64}$"},
            "rules": {
                "type": "array",
                "minItems": 1,
                "maxItems": 3,
                "uniqueItems": True,
                "items": {"type": "string", "enum": list(RULES)},
            },
        },
        ("repair_id", "rules"),
    ),
]
SCHEMAS = {t.name: Draft202012Validator(t.inputSchema) for t in TOOLS}


class DeckError(Exception):
    """A message safe to show to the caller."""


def read_deck(raw):
    path = Path(raw)
    if (
        not path.is_absolute()
        or path.suffix.lower() != ".pptx"
        or ".." in path.parts
        or raw.replace("\\", "/").startswith("//")
        or ":" in raw[len(path.drive) :]
        or any(ord(char) < 32 for char in raw)
    ):
        raise DeckError(
            "Choose one local .pptx using its full path. URLs and UNC paths are unsupported."
        )
    if path.is_symlink():
        raise DeckError("Select the presentation itself instead of a symbolic link.")
    path = path.resolve(strict=True)
    if (
        str(path).replace("\\", "/").startswith("//")
        or not path.is_file()
        or path.suffix.lower() != ".pptx"
    ):
        raise DeckError("Select a regular local PowerPoint file.")
    with path.open("rb") as source:
        data = source.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise DeckError("Choose a smaller presentation. The file limit is 128 MiB.")
    stream = io.BytesIO(data)
    _zip_preflight(stream)
    with ZipFile(stream) as archive:
        if sum(item.file_size for item in archive.infolist()) > 512 * 1024**2:
            raise DeckError("This deck exceeds the 512 MiB unpacked limit.")
        if any(
            n.lower().endswith("vbaproject.bin") or n.lower().startswith("_xmlsignatures/")
            for n in archive.namelist()
        ):
            raise DeckError("Choose an unsigned .pptx with no macros.")
    stream.seek(0)
    return path, stream


def inspection_id(path, stream, delivery):
    # Bind repair to this process, the exact bytes, the resolved file and the severity policy.
    proof = hmac.new(SESSION_KEY, digestmod=hashlib.sha256)
    proof.update(os.fsencode(path))
    proof.update(bytes([0, int(delivery)]))
    proof.update(stream.getbuffer())
    return str(int(delivery)) + proof.hexdigest()


def location(loc):
    result = {k: loc[k] for k in ("shape_id", "paragraph", "run") if type(loc.get(k)) is int}
    for key in ("cell", "bbox"):
        values = loc.get(key)
        if isinstance(values, (list, tuple)) and all(
            type(x) in (int, float) and math.isfinite(x) for x in values
        ):
            result[key] = list(values)
    return result


def finding_summary(finding, severity):
    result = {"page": finding.page, "code": finding.code, "severity": severity}
    loc = finding.loc or {}
    if loc.get("field"):
        result["field"] = True
    result.update(location(loc))
    if loc.get("related"):
        result["related"] = location(loc["related"])
    data = finding.data()
    for key in (
        "effective_pt",
        "hard_min_pt",
        "body_min_pt",
        "small_min_pt",
        "tracking_pt",
        "contrast_ratio",
        "overlap_pct",
        "overflow_in",
        "inside_pct",
        "below_in",
    ):
        number = data.get(key)
        if type(number) in (int, float) and math.isfinite(number):
            result[key] = round(number, 3)
    return result


def lint(stream, delivery, offset=0):
    stream.seek(0)
    errors, warnings = archforge.lint_pptx(stream, profile="full")
    if delivery:
        advisory = []
        for item in warnings:
            (errors if _delivery_blocker(item) else advisory).append(item)
        warnings = advisory
    items = errors + warnings
    end = offset + PAGE_SIZE
    counts = Counter(item.code for item in items)
    return {
        "delivery": delivery,
        "errors": len(errors),
        "warnings": len(warnings),
        "incomplete": "W18" in counts,
        "by_rule": dict(counts),
        "offset": offset,
        "next_offset": end if end < len(items) else None,
        "findings": [
            finding_summary(item, "error" if i < len(errors) else "warning")
            for i, item in enumerate(items[offset:end], start=offset)
        ],
    }


def edit_flagged_runs(stream, output, rules):
    # The 1.0.0 bulk fixer can disagree with the inspector on inherited fonts and fields.
    errors, _ = archforge.lint_pptx(stream, profile="full")
    targets = {}
    for item in errors:
        loc = item.loc or {}
        if item.code not in rules or loc.get("field") or loc.get("run") is None:
            continue
        key = (
            item.page,
            loc.get("shape_id"),
            tuple(loc.get("cell") or ()),
            loc["paragraph"],
            loc["run"],
        )
        targets.setdefault(key, set()).add(item.code)
    if not targets:
        return []

    stream.seek(0)
    deck = Presentation(stream)
    changes = []
    seen = set()
    for page, slide in enumerate(deck.slides, 1):
        for frame, _, shape, cell, _ in collect_frames(slide.shapes):
            for pi, paragraph in enumerate(frame.paragraphs):
                items = iter_inline_items(paragraph)
                parts = ["\n" if run is None else run.text for run, _, _ in items]
                text = "".join(parts)
                end = 0
                for part, (run, ri, field) in zip(parts, items):
                    start, end = end, end + len(part)
                    key = (page, shape.shape_id, tuple(cell or ()), pi, ri)
                    if field or run is None or key not in targets:
                        continue
                    if key in seen:
                        raise DeckError(
                            "Some objects share an ID. Check those objects in PowerPoint."
                        )
                    seen.add(key)
                    codes = targets[key]
                    if "E1" in codes and _fix_e1(run, DEFAULT_EA):
                        changes.append((page, "E1"))
                    if "E4" in codes and _fix_e4(run):
                        changes.append((page, "E4"))
                    if "E2" in codes:
                        replacement = _fix_e2_text(text, start, end)
                        if replacement is not None:
                            run.text = replacement
                            changes.append((page, "E2"))
    if changes:
        deck.save(output)
    return changes


def repair(path, stream, repair_id, rules):
    delivery = repair_id.startswith("1")
    if not hmac.compare_digest(inspection_id(path, stream, delivery), repair_id):
        raise DeckError("Inspect this version of the file again before requesting a copy.")
    target = path.with_suffix(".fixed.pptx")
    output = io.BytesIO()
    changes = edit_flagged_runs(stream, output, set(rules))
    if not changes:
        return {"saved": False, "changes": [], "reason": "No matching edits."}
    if output.tell() > MAX_BYTES:
        raise DeckError("The copy would exceed the 128 MiB limit. No copy was saved.")
    with ZipFile(output) as archive:
        if archive.testzip() is not None:
            raise DeckError("The repaired package failed its integrity check. No copy was saved.")
    after = lint(output, delivery)
    if path.is_symlink() or path.resolve(strict=True) != path:
        raise DeckError("The file location changed. Inspect the original again.")
    with path.open("rb") as current:
        if current.read(MAX_BYTES + 1) != stream.getbuffer():
            raise DeckError("The source changed during repair. Inspect the file again.")
    try:
        with target.open("xb") as saved:
            saved.write(output.getbuffer())
    except FileExistsError:
        raise DeckError(
            "The .fixed.pptx already exists. Choose a new name for the source copy."
        ) from None
    except OSError:
        raise DeckError(
            "Saving failed. Check folder permissions, free space and any partial copy."
        ) from None
    grouped = Counter(changes)
    return {
        "saved": True,
        "suffix": ".fixed.pptx",
        "total_edits": len(changes),
        "changes": [
            {"page": page, "code": code, "count": n}
            for (page, code), n in sorted(grouped.items())[:PAGE_SIZE]
        ],
        "change_groups": len(grouped),
        "after": after,
    }


def run_tool(name, args):
    # Maintain a single memory budget even when the client cancels an in-flight check.
    with DECK_LOCK:
        return handle_deck(name, args)


def handle_deck(name, args):
    if archforge.__version__ != "1.0.0":
        raise DeckError("Use the Python environment with Archforge 1.0.0 and restart the plugin.")
    path, stream = read_deck(args["path"])
    if name == "inspect_deck":
        delivery = args.get("delivery", False)
        report = lint(stream, delivery, int(args.get("offset", 0)))
        report["repair_id"] = inspection_id(path, stream, delivery)
        return report
    if name == "repair_deck":
        return repair(path, stream, args["repair_id"], args["rules"])
    if name == "check_sharing":
        return inspect_sharing(stream)
    if name == "check_rehearsal":
        report = rehearsal(
            stream, require_notes=True, require_transitions=True, uniform_duration=True
        )
        report["visible_count"] = len(report.pop("slides"))
        return report
    raise DeckError("Choose one of the four listed tools.")


@server.list_tools()
async def list_tools():
    return TOOLS


def error(message):
    return types.CallToolResult(
        isError=True, content=[types.TextContent(type="text", text=message)]
    )


@server.call_tool(validate_input=False)
async def call_tool(name, arguments):
    # SDK validation messages can repeat private tool arguments verbatim.
    if name not in SCHEMAS or not SCHEMAS[name].is_valid(arguments):
        return error(
            "Check the tool arguments. Repair needs an inspection ID and one or more of E1, E2, E4."
        )
    try:
        return await asyncio.to_thread(run_tool, name, arguments)
    except DeckError as exc:
        return error(str(exc))
    except OSError:
        return error("Cannot read that local file. Check its location and access permissions.")
    except Exception as exc:  # noqa: BLE001 - never forward a parser message containing slide text.
        if isinstance(exc, MemoryError):
            return error("Not enough memory for this file. Try a smaller deck.")
        return error("Unable to process this deck. Check that it opens as an unencrypted .pptx.")


async def main():
    async with stdio_server() as (reader, writer):
        await server.run(reader, writer, server.create_initialization_options())


if __name__ == "__main__":
    asyncio.run(main())
