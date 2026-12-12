"""Build the skills-only directory folder from the same files as the wheel."""
import argparse
import json
import re
import stat
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PLUGIN = ROOT / "plugins" / "archforge"
SKILL = "skills/archforge-pptx-lint/SKILL.md"
MANIFEST = ".claude-plugin/plugin.json"
MANIFEST_KEYS = {"name", "displayName", "description", "version", "author",
                 "homepage", "repository", "license", "keywords"}


def files(root):
    manifest = json.loads((root / MANIFEST).read_text(encoding="utf8"))
    # Use the default icon location so the manifest needs no asset paths.
    manifest.pop("icon", None)
    return {
        ".claude-plugin/icon.png": (root / "docs/assets/icon.png").read_bytes(),
        MANIFEST: json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        "LICENSE": (root / "LICENSE").read_text(encoding="utf8"),
        "README.md": (root / "docs/directory.md").read_text(encoding="utf8"),
        SKILL: (root / "src/archforge" / SKILL).read_text(encoding="utf8"),
    }


def _content_issues(expected):
    """Check the source contract even if the generated copy matches it exactly."""
    manifest = json.loads(expected[MANIFEST])
    if not isinstance(manifest, dict):
        return ["expected a manifest object"]
    issues = []
    drift = set(manifest) ^ MANIFEST_KEYS
    if drift:
        issues.append("unexpected or missing manifest keys: " + ", ".join(sorted(drift)))
    author = manifest.get("author")
    if not isinstance(author, dict) or set(author) != {"name", "url"}:
        issues.append("author must contain only name and url")
    if manifest.get("name") != "archforge" or manifest.get("displayName") != "Archforge":
        issues.append("unexpected plugin identity")
    version = manifest.get("version")
    if not version or any(f"Archforge {version}" not in expected[name]
                          for name in (SKILL, "README.md")):
        issues.append("plugin version disagrees with the skill or README")

    skill = expected[SKILL]
    if not re.match(r"\A---\nname: archforge-pptx-lint\ndescription: [^\n]+\n---\n", skill):
        issues.append("expected only the skill name and description in front matter")
    # These are regression checks for the previous installation recipe and links
    # into the larger source tree. User files and page renders are supplied inputs.
    instructions = skill.replace("does not install software", "")
    if re.search(r"\b(?:install|download|fetch|pip3?|pipx|uvx|npx|bunx|curl|wget|"
                 r"invoke-webrequest|invoke-restmethod|urlopen|git\s+clone)\b|https?://",
                 instructions, re.IGNORECASE):
        issues.append("skill must use the installed CLI without installation or network access")
    paths = skill.replace("/path/to/deck.pptx", "").replace("\\", "/")
    if re.search(r"(?:\.\.?/|(?:docs|assets|examples|scripts|references|src|corpus|tests|web)/"
                 r"|\]\((?!#)|\b[\w-]+\.(?:py|sh|ps1|md|svg|gif|whl|zip|pdf)\b"
                 r"|\b(?!deck\.pptx\b|p\d+\.png\b)[\w-]+\.(?:pptx|png|jpe?g)\b)", paths, re.IGNORECASE):
        issues.append("skill references files outside the directory bundle")
    return issues


def _linked(path):
    try:
        info = path.lstat()
    except FileNotFoundError:
        return False
    # Windows junctions are reparse points and can redirect a write like a symlink.
    return (stat.S_ISLNK(info.st_mode)
            or bool(getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT)
            or (stat.S_ISREG(info.st_mode) and info.st_nlink > 1))


def _preflight(folder, expected):
    issues = _content_issues(expected)
    if _linked(folder.parent) or _linked(folder):
        return issues + ["linked plugin directory: " + str(folder)]
    allowed = {folder / name for name in expected}
    parents = {folder / parent for name in expected for parent in Path(name).parents}
    for parent in sorted(parents, key=lambda p: len(p.parts)):
        if not parent.exists():
            continue
        if not parent.is_dir():
            return issues + ["expected a directory: " + str(parent)]
        for path in parent.iterdir():
            name = path.relative_to(folder).as_posix()
            if _linked(path):
                return issues + ["linked path: " + name]
            if path not in allowed and path not in parents:
                issues.append("unexpected file or directory: " + name)
            elif path in allowed and not path.is_file():
                issues.append("expected a regular file: " + name)
    return issues


def check(folder, expected):
    issues = _preflight(folder, expected)
    if issues:
        return issues
    for name, content in expected.items():
        path = folder / name
        if not path.exists():
            issues.append("missing file: " + name)
        elif path.stat().st_size >= 256 * 1024:
            issues.append("expected a regular file under 256 KiB: " + name)
        elif isinstance(content, bytes):
            if path.read_bytes() != content:
                issues.append("stale icon: " + name)
        elif path.read_text(encoding="utf8") != content:
            issues.append("stale file: " + name)
    return issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="only report differences")
    args = parser.parse_args()
    expected = files(ROOT)
    if not args.check:
        errors = _preflight(PLUGIN, expected)
        if errors:
            raise SystemExit("\n".join(errors))
        for name, content in expected.items():
            path = PLUGIN / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(content if isinstance(content, bytes) else content.encode("utf8"))
    errors = check(PLUGIN, expected)
    if errors:
        raise SystemExit("\n".join(errors))
    print(f"Directory plugin: {len(expected)} files, {PLUGIN}")


if __name__ == "__main__":
    main()
