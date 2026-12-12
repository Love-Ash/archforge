# -*- coding: utf-8 -*-
"""Version-consistency gate (0.8.x, external audit: a QA tool whose own docs cite three
different versions reads as a QA tool that cannot QA itself).

One source of truth: pyproject.toml. Everything below must agree with it exactly,
because the policy since the release-cadence fix is "bump the version only at the
release moment", so on main these are always equal:

  - src/archforge/__init__.py  __version__
  - CHANGELOG.md latest heading
  - README.md / README.ko.md  Action example tag and pre-commit rev
  - .pre-commit-hooks.yaml    usage-comment rev
  - .claude-plugin/plugin.json  version (plugin marketplaces gate updates on it)
  - every exact install pin of archforge (`archforge==X`, `archforge[extra]==X`) in a
    tracked text file, and the engine pin in web/index.html (0.11.x)

Second job (0.11.x, Claude plugin directory review): the root and the directory build
share a version. Install and launcher commands must name an exact version. The gate
reads the forms this repository uses: pip and python -m pip, npm, npx, bunx, uvx,
pipx run, pnpm and yarn dlx, and the web page's micropip call. A registry package
without an exact version fails; local installs (paths, `-e`, wheels, `$VAR` paths) are
exempt, and so is CHANGELOG.md, which records history.
The manifest's `icon`, when set, must name a file inside the repository.

Usage: python scripts/check_version_consistency.py [ROOT]
ROOT defaults to the repository this script sits in; pass a copy to test the gate.
Exit 1 with a diff-style listing on any mismatch. Runs in CI on every push.
"""
import io
import json
import os
import re
import subprocess
import sys
from pathlib import Path

from make_directory_plugin import check as check_bundle, files as bundle_files

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEXT_EXT = (".md", ".txt", ".py", ".js", ".html", ".yml", ".yaml", ".json", ".toml",
            ".in", ".cfg", ".sh", ".ps1")
SKIP_DIRS = {".git", "node_modules", "build", "dist", "Trash Can", ".ab", "__pycache__"}
HISTORY = {"CHANGELOG.md"}

PIN_RE = re.compile(r"\barchforge(?:\[[A-Za-z0-9_,-]+\])?==([0-9][0-9A-Za-z.+-]*)")
PIP_RE = re.compile(r"\b(?:pip3?|python3?\s+-m\s+pip|py\s+-m\s+pip)\s+install\b"
                    r"([^\n`]*)")
NPM_RE = re.compile(r"\bnpm\s+(?:i|install|add)\b([^\n`]*)")
LAUNCH_RE = re.compile(r"\b(npx|bunx|uvx|pipx\s+run|pnpm\s+dlx|yarn\s+dlx)\b([^\n`]*)")
MICROPIP_RE = re.compile(r"\bmp\.install\(\[([^\]]*)\]\)")
SEMVER = r"\d+\.\d+\.\d+"
# An exact version, or a placeholder the code fills with one at run time
# ($VAR in shell, %s or {name} in a Python message built from __version__).
PIP_PIN = re.compile(r"^[A-Za-z0-9_.\[\],-]+=="
                     r"(\d[0-9A-Za-z.+-]*|\$\{?\w+\}?|%s|\{\w*\})$")
NPM_PIN = re.compile(r"^(@[^/\s]+/)?[^@\s/]+@" + SEMVER + "$")
PY_PIN = re.compile(r"^[A-Za-z0-9_.-]+==\d[0-9A-Za-z.+-]*$")


def _read(root, rel):
    with io.open(os.path.join(root, rel), encoding="utf-8") as f:
        return f.read()


def _same_path(a, b):
    norm = [os.path.normcase(os.path.normpath(p)) for p in (a, b)]
    return norm[0] == norm[1]


def _text_files(root):
    """Tracked text files when ROOT is the top of a git checkout, else a walk with the
    usual skips (inside some other repository, git ls-files would list nothing)."""
    try:
        top = subprocess.run(["git", "-C", root, "rev-parse", "--show-toplevel"],
                             capture_output=True, text=True, check=True).stdout.strip()
        if not _same_path(top, root):
            raise OSError("not a checkout root")
        out = subprocess.run(["git", "-C", root, "ls-files"], capture_output=True,
                             text=True, check=True).stdout.splitlines()
    except (OSError, subprocess.CalledProcessError):
        out = []
        for dp, dn, fn in os.walk(root):
            dn[:] = [d for d in dn if d not in SKIP_DIRS]
            out.extend(os.path.relpath(os.path.join(dp, f), root).replace(os.sep, "/")
                       for f in fn)
    return sorted(p for p in out if p.lower().endswith(TEXT_EXT))


def _tokens(rest):
    """Arguments after an install verb, up to the end of the command."""
    rest = re.split(r"[;&|)]|\s#|\s{2,}#", rest)[0]
    return [t.strip("\"'`,.") if t.endswith((",", ".")) and "==" in t
            else t.strip("\"'`") for t in rest.split()]


def _local(tok):
    return (tok.startswith((".", "/", "$", "~", "<")) or "/" in tok or "\\" in tok
            or "*" in tok or tok.endswith((".whl", ".tar.gz", ".zip")))


def _unpinned(text):
    """Install and launcher commands that name a registry package without a pin."""
    bad = []
    for m in PIP_RE.finditer(text):
        toks = _tokens(m.group(1))
        if "-e" in toks or "--editable" in toks:
            continue
        for tok in toks:
            if not tok or tok.startswith("-") or _local(tok):
                continue
            if not PIP_PIN.match(tok):
                bad.append(m.group(0).strip())
                break
    for m in NPM_RE.finditer(text):
        for tok in _tokens(m.group(1)):
            # A scoped package (@scope/name) contains a slash but is not a path.
            if not tok or tok.startswith("-") or (_local(tok) and tok[0] != "@"):
                continue
            if not NPM_PIN.match(tok):
                bad.append(m.group(0).strip())
            break
    for m in LAUNCH_RE.finditer(text):
        toks = [t for t in _tokens(m.group(2)) if t and not t.startswith("-")]
        if not toks:
            continue
        npm_style = m.group(1) in ("npx", "bunx") or "dlx" in m.group(1)
        if not (NPM_PIN if npm_style else PY_PIN).match(toks[0]):
            bad.append(m.group(0).strip())
    for m in MICROPIP_RE.finditer(text):
        if any(item.strip() and "==" not in item for item in m.group(1).split(",")):
            bad.append(m.group(0).strip())
    return bad


def main(root=ROOT):
    truth = re.search(r'^version = "([^"]+)"', _read(root, "pyproject.toml"),
                      re.M).group(1)
    checks = []

    m = re.search(r'__version__ = "([^"]+)"', _read(root, "src/archforge/__init__.py"))
    checks.append(("src/archforge/__init__.py __version__", m.group(1) if m else None))

    m = re.search(r"^## ([0-9][^ ]*) \(", _read(root, "CHANGELOG.md"), re.M)
    checks.append(("CHANGELOG.md latest heading", m.group(1) if m else None))

    for rel in ("README.md", "README.ko.md",
                "docs/recipes/github-actions.md"):
        body = _read(root, rel)
        for label, pat in (("Action tag", r"Love-Ash/archforge@v([0-9][^\s\"']*)"),
                           ("pre-commit rev", r"rev: v([0-9][^\s\"']*)")):
            for found in re.findall(pat, body):
                checks.append(("%s %s" % (rel, label), found))

    for found in re.findall(r"rev: v([0-9][^\s\"']*)",
                            _read(root, ".pre-commit-hooks.yaml")):
        checks.append((".pre-commit-hooks.yaml rev", found))

    manifest = json.loads(_read(root, ".claude-plugin/plugin.json"))
    checks.append((".claude-plugin/plugin.json version", manifest.get("version")))
    # `claude plugin validate` accepts any icon value (a missing file and a number both
    # pass), so a moved asset would silently drop the directory listing's icon.
    bundle = bundle_files(Path(root))
    broken = check_bundle(Path(root) / "plugins/archforge", bundle)
    marketplace = json.loads(_read(root, ".claude-plugin/marketplace.json"))
    if marketplace.get("plugins") != [{"name": manifest["name"], "source": "./plugins/archforge"}]:
        broken.append("marketplace must install the isolated directory plugin")
    for rel in ("docs/directory.md", "skills/archforge-pptx-lint/SKILL.md"):
        if "Archforge " + truth not in _read(root, rel):
            broken.append("%s needs to name Archforge %s" % (rel, truth))
    icon = manifest.get("icon")
    if icon is not None:
        base = os.path.normpath(root)
        path = os.path.normpath(os.path.join(base, str(icon)))
        if not (isinstance(icon, str) and path.startswith(base + os.sep)
                and os.path.isfile(path)):
            broken.append(".claude-plugin/plugin.json icon %r is not a file in the "
                          "repository" % (icon,))

    m = re.search(r'ARCHFORGE_VERSION\s*=\s*"([^"]+)"', _read(root, "web/index.html"))
    checks.append(("web/index.html ARCHFORGE_VERSION", m.group(1) if m else None))

    unpinned = []
    pin_sites = 0
    files = _text_files(root)
    if not files:
        print("no text files found under %s, so nothing was checked" % root)
        return 1
    for rel in files:
        if rel in HISTORY or rel == "scripts/check_version_consistency.py":
            continue
        try:
            body = _read(root, rel)
        except (OSError, UnicodeDecodeError):
            continue
        for found in PIN_RE.findall(body):
            pin_sites += 1
            checks.append(("%s archforge pin" % rel, found))
        unpinned.extend((rel, cmd) for cmd in _unpinned(body))

    bad = [(where, got) for where, got in checks if got != truth]
    print("version truth (pyproject.toml): %s  |  %d reference(s) checked, "
          "%d install pin(s)" % (truth, len(checks), pin_sites))
    for where, got in bad:
        print("MISMATCH  %-40s %s (expected %s)" % (where, got, truth))
    for rel, cmd in unpinned:
        print("UNPINNED  %-40s %s" % (rel, cmd[:120]))
    for msg in broken:
        print("BROKEN    %s" % msg)
    return 1 if bad or unpinned or broken else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else ROOT))
