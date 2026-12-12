# -*- coding: utf-8 -*-
"""Command-line layer: argument parsing, the subcommands, and everything that turns a
lint result into an exit code, a report file, or a line of stdout.

Extracted from lint.py for the 0.8 decomposition (#5). The dependency runs one way: this
module imports the engine, and the engine knows nothing about it. lint.py forwards these
names through a module __getattr__ so `archforge.lint:main` and the older import paths
keep working.

Usage: archforge <built.pptx> [--hard-min 5.0] [--body-min 9.0] [--strict] [--render <pages>]
              [--delivery] [--ghost] [--json] [--skip CODES] [--w6-sim 0.90] [--w6-cluster 3]
  --strict: WARN also causes exit 1 + lifts the E2 numeric-context exception. --render:
  enables W7.
  --ghost: lists titles (for eyeballing horizontal logic). --skip: suppresses the given codes
  (e.g. --skip W14,W6 for an editorial deck).
  --delivery: use the full profile and promote severe overlap, overflow and low contrast.
Returns: exit 1 for a failed policy, 0 for a pass.

Subcommand: archforge skill [--install [DIR]] [--path]
  Prints the bundled agent skill pack (SKILL.md), or installs it to DIR (default
  ./.claude/skills).
"""
import os
import sys
import glob
import math
import argparse

try:
    from .messages import M, set_lang, get_lang
    from .rules import (ALL_CODES, PROFILES, DEFAULT_PROFILE, severity,
                        TITLES, category, _REASON_RULES, KNOWN_REASON_KEYS)
    from . import config as _config
    from . import reporters as _reporters
    from .lint import collect_wireframe, lint
    from .detectors_geometry import _LAYER_PREFIXES
except ImportError:   # fallback for standalone file execution (python cli.py)
    from messages import M, set_lang, get_lang
    from rules import (ALL_CODES, PROFILES, DEFAULT_PROFILE, severity,
                       TITLES, category, _REASON_RULES, KNOWN_REASON_KEYS)
    import config as _config
    import reporters as _reporters
    from lint import collect_wireframe, lint
    from detectors_geometry import _LAYER_PREFIXES


def _skill_res():
    """The SKILL.md skill pack bundled with the package (importlib.resources, py3.9+).
    Multi-argument joinpath requires 3.11+, so this uses a chain of / instead, which is safe
    down to the 3.9 zip loader."""
    from importlib import resources
    return resources.files("archforge") / "skills" / "archforge-pptx-lint" / "SKILL.md"


def skill_main(argv=None):
    """`archforge skill`: prints the bundled skill pack or installs it into an agent skill
    folder.
    Fixes a distribution gap where the skill pack wasn't shipped to pip users (external
    review, 2026-07-10): SKILL.md is now bundled in the wheel and can be fetched directly via
    this subcommand."""
    ap = argparse.ArgumentParser(prog="archforge skill", description=M("skill_desc"))
    ap.add_argument("--install", nargs="?", const="", metavar="DIR", help=M("help_skill_install"))
    ap.add_argument("--path", action="store_true", help=M("help_skill_path"))
    # Program-wide flag: the value was already applied by main()'s prescan, so this just
    # accepts it (without this, `archforge skill --lang ko` would die as unrecognized: measured
    # in the third adversarial panel)
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    a = ap.parse_args(argv)
    src = _skill_res()
    if a.path:
        print(str(src))
        return 0
    text = src.read_text(encoding="utf-8")
    if a.install is not None:
        root = a.install or os.path.join(".claude", "skills")
        dst_dir = os.path.join(root, "archforge-pptx-lint")
        os.makedirs(dst_dir, exist_ok=True)
        dst = os.path.join(dst_dir, "SKILL.md")
        with open(dst, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        print(M("skill_installed") % dst)
        return 0
    sys.stdout.write(text)
    return 0


def _timeout_reexec(argv):
    """--timeout SECONDS: run the whole invocation in a child process with a wall clock,
    so a hostile or pathological deck cannot hang CI (0.6.x, external review: a real
    resource bound needs process isolation, and signal.alarm is POSIX-only). Re-execs
    sys.argv minus --timeout with a sentinel env var so the child does not recurse;
    subprocess timeout is portable to Windows. Returns an exit code, or None if no
    timeout was requested or this is already the child."""
    if os.environ.get("_ARCHFORGE_TIMEOUT_CHILD") == "1":
        return None
    secs = None
    rest = []
    i = 0
    while i < len(argv):
        tok = argv[i]
        if tok == "--timeout" and i + 1 < len(argv):
            secs = argv[i + 1]; i += 2; continue
        if tok.startswith("--timeout="):
            secs = tok.split("=", 1)[1]; i += 1; continue
        rest.append(tok); i += 1
    if secs is None:
        return None
    try:
        secs_f = float(secs)
        # inf passes `> 0` and would silently disable the timeout; nan fails every
        # comparison. Require a finite positive value (0.7.1, external review).
        if not (math.isfinite(secs_f) and secs_f > 0):
            raise ValueError
    except ValueError:
        print(M("err_config") % ("--timeout must be a finite positive number of seconds, "
                                 "got %r" % secs), file=sys.stderr)
        return 2
    import subprocess
    # Use the same package in the child even if another release is installed.
    keep = ("PATH", "PATHEXT", "SYSTEMROOT", "SYSTEMDRIVE", "WINDIR", "COMSPEC",
            "TEMP", "TMP", "TMPDIR", "HOME", "USERPROFILE", "HOMEDRIVE", "HOMEPATH",
            "APPDATA", "LOCALAPPDATA", "LANG", "LANGUAGE", "TZ", "COLUMNS",
            "LC_ALL", "LC_CTYPE", "LC_MESSAGES", "LC_TIME", "ARCHFORGE_LANG",
            "VIRTUAL_ENV", "LD_LIBRARY_PATH", "DYLD_LIBRARY_PATH", "DYLD_FALLBACK_LIBRARY_PATH",
            "PYTHONUTF8", "PYTHONIOENCODING", "PYTHONDONTWRITEBYTECODE", "PYTHONNOUSERSITE")
    env = {name: os.environ[name] for name in keep if name in os.environ}
    env["PYTHONPATH"] = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    env["PYTHONSAFEPATH"] = "1"
    env["_ARCHFORGE_TIMEOUT_CHILD"] = "1"
    try:
        return subprocess.call([sys.executable, "-m", "archforge"] + rest,
                               env=env, timeout=secs_f)
    except subprocess.TimeoutExpired:
        print(M("err_timeout") % secs_f, file=sys.stderr)
        return 124


def main():
    # Reconfigured before parser creation so Korean messages and argparse help don't die with
    # UnicodeEncodeError on non-UTF-8 stdout (pipes, cp949/cp1252); --help is printed during
    # parse_args, so the order here matters.
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass
    argv = sys.argv[1:]
    rc = _timeout_reexec(argv)
    if rc is not None:
        sys.exit(rc)
    # --lang must be finalized before the --help string, so this prescans before the parser
    # is created.
    # When given multiple times, the last value wins per argparse convention (third
    # adversarial panel: fixes a first-match-wins bug).
    lang_arg = None
    for i, tok in enumerate(argv):
        if tok == "--lang" and i + 1 < len(argv):
            lang_arg = argv[i + 1]
        elif tok.startswith("--lang="):
            lang_arg = tok.split("=", 1)[1]
    if lang_arg:
        set_lang(lang_arg)
    # Detecting the skill subcommand looks past leading --lang-style flags:
    # fixes `archforge --lang ko skill` being misinterpreted as "lint a file named skill"
    # (third panel)
    rest = list(argv)
    while rest and (rest[0] == "--lang" or rest[0].startswith("--lang=")):
        rest = rest[2:] if rest[0] == "--lang" else rest[1:]
    if rest and rest[0] == "skill":
        # Warns about the conflict with wanting to lint a file literally named "skill"
        # (adversarial panel finding: prevents silent misbehavior). To lint that file, call it
        # by path, e.g. `archforge ./skill`.
        if os.path.exists("skill"):
            print(M("skill_conflict"), file=sys.stderr)
        sys.exit(skill_main(rest[1:]))
    if rest and rest[0] == "share-check":
        if __package__:
            from .sharing import sharing_main
        else:
            from sharing import sharing_main
        sys.exit(sharing_main(rest[1:]))
    if rest and rest[0] == "rehearse":
        if __package__:
            from .rehearsal import rehearse_main
        else:
            from rehearsal import rehearse_main
        sys.exit(rehearse_main(rest[1:]))
    if rest and rest[0] in ("scan", "demo", "rules", "explain", "baseline", "fix"):
        if os.path.exists(rest[0]) and os.path.isfile(rest[0]):
            print(M("subcmd_conflict") % (rest[0], rest[0]), file=sys.stderr)
        dispatch = {"scan": scan_main, "demo": demo_main,
                    "rules": rules_main, "explain": explain_main,
                    "baseline": baseline_main, "fix": fix_main}
        sys.exit(dispatch[rest[0]](rest[1:]))
    if rest and rest[0] == "lint":
        # Explicit alias for single-file mode (`archforge lint deck.pptx`), so scripts
        # can be unambiguous about the subcommand (0.6.1). Drops just the token; the
        # leading --lang prefix (already prescanned) is preserved for parsing.
        if os.path.exists("lint") and os.path.isfile("lint"):
            print(M("subcmd_conflict") % ("lint", "lint"), file=sys.stderr)
        argv = argv[:len(argv) - len(rest)] + rest[1:]
    ap = argparse.ArgumentParser(prog="archforge", description=M("prog_desc"))
    ap.add_argument("pptx")
    ap.add_argument("--render", default=None, help=M("help_render"))
    ap.add_argument("--write-baseline", default=None, metavar="PATH", help=M("help_write_baseline"))
    _add_common_flags(ap)
    a = ap.parse_args(argv)

    # Validate output-path parents up front so a bad --sarif/--junit/--write-baseline
    # target is a controlled exit 2, not a traceback after linting (0.7.1).
    err = _validate_cli_globals(a)
    if err:
        print(err, file=sys.stderr)
        sys.exit(2)

    try:
        res = _lint_one(a.pptx, a)
    except UsageError as e:
        print(str(e), file=sys.stderr)
        sys.exit(2)
    if res is None:   # --write-baseline: exit after recording
        sys.exit(0)

    if a.sarif:
        import json
        sarif_doc = _reporters.build_sarif(a.pptx, res["errors"], res["warns"])
        with open(a.sarif, "w", encoding="utf-8", newline="\n") as f:
            json.dump(sarif_doc, f, ensure_ascii=False, indent=2)

    if a.junit:
        xml_text = _reporters.build_junit_multi(
            [(a.pptx, res["errors"], res["warns"],
              set(res["summary"]["skipped_codes"]),
              res["summary"]["policy"], None)])
        with open(a.junit, "w", encoding="utf-8", newline="\n") as f:
            f.write(xml_text)

    if a.html:
        _write_html_report(a.html, [(a.pptx, res, None, a.render)])

    if a.json:
        import json
        doc = _reporters.build_json_doc(a.pptx, res["errors"], res["warns"],
                                        res["ghost"], res["summary"],
                                        schema=res["schema"],
                                        capabilities=res["capabilities"],
                                        abstentions=res["abstentions"],
                                        invocation=res["invocation"],
                                        rules_split=res["rules_split"])
        print(json.dumps(doc, ensure_ascii=False, indent=2))
        sys.exit(1 if res["fail"] else 0)

    for line in _reporters.render_text(a.pptx, res["errors"], res["warns"], res["ghost"],
                                       res["profile"], res["profile_excl"], res["skip"],
                                       config_path=res["cfg_path"],
                                       baseline_suppressed=res["baseline_suppressed"],
                                       baseline_path=res["baseline_path"]):
        print(line)

    sys.exit(1 if res["fail"] else 0)


def _capabilities_and_abstentions(warns, render_requested):
    """Turns the W18 findings into a structured capabilities map and abstentions list
    (0.7 schema 2.0). W18 detail is a machine-key Counter string ('vertical_text=1, ...'),
    so parsing it back is deterministic. Verdict is untouched; this is a richer view of the
    same incompleteness signal."""
    abstentions = []
    degraded = set()
    for f in warns:
        if f.code != "W18":
            continue
        for part in (f.detail or "").split(","):
            part = part.strip()
            if "=" not in part:
                continue
            key, _, cnt = part.partition("=")
            key = key.strip()
            try:
                count = int(cnt)
            except ValueError:
                count = 1
            rules, caps = _REASON_RULES.get(key, ([], ("meta",)))
            degraded.update(caps)
            entry = {"reason": key, "page": f.page, "count": count,
                     "affected_rules": rules}
            # Emitters that know their shape say where the excluded frames sit (#13):
            # without this, a vertical_text abstention was a count with no way to tell
            # WHICH frame needs human eyes, and the JSON-first fix path dead-ended.
            locs = (f.data() or {}).get("locations", {}).get(key)
            if locs:
                entry["locations"] = locs
            abstentions.append(entry)
    caps = {}
    caps["typography"] = "partial" if "typography" in degraded else "complete"
    caps["geometry"] = "partial" if "geometry" in degraded else "complete"
    caps["structure"] = "partial" if "structure" in degraded else "complete"
    caps["render_contrast"] = ("partial" if "render" in degraded
                               else ("complete" if render_requested else "not_requested"))
    # An unregistered reason (should not happen: enforced by test) still surfaces here
    # rather than vanishing into a "complete" verdict.
    if "meta" in degraded:
        caps["meta"] = "partial"
    return caps, abstentions


def _check_out_dir(path):
    """Error string if an output path's parent directory is missing, so a bad
    --sarif/--junit/--write-baseline target is a controlled exit 2 rather than a
    traceback mid-run (0.7.1, external review)."""
    if not path:
        return None
    d = os.path.dirname(os.path.abspath(path))
    if not os.path.isdir(d):
        return M("err_out_path") % path
    return None


def _html_thumbs(render_dir, n_slides, max_w=640):
    """Optional render thumbnails for the HTML report: p01.png-style files downscaled
    to JPEG bytes. Empty dict when no render dir; failures skip that page (the
    wireframe is the fallback)."""
    out = {}
    if not render_dir or not os.path.isdir(render_dir):
        return out
    try:
        from PIL import Image
        import io as _io
    except ImportError:
        return out
    for si in range(1, n_slides + 1):
        p = os.path.join(render_dir, "p%02d.png" % si)
        if not os.path.exists(p):
            continue
        try:
            im = Image.open(p).convert("RGB")
            if im.width > max_w:
                im = im.resize((max_w, int(im.height * max_w / im.width)))
            buf = _io.BytesIO()
            im.save(buf, "JPEG", quality=72)
            out[si] = buf.getvalue()
        except Exception:
            continue
    return out


def _write_html_report(out_path, entries):
    """entries = [(path, res_or_None, err_or_None, render_dir)] -> one HTML file."""
    items = []
    for p, res, e, rdir in entries:
        if res is None:
            items.append((p, [], [], {}, {"sw": 13.333, "sh": 7.5, "slides": []},
                          {}, e))
            continue
        try:
            wf = collect_wireframe(p)
        except Exception:
            wf = {"sw": 13.333, "sh": 7.5, "slides": []}
        thumbs = _html_thumbs(rdir, len(wf["slides"]))
        items.append((p, res["errors"], res["warns"], res["summary"], wf, thumbs, None))
    with open(out_path, "w", encoding="utf-8", newline="\n") as f:
        f.write(_reporters.build_html_multi(items))


_DELIVERY_CODES = frozenset({"W15", "W16", "W19", "W20"})


def _delivery_blocker(finding):
    """The threshold applies to emitted findings. It does not broaden detector scope."""
    if finding.code == "W16":
        return True
    if finding.code in ("W19", "W20"):
        ratio = finding.data().get("contrast_ratio")
        return ratio is None or ratio < 3.0
    if finding.code != "W15" or finding.data()["overlap_pct"] < 60.0:
        return False
    loc = finding.loc or {}
    return not any((shape.get("shape_name") or "").startswith(_LAYER_PREFIXES)
                   for shape in (loc, loc.get("related") or {}))


def _delivery_conflict(profile, skip, baseline, severity):
    if profile is not None and profile != "full":
        return M("err_delivery_profile")
    if baseline:
        return M("err_delivery_baseline")
    conflicts = _DELIVERY_CODES.intersection(skip) | _DELIVERY_CODES.intersection(severity)
    if conflicts:
        return M("err_delivery_rules") % ",".join(sorted(conflicts))
    return None


def _validate_cli_globals(a):
    """Validation of CLI-supplied values that are identical for every file in a scan.
    Returns an error string (caller exits 2) or None. Deck-config-supplied values stay
    per-file (a bad config next to one deck is that file's problem, not the batch's)."""
    if a.config and a.no_config:
        return M("err_config") % "--config conflicts with --no-config"
    if a.config and not os.path.exists(a.config):
        return M("err_config") % a.config
    for v, name in ((a.hard_min, "hard_min"), (a.body_min, "body_min"),
                    (a.small_min, "small_min")):
        if v is not None and (not math.isfinite(v) or v <= 0):
            return M("err_config") % ("threshold out of range: %s=%r" % (name, v))
    if a.w6_sim is not None and (not math.isfinite(a.w6_sim) or not (0 < a.w6_sim <= 1)):
        return M("err_config") % ("threshold out of range: w6_sim=%r" % a.w6_sim)
    if a.w6_cluster is not None and a.w6_cluster < 1:
        return M("err_config") % ("threshold out of range: w6_cluster=%r" % a.w6_cluster)
    codes_ = set()
    if a.skip:
        codes_ = {c.strip().upper() for c in a.skip.split(",") if c.strip()}
        bad = sorted(c for c in codes_ if not c.startswith("W"))
        if bad:
            return M("err_skip_e") % ",".join(bad)
        unknown = sorted(c for c in codes_ if c not in ALL_CODES)
        if unknown:
            return M("err_skip_unknown") % ",".join(unknown)
        if "W18" in codes_:
            return M("err_skip_w18")
    if a.delivery:
        err = _delivery_conflict(a.profile, codes_, a.baseline or a.write_baseline, {})
        if err:
            return err
    for outp in (getattr(a, "sarif", None), getattr(a, "junit", None),
                 getattr(a, "html", None), getattr(a, "write_baseline", None)):
        err = _check_out_dir(outp)
        if err:
            return err
    return None


class UsageError(Exception):
    """A per-file usage/config error (missing file, bad config, invalid pptx, bad flags).

    Single-file mode prints it and exits 2, preserving the existing contract. scan mode
    converts it into a per-file result and keeps scanning: one broken deck must not kill
    the batch or swallow the aggregate report (0.6.0, external review P0)."""


def _pkg_version():
    return _reporters._tool_version()


def _add_common_flags(ap):
    """Flags shared by single-file mode and scan mode (prevents duplicate-definition drift,
    0.5.0)."""
    ap.add_argument("--version", action="version", version="archforge " + _pkg_version())
    ap.add_argument("--hard-min", type=float, default=None, help=M("help_hard_min"))
    ap.add_argument("--body-min", type=float, default=None, help=M("help_body_min"))
    ap.add_argument("--strict", action="store_true", help=M("help_strict"))
    # --strict split into orthogonal policies (0.6.0, external review): failing every
    # advisory warning, failing on incomplete checks, and lifting E2's numeric exemptions
    # are three different decisions. --strict remains as the union for compatibility.
    ap.add_argument("--fail-on-warning", action="store_true", help=M("help_fail_on_warning"))
    ap.add_argument("--delivery", action="store_true", help=M("help_delivery"))
    ap.add_argument("--fail-incomplete", action="store_true", help=M("help_fail_incomplete"))
    ap.add_argument("--e2-no-exemptions", action="store_true", help=M("help_e2_no_exemptions"))
    ap.add_argument("--small-min", type=float, default=None, help=M("help_small_min"))
    ap.add_argument("--ghost", action="store_true", help=M("help_ghost"))
    ap.add_argument("--json", action="store_true", help=M("help_json"))
    ap.add_argument("--schema", default="1.0", choices=("1.0", "2.0", "1", "2"),
                    help=M("help_schema"))
    ap.add_argument("--skip", default=None, metavar="CODES", help=M("help_skip"))
    ap.add_argument("--profile", default=None, choices=sorted(PROFILES), help=M("help_profile"))
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    ap.add_argument("--w6-sim", type=float, default=None, help=M("help_w6_sim"))
    ap.add_argument("--w6-cluster", type=int, default=None, help=M("help_w6_cluster"))
    ap.add_argument("--config", default=None, metavar="PATH", help=M("help_config"))
    ap.add_argument("--no-config", action="store_true", help=M("help_no_config"))
    ap.add_argument("--sarif", default=None, metavar="PATH", help=M("help_sarif"))
    ap.add_argument("--junit", default=None, metavar="PATH", help=M("help_junit"))
    ap.add_argument("--html", default=None, metavar="PATH", help=M("help_html"))
    ap.add_argument("--timeout", default=None, metavar="SECONDS", help=M("help_timeout"))
    ap.add_argument("--baseline", default=None, metavar="PATH", help=M("help_baseline"))


def _lint_one(path, a):
    """One file's config resolution -> check -> filter -> summary. Shared by main (single
    mode) and scan_main.
    Usage errors (missing file, bad config, invalid pptx, bad flags) raise UsageError:
    single-file mode turns that into exit 2 (unchanged contract), scan mode turns it into
    a per-file result and keeps going (0.6.0). All flag/config validation happens BEFORE
    the lint run and before --write-baseline recording (0.6.0: a typo'd --skip used to
    record a baseline as if nothing were wrong). If --write-baseline is set, returns None
    after recording. Returned dict: errors/warns/ghost/summary/fail/profile/profile_excl/
    skip/cfg_path/baseline_suppressed/baseline_path."""
    if not os.path.exists(path):
        raise UsageError(M("err_notfound") % path)

    # Explicit --config combined with --no-config used to silently drop the explicit
    # config; that contradiction is now an error (0.6.0, external review).
    if a.config and a.no_config:
        raise UsageError(M("err_config") % "--config conflicts with --no-config")

    # Config file (.archforge.json/.yml): CLI flags always win (0.4.0).
    # Trust boundary (fourth review): since a config file in the deck folder could weaken the
    # gate, the applied config path is recorded in the output contract (JSON summary.config,
    # a text footnote) and can be turned off with --no-config.
    cfg = {}
    cfg_path = None if a.no_config else _config.find_config(path, a.config)
    if a.config and not a.no_config and cfg_path is None:
        raise UsageError(M("err_config") % a.config)
    if cfg_path:
        try:
            cfg, cfg_warns = _config.load_config(cfg_path)
            for wmsg in cfg_warns:
                print("archforge: %s (%s)" % (wmsg, cfg_path), file=sys.stderr)
        except Exception as e:
            raise UsageError(M("err_config") % ("%s (%s)" % (cfg_path, e)))

    def pick(cli_val, cfg_key, default):
        if cli_val is not None:
            return cli_val
        return cfg.get(cfg_key, default)

    try:
        hard_min = float(pick(a.hard_min, "hard_min", 5.0))
        body_min = float(pick(a.body_min, "body_min", 9.0))
        small_min = float(pick(a.small_min, "small_min", 7.5))
        w6_sim = float(pick(a.w6_sim, "w6_sim", 0.90))
        w6_cluster = int(pick(a.w6_cluster, "w6_cluster", 3))
    except (TypeError, ValueError) as e:
        raise UsageError(M("err_config") % ("threshold: %s" % e))
    # Range validation: closes a bypass where --hard-min 0 silently disabled E3 (the
    # unreadable-text block) (formerly X1). NaN slips through ordinary comparisons
    # (NaN <= 0 is False), which re-opened the same bypass via --hard-min nan or a bare
    # NaN literal in .archforge.json (json.load accepts it), so finiteness is checked
    # explicitly (0.6.0, external verification finding).
    if not all(math.isfinite(v) for v in (hard_min, body_min, small_min, w6_sim)) \
            or hard_min <= 0 or body_min <= 0 or small_min <= 0 \
            or not (0 < w6_sim <= 1) or w6_cluster < 1:
        raise UsageError(M("err_config") % (
            "threshold out of range (hard_min/body_min/small_min > 0, "
            "0 < w6_sim <= 1, w6_cluster >= 1, all finite)"))
    profile = pick(a.profile, "profile", "full" if a.delivery else DEFAULT_PROFILE)
    if profile not in PROFILES:
        raise UsageError(M("err_config") % ("profile=%r" % profile))
    lang_final = pick(a.lang, "lang", None)
    if lang_final:
        set_lang(lang_final)
    baseline_path = pick(a.baseline, "baseline", None)
    skip_raw = pick(a.skip, "skip", "")
    if isinstance(skip_raw, list):
        skip_raw = ",".join(str(c) for c in skip_raw)

    # --skip validation happens BEFORE the run and before baseline recording (0.6.0).
    # --skip is WARN-only: silently swallowing even E codes would be a footgun that turns
    # off the deployment-blocking gate without a trace (second external re-check). Unknown
    # codes are typos that would make CI look normal (third review P1), and W18 is an
    # incompleteness signal, not something to suppress (third review P1).
    skip = {c.strip().upper() for c in skip_raw.split(",") if c.strip()}
    bad_skip = sorted(c for c in skip if not c.startswith("W"))
    if bad_skip:
        raise UsageError(M("err_skip_e") % ",".join(bad_skip))
    unknown_skip = sorted(c for c in skip if c not in ALL_CODES)
    if unknown_skip:
        raise UsageError(M("err_skip_unknown") % ",".join(unknown_skip))
    if "W18" in skip:
        raise UsageError(M("err_skip_w18"))
    sev_over = cfg.get("severity") or {}
    if a.delivery:
        err = _delivery_conflict(profile, skip, baseline_path, sev_over)
        if err:
            raise UsageError(err)

    # --strict = the union of the three orthogonal policies (compatibility alias)
    fail_on_warning = a.strict or a.fail_on_warning
    fail_incomplete = a.strict or a.fail_incomplete
    e2_no_exemptions = a.strict or a.e2_no_exemptions

    ghost = [] if (a.ghost or a.json) else None
    try:
        errors, warns = lint(path, hard_min, body_min, small_min, render_dir=a.render,
                             ghost=ghost, strict=e2_no_exemptions, w6_sim=w6_sim,
                             w6_min_cluster=w6_cluster, profile=profile)
    except Exception as e:
        # ValueError carries an intentional diagnosis (zip preflight budgets); other
        # exception types stay name-only to avoid echoing arbitrary parser internals
        reason = type(e).__name__
        if isinstance(e, ValueError) and str(e):
            reason = "%s: %s" % (reason, e)
        raise UsageError(M("err_open") % (path, reason))

    # Baseline recording mode: saves current violations (excluding the W18 incompleteness
    # signal) as a fingerprint and exits. Runs only after all validation above.
    if getattr(a, "write_baseline", None):
        n = _config.write_baseline(a.write_baseline,
                                   [f for f in list(errors) + list(warns) if f.code != "W18"],
                                   profile=profile, lang=get_lang(),
                                   thresholds={"hard_min": hard_min, "body_min": body_min,
                                               "small_min": small_min, "w6_sim": w6_sim,
                                               "w6_cluster": w6_cluster},
                                   artifact=_config.deck_artifact(path))
        print(M("baseline_written") % (n, a.write_baseline))
        return None

    # Incompleteness is determined before filtering: even if W18 is --skip'd, the
    # machine-readable signal remains
    has_w18 = any(w[1] == "W18" for w in warns)
    baseline_suppressed = 0
    if baseline_path:
        try:
            known = _config.load_baseline(baseline_path)
        except Exception as e:
            raise UsageError(M("err_config") % ("baseline %s (%s)" % (baseline_path, e)))
        # Recorded run conditions are checked, not just stored (0.6.0, external review):
        # a baseline made under a different profile or tool version suppresses different
        # things than the reader expects. Warning, not error: baselines are beta.
        meta = _config.load_baseline_meta(baseline_path)
        if meta.get("profile") not in (None, "", profile):
            print(M("note_baseline_meta") % ("profile", meta.get("profile"), profile),
                  file=sys.stderr)
        rec_v = str(meta.get("tool_version") or "")
        cur_v = _pkg_version()
        if rec_v and cur_v != "unknown" and rec_v.split(".")[:2] != cur_v.split(".")[:2]:
            print(M("note_baseline_meta") % ("tool_version", rec_v, cur_v), file=sys.stderr)
        rec_thr = meta.get("threshold_hash")
        if rec_thr:
            import hashlib as _hl
            cur_thr = {"hard_min": hard_min, "body_min": body_min, "small_min": small_min,
                       "w6_sim": w6_sim, "w6_cluster": w6_cluster}
            cur_hash = _hl.sha1((",".join("%s=%r" % (k, cur_thr[k]) for k in sorted(cur_thr)))
                                .encode("utf-8")).hexdigest()[:12]
            if cur_hash != rec_thr:
                print(M("note_baseline_meta") % ("thresholds", rec_thr, cur_hash),
                      file=sys.stderr)
        # Artifact identity (0.8): a baseline written from one deck applied to a
        # different one still suppresses shared fingerprints; the file basename is the
        # identity signal that survives regeneration, so a mismatch is surfaced.
        rec_art = meta.get("artifact") or {}
        rec_name = rec_art.get("file_name")
        if rec_name and rec_name != os.path.basename(path):
            print(M("note_baseline_meta") % ("artifact", rec_name,
                                             os.path.basename(path)), file=sys.stderr)
        errors, s1 = _config.apply_baseline(errors, known)
        warns, s2 = _config.apply_baseline(warns, known)
        baseline_suppressed = s1 + s2
    # Profile exclusions were already not run at the engine stage (0.3.1). Only --skip is
    # filtered here; the applied skip is recorded in the JSON summary to leave a trace.
    profile_excl = PROFILES[profile]
    excluded = skip | profile_excl
    if skip:
        warns = [w for w in warns if w[1] not in skip]

    # Per-rule severity overrides from the config (policy-layer rules only; validated in
    # config.load_config). "off" drops the findings, "warning"/"error" move them between
    # the two lists. Applied before counting so summary/policy see the effective levels;
    # recorded in the summary so a demoted E2 is never invisible (0.8.x, external audit).
    if sev_over:
        moved_to_warn = [f for f in errors if sev_over.get(f.code) == "warning"]
        moved_to_err = [f for f in warns if sev_over.get(f.code) == "error"]
        errors = [f for f in errors
                  if sev_over.get(f.code) not in ("warning", "off")] + moved_to_err
        warns = [f for f in warns
                 if sev_over.get(f.code) not in ("error", "off")] + moved_to_warn

    policy = {"fail_on_warning": bool(fail_on_warning),
              "fail_incomplete": bool(fail_incomplete),
              "e2_no_exemptions": bool(e2_no_exemptions)}
    if a.delivery:
        policy["delivery"] = True
        # Partition once so every reporter uses the same effective severity.
        blockers, advisory = [], []
        for f in warns:
            (blockers if _delivery_blocker(f) else advisory).append(f)
        errors = errors + blockers
        warns = advisory

    schema = "2.0" if str(getattr(a, "schema", "1.0")) in ("2", "2.0") else "1.0"
    caps, abstentions = _capabilities_and_abstentions(warns, bool(a.render))
    # schema 2.0 invocation + rule accounting: skipped_codes mixed profile exclusion and
    # --skip, which mean different things to a consumer (0.7.1, external review section 5).
    invocation = {"profile": profile,
                  "policy": policy,
                  "config": cfg_path,
                  "thresholds": {"hard_min": hard_min, "body_min": body_min,
                                 "small_min": small_min, "w6_sim": w6_sim,
                                 "w6_cluster": w6_cluster}}
    rules_split = {"executed": sorted(ALL_CODES - excluded),
                   "profile_excluded": sorted(profile_excl),
                   "user_suppressed": sorted(skip)}
    fail = bool(errors or (fail_on_warning and warns) or (fail_incomplete and has_w18))
    summary = {"error_count": len(errors), "warn_count": len(warns),
               "pass": not fail,
               # The active failure policy travels with the verdict (0.6.1, external
               # review): identical counts can pass or fail depending on flags, and a
               # JSON consumer could not tell why. Gate on summary.pass.
               "policy": policy,
               "incomplete": has_w18,
               "profile": profile,
               "skipped_codes": sorted(excluded),
               "baseline_suppressed": baseline_suppressed,
               "config": cfg_path}   # always makes visible which config adjusted the gate
                                     # (trust boundary)
    if sev_over:
        summary["severity_overrides"] = dict(sorted(sev_over.items()))
    if a.delivery:
        summary["delivery_blockers"] = len(blockers)

    return {"errors": errors, "warns": warns, "ghost": ghost, "summary": summary,
            "fail": fail,
            "profile": profile, "profile_excl": profile_excl, "skip": skip,
            "cfg_path": cfg_path, "baseline_suppressed": baseline_suppressed,
            "baseline_path": baseline_path,
            "schema": schema, "capabilities": caps, "abstentions": abstentions,
            "invocation": invocation, "rules_split": rules_split}


def _expand_scan_paths(patterns):
    """Expands scan arguments: a directory recurses for .pptx files, a glob pattern is
    globbed, and anything else is taken as a literal file path.
    PowerPoint lock files (~$*.pptx) are excluded, and duplicates are removed while
    preserving order. Returns (files, per_pattern_counts): match counts are tracked per
    input so a typo'd second pattern cannot hide behind a first pattern that matched
    (0.6.1, external review P0: zero-match was only detected for the whole set)."""
    out = []
    counts = []
    for pat in patterns:
        n0 = len(out)
        if os.path.isdir(pat):
            for root, dirs, files in os.walk(pat):
                # os.walk's directory order is filesystem-dependent; sorting both lists
                # makes aggregate output deterministic across machines (0.6.0, external
                # review: matters for snapshot tests and CI diffs)
                dirs.sort()
                for fn in sorted(files):
                    if fn.lower().endswith(".pptx") and not fn.startswith("~$"):
                        out.append(os.path.join(root, fn))
        elif any(ch in pat for ch in "*?["):
            for p in sorted(glob.glob(pat, recursive=True)):
                if p.lower().endswith(".pptx") and not os.path.basename(p).startswith("~$"):
                    out.append(p)
        else:
            # A literal path counts as matched here; a missing file becomes a per-file
            # error entry downstream (visible, not silent)
            out.append(pat)
        counts.append((pat, len(out) - n0))
    seen, uniq = set(), []
    for p in out:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            uniq.append(p)
    return uniq, counts


def scan_main(argv=None):
    """`archforge scan PATHS...`: lints multiple files, directories, and globs in one run
    (0.5.0, for CI/pre-commit use). Per-file judgment goes through the same path as single
    mode (_lint_one). Batch failure semantics (0.6.0, external review P0): a broken or
    misconfigured file becomes a per-file "error" entry and the scan continues; it never
    aborts the batch or swallows the aggregate report. Exit is 1 if any file fails or
    errors. Zero matches is not a silent pass; it exits 2 (prevents a CI footgun)."""
    ap = argparse.ArgumentParser(prog="archforge scan", description=M("scan_desc"))
    ap.add_argument("paths", nargs="+", help=M("help_scan_paths"))
    ap.add_argument("--allow-empty-pattern", action="store_true",
                    help=M("help_allow_empty_pattern"))
    _add_common_flags(ap)
    # Flags exclusive to single-file mode are not supported: only defaults for _lint_one
    # compatibility are seeded here
    # (--render doesn't make sense in scan since the page render folder differs per deck)
    ap.set_defaults(render=None, write_baseline=None)
    a = ap.parse_args(argv)

    # Global usage errors are not per-file errors (0.6.1, external review): a bad CLI
    # flag must exit 2 up front, not degrade into N identical per-file entries.
    err = _validate_cli_globals(a)
    if err:
        print(err, file=sys.stderr)
        return 2

    files, pattern_counts = _expand_scan_paths(a.paths)
    empty = [pat for pat, n in pattern_counts if n == 0]
    if empty and not a.allow_empty_pattern:
        # One input matching nothing must not hide behind another that matched: a typo'd
        # glob or a broken build directory silently passing is the exact CI footgun the
        # whole-set zero check missed (0.6.1, external review P0)
        print(M("err_scan_pattern_empty") % "; ".join(empty), file=sys.stderr)
        return 2
    if not files:
        print(M("err_scan_none") % " ".join(a.paths), file=sys.stderr)
        return 2

    # A single CLI baseline applied across many decks is unsafe: fingerprints carry no
    # file identity, so a finding accepted in deck A would suppress the same finding in
    # deck B (0.6.0, external review P0). Per-deck baselines still work via each deck
    # folder's config file.
    if a.baseline and len(files) > 1:
        print(M("err_scan_baseline"), file=sys.stderr)
        return 2

    # A deck folder's config may set "lang"; without restoration it would leak into every
    # later file and, because messages render lazily, into the whole aggregate report
    # (0.6.0, external verification finding). The scan report renders in the language the
    # scan was invoked with; per-deck config lang is a single-file-mode feature.
    lang0 = get_lang()
    results = []   # (path, res_dict_or_None, usage_error_message_or_None)
    for path in files:
        try:
            res = _lint_one(path, a)
            results.append((path, res, None))
        except UsageError as e:
            print(str(e), file=sys.stderr)
            results.append((path, None, str(e)))
        finally:
            set_lang(lang0)

    ok = [(p, r) for (p, r, _e) in results if r is not None]
    errored = [(p, e) for (p, r, e) in results if r is None]
    failed = sum(1 for (_p, r) in ok if r["fail"]) + len(errored)

    if a.sarif:
        import json
        sarif_doc = _reporters.build_sarif_multi(
            [(p, r["errors"], r["warns"]) for (p, r) in ok])
        with open(a.sarif, "w", encoding="utf-8", newline="\n") as f:
            json.dump(sarif_doc, f, ensure_ascii=False, indent=2)

    if a.junit:
        junit_items = []
        for p, r, e in results:
            if r is None:
                junit_items.append((p, [], [], set(),
                                    {"fail_on_warning": False, "fail_incomplete": False}, e))
            else:
                junit_items.append((p, r["errors"], r["warns"],
                                    set(r["summary"]["skipped_codes"]),
                                    r["summary"]["policy"], None))
        with open(a.junit, "w", encoding="utf-8", newline="\n") as f:
            f.write(_reporters.build_junit_multi(junit_items))

    if a.html:
        _write_html_report(a.html, [(p, r, e, None) for p, r, e in results])

    if a.json:
        import json
        # The scan report is its own document type. Its root schema_version tracks the
        # per-file schema so a consumer that keys on the root does not misparse a v2 file
        # object under a v1 root (0.7.1, external review P0). file_schema_version names the
        # per-file shape explicitly.
        file_schema = "2.0" if str(getattr(a, "schema", "1.0")) in ("2", "2.0") else "1.0"
        root_schema = "scan-2.0" if file_schema == "2.0" else "scan-1.0"
        docs = []
        for p, r, e in results:
            if r is None:
                docs.append({"file": p, "status": "error", "error": e})
            else:
                doc = _reporters.build_json_doc(p, r["errors"], r["warns"], r["ghost"],
                                                r["summary"], schema=r["schema"],
                                                capabilities=r["capabilities"],
                                                abstentions=r["abstentions"],
                                                invocation=r["invocation"],
                                                rules_split=r["rules_split"])
                doc["status"] = "fail" if r["fail"] else "pass"
                docs.append(doc)
        agg = {"schema_version": root_schema,
               "kind": "scan-report",
               "file_schema_version": file_schema,
               "tool": {"name": "archforge", "version": _reporters._tool_version()},
               "lang": get_lang(),
               "scan": {"inputs": [{"pattern": pat, "matches": n}
                                   for pat, n in pattern_counts]},
               "files": docs,
               "summary": {"file_count": len(results), "failed_files": failed,
                           "error_files": len(errored),
                           "error_count": sum(len(r["errors"]) for (_p, r) in ok),
                           "warn_count": sum(len(r["warns"]) for (_p, r) in ok),
                           "pass": failed == 0,
                           "incomplete": any(r["summary"]["incomplete"] for (_p, r) in ok)}}
        if a.delivery:
            agg["summary"]["delivery_blockers"] = sum(r["summary"]["delivery_blockers"] for _, r in ok)
        print(json.dumps(agg, ensure_ascii=False, indent=2))
        return 1 if failed else 0

    for p, r, e in results:
        if r is None:
            print(M("scan_file_error") % (p, e))
            print()
            continue
        for line in _reporters.render_text(p, r["errors"], r["warns"], r["ghost"],
                                           r["profile"], r["profile_excl"], r["skip"],
                                           config_path=r["cfg_path"],
                                           baseline_suppressed=r["baseline_suppressed"],
                                           baseline_path=r["baseline_path"]):
            print(line)
        print()
    print(M("scan_summary") % (len(results), failed))
    return 1 if failed else 0


def rules_main(argv=None):
    """`archforge rules`: one line per rule so users can discover the gate set without
    opening the README (0.6.1, external review)."""
    ap = argparse.ArgumentParser(prog="archforge rules", description=M("rules_desc"))
    ap.add_argument("--json", action="store_true", help=M("help_json"))
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    a = ap.parse_args(argv)
    rows = []
    for code in sorted(ALL_CODES, key=lambda c: (c[0] != "E", int(c[1:]))):
        profiles = sorted(p for p, excl in PROFILES.items() if code not in excl)
        rows.append({"code": code, "severity": severity(code), "category": category(code),
                     "title": TITLES.get(code, code), "profiles": profiles})
    if a.json:
        import json
        print(json.dumps(rows, ensure_ascii=False, indent=2))
        return 0
    for r in rows:
        print("%-4s %-8s %-11s %s" % (r["code"], r["severity"], r["category"], r["title"]))
    return 0


def fix_main(argv=None):
    """`archforge fix deck.pptx -o fixed.pptx`: deterministic auto-fixes for the three
    mechanically safe rules (E1 a:ea font, E2 dash punctuation, E4 tracking). Everything
    that needs layout judgment stays find-only; re-lint after fixing."""
    ap = argparse.ArgumentParser(prog="archforge fix", description=M("fix_desc"))
    ap.add_argument("pptx")
    ap.add_argument("-o", "--output", required=True, metavar="PATH",
                    help=M("help_fix_output"))
    ap.add_argument("--rules", default="E1,E2,E4", metavar="CODES",
                    help=M("help_fix_rules"))
    ap.add_argument("--ea-font", default=None, metavar="FONT", help=M("help_fix_ea"))
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    a = ap.parse_args(argv)
    from . import fixes as _fixes
    rules = {c.strip().upper() for c in a.rules.split(",") if c.strip()}
    bad = sorted(rules - set(_fixes.FIXABLE))
    if bad:
        print(M("err_fix_rules") % (",".join(bad), ",".join(_fixes.FIXABLE)),
              file=sys.stderr)
        return 2
    if not os.path.exists(a.pptx):
        print(M("err_notfound") % a.pptx, file=sys.stderr)
        return 2
    err = _check_out_dir(a.output)
    if err:
        print(err, file=sys.stderr)
        return 2
    try:
        changes = _fixes.apply_fixes(a.pptx, a.output, rules=rules,
                                     ea_font=a.ea_font or _fixes.DEFAULT_EA)
    except Exception as e:
        print(M("err_open") % (a.pptx, e), file=sys.stderr)
        return 2
    for ch in changes:
        print("  FIX p%02d [%s] %s" % (ch["page"], ch["code"], ch["detail"]))
    print(M("fix_summary") % (len(changes), a.output))
    return 0


def baseline_main(argv=None):
    """`archforge baseline inspect PATH`: what a baseline actually suppresses, and under
    which recorded conditions (0.8, external review: baselines were opaque blobs)."""
    ap = argparse.ArgumentParser(prog="archforge baseline",
                                 description=M("baseline_desc"))
    ap.add_argument("action", choices=("inspect",))
    ap.add_argument("path")
    ap.add_argument("--json", action="store_true", help=M("help_json"))
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    a = ap.parse_args(argv)
    import json
    from collections import Counter
    try:
        with open(a.path, encoding="utf-8") as f:
            doc = json.load(f)
    except Exception as e:
        print(M("err_config") % ("baseline %s (%s)" % (a.path, e)), file=sys.stderr)
        return 2
    by_code = Counter()
    total = 0
    for e in doc.get("findings", []):
        by_code[e.get("code", "?")] += int(e.get("count", 1))
        total += int(e.get("count", 1))
    info = {"schema_version": doc.get("schema_version"),
            "tool_version": doc.get("tool_version"),
            "profile": doc.get("profile"),
            "lang": doc.get("lang"),
            "threshold_hash": doc.get("threshold_hash"),
            "artifact": doc.get("artifact"),
            "suppressed_total": total,
            "suppressed_by_code": dict(sorted(by_code.items()))}
    if a.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0
    print("baseline %s (schema %s, tool %s, profile %s)"
          % (a.path, info["schema_version"], info["tool_version"], info["profile"]))
    art = info["artifact"] or {}
    if art:
        print("  artifact: %s (sha256 %s)"
              % (art.get("file_name"), art.get("sha256_12")))
    print("  suppresses %d finding(s):" % total)
    for code, n in info["suppressed_by_code"].items():
        print("    %-4s x%d" % (code, n))
    if str(info["schema_version"]) != "3":
        print(M("err_config") % ("outdated baseline schema; regenerate"), file=sys.stderr)
        return 1
    return 0


def explain_main(argv=None):
    """`archforge explain CODE`: what a rule means, when it fires, and how to fix it,
    from the same fix guidance the agent skill pack teaches (0.6.1)."""
    ap = argparse.ArgumentParser(prog="archforge explain", description=M("explain_desc"))
    ap.add_argument("code")
    ap.add_argument("--json", action="store_true", help=M("help_json"))
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    a = ap.parse_args(argv)
    code = a.code.strip().upper()
    if code not in ALL_CODES:
        print(M("err_unknown_code") % code, file=sys.stderr)
        return 2
    profiles = sorted(p for p, excl in PROFILES.items() if code not in excl)
    doc = {"code": code, "severity": severity(code), "category": category(code),
           "title": TITLES.get(code, code), "profiles": profiles,
           "fix": M("fix_" + code.lower()),
           "help_uri": "https://github.com/Love-Ash/archforge/blob/main/docs/rules/%s.md" % code}
    if a.json:
        import json
        print(json.dumps(doc, ensure_ascii=False, indent=2))
        return 0
    print("%s  %s" % (code, doc["title"]))
    print("  severity: %s | category: %s | profiles: %s"
          % (doc["severity"], doc["category"], ",".join(profiles)))
    print("  fix: %s" % doc["fix"])
    print("  docs: %s" % doc["help_uri"])
    return 0


def demo_main(argv=None):
    """`archforge demo`: generates a deck seeded with defects and its corrected version, then
    lints them on the spot (0.5.0 onboarding).
    Serves as a first-run experience that shows, within 30 seconds of installing, exactly
    what the tool catches."""
    ap = argparse.ArgumentParser(prog="archforge demo", description=M("demo_desc"))
    ap.add_argument("--dir", default="archforge-demo", help=M("help_demo_dir"))
    ap.add_argument("--lang", default=None, choices=("ko", "en"), help=M("help_lang"))
    a = ap.parse_args(argv)
    try:
        from . import demo as _demo
    except ImportError:
        import demo as _demo
    os.makedirs(a.dir, exist_ok=True)
    broken = os.path.join(a.dir, "broken.pptx")
    fixed = os.path.join(a.dir, "fixed.pptx")
    # Deck text also follows the report language (an English user gets an English demo deck,
    # 0.5.0)
    deck_lang = get_lang() if get_lang() in ("ko", "en") else "en"
    _demo.build_broken(broken, lang=deck_lang)
    _demo.build_fixed(fixed, lang=deck_lang)
    print(M("demo_built") % a.dir)
    print()
    rc = 0
    for path in (broken, fixed):
        errors, warns = lint(path, profile="full")
        for line in _reporters.render_text(path, errors, warns, None,
                                           "full", PROFILES["full"], set()):
            print(line)
        print()
        if path == fixed and (errors or warns):
            rc = 1   # the corrected version must always be clean (a contract pinned by tests)
    print(M("demo_next") % broken)
    return rc


if __name__ == "__main__":   # `python -m archforge.cli`, and the standalone path the
    main()                   # ImportError fallback above claims
