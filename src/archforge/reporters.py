# -*- coding: utf-8 -*-
"""Reporters (0.4.0): render a findings list as text/JSON/SARIF. Language is decided here
(findings are locale-neutral: the check/presentation split from the third external
review)."""
from typing import Dict, List, Optional

try:
    from .messages import M, get_lang
    from .rules import RULES, TITLES, severity
except ImportError:
    from messages import M, get_lang
    from rules import RULES, TITLES, severity


def _tool_version() -> str:
    if not __package__:
        return "unknown"
    from . import __version__
    return __version__


def build_json_doc(path: str, errors: List, warns: List, ghost, summary: Dict,
                   schema: str = "1.0", capabilities: Optional[Dict] = None,
                   abstentions: Optional[List] = None,
                   invocation: Optional[Dict] = None,
                   rules_split: Optional[Dict] = None) -> Dict:
    """schema "1.0" (default, stable through 1.x): split errors[]/warnings[], no per-item
    severity. schema "2.0" (0.7, opt-in via --schema 2): a single findings[] array with
    severity and structured `data` on each item, plus `capabilities`, structured
    `abstentions[]`, an `invocation` block (profile/policy/config/thresholds), and a
    `rules` split (executed / profile_excluded / user_suppressed) so a consumer can tell
    why a rule produced nothing (0.7.1). Both shapes carry the same verdict."""
    # Canvas dimensions travel with the report (#14): bbox is useless for planning a
    # W16 move without knowing how big the canvas is, and the HTML reporter already
    # reads this exact value. None (unreadable package) is omitted, not guessed.
    try:
        from .ooxml import canvas_size_in
    except ImportError:   # standalone execution
        from ooxml import canvas_size_in
    cv = canvas_size_in(path)
    canvas = {"width_in": cv[0], "height_in": cv[1]} if cv else None
    if schema == "2.0":
        findings = ([f.to_dict("2.0", severity_override="error") for f in errors] +
                    [f.to_dict("2.0", severity_override="warning") for f in warns])
        return {
            "schema_version": "2.0",
            "tool": {"name": "archforge", "version": _tool_version()},
            "target_renderer": "powerpoint-windows",
            "canvas": canvas,
            "file": path,
            "lang": get_lang(),
            "invocation": invocation or {},
            "rules": rules_split or {},
            "findings": findings,
            "capabilities": capabilities or {},
            "abstentions": abstentions or [],
            "ghost": [{"page": si, "title": t} for si, t in (ghost or [])],
            "summary": summary,
        }
    return {
        "schema_version": "1.0",
        "tool": {"name": "archforge", "version": _tool_version()},
        "target_renderer": "powerpoint-windows",
        "canvas": canvas,
        "file": path,
        "lang": get_lang(),
        "errors": [f.to_dict() for f in errors],
        "warnings": [f.to_dict() for f in warns],
        "ghost": [{"page": si, "title": t} for si, t in (ghost or [])],
        "summary": summary,
    }


def render_text(path: str, errors: List, warns: List, ghost,
                profile: str, profile_excl, skip,
                config_path: Optional[str] = None,
                baseline_suppressed: int = 0,
                baseline_path: Optional[str] = None) -> List[str]:
    lines = ["=== ARCHFORGE LINT: %s ===" % path]
    if ghost:
        lines.append(M("ghost_header"))
        for si, txt in ghost:
            lines.append("  p%02d  %s" % (si, txt[:60]))
    if not errors and not warns:
        lines.append("clean: ERROR 0, WARN 0")
    # Same-cause rollup (#14): a real deck produced 91 errors of which 80 were E1 with the
    # identical font token, and a flat list buries "one font choice is wrong" under its own
    # evidence. When a code fires 4+ times, one header line states the count and, if a
    # single detail token dominates, the shared cause. The per-finding lines stay: the
    # rollup is a table of contents, not a replacement, and the JSON stays flat because
    # machine consumers group for themselves.
    import re as _re
    from collections import Counter as _Counter
    by_code = _Counter(f.code for f in errors + warns)
    rollup = []
    for code, n in sorted(by_code.items(), key=lambda kv: -kv[1]):
        if n < 4:
            continue
        tokens = _Counter()
        for f in errors + warns:
            if f.code == code:
                m = _re.search(r"(\w+='[^']*')", f.detail or "")
                if m:
                    tokens[m.group(1)] += 1
        top = tokens.most_common(1)
        if top and top[0][1] >= max(3, n // 2):
            rollup.append(M("rollup_line_cause") % (code, n, top[0][0], top[0][1]))
        else:
            rollup.append(M("rollup_line") % (code, n))
    if rollup:
        lines.append(M("rollup_header"))
        lines.extend("  " + r for r in rollup)
    for f in errors:
        lines.append("  ERROR p%02d [%s] %s | %s" % (f.page, f.code, f.message, f.detail))
    for f in warns:
        lines.append("  WARN  p%02d [%s] %s | %s" % (f.page, f.code, f.message, f.detail))
    if profile != "full":
        lines.append(M("profile_applied") % (profile, ",".join(sorted(profile_excl))))
    if skip:
        lines.append(M("skip_applied") % ",".join(sorted(skip)))
    if config_path:
        # Trust-boundary visibility (fourth review): always show which config file
        # adjusted the gate
        lines.append(M("config_applied") % config_path)
    if baseline_suppressed:
        # Fixes baseline suppression being entirely invisible in human-facing output and
        # misread as 'clean'
        lines.append(M("baseline_applied") % (baseline_suppressed, baseline_path or ""))
    lines.append("--- ERROR %d, WARN %d ---" % (len(errors), len(warns)))
    return lines


def _junit_sanitize(s):
    return "".join(ch for ch in s if ch == "\t" or ch == "\n" or ord(ch) >= 0x20)


def build_junit_multi(items: List) -> str:
    """JUnit XML for CI systems that consume test reports (Jenkins, GitLab, ...).

    items = [(path, errors, warns, excluded_codes, policy, usage_error)], one testsuite
    per file, where policy = {"fail_on_warning": bool, "fail_incomplete": bool}. The
    honest mapping (issue #2 design discussion): a testcase is a RULE THAT RAN, so
    "tests" means "checks executed". ERROR findings map to <failure>; WARN findings fail
    only under fail_on_warning and otherwise land in <system-out> (JUnit <skipped> means
    "not run", so it is reserved for rules excluded by the active profile/--skip). W18 is
    a <failure> when fail_incomplete is set, so the JUnit verdict matches the CLI exit
    code instead of a suite reading green while the run exited 1 (0.7.1, external review
    P0). A file that could not be checked at all becomes a single <error> testcase."""
    import xml.etree.ElementTree as ET
    from .rules import ALL_CODES, TITLES

    def _order(c):
        return (c[0] != "E", int(c[1:]))

    root = ET.Element("testsuites", name="archforge")
    total = failures = errors_n = skipped_n = 0
    for path, errs, warns, excluded, policy, usage_error in items:
        if isinstance(policy, bool):   # back-compat: a bare warn_fail flag
            policy = {"fail_on_warning": policy, "fail_incomplete": False}
        warn_fail = policy.get("fail_on_warning", False)
        fail_incomplete = policy.get("fail_incomplete", False)
        suite = ET.SubElement(root, "testsuite", name=path)
        if usage_error is not None:
            case = ET.SubElement(suite, "testcase", classname=path, name="usage")
            err = ET.SubElement(case, "error", message=_junit_sanitize(usage_error))
            err.text = _junit_sanitize(usage_error)
            suite.set("tests", "1")
            suite.set("errors", "1")
            suite.set("failures", "0")
            suite.set("skipped", "0")
            total += 1
            errors_n += 1
            continue
        by_code: Dict[str, List] = {}
        err_ids = {id(f) for f in errs}   # effective severity = list membership
                                          # (severity overrides can demote E2, 0.8.x)
        for f in list(errs) + list(warns):
            by_code.setdefault(f.code, []).append(f)
        s_tests = s_fail = s_skip = 0
        for code in sorted(ALL_CODES, key=_order):
            case = ET.SubElement(suite, "testcase", classname=path,
                                 name="%s %s" % (code, TITLES.get(code, code)))
            s_tests += 1
            if code in excluded:
                ET.SubElement(case, "skipped",
                              message="excluded by the active profile or --skip")
                s_skip += 1
                continue
            hits = by_code.get(code, [])
            if not hits:
                continue
            # One W15 case can contain both a blocking collision and an intentional layer.
            failures_for_rule, notes = [], []
            for f in hits:
                line = _junit_sanitize("p%02d %s | %s" % (f.page, f.message, f.detail))
                if id(f) in err_ids or warn_fail or (code == "W18" and fail_incomplete):
                    failures_for_rule.append(line)
                else:
                    notes.append(line)
            if failures_for_rule:
                fail = ET.SubElement(case, "failure",
                                     message="%d finding(s)" % len(failures_for_rule))
                fail.text = "\n".join(failures_for_rule)
                s_fail += 1
            if notes:
                out = ET.SubElement(case, "system-out")
                out.text = "\n".join(notes)
        suite.set("tests", str(s_tests))
        suite.set("failures", str(s_fail))
        suite.set("errors", "0")
        suite.set("skipped", str(s_skip))
        total += s_tests
        failures += s_fail
        skipped_n += s_skip
    root.set("tests", str(total))
    root.set("failures", str(failures))
    root.set("errors", str(errors_n))
    root.set("skipped", str(skipped_n))
    return '<?xml version="1.0" encoding="utf-8"?>\n' + ET.tostring(root, encoding="unicode")


def _esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


_HTML_CSS = """
body{font-family:ui-sans-serif,system-ui,'Segoe UI',sans-serif;margin:0;
     background:#fafafa;color:#1a1d21}
header{padding:20px 28px;border-bottom:1px solid #d9dee4;background:#fff}
h1{font-size:17px;margin:0 0 6px;font-weight:600}
.meta{font-size:12.5px;color:#5b6570}
.chip{display:inline-block;padding:1px 9px;border-radius:10px;font-size:12px;
      font-weight:600;margin-left:8px;border:1px solid}
.pass{color:#1d7a4f;border-color:#1d7a4f}.fail{color:#b3261e;border-color:#b3261e}
main{padding:20px 28px;max-width:1200px}
.slide{display:flex;gap:18px;margin:0 0 22px;padding:16px;background:#fff;
       border:1px solid #d9dee4;border-radius:6px;align-items:flex-start}
.canvas{flex:0 0 auto}
svg{border:1px solid #c9cfd6;background:#fff;display:block}
.flist{flex:1;min-width:0;font-size:13px}
.flist h3{font-size:13px;margin:0 0 8px;color:#5b6570;font-weight:600}
.f{margin:0 0 7px;padding-left:9px;border-left:3px solid}
.f.err{border-color:#b3261e}.f.warn{border-color:#b8860b}
.f code{font-weight:700;font-family:ui-monospace,Consolas,monospace;font-size:12px}
.f .d{color:#5b6570;font-size:12px}
footer{padding:14px 28px;font-size:12px;color:#5b6570;border-top:1px solid #d9dee4}
.thumb{max-width:420px;display:block;border:1px solid #c9cfd6;margin-bottom:6px}
"""


def build_html_multi(items: List) -> str:
    """Annotated visual report as ONE self-contained static HTML file (issue #4, taken
    one step past the original static-list scope). Per slide: a wireframe SVG drawn
    from the shape geometry with finding bboxes overlaid and colored by effective
    severity; when the caller supplies render thumbnails they are embedded (base64)
    above the wireframe. No external requests of any kind.

    items = [(path, errors, warns, summary, wireframe, thumbs, usage_error)] where
    wireframe = lint.collect_wireframe(path) and thumbs = {page: jpeg_bytes} or {}."""
    import base64
    parts = []
    total_err = total_warn = 0
    for path, errors, warns, summary, wf, thumbs, usage_error in items:
        if usage_error is not None:
            parts.append('<main><div class="slide"><div class="flist">'
                         '<h3>%s</h3><p class="f err">could not check: %s</p>'
                         '</div></div></main>' % (_esc(path), _esc(usage_error)))
            continue
        total_err += len(errors)
        total_warn += len(warns)
        err_ids = {id(f) for f in errors}
        by_page: Dict[int, List] = {}
        for f in list(errors) + list(warns):
            by_page.setdefault(f.page, []).append(f)
        sw, sh = wf["sw"], wf["sh"]
        scale = 420.0 / sw
        body = ['<main>']
        ok = summary.get("pass")
        body.append('<header style="padding:0 0 14px;border:0;background:none">'
                    '<h1>%s <span class="chip %s">%s</span></h1>'
                    '<div class="meta">ERROR %d &middot; WARN %d &middot; profile %s'
                    '%s</div></header>'
                    % (_esc(path), "pass" if ok else "fail",
                       "PASS" if ok else "FAIL",
                       summary.get("error_count", 0), summary.get("warn_count", 0),
                       _esc(summary.get("profile", "")),
                       " &middot; INCOMPLETE" if summary.get("incomplete") else ""))
        for si, shapes in enumerate(wf["slides"], 1):
            findings = by_page.get(si, [])
            svg = ['<svg width="420" height="%d" viewBox="0 0 %f %f">'
                   % (int(sh * scale), sw, sh)]
            for s in shapes:
                color = {"picture": "#8fa6bd", "text": "#b9c2cc"}.get(s["kind"], "#d5dae0")
                svg.append('<rect x="%f" y="%f" width="%f" height="%f" fill="none" '
                           'stroke="%s" stroke-width="0.03"/>'
                           % (s["x"], s["y"], s["w"], s["h"], color))
            for f in findings:
                bbox = (f.loc or {}).get("bbox")
                if not bbox:
                    continue
                is_err = id(f) in err_ids
                c = "#b3261e" if is_err else "#b8860b"
                svg.append('<rect x="%f" y="%f" width="%f" height="%f" fill="%s" '
                           'fill-opacity="0.12" stroke="%s" stroke-width="0.045"/>'
                           % (bbox[0], bbox[1], bbox[2], bbox[3], c, c))
                svg.append('<text x="%f" y="%f" font-size="0.28" fill="%s" '
                           'font-family="monospace" font-weight="bold">%s</text>'
                           % (bbox[0] + 0.06, max(bbox[1] - 0.08, 0.25), c, f.code))
                rel = (f.loc or {}).get("related", {})
                rbox = rel.get("bbox") if isinstance(rel, dict) else None
                if rbox:
                    svg.append('<rect x="%f" y="%f" width="%f" height="%f" fill="none" '
                               'stroke="%s" stroke-width="0.03" '
                               'stroke-dasharray="0.09,0.06"/>'
                               % (rbox[0], rbox[1], rbox[2], rbox[3], c))
            svg.append('</svg>')
            flist = ['<div class="flist"><h3>slide %d</h3>' % si]
            for f in findings:
                is_err = id(f) in err_ids
                flist.append('<p class="f %s"><code>%s</code> %s'
                             '<br><span class="d">%s</span></p>'
                             % ("err" if is_err else "warn", _esc(f.code),
                                _esc(f.message), _esc(f.detail)))
            if not findings:
                flist.append('<p class="f" style="border-color:#1d7a4f">clean</p>')
            flist.append('</div>')
            thumb = ""
            if thumbs.get(si):
                thumb = ('<img class="thumb" alt="slide %d render" '
                         'src="data:image/jpeg;base64,%s">'
                         % (si, base64.b64encode(thumbs[si]).decode("ascii")))
            body.append('<div class="slide"><div class="canvas">%s%s</div>%s</div>'
                        % (thumb, "".join(svg), "".join(flist)))
        deck_level = by_page.get(0, [])
        if deck_level:
            flist = ['<div class="slide"><div class="flist"><h3>deck-level</h3>']
            for f in deck_level:
                is_err = id(f) in err_ids
                flist.append('<p class="f %s"><code>%s</code> %s'
                             '<br><span class="d">%s</span></p>'
                             % ("err" if is_err else "warn", _esc(f.code),
                                _esc(f.message), _esc(f.detail)))
            flist.append('</div></div>')
            body.append("".join(flist))
        body.append('</main>')
        parts.append("".join(body))
    return ("<!DOCTYPE html><html><head><meta charset=\"utf-8\">"
            "<title>archforge report</title><style>%s</style></head><body>"
            "%s<footer>archforge %s &middot; wireframes are drawn from the file's "
            "geometry; boxes are the linter's own finding locations. Verify WARNs on a "
            "real render.</footer></body></html>"
            % (_HTML_CSS, "".join(parts), _tool_version()))


def build_sarif(path: str, errors: List, warns: List) -> Dict:
    """Minimal valid SARIF 2.1.0 document (a shape GitHub code scanning accepts)."""
    return build_sarif_multi([(path, errors, warns)])


def build_sarif_multi(items: List) -> Dict:
    """items = [(path, errors, warns), ...]. When there are multiple files, merges them
    into one run with a per-file artifactLocation (scan mode, 0.5.0)."""
    rules_meta = []
    used = sorted({f.code for (_p, errs, ws) in items for f in list(errs) + list(ws)})
    for code in used:
        sev, cat, _msg_id = RULES.get(code, ("warning", "unknown", None))
        # Static titles, not parameterized finding templates: a rule shortDescription
        # with raw %.1fpt placeholders leaked into code-scanning UIs (0.6.0, external
        # review)
        rules_meta.append({
            "id": code,
            "shortDescription": {"text": TITLES.get(code, code)},
            "helpUri": "https://github.com/Love-Ash/archforge/blob/main/docs/rules/%s.md" % code,
            "defaultConfiguration": {"level": "error" if sev == "error" else "warning"},
            "properties": {"category": cat},
        })
    results = []
    for path, errors, warns in items:
        err_ids = {id(f) for f in errors}   # effective severity = list membership
        for f in list(errors) + list(warns):
            res = {
                "ruleId": f.code,
                "level": "error" if id(f) in err_ids else "warning",
                "message": {"text": "%s | %s" % (f.message, f.detail) if f.detail else f.message},
                "locations": [{
                    "physicalLocation": {
                        "artifactLocation": {"uri": path.replace("\\", "/")},
                    },
                    "logicalLocations": [{"name": "slide %d" % f.page, "kind": "module"}],
                }],
                # The cross-run identity matches the baseline v3 fingerprint (structural,
                # location-aware) so GitHub code scanning and the baseline agree on when a
                # finding is "the same" instead of diverging (0.7.1, external review). The
                # v2 content-only fingerprint stays alongside for one release for tools
                # that pinned it.
                "partialFingerprints": {"archforgeFinding/v3": f.structural_fp(),
                                        "archforgeFinding/v2": f.fingerprint()},
            }
            props = {}
            if f.loc:
                props["target"] = f.loc
            data = f.data()
            if data:
                props["data"] = data
            if props:
                res["properties"] = props
            # Pair findings (W15 overlap, W17 straddle) carry the counterpart in loc.related;
            # surface it via the SARIF-standard relatedLocations, not only properties
            # (0.7.1, external review, section 10).
            rel = (f.loc or {}).get("related")
            if isinstance(rel, dict) and rel:
                phys = {"artifactLocation": {"uri": path.replace("\\", "/")}}
                bbox = rel.get("bbox")
                res["relatedLocations"] = [{
                    "physicalLocation": phys,
                    "message": {"text": "related shape %s" % (rel.get("shape_name")
                                                              or rel.get("shape_id") or "")},
                    "logicalLocations": [{"name": "slide %d" % f.page, "kind": "module"}],
                }]
                if bbox:
                    res["relatedLocations"][0]["properties"] = {"bbox": bbox}
            results.append(res)
    return {
        "$schema": "https://raw.githubusercontent.com/oasis-tcs/sarif-spec/master/Schemata/sarif-schema-2.1.0.json",
        "version": "2.1.0",
        "runs": [{
            "tool": {"driver": {"name": "archforge", "version": _tool_version(),
                                "informationUri": "https://github.com/Love-Ash/archforge",
                                "rules": rules_meta}},
            "results": results,
        }],
    }
