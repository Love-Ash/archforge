# -*- coding: utf-8 -*-
"""Deck-structure and style rules (W6-W14, render) (split from test_lint.py, 0.8.x)."""
from helpers import *   # noqa: F401,F403
from helpers import (_by, _add_fld, _repo_root, _require_repo_file,
                     patch_theme_fonts)   # noqa: F401


def test_w6_page_numbers_survive_token_failure(tmp_path, monkeypatch):
    """sigs double-append regression (adversarial panel confirmed): even if
    _fill_tokens dies, the sigs positions don't shift, so W6 page numbers point to
    the actual slide number."""
    def boom(slide, sw, sh):
        raise RuntimeError("token fail")
    monkeypatch.setattr(jl, "_fill_tokens", boom)
    p = new_prs()
    for i in range(6):
        s = add_slide(p)
        tb(s, 1, 0.8, 8, 0.6, "Title block %d" % i, font="Wanted Sans", size=24)
        tb(s, 1, 2.0, 6, 2.5, "Body block", font="Wanted Sans", size=12)
        tb(s, 8, 2.0, 4, 2.5, "Side block", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    w6 = by_code(warns, "W6")
    assert w6, warns
    pages = [int(m) for m in re.findall(r"p(\d+)", w6[0][2])]
    assert pages and max(pages) <= 6, w6   # in the days of double-append, p7-p11 used to show up
    # 0.2.1: token-collection failure is also surfaced as W18 (guard wiring extended everywhere)
    assert any("w10_tokens" in d for (_si, m, d) in by_code(warns, "W18")), warns

def test_w6_layout_clones(tmp_path):
    p = new_prs()
    for i in range(6):
        s = add_slide(p)
        tb(s, 1, 0.8, 8, 0.6, "Title block %d" % i, font="Wanted Sans", size=24)
        tb(s, 1, 2.0, 6, 2.5, "Body block", font="Wanted Sans", size=12)
        tb(s, 8, 2.0, 4, 2.5, "Side block", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W6" in codes(warns)

def test_w6_tunables_suppress(tmp_path):
    """W6 tunable: raising the cluster threshold makes the same deck pass (an
    intentional relief knob for template houses)."""
    p = new_prs()
    for i in range(6):
        s = add_slide(p)
        tb(s, 1, 0.8, 8, 0.6, "Title block %d" % i, font="Wanted Sans", size=24)
        tb(s, 1, 2.0, 6, 2.5, "Body block", font="Wanted Sans", size=12)
        tb(s, 8, 2.0, 4, 2.5, "Side block", font="Wanted Sans", size=12)
    path = save(p, tmp_path, "fx.pptx")
    _e, warns = lint_full(path, w6_min_cluster=10)
    assert "W6" not in codes(warns)
    # an exact clone has cosine exactly 1.00, so the sim threshold must be set to 1.0 to exclude it (confirms the parameter passes through)
    _e, warns = lint_full(path, w6_sim=1.0)
    assert "W6" not in codes(warns)

def test_w7_low_contrast_needs_render(tmp_path):
    from PIL import Image
    img = os.path.join(str(tmp_path), "bg.jpg")
    Image.new("RGB", (1536, 864), (240, 240, 240)).save(img)
    p = new_prs()
    s = add_slide(p)
    s.shapes.add_picture(img, 0, 0, Inches(13.333), Inches(7.5))
    tb(s, 2, 3, 9, 1, "white on white low contrast", font="Wanted Sans", size=40, color="F5F5F5")
    path = save(p, tmp_path, "fx.pptx")
    pages = os.path.join(str(tmp_path), "pages")
    os.makedirs(pages)
    Image.new("RGB", (1600, 900), (240, 240, 240)).save(os.path.join(pages, "p01.png"))
    _e, warns = lint_full(path, render_dir=pages)
    assert "W7" in codes(warns)

def test_render_on_textonly_deck_no_crash(tmp_path):
    """Linting a text-only deck with not a single image via --render must not crash.
    Regression: back when glob existed only as a local import inside
    contrast_check, glob.glob in the render_png_hits==0 branch died with a
    NameError, which got mislabeled as "could not open pptx" (2026-07-04)."""
    p = new_prs()
    s = add_slide(p)
    tb(s, 1, 0.8, 9, 0.8, "제목만 있는 페이지", font="Wanted Sans", size=28)
    tb(s, 1, 2.2, 10, 3, "본문 텍스트, 이미지는 없다.", font="Wanted Sans", size=13)
    pages = os.path.join(str(tmp_path), "pages")
    os.makedirs(pages)
    from PIL import Image
    Image.new("RGB", (1600, 900), (240, 240, 240)).save(os.path.join(pages, "slide-1.png"))  # a name that breaks the convention
    errors, warns = lint_full(save(p, tmp_path, "fx.pptx"), render_dir=pages)  # fails if NameError occurs
    assert isinstance(errors, list) and isinstance(warns, list)

def test_w9_accent_vbars(tmp_path):
    p = new_prs()
    s = add_slide(p)
    for i in range(4):
        y = 1.5 + i * 1.1
        vconn(s, 5.0, y, y + 0.65, "E6A94E")
        tb(s, 5.2, y, 5.5, 0.6, "callout item %d body" % i, font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W9" in codes(warns)

def test_w10_diagram_clone_marks(tmp_path):
    p = new_prs()
    for _ in range(2):
        s = add_slide(p)
        rect(s, 2.0, 2.0, 8.0, 3.0, "2E3540")
        for i in range(9):
            rect(s, 2.5 + i * 0.8, 3.0, 0.18, 0.18, "5B6470")
        tb(s, 1, 0.8, 8, 0.6, "diagram page", font="Wanted Sans", size=20)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W10" in codes(warns)

def test_w11_ai_copy(tmp_path):
    p = new_prs()
    s = add_slide(p)
    tb(s, 1, 1, 10, 0.8, "오늘날 급변하는 시장 환경에서", font="Wanted Sans", size=24)
    s = add_slide(p)
    tb(s, 1, 1, 10, 0.8, "두 사업의 시너지 효과를 극대화", font="Wanted Sans", size=14)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    w11 = by_code(warns, "W11")
    assert any("도입부" in m for (_si, m, _d) in w11)   # the opening-cliche variant
    assert any("상투어" in m for (_si, m, _d) in w11)   # the buzzword variant

def test_w12_footer_baseline(tmp_path):
    p = new_prs()
    s = add_slide(p)
    tb(s, 1, 3, 8, 1, "Cover page", font="Wanted Sans", size=30)
    for i in range(6):
        s = add_slide(p)
        tb(s, 1, 1, 8, 0.6, "Content %d" % i, font="Wanted Sans", size=20)
        fy = 7.05 if i == 3 else 6.9
        tb(s, 1, fy, 5, 0.3, "footer text", font="Wanted Sans", size=8)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W12" in codes(warns)

def test_w13_native_effects(tmp_path):
    p = new_prs()
    s = add_slide(p)
    for i in range(2):
        sp = rect(s, 1 + i * 3, 2, 2, 1.2, "2E3540")
        spPr = sp._element.spPr
        eff = spPr.makeelement(qn("a:effectLst"), {})
        sh = spPr.makeelement(qn("a:outerShdw"), {"blurRad": "40000", "dist": "20000"})
        eff.append(sh)
        spPr.append(eff)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W13" in codes(warns)

def test_w14_nominal_titles_and_ghost(tmp_path):
    p = new_prs()
    for t in ("시장 현황", "경쟁 구도 분석", "제품 라인업 개요", "사업 확장 전략",
              "재무 운용 계획", "향후 추진 방안"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "본문 내용", font="Wanted Sans", size=12)
    ghost = []
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"), ghost=ghost)
    assert "W14" in codes(warns)
    assert len(ghost) == 6

def test_w14_numeric_claim_titles_pass(tmp_path):
    """A number+unit title is a claim even when it ends in a noun: W14 must not
    false-fire (mitigates genre bias)."""
    p = new_prs()
    for t in ("매출 3배 성장", "점유율 42% 달성", "비용 120억 절감", "가입자 500만 돌파",
              "마진 8pp 개선", "리텐션 2x 향상"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "본문 내용", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" not in codes(warns), by_code(warns, "W14")

def test_w14_en_nominal_titles_fire(tmp_path):
    """English noun-phrase titles across pages: W14 fires under the full profile."""
    p = new_prs()
    for t in ("Market Overview", "Competitive Analysis", "Product Lineup",
              "Expansion Strategy", "Financial Plan", "Next Steps Summary"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "Supporting body copy", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" in codes(warns)

def test_w14_en_action_titles_pass(tmp_path):
    """English titles with a finite verb or number+unit are claims: W14 stays silent."""
    p = new_prs()
    for t in ("Market grows 18% on subscriptions", "Revenue reaches $12 million",
              "Costs fall 8pp year over year", "Retention improves 2x",
              "Margin expands after price cuts", "Pipeline adds 40% coverage"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "Supporting body copy", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" not in codes(warns), by_code(warns, "W14")

def test_w14_ko_noun_finals_are_not_sentence_endings(tmp_path):
    """개요 / 투자 / 사용자 / 게임 end in syllables that also end a Korean sentence.
    Reading them as predicates made W14 silent on a deck of pure noun phrases (#10)."""
    p = new_prs()
    for t in ("제품 개요", "사업 개요", "해외 투자", "핵심 사용자", "모바일 게임",
              "시장 현황"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "본문 내용", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" in codes(warns)

def test_w14_ko_real_predicates_still_pass(tmp_path):
    """The mirror of the above, and the guard that matters most: subtracting the noun
    collisions may not start reading declarative, polite, propositive or interrogative
    endings as noun phrases, because that error fires on a deck of real claims."""
    p = new_prs()
    for t in ("매출이 전년 대비 늘었다", "성장세가 꺾였어요", "비용을 줄이자",
              "점유율이 3분기에 반등했다", "이것이 최선인가", "지금 진입해야 한다"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "본문 내용", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" not in codes(warns), by_code(warns, "W14")

def test_w14_ko_structural_titles_are_not_eligible(tmp_path):
    """Cover, divider and closing slides are not the deck's argument. Counting the three
    structural titles here would put five noun phrases in the pool and fire; excluding
    them leaves two, under the three-title minimum."""
    p = new_prs()
    for t in ("질의응답", "참고 문헌", "회사 소개", "시장 현황", "매출 추이"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "본문 내용", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" not in codes(warns), by_code(warns, "W14")


def test_w14_en_verb_only_action_titles_pass(tmp_path):
    """Verb-allowlist branch alone (no digits) keeps W14 silent."""
    p = new_prs()
    for title in (
        "Margin expands after price cuts",
        "Pipeline grows after relaunch",
        "Retention improves after redesign",
        "Demand accelerates after launch",
        "Costs fall on lower freight",
        "Share gains after expansion",
    ):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, title, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "Supporting body copy", font="Wanted Sans", size=12)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" not in codes(warns), by_code(warns, "W14")


def test_w14_en_known_structural_titles_excluded(tmp_path):
    """Generic structural English titles (agenda/appendix/…) are not W14-eligible."""
    p = new_prs()
    for title in ("Agenda", "Appendix", "Thank you", "Introduction", "Overview", "References"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, title, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "Readable body text at normal size.", font="Wanted Sans", size=13)
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"))
    assert "W14" not in codes(warns), by_code(warns, "W14")

def test_profile_editorial_drops_w14_en(tmp_path):
    """Editorial profile skips W14 for English nominal decks (same gate as Korean)."""
    p = new_prs()
    for t in ("Market Overview", "Competitive Analysis", "Product Lineup",
              "Expansion Strategy", "Financial Plan", "Next Steps Summary"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "Supporting body copy", font="Wanted Sans", size=12)
    path = save(p, tmp_path, "fx.pptx")
    doc = json.loads(run_cli([path, "--json", "--profile", "editorial"]).stdout)
    assert not any(w["code"] == "W14" for w in doc["warnings"])


# ---------------------------------------------------------------- geometry gates

def test_cli_text_output_and_ghost(tmp_path):
    """Human-readable text output + the --ghost section (untested in the old version)."""
    p = new_prs()
    s = add_slide(p)
    tb(s, 1, 0.8, 9, 0.8, "고스트 타이틀 페이지", font="Wanted Sans", size=26)
    tb(s, 1, 2, 5, 0.5, "모노 폴백 한글", font="IBM Plex Mono", size=12)
    path = save(p, tmp_path, "fx.pptx")
    r = run_cli([path, "--ghost"])
    assert r.returncode == 1
    assert "=== ARCHFORGE LINT" in r.stdout
    assert "ghost deck" in r.stdout and "고스트 타이틀" in r.stdout
    assert "ERROR p01 [E1]" in r.stdout
    assert re.search(r"--- ERROR \d+, WARN \d+ ---", r.stdout)

def test_title_flood_regression(tmp_path):
    """Pins the regression where the defaultTextStyle fallback 18pt got collected as
    a title candidate, flooding ghost/W14 (second external re-review confirmed).
    A deck with only size-unspecified body text must have an empty ghost."""
    p = new_prs()
    s = add_slide(p)
    for i, txt in enumerate(("본문 첫 문장입니다", "본문 둘째 문장입니다", "표 안 텍스트 셋째")):
        tb(s, 1, 1 + i, 8, 0.5, txt, font="Wanted Sans", no_size=True)
    ghost = []
    _e, warns = lint_full(save(p, tmp_path, "fx.pptx"), ghost=ghost)
    assert ghost == [], ghost
    assert "W14" not in codes(warns)

def test_title_own_lststyle_not_flooded(tmp_path):
    """Body prose in a shape's own lstStyle 20pt is not swept into ghost (closes a
    case reproduced measured by the third panel). Title eligibility = an explicit
    size or a title-family placeholder."""
    p = new_prs()
    s = add_slide(p)
    box = tb(s, 1, 1, 9, 0.6, "이것은 본문 카피 문장입니다 절대 제목이 아닙니다",
             font="Wanted Sans", no_size=True)
    txBody = box.text_frame._txBody
    lst = txBody.makeelement(qn("a:lstStyle"), {})
    lvl1 = lst.makeelement(qn("a:lvl1pPr"), {})
    defR = lst.makeelement(qn("a:defRPr"), {"sz": "2000"})
    lvl1.append(defR)
    lst.append(lvl1)
    txBody.insert(1, lst)
    ghost = []
    lint_full(save(p, tmp_path, "fx.pptx"), ghost=ghost)
    assert ghost == [], ghost

def test_profile_editorial_drops_w14(tmp_path):
    p = new_prs()
    for t in ("시장 현황", "경쟁 구도 분석", "제품 라인업 개요", "사업 확장 전략",
              "재무 운용 계획", "향후 추진 방안"):
        s = add_slide(p)
        tb(s, 1, 0.8, 9, 0.8, t, font="Wanted Sans", size=26)
        tb(s, 1, 2.2, 10, 3, "본문 내용", font="Wanted Sans", size=12)
    path = save(p, tmp_path, "fx.pptx")
    doc = json.loads(run_cli([path, "--json", "--profile", "editorial"]).stdout)
    assert not any(w["code"] == "W14" for w in doc["warnings"])
    assert doc["summary"]["profile"] == "editorial"


# ---------------------------------------------------------------- 0.3.1 (third external review P0/P1)

def test_render_dir_contract(tmp_path):
    """P0-4: a missing --render folder or missing page renders are surfaced as
    incomplete; a deck with no pictures is unaffected."""
    p = new_prs()
    s = add_slide(p)
    s.shapes.add_picture(png(tmp_path, "pic.png"), Inches(2), Inches(2), Inches(3), Inches(2))
    tb(s, 1, 1, 5, 0.5, "clean text", font="Wanted Sans", size=20)
    deck = save(p, tmp_path, "fx.pptx")
    doc = json.loads(run_cli([deck, "--json", "--render",
                              os.path.join(str(tmp_path), "no_such_dir")]).stdout)
    assert doc["summary"]["incomplete"] is True, doc["summary"]
    empty = os.path.join(str(tmp_path), "empty_pages")
    os.makedirs(empty)
    doc = json.loads(run_cli([deck, "--json", "--render", empty]).stdout)
    assert doc["summary"]["incomplete"] is True, doc["summary"]   # missing render for a page that has a picture
    # a deck with no pictures is complete even with no render (there's no W7 target to check at all)
    p2 = new_prs()
    s2 = add_slide(p2)
    tb(s2, 1, 1, 5, 0.5, "text only", font="Wanted Sans", size=20)
    doc = json.loads(run_cli([save(p2, tmp_path, "t.pptx"), "--json", "--render", empty]).stdout)
    assert doc["summary"]["incomplete"] is False, doc["summary"]

def test_ghost_prefers_title_placeholder(tmp_path):
    """When a title placeholder exists, a bigger KPI big-number must not push the
    ghost title out (third review)."""
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[1])
    s.shapes.title.text_frame.text = "시장 규모는 빠르게 확대된다"
    for r in s.shapes.title.text_frame.paragraphs[0].runs:
        r.font.size = Pt(26)
    s.placeholders[1].text_frame.text = ""
    box = s.shapes.add_textbox(Inches(4), Inches(3), Inches(5), Inches(1.5))
    r = box.text_frame.paragraphs[0].add_run()
    r.text = "300억"
    r.font.size = Pt(60)
    ghost = []
    lint_full(save(p, tmp_path, "fx.pptx"), ghost=ghost)
    assert ghost and "시장 규모" in ghost[0][1], ghost

def test_w6_detail_english(tmp_path):
    """P1: i18n extends even to detail (in English mode, W6's detail starts with "e.g.")."""
    p = new_prs()
    for i in range(6):
        s = add_slide(p)
        tb(s, 1, 0.8, 8, 0.6, "Title block %d" % i, font="Wanted Sans", size=24)
        tb(s, 1, 2.0, 6, 2.5, "Body block", font="Wanted Sans", size=12)
        tb(s, 8, 2.0, 4, 2.5, "Side block", font="Wanted Sans", size=12)
    doc = json.loads(run_cli([save(p, tmp_path, "fx.pptx"), "--json", "--profile", "full"], lang="en").stdout)
    w6 = [w for w in doc["warnings"] if w["code"] == "W6"]
    assert w6 and w6[0]["detail"].startswith("e.g."), w6


# ---------------------------------------------------------------- 0.4.0 structural overhaul

def test_br_offsets_and_fld_not_title(tmp_path):
    """a:br contributes only a single line-break character in the E2 context
    (offset preserved: an em dash in the run after br is still caught). A large
    auto field (a 40pt page number) is not collected as a ghost title."""
    p = new_prs()
    s = add_slide(p)
    box = tb(s, 1, 1, 8, 1, "첫 줄", size=14)
    para = box.text_frame.paragraphs[0]
    para._p.append(para._p.makeelement(qn("a:br"), {}))
    r2 = para.add_run()
    r2.text = "결론" + EM_DASH + "정리"
    r2.font.size = Pt(14)
    box2 = s.shapes.add_textbox(Inches(11), Inches(6.5), Inches(2), Inches(0.8))
    _add_fld(box2.text_frame.paragraphs[0], "01", sz=4000)
    ghost = []
    errors, _w = lint_full(save(p, tmp_path, "br.pptx"), ghost=ghost)
    assert "E2" in codes(errors), codes(errors)
    assert not any("01" in str(g) for g in ghost), ghost

def test_w7_unknown_explicit_color_abstains(tmp_path):
    """An explicit color the decoder cannot resolve (hslClr) must stop resolution and
    abstain, not fall through to an inherited color (external review P1: a white hslClr
    run was judged with inherited black = false positive)."""
    from PIL import Image
    p = new_prs()
    s = add_slide(p)
    d = os.path.join(str(tmp_path), "pages")
    os.makedirs(d)
    Image.new("RGB", (1333, 750), (10, 10, 10)).save(os.path.join(d, "p01.png"))
    s.shapes.add_picture(png(tmp_path, "bg.png", size=(800, 500)),
                         Inches(1), Inches(1), Inches(8), Inches(4))
    box = tb(s, 2, 2, 5, 1, "white text via hslClr", size=20)
    r = box.text_frame.paragraphs[0].runs[0]
    rPr = r._r.get_or_add_rPr()
    fill = rPr.makeelement(qn("a:solidFill"), {})
    hsl = rPr.makeelement(qn("a:hslClr"), {"hue": "0", "sat": "0%", "lum": "100%"})
    fill.append(hsl)
    rPr.insert(0, fill)
    _e, warns = lint_full(save(p, tmp_path, "hsl.pptx"), render_dir=d)
    assert "W7" not in codes(warns), codes(warns)
    assert "W18" in codes(warns), codes(warns)


def test_w19_solid_fill_contrast(tmp_path):
    """W19 (0.10): text nearly indistinguishable from its own shape's solid fill.
    Calibrated at 2.0:1 on the 29-deck set; the killer case is ghost placeholder text
    left the same color as its fill (1.0:1, literally invisible). Findings cap at 2 per
    page with a w19_capped disclosure, and the rule runs in the full profile only."""
    from pptx.dml.color import RGBColor
    p = new_prs()
    s = add_slide(p)
    for i in range(3):   # three same-color ghosts: expect 2 findings + capped=1
        box = tb(s, 1, 1 + i * 1.5, 5, 1, "ghost %d" % i, size=18)
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string("E5B704")
        box.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("E5B704")
    deck = save(p, tmp_path, "ghost.pptx")
    r = run_cli([deck, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc = json.loads(r.stdout)
    w19 = [f for f in doc["findings"] if f["code"] == "W19"]
    assert len(w19) == 2, [f["code"] for f in doc["findings"]]
    assert w19[0]["data"]["contrast_ratio"] == 1.0
    assert w19[0]["data"]["bg_hex"] == "E5B704"
    assert "location" in w19[0] and "shape_id" in w19[0]["location"]
    capped = [a for a in doc["abstentions"] if a["reason"] == "w19_capped"]
    assert capped and capped[0]["count"] == 1
    # full-only while the threshold soaks
    r_core = run_cli([deck, "--json"], lang="en")
    doc_core = json.loads(r_core.stdout)
    assert not [f for f in doc_core["warnings"] if f["code"] == "W19"]


def test_w20_background_contrast(tmp_path):
    """W20 background variant (unreleased): a transparent text frame judged against the
    resolved slide background. Ghost text on the bare default page fires; a gradient
    shape under the text abstains as w20_fill_unknown instead of guessing; and merely
    resolving colors must not manufacture abstentions -- reading run.font.color makes
    python-pptx insert an empty <a:solidFill/> into rPr, and before the empty-solidFill
    guard in colors.py the resolver reported its own probe as w20_color_unknown."""
    from pptx.enum.shapes import MSO_SHAPE

    # 1) ghost text on the default (theme bg1 -> white) background
    p = new_prs()
    s = add_slide(p)
    tb(s, 2, 3, 8, 0.8, "Ghost note on the empty page", size=18, color="DDDDDD")
    deck = save(p, tmp_path, "bg_ghost.pptx")
    r = run_cli([deck, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc = json.loads(r.stdout)
    w20 = [f for f in doc["findings"] if f["code"] == "W20"]
    assert len(w20) == 1, [f["code"] for f in doc["findings"]]
    assert w20[0]["data"]["bg_hex"] == "FFFFFF"
    assert "exposed_pct" in w20[0]["data"], w20[0]["data"]
    # full-only while the floor soaks
    r_core = run_cli([deck, "--json"], lang="en")
    assert not [f for f in json.loads(r_core.stdout)["warnings"] if f["code"] == "W20"]

    # 2) a gradient-filled shape under the text: not decodable, must abstain
    p2 = new_prs()
    s2 = add_slide(p2)
    bar = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2), Inches(1.5),
                              Inches(4), Inches(4))
    bar.fill.gradient()
    tb(s2, 2.4, 3.0, 3.2, 0.6, "caption over the gradient", size=14, color="8A8A8A")
    deck2 = save(p2, tmp_path, "bg_gradient.pptx")
    r2 = run_cli([deck2, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc2 = json.loads(r2.stdout)
    assert not [f for f in doc2["findings"] if f["code"] == "W20"]
    unk = [a for a in doc2["abstentions"] if a["reason"] == "w20_fill_unknown"]
    assert unk and unk[0]["count"] >= 1, doc2["abstentions"]

    # 3) observer-artifact regression: a run with no color anywhere must not surface
    # as w20_color_unknown just because the resolver looked at it
    p3 = new_prs()
    s3 = add_slide(p3)
    box = s3.shapes.add_textbox(Inches(2), Inches(3), Inches(8), Inches(0.8))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "plain text with no explicit color"
    run.font.size = Pt(18)
    deck3 = save(p3, tmp_path, "bg_plain.pptx")
    r3 = run_cli([deck3, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc3 = json.loads(r3.stdout)
    assert not [a for a in doc3["abstentions"]
                if a["reason"] == "w20_color_unknown"], doc3["abstentions"]
    assert not [f for f in doc3["findings"] if f["code"] == "W20"]


def test_w20_svg_buried_text(tmp_path):
    """W20 svg variant (unreleased): text inside an svgBlip picture, judged against
    the SVG shapes painted before it. A buried caption fires; the same SVG with its
    text outlined to paths (the matplotlib default) has no text elements left and
    the gate must stay honestly silent rather than guess at pixels."""
    from pptx.oxml.ns import qn
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI

    def svg_deck(tmp_path, name, body):
        p = new_prs()
        s = add_slide(p)
        png = str(tmp_path / "fallback.png")
        import zlib, struct

        def chunk(tag, data):
            c = struct.pack(">I", len(data)) + tag + data
            return c + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

        raw = b"".join(b"\x00" + b"\x10\x10\x10" * 4 for _ in range(4))
        with open(png, "wb") as f:
            f.write(b"\x89PNG\r\n\x1a\n"
                    + chunk(b"IHDR", struct.pack(">IIBBBBB", 4, 4, 8, 2, 0, 0, 0))
                    + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
        pic = s.shapes.add_picture(png, Inches(1), Inches(1), width=Inches(8), height=Inches(4))
        part = Part(PackURI("/ppt/media/svgimage1.svg"), "image/svg+xml",
                    p.part.package, body.encode("utf-8"))
        rid = s.part.relate_to(
            part,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        blip = pic._element.blipFill.find(qn("a:blip"))
        ext_lst = blip.makeelement(qn("a:extLst"), {})
        ext = blip.makeelement(qn("a:ext"),
                               {"uri": "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"})
        svg_el = blip.makeelement(
            "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip",
            {qn("r:embed"): rid})
        ext.append(svg_el)
        ext_lst.append(ext)
        blip.append(ext_lst)
        return save(p, tmp_path, name)

    buried = ('<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200">'
              '<path d="M 120 180 L 280 180 L 280 30 L 120 30 z" style="fill: #20C997"/>'
              '<text x="200" y="120" style="font-size: 12px; text-anchor: middle; '
              'fill: #8A8F98">caption resting on the bar</text></svg>')
    deck = svg_deck(tmp_path, "svg_buried.pptx", buried)
    r = run_cli([deck, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc = json.loads(r.stdout)
    w20 = [f for f in doc["findings"] if f["code"] == "W20"]
    assert len(w20) == 1, [f["code"] for f in doc["findings"]]
    assert w20[0]["data"]["evidence_source"] == "svg_vector"
    assert w20[0]["data"]["bg_hex"] == "20C997"

    outlined = ('<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200">'
                '<path d="M 120 180 L 280 180 L 280 30 L 120 30 z" '
                'style="fill: #20C997"/>'
                '<path d="M 130 118 L 270 118 L 270 122 L 130 122 z" '
                'style="fill: #8A8F98"/></svg>')
    deck2 = svg_deck(tmp_path, "svg_outlined.pptx", outlined)
    r2 = run_cli([deck2, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc2 = json.loads(r2.stdout)
    assert not [f for f in doc2["findings"] if f["code"] == "W20"], doc2["findings"]


def test_w21_stray_color_beside_dominant(tmp_path):
    """The positive control: one rect painted a hex step off the dominant fill. Without a
    firing here the rule is dead code, which is how W7 sat unnoticed for a release."""
    p = new_prs()
    s = add_slide(p)
    for i in range(12):
        rect(s, 0.4 + i * 0.8, 1.0, 0.6, 0.6, "8C8C8C")
    rect(s, 0.4, 3.0, 0.6, 0.6, "888888")
    rect(s, 1.2, 3.0, 0.6, 0.6, "888888")
    _e, warns = lint_full(save(p, tmp_path, "stray.pptx"))
    assert "W21" in codes(warns)
    _si, msg, _d = by_code(warns, "W21")[0]
    assert "888888" in msg and "8C8C8C" in msg


def test_w21_gradient_ramp_is_not_drift(tmp_path):
    """Negative control for the false-positive class the corpus surfaced: a ramp of stacked
    rectangles is many near-identical colors used evenly, and reads as design, not typo."""
    p = new_prs()
    s = add_slide(p)
    for i in range(8):
        shade = "%02X%02X%02X" % (32 + i * 3, 34 + i * 3, 36 + i * 3)
        for j in range(4):
            rect(s, 0.4 + j * 0.8, 1.0 + i * 0.5, 0.6, 0.4, shade)
    _e, warns = lint_full(save(p, tmp_path, "ramp.pptx"))
    assert "W21" not in codes(warns)


def test_w21_balanced_pair_is_not_drift(tmp_path):
    """Two near colors used about as often as each other is a decision, not a slip. This is
    the ratio guard: without it the rule fires on every duotone."""
    p = new_prs()
    s = add_slide(p)
    for i in range(6):
        rect(s, 0.4 + i * 0.8, 1.0, 0.6, 0.6, "44483F")
        rect(s, 0.4 + i * 0.8, 2.0, 0.6, 0.6, "45473F")
    _e, warns = lint_full(save(p, tmp_path, "duo.pptx"))
    assert "W21" not in codes(warns)


def test_w21_absent_from_core_profile(tmp_path):
    """W21 ships full-only while its thresholds soak, the way W19 and W20 did."""
    from archforge.rules import PROFILES
    assert "W21" in PROFILES["core"] and "W21" in PROFILES["editorial"]
    assert "W21" not in PROFILES["full"]


def test_w23_footer_zone(tmp_path):
    """The body can slip below the divider without touching the page number or the line."""
    p = new_prs()
    s = add_slide(p)
    rect(s, 0.92, 7.0, 11.49, 0.02, "DBD8CC")
    tb(s, 1, 7.0, 6, 0.35, "Conclusion", size=12.5)
    tb(s, 11, 7.0, 1, 0.3, "01", size=8.5)

    s = add_slide(p)
    rect(s, 0.92, 7.0, 11.49, 0.02, "DBD8CC")
    tb(s, 1, 6.4, 6, 0.35, "Above the divider", size=12.5)
    tb(s, 11, 7.0, 1, 0.3, "02", size=10.5)

    s = add_slide(p)
    tb(s, 1, 6.70, 6, 0.35, "Decorative underline", size=12.5)
    rect(s, 0.92, 6.90, 11.49, 0.02, "DBD8CC")

    s = add_slide(p)
    group = s.shapes.add_group_shape()
    rule = rect(group, 0.92, 4.0, 11.49, 0.02, "DBD8CC")
    tb(group, 11, 4.08, 1, 0.3, "04", size=8.5)
    group.top = Inches(7.0)
    tb(s, 1, 6.85, 6, 0.35, "Across the moved divider", size=12.5)

    s = add_slide(p)
    rect(s, 0.92, 6.42, 11.49, 0.02, "DBD8CC")
    tb(s, 1, 6.60, 8, 0.35, "Spaced closing line", size=11.5)
    tb(s, 11, 7.0, 1.5, 0.3, "05", size=9)

    deck = save(p, tmp_path, "footer.pptx")
    _, warns = lint_full(deck)
    hits = [f for f in warns if f.code == "W23"]
    assert [f.page for f in hits] == [1, 4], warns
    assert not [f for f in warns if f.page == 1 and f.code in ("W15", "W22")]
    assert hits[0].data()["below_in"] == pytest.approx(0.05 + 12.5 * 1.2 / 72)
    assert hits[1].loc["related"]["shape_id"] == rule.shape_id
    assert hits[1].loc["related"]["bbox"][1] == 7.0
    for profile in ("core", "editorial"):
        assert "W23" not in codes(jl.lint(deck, profile=profile)[1])


def test_w23_cap_and_disclosure(tmp_path):
    p = new_prs()
    s = add_slide(p)
    rect(s, 1, 7, 11, 0.02, "DBD8CC")
    rect(s, 1, 7.04, 11, 0.02, "DBD8CC")
    for i in range(3):
        tb(s, 1 + 3 * i, 7, 2, 0.35, "Note %d" % i, size=12)
    deck = save(p, tmp_path, "capped.pptx")
    result = run_cli([deck, "--profile", "full", "--json", "--schema", "2"], lang="en")
    doc = json.loads(result.stdout)
    hits = [f for f in doc["findings"] if f["code"] == "W23"]
    assert len(hits) == 2
    assert hits[0]["data"]["render_confirmed"] is False
    assert hits[0]["data"]["below_in"] == pytest.approx(0.25)
    capped = [a for a in doc["abstentions"] if a["reason"] == "w23_capped"]
    assert len(capped) == 1 and capped[0]["count"] == 1
    assert capped[0]["affected_rules"] == ["W23"]


def test_w23_divider_bounds(tmp_path):
    p = new_prs()
    p.slide_width = Inches(12)
    for y, width, height in ((7, 6, 0.05), (7, 5.99, 0.05), (7, 6, 0.051), (6.375, 6, 0.05)):
        s = add_slide(p)
        rect(s, 1, y, width, height, "DBD8CC")
        tb(s, 1, y, 4, 0.35, "Body", size=12)
    s = add_slide(p)
    s.shapes.add_picture(png(tmp_path, "strip.png"), Inches(1), Inches(7), Inches(8), Inches(0.02))
    tb(s, 1, 7, 4, 0.35, "Picture strip", size=12)
    _, warns = lint_full(save(p, tmp_path, "bounds.pptx"))
    assert [f.page for f in warns if f.code == "W23"] == [1]
