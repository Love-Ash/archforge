# -*- coding: utf-8 -*-
"""Rule registry (0.4.0, phase 1 of the third external review's structural overhaul).

Separates rule metadata (severity, category, message id) and profile definitions from the
check implementation. CLI validation (--skip typos), profiles, and SARIF rules[]
generation all consume this single table. Physically decomposing the check implementation
itself (packaging into rules/typography etc.) is the next phase.
"""

# code -> (severity, category, representative message id)
RULES = {
    "E1": ("error",   "typography", "e1_nofont"),
    "E2": ("error",   "style",      "e2"),
    "E3": ("error",   "typography", "e3"),
    "E4": ("error",   "typography", "e4"),
    "W1": ("warning", "typography", "w1"),
    "W5": ("warning", "typography", "w5"),
    "W6": ("warning", "structure",  "w6"),
    "W7": ("warning", "render",     "w7"),
    "W8": ("warning", "typography", "w8"),
    "W9": ("warning", "style",      "w9"),
    "W10": ("warning", "structure", "w10"),
    "W11": ("warning", "style",     "w11_buzz"),
    "W12": ("warning", "structure", "w12"),
    "W13": ("warning", "style",     "w13"),
    "W14": ("warning", "style",     "w14"),
    "W15": ("warning", "geometry",  "w15"),
    "W16": ("warning", "geometry",  "w16"),
    "W17": ("warning", "geometry",  "w17"),
    "W18": ("warning", "meta",      "w18_page"),
    "W19": ("warning", "render",    "w19"),
    "W20": ("warning", "render",    "w20"),
    "W21": ("warning", "render",    "w21"),
    "W22": ("warning", "geometry",  "w22"),
    "W23": ("warning", "geometry",  "w23"),
}

ALL_CODES = frozenset(RULES)

# Static rule titles for machine-facing metadata (SARIF rules[].shortDescription).
# Finding messages are parameterized templates; a rule TITLE must not carry format
# placeholders like %.1fpt (0.6.0, external review). English by SARIF convention.
TITLES = {
    "E1": "Text set in a font lacking its script's glyphs (silent fallback)",
    "E2": "Dash-family character used as punctuation",
    "E3": "Unreadable effective font size",
    "E4": "Positive tracking on Hangul text",
    "W1": "Body-class text below the recommended floor",
    "W5": "No font size anywhere in the inheritance chain",
    "W6": "Layout skeleton repeated across pages",
    "W7": "Low text-over-image contrast",
    "W8": "Small CJK text in a narrow frame",
    "W9": "Accent vertical bars repeated as list markers",
    "W10": "Hand-drawn diagram cloned across pages",
    "W11": "AI-tell copy (buzzwords, stock openings)",
    "W12": "Footer baseline drift",
    "W13": "Native PowerPoint shadow/glow/3D effects",
    "W14": "Titles are noun phrases, not claims",
    "W15": "Estimated text-on-text overlap",
    "W16": "Text or picture ink off-canvas",
    "W17": "Text straddling a picture ink edge",
    "W18": "Some spans could not be checked (incomplete result)",
    "W19": "Low text contrast on a solid fill",
    "W20": "Low text contrast on an underlying filled shape",
    "W21": "A rare color painted beside a dominant near-identical one",
    "W22": "Text crossed by a hairline rule",
    "W23": "Body text intruding into the footer",
}

# Profile = engine execution policy (since 0.3.1, excluded rules simply do not run).
# 0.4.0: the default profile changed to core (a breaking change). Only objective defects
# run by default; AI-tell/house-style rules (E2, W6, W9-W14) are full opt-in.
PROFILES = {
    "full": frozenset(),
    # W19 and W20 ship full-only while their thresholds soak. W19's 2.0:1 was
    # calibrated on the 29-deck
    # private set (7 firings, all defensible: two same-color ghost placeholders, five
    # white-on-bright-green watermarks; everything >= 2.3 was intentional design).
    "core": frozenset({"E2", "W6", "W9", "W10", "W11", "W12", "W13", "W14", "W19",
                       "W20", "W21", "W22", "W23"}),
    "editorial": frozenset({"W6", "W14", "W19", "W20", "W21", "W22", "W23"}),
}

DEFAULT_PROFILE = "core"


def severity(code: str) -> str:
    return RULES.get(code, ("warning",))[0]


def category(code: str) -> str:
    return RULES.get(code, ("", "unknown"))[1]


# Skip reason -> (rules that may not have run, the capability it degrades). Schema 2.0's
# abstentions[] payload is built from this, so a CI consumer deciding "was E2 actually
# checked on this deck" reads it.
#
# It lives here rather than in the CLI because the engine writes the keys and the CLI only
# renders them; the registry belongs with the rule metadata that both of them import.
#
# The lists are a "may not have run" superset, deliberately. A guard wraps several calls and
# which rules survive depends on where inside the block the failure landed, so listing the
# guard's whole reach is the safe direction: over-reporting what might be missing costs a
# consumer some caution, while under-reporting tells them a rule ran when it did not. #11
# was the second kind.
#
# Corrected by measurement (#11): each guard was broken in turn and the findings that
# disappeared across 25 corpus and example decks were recorded. That is a lower bound, since
# a rule that never fires on the deck set cannot be seen going missing, so these values are
# the union of that measurement, the codes emitted lexically inside each guarded block, and
# what was already registered. Four grew -- frames, frame, para and run -- and all four
# reach W14, which nobody had noticed: titles are collected from the same frame walk, so a
# frame failure takes the action-title gate with it.
#
# The capability side is DERIVED from the affected rules, not written twice. It used to be
# a second hand-maintained field, and it drifted the same way the rule lists did (#12): a
# frames failure blocks W14, W14 reports under the structure capability, and the report
# still said structure was complete because the hand-written field only knew "typography".
# A value computed from the rule list cannot disagree with it.
#
# The rule -> capability assignment below is not new policy; it is the assignment the old
# hand-written field already implied, stated once. The report's capability keys are frozen
# at four (schema 2.0: typography / geometry / structure / render_contrast), and there is
# no style capability, so the style-category rules keep the homes they have always
# reported under: E2 rides the typography machinery (its abstention reasons are the
# para/run guards), and W9/W11/W13/W14 have always been counted under structure.
_CAPABILITY_OF_RULE = {
    "E1": "typography", "E3": "typography", "E4": "typography",
    "W1": "typography", "W5": "typography", "W8": "typography",
    "E2": "typography",
    "W15": "geometry", "W16": "geometry", "W17": "geometry", "W22": "geometry",
    "W23": "geometry",
    "W6": "structure", "W10": "structure", "W12": "structure",
    "W9": "structure", "W11": "structure", "W13": "structure", "W14": "structure",
    "W7": "render", "W19": "render", "W20": "render", "W21": "render",
}

_REASON_AFFECTED = {
    "vertical_text": ["W15", "W16", "W17", "W22", "W23"],
    "complex_script": ["W15", "W16", "W17", "W22", "W23"],
    "glyph_boxes": ["W15", "W16", "W17", "W22", "W23"],
    "pic_boxes": ["W16", "W17"],
    "w15": ["W15"],
    "w15_capped": ["W15"],
    "w16_capped": ["W16"],
    "w17_capped": ["W17"],
    "w16_w17": ["W16", "W17"],
    "image_decode": ["W16", "W17"],
    "image_decode_budget": ["W16", "W17"],
    "frames": ["E1", "E2", "E3", "E4", "W1", "W5", "W8", "W14"],
    "frame": ["E1", "E2", "E3", "E4", "W1", "W5", "W8", "W14"],
    "para": ["E1", "E2", "E3", "E4", "W1", "W8", "W14"],
    "para_size": ["E3"],
    "run": ["E1", "E2", "E3", "E4", "W1", "W5", "W8", "W14"],
    "w7": ["W7"],
    "w7_no_render": ["W7"],
    "w7_color_unknown": ["W7"],
    "render_dir_missing": ["W7"],
    "w19": ["W19"],
    "w19_capped": ["W19"],
    "w19_color_unknown": ["W19"],
    "w20": ["W20"],
    "w20_capped": ["W20"],
    "w20_color_unknown": ["W20"],
    "w20_fill_unknown": ["W20"],
    "w21": ["W21"],
    "w22": ["W22"],
    "w22_capped": ["W22"],
    "w23": ["W23"],
    "w23_capped": ["W23"],
    "w9": ["W9"],
    "w6_sig": ["W6"],
    "w6": ["W6"],
    "w6_capped": ["W6"],
    "w10_tokens": ["W10"],
    "w10": ["W10"],
    "w10_capped": ["W10"],
    "w11_w14": ["W11", "W12", "W13", "W14"],
    "w12_w13": ["W12", "W13"],
    "theme_parse": ["E1"],
}

# key -> (affected rules, capabilities degraded), the second element computed from the
# first. Kept in the same (rules, capabilities) tuple shape the consumers already unpack;
# the capabilities element is a tuple because one guard can degrade more than one.
_REASON_RULES = {
    key: (rules, tuple(sorted({_CAPABILITY_OF_RULE[c] for c in rules})))
    for key, rules in _REASON_AFFECTED.items()
}

# Every skip-reason key a detector can emit must be registered above, so a structural
# abstention never lands as ([], "meta") with structure still reported "complete"
# (0.7.1, external review P0). test_reason_registry_covers_all_keys enforces this.
KNOWN_REASON_KEYS = frozenset(_REASON_RULES)
