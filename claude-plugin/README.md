# Archforge

Preflight linter for AI-generated PowerPoint decks. This plugin adds one skill,
`archforge-pptx-lint`, that teaches Claude a build, lint, fix loop for `.pptx` files:
run the linter on the built file, read its gate codes, fix the defects, and lint again
until the error count is zero.

The linter reads the built `.pptx` itself (the XML, the font-resolution chain, shape
geometry, image alpha), so it needs no PowerPoint installation. It blocks silent font
fallback, unreadable sizes, colliding frames, off-canvas text, text buried in
same-color fills, and AI-tell punctuation before a human sees a render. The
font-fallback and letter-tracking checks are CJK-specific by design and go deepest for
Hangul. Every other check is script-independent.

## What the plugin contains

- One skill: `skills/archforge-pptx-lint/SKILL.md`.
- No hooks, commands, agents, or MCP servers.

## What it runs, sends, and fetches

- If the `archforge` Python package is missing, the skill tells Claude to install it
  from PyPI with `pip install archforge`. That download is the only network access.
- Claude then runs the `archforge` command-line linter on `.pptx` files you name. The
  linter reads those files on the machine where it runs, makes no network requests,
  and sends your files and results nowhere.
- It writes files only when you ask for them: a JSON, SARIF, JUnit, or HTML report, a
  baseline file, or a fixed copy of the deck from `archforge fix`.
- It needs a shell with Python 3.9 or later. Where there is no shell or no network, the
  skill tells Claude to say so instead of reporting results.

## Try it

- "Lint deck.pptx with archforge and fix every ERROR before you tell me it is done."
- "Run archforge on every .pptx in decks/ and tell me which files fail and why."
- "Run archforge demo, then explain each finding it reports on broken.pptx."

## More

Source code, the full rule catalog, and CI integrations (GitHub Action, pre-commit,
SARIF, JUnit) are at https://github.com/Love-Ash/archforge. MIT licensed.
