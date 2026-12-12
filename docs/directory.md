# Archforge

Check a PowerPoint deck before you send it. Ask for a preflight on a specific
file and Archforge reports the slide, the issue and a suggested fix. It can
flag a missing Korean typeface, text that overlaps a chart or a line that
slipped into the footer. You can review the results without editing the deck.

## Setup

You need a shell with the [Archforge 0.12.0 command-line tool](https://pypi.org/project/archforge/0.12.0/)
already installed. Follow the [installation instructions](https://github.com/Love-Ash/archforge/blob/main/docs/recipes/claude-code.md)
and check the version before use. The plugin contains a single skill. It does
not install software, start a background service or ask for account credentials.

To add the plugin from the project marketplace in Claude Code, use

```text
/plugin install archforge --marketplace Love-Ash/archforge
```

## Example

Ask it to check the selected presentation for collisions and list the affected
slide numbers. For contrast checks over photographs, supply rendered slide
images as well. Archforge does not require PowerPoint and does not render slides.

For a delivery check, ask which warnings would block the handoff. Before a
talk, ask which slides lack speaker notes or use different transition timings.
The rehearsal report gives slide numbers without reproducing your notes.
Before you send a deck outside your team, ask for a sharing check to locate
notes, hidden slides, comments, embedded objects and linked resources.

## Data and support

The CLI reads the selected file locally and makes no network requests. The
application running the skill receives the report, which may contain slide
text, shape names and file paths. A repair requires a separate request and
writes a new file. Keep confidential content out of public
[support requests](https://github.com/Love-Ash/archforge/issues).
