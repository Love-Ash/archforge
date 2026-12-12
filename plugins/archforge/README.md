# Archforge for PowerPoint

The [sample deck](https://github.com/Love-Ash/archforge/blob/main/examples/broken.pptx)
has four errors and two warnings. Archforge can fix the font, spacing and
punctuation on slide 1 in a separate copy. It checks that copy again and
points out what still needs a decision. The small type on slide 1 and
the overlap and off-slide text on slide 2 are still there.

[Privacy policy](https://github.com/Love-Ash/archforge/blob/directory/plugins/archforge/PRIVACY.md) | [Support](https://github.com/Love-Ash/archforge/issues)

## Where it works

Claude Code and Cowork sessions running on your computer can use the
local MCP server when your administrator permits it. In Claude chat and
cloud sessions, paste a few redacted findings to ask what they mean.
The skill cannot open a local deck in those sessions.

## Set up local checks

Use a Python 3.11 to 3.14 environment that Claude can start as
`python`. Install [Archforge 1.0.0](https://pypi.org/project/archforge/1.0.0/)
and the [MCP Python SDK](https://pypi.org/project/mcp/1.30.0/) in that
environment. The server uses the 1.x SDK interface. For a clean environment,
run this setup step yourself before starting Claude.

```sh
python -m pip install "archforge==1.0.0" "mcp==1.30.0"
```

The server runs in isolated mode. Packages installed only in the Python
user site are invisible to it. Start Claude Code from the environment
where you installed both packages. In Claude Code 2.1.275 or later,
install the plugin from the directory branch.

```text
/plugin install archforge --marketplace Love-Ash/archforge#directory
```

Restart the session and look for the archforge server under `/mcp`.
If the server is missing, check that local MCP is allowed and that
`python -I -m pip show archforge mcp` lists both packages in the same
environment. The plugin never runs an installer.

## Try it

Replace the sample path with the full path to one local, unsigned,
unencrypted .pptx on your computer. You can also use a Windows path.

- Check /home/me/talk.pptx for delivery. Which slide needs work first?
- Before I share /home/me/talk.pptx, which slides have notes or hidden content?
- Check /home/me/talk.pptx for missing speaker notes and inconsistent transitions.
- Save a copy of /home/me/talk.pptx with the Hangul font and spacing fixed. Keep my wording.

A rehearsal check skips hidden slides and treats the first visible slide
as the cover. A sharing check flags speaker notes, hidden slides, comments,
embedded objects and linked resources. It ignores ordinary hyperlinks.
Review the content yourself before sharing.

## What a repair changes

| Rule | Edit |
|---|---|
| E1 | Set the East Asian typeface on flagged runs to Malgun Gothic (맑은 고딕). Check that the font is installed on the presentation computer. |
| E4 | Remove excessive tracking from flagged Hangul runs. |
| E2 | Replace flagged sentence dashes with a comma and space. Ask for this text change explicitly. |

For `talk.pptx`, the server saves `talk.fixed.pptx` in the same folder.
If that file exists, rename it yourself or work from a differently named
source. If the original changes after inspection, run the check again.
Automatic fields stay intact. If nothing matches, you get no extra file.
Review the copy in PowerPoint,
especially if you use embedded content or advanced effects.

The full check uses slide geometry and formatting. Delivery mode raises
the severity of certain layout and contrast findings. Neither mode renders
slides or checks contrast against rendered pictures (W7). Inspect small
type, overlap and off-slide items visually. An incomplete report leaves
some checks unresolved.

## Local processing and limits

The only executable entry is a local MCP server declared in `.mcp.json`.
Claude may start it when the session opens. It reads a deck only on a
tool request. It uses standard input and output, has no remote service,
and needs no API keys. The input limit is 128 MiB per file and 512 MiB
unpacked. Use a local copy in a folder where you can save a new file.
Claude receives the path you specify and a compact report. See the
[privacy policy](PRIVACY.md) for details.
