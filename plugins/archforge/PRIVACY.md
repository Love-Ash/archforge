# Archforge for PowerPoint privacy policy

Effective December 12, 2026. Minjae Kwon maintains this plugin. This
policy covers the Archforge skill and its local MCP server.

## What the plugin reads

When you request a local check, Claude gives the server the path to one
presentation and the options for that check. The server processes the
file on your computer. It can read slide text, shapes, notes, relationships
and other parts of the presentation. File paths and presentation content
may include names, email addresses or other personal information.

The server checks the selected file in memory. It does not search your
folders, follow links in the presentation, request credentials or retrieve
your conversation history. If you use the report explanation feature in
chat, share only the rule codes, page numbers and counts you need.
Remove identifying details before pasting a report.

## What Claude receives

Claude handles the request, including the file path, and receives the
tool result. Results can include slide numbers, shape IDs, locations,
rule codes, counts, measurements, presentation cues and the outcome of a
repair. A check also returns an opaque repair ID that binds a later edit
to the inspected file in that session. The server excludes slide text,
speaker notes, shape names, link targets and the presentation file from
its responses.

The server communicates with the host over standard input and output.
It makes no network requests and has no analytics or developer-operated
storage. The developer receives and retains no deck, report or prompt
through this plugin. Claude handles conversations, tool calls, results
and any separate uploads under your account or organization settings
and [Anthropic's privacy policy](https://www.anthropic.com/legal/privacy).
Your local client may keep diagnostic logs.

## Copies and retention

Inspection alone writes no presentation. If you request a repair, the
server can save a new .fixed.pptx file next to the original. This copy
can still contain personal information, comments, hidden slides, notes
and embedded objects. A repair does not sanitize a deck.

You control how long the files remain on your computer. Remove copies
you no longer need through your file manager. Your storage provider may
sync or back up the folder independently. Removing a local file does
not remove a conversation from Claude. The server keeps no database of
checks. Its temporary signing key expires when the process ends.

## Contact

Use [project support](https://github.com/Love-Ash/archforge/issues) for
questions about this policy. Issues are public. Keep personal details,
file paths and presentations out of your post. GitHub handles posts under
[its privacy statement](https://docs.github.com/en/site-policy/privacy-policies/github-general-privacy-statement).
For a security concern, follow the
[security reporting instructions](https://github.com/Love-Ash/archforge/blob/main/SECURITY.md).
