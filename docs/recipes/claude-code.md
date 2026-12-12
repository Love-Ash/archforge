# Check PowerPoint decks in Claude Code

Install the CLI in the environment where the skill will run. Use a virtual
environment if your system manages Python. Activate it before starting your session.

```sh
python -m pip install archforge==0.12.0
archforge --version
```

If you have the directory plugin, its skill is already available. For a
standalone project without the plugin, run `archforge skill --install` from
the project root. This copies the bundled skill to `.claude/skills/`.

Ask for a read-only preflight on a specific file. To reproduce the check in
a terminal, run

```sh
archforge lint deck.pptx --no-config --profile full --fail-incomplete --json
```

For E1, E2 and E4, you can request a corrected copy. Use a fresh output name
and check the result. Layout warnings still need a visual review.

```sh
archforge fix deck.pptx -o fixed.pptx
archforge lint fixed.pptx --no-config --profile full --fail-incomplete --json
```
