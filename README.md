# pptx-intro-skill

Client facts in, checked PowerPoint out. A model writes a small JSON plan, and one script does all the slide work: it fills the template, fits the text and checks that nothing was lost.

Use it in two ways:

- **As a Claude skill.** Claude reads `SKILL.md` and runs the script for you.
- **Inside your own service.** Call `scripts/deck.py` from any backend, with any model. See [docs/automation.md](docs/automation.md).

## Try it (no API key needed)

```bash
pip install -r requirements.txt
python3 examples/make_template.py
python3 scripts/deck.py build examples/plan.json -o intro.pptx --no-preview
```

The last line must say `CHECKS PASSED`. Leave out `--no-preview` to get preview pictures; that needs LibreOffice.

## Try it with the API (paid)

```bash
pip install anthropic
export ANTHROPIC_API_KEY=...
python3 examples/api_intro.py examples/template.pptx examples/client.txt -o intro.pptx
```

It prints the check report, the facts that were missing, and the cost of the run.

## Install as a Claude skill

Claude Code: copy this folder to `~/.claude/skills/netpeak-pptx`. Claude app: zip the folder and upload it in the skill settings.

## What is not here

The Netpeak template is not included, because it holds company slides and photos of people. The skill works with any `.pptx` template. People at Netpeak can make the template file from the official deck:

```bash
python3 scripts/deck.py slim "official template.pptx" -o assets/netpeak-2026.pptx
```

## Limits

- The check finds lost text, leftover placeholders and text that does not fit. It does **not** know that a picture is the wrong one. A person must look at the slides before they go to a client.
- SmartArt and video must be moved by hand.
- Text that is too long for its place is reported, not cut.

## Tests

`python3 tests/test_example.py` builds the example and runs the API flow with a fake client, so it costs nothing.
