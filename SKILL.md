---
name: netpeak-pptx
description: "Build, fill, restyle, translate or edit PowerPoint decks in the Netpeak 2026 brand, fast and without lost content. Use this skill whenever the user wants to: redesign an old presentation to Netpeak style, fill a ready template or a designer's mapping with text from another deck, make a commercial proposal, case, report or client intro, build a deck from a Word, PDF or text brief, make a language version (translate + keep the design), or check a deck against the Netpeak guidelines. Also works with any other .pptx template. Trigger on 'Netpeak style', 'Netpeak design', 'Netpeak presentation', 'redesign presentation', 'old design', 'wrong design', 'apply branding', 'fill the template', 'intro', 'комерційна пропозиція', 'заповни шаблон', 'перевдягнути презентацію', 'мовна версія', or when a .pptx file is shared with a request to update, fill, fix, translate or redesign it."
---

# Netpeak decks

**Public copy: the Netpeak template is not included.** `"base": "netpeak"` and `"netpeak:118"` photos work only after someone at Netpeak runs `python3 S/scripts/deck.py slim OFFICIAL.pptx -o S/assets/netpeak-2026.pptx`. Until then, set `"base"` to the path of a template file. Everything else works the same.

One tested script, `scripts/deck.py`, does the slide work: it copies layouts, fits text, places pictures, builds tables and charts, and checks that nothing was lost. You write a small JSON plan. **Do not write your own python-pptx or XML code, and do not unpack the pptx.** If the script cannot do something, say so and name the slide.

Call the skill folder `S`. Work in the folder of the user's files and never overwrite their originals.

```bash
python3 S/scripts/deck.py read  SOURCE                     # texts, tables, pictures with @refs (pptx pdf docx md txt)
python3 S/scripts/deck.py draft TEMPLATE SOURCE -o plan.json
python3 S/scripts/deck.py build plan.json -o OUT.pptx      # build + checks + preview pictures
python3 S/scripts/deck.py slots TEMPLATE --slides 2-13     # shape ids of any template
```

First run only: `python3 -c "import pptx, PIL"`; if it fails, `pip install python-pptx Pillow pymupdf` (in Cowork add `--break-system-packages`). Previews need LibreOffice (Cowork has it; Mac: `brew install --cask libreoffice`). Without it the build and the checks still work; tell the user there is no preview.

**Commands with a time limit (Cowork stops one after about 45 seconds).** The result of the checks is printed before the preview starts, so a stopped command loses only the pictures. For a deck of 25 slides or more, use `build ... --no-preview`, then make the pictures in a second command: `python3 S/scripts/deck.py sheet OUT.pptx --plan plan.json -o preview`. If that one is stopped too, run it once more: the "before" pictures are kept from the first try.

## Pick the job

| The user has | Do |
|---|---|
| **A template to fill** and a source where slide N goes to slide N (also a designer's `mapping.pptx`) | `draft TEMPLATE SOURCE`, then `build` |
| **An old or off-brand deck** to restyle, or a mapping list ("1 → 14, 2 → 31") | `read` it, write a plan with `"base": "netpeak"`, `build` |
| **A brief** (Word, PDF, text, chat) | the same as restyle; without a file, write the texts straight into the plan |
| **A finished deck** to translate or edit | `draft DECK DECK`, change the texts in the plan, `build` |
| **A client intro** | see "Client intro" |

If the user gave a mapping, follow it exactly.

## The rhythm

1. **Read** the source once. Its output has everything you need: do not open the pptx another way.
2. **Plan.** For Netpeak layouts read `references/catalog.md` (86 layouts, slots and how many characters fit).
3. **Build a draft at once.** It takes seconds, so do not ask for the mapping first.
4. **Fix every `FIX` line** in the plan and build again. Read the `note` lines too. Two or three rounds are normal.
5. **Look at the preview pictures once**, all of them: wrong pairs, a picture that covers something, an empty half. Fix, build.
6. **Show the user** the before/after pictures and a short list: weak matches, slides that need a designer, text you moved. Ask which slides to change, then change only those lines and build.

Stop when it says `CHECKS PASSED` and you have looked at the preview. If a `FIX` cannot be solved (the text is too long for a fixed template), do not cut the text: leave it and tell the user the slide number.

## The plan

```json
{"base": "netpeak", "source": "old deck.pptx", "label": "CLIENT.COM | SEO | 2026", "title": "file title",
 "skip": [12], "omit": ["@4.17", "old footer text"],
 "slides": [
  {"from": 15, "src": 1, "title": "SEO FOR client.com", "text": ["Valid till\n31.01.2027", "Prepared by\nName"], "images": ["site.png", "logo.png"]},
  {"from": 22, "items": ["GOALS", "PLAN", "BUDGET"]},
  {"from": 19, "title": "@2.5"},
  {"from": 32, "src": 3, "title": "@3.2", "items": [{"title": "@3.4#1", "body": "@3.4#2-4"}, {"title": "@3.5", "body": "@3.6"}]},
  {"from": 49, "src": 5, "title": "@5.2", "chart": "@5.9"},
  {"from": 67, "src": 6, "title": "Budget", "table": "@6.3", "total": true}
 ]}
```

- `from`: layout number (same as in the official template). `src`: source slide or list of slides, for the before/after view.
- **Use refs for source text; do not retype it.** `@3.12` is block 12 of source slide 3, `@3.12#2` its second line, `@3.12#2-4` lines 2 to 4, `@3.notes` the speaker notes. Refs keep bold, bullets and links, and work inside a sentence.
- Your own text may use `**bold**`, `[text](https://url)`, and lines that start with `• `.
- Slots: `title`, `subtitle`, `label`, `text`, `button`, `items`, `images`, `table` or `tables`, `chart`. The catalogue says which a layout has. An unused slot is removed from the slide.
- Titles become CAPS by themselves; addresses such as client.com do not. `"caps": false` turns it off for the deck or a slide.
- Pictures: a file, a ref (`"@3.7"`), or `"netpeak:118"` to `"netpeak:126"` for branded photos. `{"path": "x.png", "fit": "contain"}` shows all of it, `"cover"` fills the frame.
- Charts: a ref, or `{"type": "bar", "cats": ["Jan"], "series": {"2026": [10]}}`. Types: bar, hbar, stacked, line, area, pie, donut (`{"type": "donut", "value": 70}`).
- Fine control by shape id, for any template: `"set": {"id": "text"}`, `"img": {"id": "pic.png"}`, `"del": [ids]`, `"keep": [ids]` (template text that is right as it is), `"link": {"id": "url"}`, `"notes": "speaker notes"`.
- `skip`: source slides left out on purpose. `omit`: single texts or pictures left out on purpose. Tell the user what you put there. Never use them to silence a real loss.

## Choosing layouts (restyle and brief)

- Count first: the layout must have as many items as the content. The script refuses more; split long content over two slides.
- One idea per slide. Different layouts in a row, not one layout ten times. A blue divider (19) before each section.
- Numbers go to results or chart layouts, comparisons to tables, steps to process layouts, people to team layouts.
- A layout with a picture area needs a picture. No picture: take another layout or a branded photo.
- Never invent facts, numbers, quotes or contacts. If a slot has no content, leave it out.

## Fill a template

`draft` matches texts by wording, length and place, and prints what it could not place and which pictures it guessed. Go through that list, correct `plan.json`, build. A PDF or Word source has no shapes to match, so `draft` is weak there: `read` the source, run `slots TEMPLATE`, and write the `set` entries yourself. The template's own design, order and text sizes stay; only small shrinking happens.

## Language version

`draft DECK DECK -o plan.json`, add `"translated": true`, translate every value in `set`, build. Keep names, numbers, brands and links. The check then finds lost numbers and lines still in the old language. Say that a person must proofread it.

For small edits do the same without `translated`: change only the texts that must change. Each one comes back as a `note ... changed`, so the user can see the list; a `FIX` still means a real loss.

## Client intro

Template: `Intro _ Universal _ EN _ .pptx` (also UA and KZ versions) in the `intro` folder of the user's Netpeak folder. Slide 1 is a hidden checklist: read it, do not copy it. Use slides 2-13.
1. `slots TEMPLATE`. Lines marked `NOTE` are hints from designers; the script removes them.
2. Plan with `"base": "path to the template"`, one entry for each slide you need, texts in `set`, pictures in `img`, unused blocks in `del`, ready template text in `keep`.
3. Build. The script reports every template sentence that is still there.

## Brand

`references/brand.md` holds the rules from the official guide. The script follows them; read it only for a design question or when you set something by hand.

## Deliver

Save next to the source as `<name>_Netpeak2026.pptx` (for a fill job: the template's name plus the client). Give the link to the file, the before/after pictures, and at most five lines: what is ready, what to check, what was left out. Preview pictures come from LibreOffice, so emoji can look different from PowerPoint.
