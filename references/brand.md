# Netpeak brand rules for slides

Source: slides 3-4 of the official template `Шаблони слайдів презентацій _ Netpeak.pptx` and `Netpeak style NEW 2026.pptx` (read 2026-12-22). If a newer guide says something else, the guide wins.

## Colours

| Hex | Use |
|---|---|
| 5BACEA | main blue: dividers, accents, buttons |
| E3F3FF | pale blue: plates, picture areas |
| F3F3F3 | light grey: plates, tables |
| B7B7B7 | grey text: label, subtitle, captions |
| 001323 | dark navy: gradients, charts |
| 000000, FFFFFF | text and backgrounds |
| FF5223 | orange, only for the strongest accent |

- Charts, in this order: 5BACEA, 001323, 2C6290, B7B7B7, 0E3352, 5C99C8.
- **EEFF41 (yellow) is not a brand colour.** In the template it marks designers' notes and things to replace. It must not stay in a finished deck.

## Text

- One font: **Arial**. At most three sizes on a slide, plus footnotes.
- Title 30-36, or 18 where the layout has a small title. Bold, CAPS. A long title (a full sentence) is bold in normal case.
- Subheading 12 bold. Body **10 regular**. Label 12 bold grey. Footnote 8 grey.
- Big numbers in accents are regular, not bold.
- Line spacing 1, 10 pt after a paragraph.

## Slides

- Content slides are **white**. Covers are gradients or photos. Dividers are blue; black only for strong emphasis.
- Tables: F3F3F3 with thin lines, bold black header. No blue header row.
- Plates are pale blue and light grey in turn. No shadows, no outlines, no new colours from the old deck.
- Do not stretch or recolour the logo.
- White space is part of the style: do not fill it with decoration.

## When a new official template comes out

`python3 scripts/deck.py slim "official.pptx" -o assets/netpeak-2026.pptx`. If slide numbers or shapes changed, correct them in `references/catalog.json`.
