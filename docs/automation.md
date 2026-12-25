# Use the engine in your own service

## The flow

1. Collect the client facts: CRM or task fields, the proposal, the brief, call notes.
2. `deck.py slots TEMPLATE.pptx` prints every editable shape with its id. Run it once per template version and store the result.
3. The model gets the slots and the facts, and returns a plan. It never touches the pptx.
4. `deck.py build plan.json -o intro.pptx --no-preview` builds and checks the deck.
5. If the exit code is 1, send the printed `FIX` lines back to the model and build again. Stop after 3 rounds and call a person.
6. A person looks at the deck and approves it.

`examples/api_intro.py` does steps 2 to 5.

## The contract

| | |
|---|---|
| Input | `plan.json` and a template `.pptx` |
| Output | the `.pptx`, and a text report on stdout |
| Exit code 0 | `CHECKS PASSED` |
| Exit code 1 | `FIX` lines to solve, or `ERROR: ...` on stderr for a broken plan |
| Needs | Python 3.9 or newer, python-pptx, Pillow. LibreOffice and pymupdf only for preview pictures |

```json
{"base": "template.pptx",
 "slides": [
  {"from": 4,
   "set": {"138": "example.com", "156": "Contract signed."},
   "img": {"113": "site.png"},
   "keep": [155, 149],
   "del": [153]}
 ]}
```

`from` is the slide number in the template. `set` puts text in a shape, `img` puts a picture in a frame, `keep` confirms ready template text, `del` removes a shape. Paths are relative to the plan file. Shape ids belong to one template file: when the template changes, run `slots` again.

## Keep the cost low

- **Do not use a model for fields you already have.** Client name, budget, manager and contacts can go from the CRM straight into `set`. The model is needed only where long text must become short text.
- **Send only the useful files.** Input is most of the cost. A full call transcript is long; a summary is often enough.
- **Let code do the slides.** Do not ask the model to write python-pptx code for each deck.
- **Cache the fixed part.** Rules and slots are the same for every client, so put them first.
- **Try a cheaper model** on 5 to 10 old clients and compare the results before you choose.

## Personal and client data

Client facts go to the model provider. Agree on what may be sent before you connect a CRM, and keep keys in environment variables.
