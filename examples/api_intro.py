"""Client facts in, intro deck out: one model call writes the plan, deck.py builds and checks it.

    pip install -r requirements.txt anthropic
    python3 examples/api_intro.py TEMPLATE.pptx client.txt -o intro.pptx

Text only: pictures (site screenshot, photos) go into plan["slides"][i]["img"] by your own code.
"""
import argparse
import json
import subprocess
import sys
from pathlib import Path

DECK = Path(__file__).resolve().parent.parent / "scripts" / "deck.py"
PRICE = {"claude-opus-5-6": (4, 20), "claude-sonnet-5-6": (2, 10)}  # USD per 1M tokens, December 2026

RULES = """You fill a client intro deck. You get the editable shapes of a template and the facts about a client.
Return every slide that the intro needs, in order. For each slide:
- "from" is the template slide number.
- "set" gives new text for a shape id. Use only facts from the client data. Never invent names, sums or dates.
- "keep" lists shape ids whose template text is right as it is, such as headings.
- "delete" lists shape ids that have no data for this client.
Skip slides marked HIDDEN and shapes marked NOTE: they are hints for people.
Keep each text about as long as the sample text in its shape. "\\n" starts a new line.
Put every fact that the template needs and the client data does not have into "missing"."""

IDS = {"type": "array", "items": {"type": "string"}}
TEXTS = {"type": "array", "items": {"type": "object", "additionalProperties": False, "required": ["id", "text"],
                                    "properties": {"id": {"type": "string"}, "text": {"type": "string"}}}}
SLIDE = {"type": "object", "additionalProperties": False, "required": ["from", "set", "keep", "delete"],
         "properties": {"from": {"type": "integer"}, "set": TEXTS, "keep": IDS, "delete": IDS}}
SCHEMA = {"type": "object", "additionalProperties": False, "required": ["slides", "missing"],
          "properties": {"slides": {"type": "array", "items": SLIDE}, "missing": {"type": "array", "items": {"type": "string"}}}}


def deck(*args):
    return subprocess.run([sys.executable, str(DECK), *map(str, args)], capture_output=True, text=True)


def ask(client, model, messages):
    with client.messages.stream(model=model, max_tokens=32000, system=RULES, messages=messages,
                                cache_control={"type": "ephemeral"},
                                output_config={"effort": "medium", "format": {"type": "json_schema", "schema": SCHEMA}}) as stream:
        reply = stream.get_final_message()
    if reply.stop_reason != "end_turn":
        sys.exit(f"The model stopped early: {reply.stop_reason}")
    return reply


def cost(usage, model):
    """Cache writes cost 1.25 of the input price, cache reads 0.05 on these two models."""
    if model not in PRICE:
        return 0
    i, o = PRICE[model]
    return (usage.input_tokens * i + usage.output_tokens * o + (usage.cache_creation_input_tokens or 0) * i * 1.25
            + (usage.cache_read_input_tokens or 0) * i * .05) / 1e6


def make_intro(client, template, facts, out, model="claude-opus-5-6", rounds=3):
    slots = deck("slots", template)
    if slots.returncode:
        sys.exit(slots.stderr)
    messages = [{"role": "user", "content": f"<template>\n{slots.stdout}\n</template>\n<client>\n{facts}\n</client>"}]
    plan_file, spent, answer, result = Path(out).with_suffix(".plan.json"), 0, {}, None
    for _ in range(rounds):
        reply = ask(client, model, messages)
        spent += cost(reply.usage, model)
        answer = json.loads(next(b.text for b in reply.content if b.type == "text"))
        plan = {"base": str(Path(template).resolve()), "slides": [
            {"from": s["from"], "set": {t["id"]: t["text"] for t in s["set"]}, "keep": s["keep"], "del": s["delete"]}
            for s in answer["slides"]]}
        plan_file.write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
        result = deck("build", plan_file, "-o", out, "--no-preview")
        if result.returncode == 0:
            break
        messages += [{"role": "assistant", "content": reply.content},
                     {"role": "user", "content": f"The check found problems. Return the full corrected plan.\n{result.stdout}{result.stderr}"}]
    return {"ok": result.returncode == 0, "report": (result.stdout + result.stderr).strip(), "missing": answer["missing"], "usd": round(spent, 4)}


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("template")
    ap.add_argument("client")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--model", default="claude-opus-5-6")
    a = ap.parse_args()
    import anthropic
    done = make_intro(anthropic.Anthropic(), a.template, Path(a.client).read_text(encoding="utf-8"), a.out, a.model)
    print(json.dumps(done, ensure_ascii=False, indent=1))
    sys.exit(0 if done["ok"] else 1)
