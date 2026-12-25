"""Run: python3 tests/test_example.py   No API key and no company template needed."""
import json, subprocess, sys, tempfile
from pathlib import Path
from types import SimpleNamespace as NS

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "examples"))
import api_intro

subprocess.run([sys.executable, str(ROOT / "examples/make_template.py")], check=True)
tpl = ROOT / "examples/template.pptx"
plan = json.loads((ROOT / "examples/plan.json").read_text())


def answer(slides):
    return {"missing": ["meeting date"], "slides": [
        {"from": s["from"], "set": [{"id": k, "text": v} for k, v in s["set"].items()], "keep": [str(k) for k in s.get("keep", [])], "delete": []} for s in slides]}


class FakeClient:
    """First answer leaves a placeholder on slide 3, the second one is right."""
    def __init__(self):
        bad = json.loads(json.dumps(plan["slides"]))
        bad[2]["set"] = {}
        self.replies, self.calls, self.messages = [answer(bad), answer(plan["slides"])], [], self

    def stream(self, **kw):
        self.calls.append(kw)
        msg = NS(stop_reason="end_turn", content=[NS(type="text", text=json.dumps(self.replies.pop(0)))],
                 usage=NS(input_tokens=1000, output_tokens=100, cache_creation_input_tokens=0, cache_read_input_tokens=0))
        class S:
            def __enter__(s): return s
            def __exit__(s, *a): pass
            def get_final_message(s): return msg
        return S()


with tempfile.TemporaryDirectory() as d:
    r = api_intro.deck("build", ROOT / "examples/plan.json", "-o", Path(d) / "a.pptx", "--no-preview")
    assert r.returncode == 0 and "CHECKS PASSED" in r.stdout, r.stdout + r.stderr
    fake = FakeClient()
    done = api_intro.make_intro(fake, tpl, "facts", str(Path(d) / "b.pptx"))
    assert done["ok"] and len(fake.calls) == 2, done
    assert "[insert sum]" in fake.calls[1]["messages"][-1]["content"]
    assert done["usd"] == .012 and done["missing"] == ["meeting date"], done
    r = subprocess.run([sys.executable, str(ROOT / "scripts/deck.py"), "build", "/dev/stdin", "-o", d + "/c.pptx", "--no-preview"],
                       input='{"base":"netpeak","slides":[{"from":19,"title":"A"}]}', capture_output=True, text=True)
    if not (ROOT / "assets/netpeak-2026.pptx").exists():
        assert "not in this public copy" in r.stderr, r.stderr
print("ok: example built, a placeholder was caught and fixed, clear message without the Netpeak template")
