"""One-off: copy the demo's in-code golden lists into versioned JSONL files.
Reads the demo eval scripts with ast, so nothing in them runs."""
import ast
import json
import sys
from pathlib import Path

def literal(path: str, name: str):
    tree = ast.parse(Path(path).read_text())
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(getattr(t, "id", None) == name for t in node.targets):
            return ast.literal_eval(node.value)
    sys.exit(f"{name} not found in {path}")

out = Path(__file__).parent
with open(out / "retrieval.jsonl", "w") as f:
    for i, (q, needle) in enumerate(literal("eval_retrieval.py", "GOLDEN"), 1):
        f.write(json.dumps({"id": f"ret-{i:02d}", "question": q, "needle": needle}) + "\n")
with open(out / "routing.jsonl", "w") as f:
    for i, (q, want) in enumerate(literal("eval_routing.py", "LABELLED"), 1):
        f.write(json.dumps({"id": f"route-{i:02d}", "question": q, "expected": want}) + "\n")
print("wrote", sorted(p.name for p in out.glob("*.jsonl")))
