"""Validate the v0.1 examples without invoking any business operation."""
import json
from pathlib import Path
from copy import deepcopy
from jsonschema import Draft202012Validator

ROOT = Path(__file__).resolve().parent


def read(name):
    return json.loads((ROOT / name).read_text(encoding="utf-8-sig"))


def check(condition, message):
    if not condition:
        raise ValueError(message)


validators = {}
for key in ("tool", "command", "result", "workflow"):
    schema = read(f"schemas/{key}.schema.json")
    Draft202012Validator.check_schema(schema)
    validators[key] = Draft202012Validator(schema)

catalog = read("examples/catalog.json")
cases = read("examples/cases.json")
workflow = read("examples/workflow.json")
validators["workflow"].validate(workflow)
for entry in catalog:
    validators["tool"].validate(entry)
    check(not entry["enabled"], "Examples must be inactive")
names = {entry["name"] for entry in catalog}
pairs = {}
for case in cases:
    cmd, res = case["command"], case["result"]
    validators["command"].validate(cmd)
    validators["result"].validate(res)
    check(all(cmd[k] == res[k] for k in ("version", "requestId", "tool")), "Mismatched header")
    pairs[cmd["tool"]] = (cmd["input"], res["output"])
check(len(catalog) == len(cases) == len(names) == 5 and set(pairs) == names, "Coverage")
preview, copy = (pairs[n] for n in workflow["steps"])
check(len(preview[0]["fields"]) == preview[1]["fieldCount"], "Field count")
check(preview[1]["previewId"] == copy[0]["previewId"], "Preview reference")
expense, summary = pairs["erp.preview_expense"]
check(sum(line["amountKrw"] for line in expense["lines"]) == summary["totalKrw"] == 350000, "Total")
check(len(expense["lines"]) == summary["lineCount"], "Line count")
batch = pairs["members.inspect_import"][1]
apply, receipt = pairs["members.apply_import"]
check(batch["total"] == sum(batch[k] for k in ("valid", "duplicate", "invalid")), "Rows")
check(all(apply[k] == batch[k] for k in ("batchId", "batchVersion")), "Batch reference")
check(receipt["created"] == len(apply["rowIds"]) <= batch["valid"], "Selected rows")
write = next(x["command"] for x in cases if x["command"]["tool"] == "members.apply_import")
header = {k: write[k] for k in ("version", "requestId", "tool")}
validators["result"].validate(dict(header, status="unknown", operationId="op1"))
validators["result"].validate(dict(header, status="failed", error="STALE"))
invalid = [
    ("command", {k: v for k, v in write.items() if k != "approvalRef"}),
    ("command", {k: v for k, v in write.items() if k != "idempotencyKey"}),
    ("command", dict(write, input=dict(apply, rowIds=["r1", "r1"]))),
    ("command", dict(write, tenantId="other")),
    ("command", dict(write, tool="erp.submit")),
    ("result", dict(header, status="succeeded", output=summary)),
    ("result", dict(header, status="succeeded", output={"ok": True})),
    ("workflow", dict(workflow, steps=workflow["steps"][::-1])),
    ("tool", dict(next(t for t in catalog if t["effect"] == "write"), requiresConfirmation=False)),
]
bad = deepcopy(next(x["command"] for x in cases if x["command"]["tool"] == "erp.preview_expense"))
bad["input"]["lines"][0]["amountKrw"] = 0
invalid.append(("command", bad))
for kind, data in invalid:
    check(not validators[kind].is_valid(data), f"Unexpectedly accepted {kind}: {data}")
print(f"PASS: 4 schemas, 5 tools, 5 pairs, 2 other results, 1 workflow, {len(invalid)} rejected cases")
