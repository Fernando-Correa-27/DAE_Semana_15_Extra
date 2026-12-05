import json
from pathlib import Path

pairs = [
    ("38_team_after_catalog_summary.txt", "05_team_gate_after_catalog.json"),
    ("39_team_after_orders_post_summary.txt", "08_team_gate_after_orders_post.json"),
    ("40_team_after_orders_detail_summary.txt", "10_team_gate_after_orders_detail.json"),
    ("41_team_after_reviews_summary.txt", "12_team_gate_after_reviews.json"),
]
for out, name in pairs:
    data = json.loads(Path("evidencias", name).read_text(encoding="utf-8"))
    text = (
        f"gate --source team --json\n"
        f"tests: total={data['tests']['total']} passed={data['tests']['passed']} failed={data['tests']['failed']}\n"
        f"findings={len(data['findings'])} verdict={data['verdict']} exit_code={data['exit_code']}\n"
    )
    Path("evidencias", out).write_text(text, encoding="utf-8")

before = json.loads(Path("evidencias/32_experiment_gate_before.json").read_text(encoding="utf-8"))
after = json.loads(Path("evidencias/33_experiment_gate_after.json").read_text(encoding="utf-8"))
text = (
    "gate --source team --json (main, antes del cambio)\n"
    f"verdict={before['verdict']} exit_code={before['exit_code']} "
    f"failed={before['tests']['failed']} findings={len(before['findings'])}\n"
    "gate --source team --json (rama experiment/rejected-diff, con ?all=1)\n"
    f"verdict={after['verdict']} exit_code={after['exit_code']} "
    f"failed={after['tests']['failed']} findings={len(after['findings'])}\n"
)
Path("evidencias/42_experiment_gate_summary.txt").write_text(text, encoding="utf-8")
print("ok")
