import json
import subprocess
import sys
from pathlib import Path

PY = str(Path(".venv/Scripts/python.exe"))
OUT = Path("evidencias")


def run(name, args, ok_codes=(0,)):
    proc = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace")
    (OUT / name).write_text(proc.stdout + proc.stderr, encoding="utf-8")
    return proc.returncode


checks = []
checks.append(("43_final_gate_team.txt", run("43_final_gate_team.txt", [PY, "manage.py", "gate", "--source", "team"])))
checks.append(("44_final_gate_team.json", run("44_final_gate_team.json", [PY, "manage.py", "gate", "--source", "team", "--json"])))
checks.append(("45_final_gate_ai.txt", run("45_final_gate_ai.txt", [PY, "manage.py", "gate", "--source", "ai"])))
checks.append(("46_final_gate_ai.json", run("46_final_gate_ai.json", [PY, "manage.py", "gate", "--source", "ai", "--json"])))
checks.append(("47_final_audit_ai_static.txt", run("47_final_audit_ai_static.txt", [PY, "manage.py", "audit", "--source", "ai", "--only", "static"])))
checks.append(("48_final_audit_team_static.txt", run("48_final_audit_team_static.txt", [PY, "manage.py", "audit", "--source", "team", "--only", "static"])))

grep = [
    "git", "grep", "-n", "-E",
    r"sk_(live|test|demo)_[A-Za-z0-9]{8,}|AKIA[0-9A-Z]{16}",
    "--", "shop/ai", "shop/team", "config",
]
checks.append(("49_final_secret_grep.txt", run("49_final_secret_grep.txt", grep)))

ignore = subprocess.run(
    ["git", "check-ignore", "-v", ".env", "sandbox/.env"],
    capture_output=True, text=True, encoding="utf-8", errors="replace",
)
(OUT / "50_final_gitignore.txt").write_text(ignore.stdout + ignore.stderr, encoding="utf-8")
checks.append(("50_final_gitignore.txt", ignore.returncode))

status = subprocess.run(["git", "status", "--short"], capture_output=True, text=True, encoding="utf-8", errors="replace")
(OUT / "51_final_status.txt").write_text(status.stdout + status.stderr, encoding="utf-8")
checks.append(("51_final_status.txt", status.returncode))

log = subprocess.run(["git", "log", "--oneline", "-25"], capture_output=True, text=True, encoding="utf-8", errors="replace")
(OUT / "52_final_log.txt").write_text(log.stdout + log.stderr, encoding="utf-8")
checks.append(("52_final_log.txt", log.returncode))

summary = {
    "checks": [{"file": name, "exit_code": code} for name, code in checks],
    "gates": {},
}
for name in ("44_final_gate_team.json", "46_final_gate_ai.json"):
    summary["gates"][name] = json.loads((OUT / name).read_text(encoding="utf-8"))
(OUT / "53_final_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(summary, ensure_ascii=False, indent=2))
