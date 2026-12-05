from pathlib import Path

parts = []
for name in (
    "43_final_gate_team.txt",
    "45_final_gate_ai.txt",
    "47_final_audit_ai_static.txt",
    "50_final_gitignore.txt",
):
    parts.append(Path("evidencias", name).read_text(encoding="utf-8").strip())
Path("evidencias/54_final_checks_summary.txt").write_text("\n\n".join(parts) + "\n", encoding="utf-8")
print(Path("evidencias/54_final_checks_summary.txt").read_text(encoding="utf-8"))
