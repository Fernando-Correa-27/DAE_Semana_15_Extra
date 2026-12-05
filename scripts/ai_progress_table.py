import json
from pathlib import Path

stages = [
    ("Estado inicial (ai-original)", "19_ai_gate_initial.json"),
    ("Arreglo 1: permiso del catálogo", "20_ai_gate_after_permission.json"),
    ("Arreglo 2: búsqueda con el ORM", "21_ai_gate_after_search.json"),
    ("Arreglo 3: precio y total del servidor", "22_ai_gate_after_price.json"),
    ("Arreglo 4: pedido solo de su dueño", "23_ai_gate_after_idor.json"),
    ("Arreglo 5: reseñas escapadas", "24_ai_gate_after_xss.json"),
    ("Arreglo 6: clave desde el entorno", "26_ai_gate_final.json"),
]
lines = [
    "| Etapa | Pruebas que fallan | Hallazgos | Veredicto | Código |",
    "|---|---:|---:|---|---:|",
]
for label, name in stages:
    data = json.loads(Path("evidencias", name).read_text(encoding="utf-8"))
    lines.append(
        f"| {label} | {data['tests']['failed']} | {len(data['findings'])} | {data['verdict']} | {data['exit_code']} |"
    )
Path("evidencias/37_ai_fix_progress.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
print("\n".join(lines))
