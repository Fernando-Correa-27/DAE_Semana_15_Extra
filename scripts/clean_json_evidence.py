import json
from pathlib import Path

root = Path("evidencias")
codes = []
for path in sorted(root.glob("*.json")):
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-16", "utf-8"):
        try:
            text_raw = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        print(f"SKIP {path.name}: unknown encoding")
        continue
    lines = [line for line in text_raw.splitlines() if not line.startswith("EXIT_CODE=")]
    text = "\n".join(lines).strip() + "\n"
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        print(f"SKIP {path.name}: {exc}")
        continue
    path.write_text(text, encoding="utf-8")
    codes.append(f"{path.name}: exit_code={data.get('exit_code')} verdict={data.get('verdict')}")

Path("evidencias/exit_codes.txt").write_text("\n".join(codes) + "\n", encoding="utf-8")
print("\n".join(codes))
