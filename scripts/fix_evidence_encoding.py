from pathlib import Path

root = Path("evidencias")
changed = []
for path in sorted(root.glob("*")):
    if path.suffix not in {".txt", ".md", ".diff"}:
        continue
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-16", "utf-8"):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        continue
    fixed_lines = []
    fixes = 0
    for line in text.splitlines():
        try:
            candidate = line.encode("cp850").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            fixed_lines.append(line)
            continue
        if candidate != line:
            fixes += 1
        fixed_lines.append(candidate)
    fixed = "\n".join(fixed_lines) + "\n"
    if fixes or encoding != "utf-8":
        path.write_text(fixed, encoding="utf-8")
        changed.append(f"{path.name}: encoding={encoding} fixed_lines={fixes}")
print("\n".join(changed))
