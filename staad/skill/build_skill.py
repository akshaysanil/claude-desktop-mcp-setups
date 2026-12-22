#!/usr/bin/env python3
"""Check the staad-company-standard skill and write STAAD-Company-Standard-Skill.zip for upload to Claude.

  python3 build_skill.py

The zip holds the folder staad-company-standard/ with SKILL.md in it, which is what Claude's
"Upload plugin" (or the older Customize > Skills > Upload a skill) expects.

The check (check_skill, also used by ../cowork-plugin/build_plugin.py):
- SKILL.md starts with front matter that has exactly name and description
- name equals the folder name, uses only a-z, 0-9 and hyphens (at most 64), and has no reserved word
- description is 1 to 1024 characters and has no < or >
- the file is UTF-8 with LF line endings
It also reports how many TO FILL rules are left for the company to fill in.
"""

import hashlib
import io
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE / "staad-company-standard"
OUTPUT = HERE / "STAAD-Company-Standard-Skill.zip"
ZIP_DATE = (2026, 1, 1, 0, 0, 0)
RESERVED = ("anthropic", "claude")


def fail(message: str) -> None:
    sys.exit(f"build_skill: {message}")


def front_matter(text: str) -> dict:
    match = re.match(r"---\n(.*?)\n---\n", text, re.S)
    if not match:
        fail("SKILL.md must start with front matter between two --- lines")
    fields = {}
    for line in match.group(1).splitlines():
        key, sep, value = line.partition(":")
        if not sep or not key.strip() or key != key.strip():
            fail(f"front matter line isn't 'key: value': {line!r}")
        fields[key] = value.strip()
    return fields


def check_skill(folder: Path = SKILL) -> str:
    """Check a skill folder; return its SKILL.md text."""
    path = folder / "SKILL.md"
    if not path.is_file():
        fail(f"{path} is missing")
    data = path.read_bytes()
    if b"\r" in data:
        fail("SKILL.md must have LF line endings")
    text = data.decode("utf-8")
    fields = front_matter(text)
    if set(fields) != {"name", "description"}:
        fail(f"front matter must have exactly name and description, has {sorted(fields)}")
    name, description = fields["name"], fields["description"]
    if name != folder.name:
        fail(f"name {name!r} must equal the folder name {folder.name!r}")
    if not re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", name) or len(name) > 64:
        fail(f"name {name!r}: use a-z, 0-9 and single hyphens, at most 64 characters")
    if any(word in name for word in RESERVED):
        fail(f"name {name!r} must not contain {' or '.join(RESERVED)}")
    if not 1 <= len(description) <= 1024:
        fail(f"description is {len(description)} characters; it must be 1 to 1024")
    if "<" in description or ">" in description:
        fail("description must not contain < or >")
    return text


def build() -> None:
    text = check_skill()
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(p for p in SKILL.rglob("*") if p.is_file()):
            info = zipfile.ZipInfo(path.relative_to(HERE).as_posix(), ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, path.read_bytes())
    OUTPUT.write_bytes(buffer.getvalue())
    rules = text.split("\n## ", 1)[-1]  # the intro explains TO FILL; count only the rules
    print(f"Checked {SKILL.name}/SKILL.md ({rules.count('TO FILL')} TO FILL rules left for the company)")
    print(f"Wrote {OUTPUT.name}")
    print(f"SHA-256 {hashlib.sha256(buffer.getvalue()).hexdigest()}")


if __name__ == "__main__":
    if sys.argv[1:]:
        fail("usage: build_skill.py")
    build()
