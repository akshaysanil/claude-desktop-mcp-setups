#!/usr/bin/env python3
"""Build the staad-team plugin for Claude Cowork: STAAD-Team-Plugin.zip.

  python3 build_plugin.py                check, validate with `claude plugin validate` if claude is
                                         installed, then write the zip
  python3 build_plugin.py --no-validate  the same without `claude plugin validate`

The company standard skill isn't kept in this folder: the build copies it from
../skill/staad-company-standard/, so the uploadable skill and the plugin always carry the same rules.

The plugin has no MCP server of its own. Its agents use the tools of Bentley's OpenSTAAD MCP Server
extension, which the STAAD setup (../setup-staad-mcp.ps1) installs in Claude Desktop. A server here
would give Claude every STAAD tool twice.

The build checks:
- plugin.json parses, its name is staad-team and its version is x.y.z
- there is no .mcp.json and no top-level bin/ folder (Cowork refuses a plugin that has one)
- each agent has name (equal to its file name) and description; only report-writer has a tools
  list, and it names no STAAD tool; no agent names an mcp__ tool (the extension's tool names
  aren't the same everywhere, so the STAAD agents take the tools they inherit)
- each command has a description, and every agent it hands work to exists
- the skill passes ../skill/build_skill.py's check
- every text file is UTF-8 with LF line endings
"""

import hashlib
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PLUGIN = HERE / "staad-team"
SKILL_HOME = HERE.parent / "skill"
SKILL = SKILL_HOME / "staad-company-standard"
OUTPUT = HERE / "STAAD-Team-Plugin.zip"
ZIP_DATE = (2026, 1, 1, 0, 0, 0)

STAAD_TOOLS = {"discover_api", "read_skills", "list_instances", "get_status", "execute_code"}
TOOLS_ALLOWED = {"report-writer"}  # the one agent that must not inherit the STAAD tools

sys.dont_write_bytecode = True  # no __pycache__ in ../skill/
sys.path.insert(0, str(SKILL_HOME))
from build_skill import check_skill  # noqa: E402


def fail(message: str) -> None:
    sys.exit(f"build_plugin: {message}")


def front_matter(path: Path) -> dict:
    text = path.read_text(encoding="utf-8")
    match = re.match(r"---\n(.*?)\n---\n", text, re.S)
    if not match:
        fail(f"{path.relative_to(HERE)} must start with front matter between two --- lines")
    fields = {}
    for line in match.group(1).splitlines():
        key, sep, value = line.partition(":")
        if not sep:
            fail(f"{path.relative_to(HERE)}: front matter line isn't 'key: value': {line!r}")
        fields[key.strip()] = value.strip()
    return fields


def check_plugin() -> None:
    manifest = json.loads((PLUGIN / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    if manifest.get("name") != "staad-team":
        fail("plugin.json name must be staad-team: the commands are /staad-team:<name>")
    if not re.fullmatch(r"\d+\.\d+\.\d+", str(manifest.get("version", ""))):
        fail("plugin.json version must look like 0.1.0")
    if (PLUGIN / ".mcp.json").exists():
        fail(".mcp.json found: the plugin uses the OpenSTAAD extension, and a server here gives every tool twice")
    if (PLUGIN / "bin").exists():
        fail("a top-level bin/ folder stops Cowork from installing the plugin")
    if (PLUGIN / "skills").exists():
        fail("staad-team/skills/ found: the build adds the skill from ../skill/, so remove this folder")

    for path in sorted(PLUGIN.rglob("*")):
        if path.is_file() and path.suffix in {".md", ".json"}:
            data = path.read_bytes()
            if b"\r" in data:
                fail(f"{path.relative_to(HERE)} must have LF line endings")
            data.decode("utf-8")

    agents = {}
    for path in sorted((PLUGIN / "agents").glob("*.md")):
        fields = front_matter(path)
        if fields.get("name") != path.stem or not fields.get("description"):
            fail(f"agents/{path.name} needs name: {path.stem} and a description")
        if "mcp__" in path.read_text(encoding="utf-8").split("\n---\n", 1)[0]:
            fail(f"agents/{path.name} names an mcp__ tool; the STAAD agents must inherit the extension's tools")
        if "tools" in fields and path.stem not in TOOLS_ALLOWED:
            fail(f"agents/{path.name} has a tools list, so it would lose the STAAD tools")
        agents[path.stem] = fields
    for name in TOOLS_ALLOWED:
        tools = {t.strip() for t in agents.get(name, {}).get("tools", "").split(",") if t.strip()}
        if not tools:
            fail(f"agents/{name}.md needs a tools list without STAAD tools")
        if tools & STAAD_TOOLS:
            fail(f"agents/{name}.md must not have STAAD tools: {sorted(tools & STAAD_TOOLS)}")

    commands = sorted((PLUGIN / "commands").glob("*.md"))
    if not commands:
        fail("no commands found")
    for path in commands:
        if not front_matter(path).get("description"):
            fail(f"commands/{path.name} needs a description")
        named = set(re.findall(r"the ([a-z-]+) agent", path.read_text(encoding="utf-8")))
        if named - set(agents):
            fail(f"commands/{path.name} hands work to agents that don't exist: {sorted(named - set(agents))}")
        if f"the {SKILL.name} skill" not in path.read_text(encoding="utf-8"):
            fail(f"commands/{path.name} should load the {SKILL.name} skill")
    print(f"Checked: manifest, {len(agents)} agents, {len(commands)} commands")


def stage(root: Path) -> list[Path]:
    """Copy the plugin and the skill into root; return the staged files."""
    shutil.copytree(PLUGIN, root, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"), dirs_exist_ok=True)
    shutil.copytree(SKILL, root / "skills" / SKILL.name)
    return sorted(p for p in root.rglob("*") if p.is_file())


def validate(root: Path) -> None:
    claude = shutil.which("claude")
    if not claude:
        print("Skipped `claude plugin validate`: claude isn't installed here")
        return
    run = subprocess.run([claude, "plugin", "validate", str(root)], capture_output=True, text=True, timeout=120)
    output = (run.stdout + run.stderr).strip()
    if run.returncode != 0:
        fail(f"`claude plugin validate` failed:\n{output}")
    print(f"claude plugin validate: {output.splitlines()[-1] if output else 'passed'}")


def build(run_validate: bool) -> None:
    check_plugin()
    check_skill(SKILL)
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp) / "staad-team"
        files = stage(root)
        if run_validate:
            validate(root)
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for path in files:
                info = zipfile.ZipInfo(path.relative_to(root).as_posix(), ZIP_DATE)
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o644 << 16
                zf.writestr(info, path.read_bytes())
    OUTPUT.write_bytes(buffer.getvalue())
    print(f"Wrote {OUTPUT.name} ({len(files)} files)")
    print(f"SHA-256 {hashlib.sha256(buffer.getvalue()).hexdigest()}")


if __name__ == "__main__":
    args = sys.argv[1:]
    if args not in ([], ["--no-validate"]):
        fail("usage: build_plugin.py [--no-validate]")
    build(run_validate=not args)
