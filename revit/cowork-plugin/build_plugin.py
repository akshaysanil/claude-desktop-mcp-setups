#!/usr/bin/env python3
"""Build the revit-team plugin for Claude Cowork, and refresh its copy of the Revit MCP server.

  python3 build_plugin.py           check the plugin folder, then write Revit-Team-Plugin.zip
  python3 build_plugin.py --vendor  download the pinned upstream commit (checked by SHA-256), copy
                                    the server files into revit-team/server/upstream/ and write
                                    upstream/FILES.sha256

To move to a newer upstream commit: change UPSTREAM_COMMIT and UPSTREAM_SHA256, run --vendor,
read the diff of revit-team/server/upstream/, then build.

The build checks:
- every file in server/upstream/ matches FILES.sha256, and nothing else is there
- plugin.json and .mcp.json parse, and plugin.json's version is the one start.cmd uses
- every Revit tool an agent names exists on the server and isn't one the launcher removes
- start.cmd has Windows (CRLF) line endings, and there is no top-level bin/ folder
  (Cowork refuses a plugin that has one)
"""

import ast
import fnmatch
import hashlib
import io
import json
import re
import sys
import urllib.request
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PLUGIN = HERE / "revit-team"
SERVER = PLUGIN / "server"
UPSTREAM = SERVER / "upstream"
MANIFEST = UPSTREAM / "FILES.sha256"
OUTPUT = HERE / "Revit-Team-Plugin.zip"

UPSTREAM_REPO = "mcp-servers-for-revit/mcp-server-for-revit-python"
UPSTREAM_COMMIT = "6ca46b3ea96a8f7cce9894cf865d8f19ca2c549d"  # 2026-10-14, merge of PR #69
UPSTREAM_SHA256 = "96389d15995f1473e58d1a3439701c72b9e569fd967004c6ddde31efe87587c9"
UPSTREAM_URL = f"https://github.com/{UPSTREAM_REPO}/archive/{UPSTREAM_COMMIT}.zip"

# The server side only. The rest of upstream (MCP.tab, the other revit_mcp modules, startup.py)
# is the pyRevit extension, which the user installs in Revit from pyRevit's Extensions list.
VENDORED = [
    "LICENSE",
    "main.py",
    "revit_mcp/__init__.py",
    "revit_mcp/pairing.py",
    "tools/*.py",
]

TOOL_PREFIX = "mcp__plugin_revit-team_revit__"
ZIP_DATE = (2026, 1, 1, 0, 0, 0)


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def fail(message: str) -> None:
    sys.exit(f"build_plugin: {message}")


# --------------------------------------------------------------------------- vendor


def matches(relative: str, pattern: str) -> bool:
    """fnmatch, but * stays inside one folder (tools/*.py doesn't take tools/sub/x.py)."""
    return fnmatch.fnmatchcase(relative, pattern) and relative.count("/") == pattern.count("/")


def vendor() -> None:
    print(f"Downloading {UPSTREAM_URL}")
    with urllib.request.urlopen(UPSTREAM_URL, timeout=120) as response:
        archive = response.read()
    actual = sha256(archive)
    if actual != UPSTREAM_SHA256:
        fail(f"upstream archive SHA-256 is {actual}, expected {UPSTREAM_SHA256}. Not vendored.")

    files = {}
    with zipfile.ZipFile(io.BytesIO(archive)) as zf:
        for name in zf.namelist():
            if name.endswith("/"):
                continue
            relative = name.split("/", 1)[1]  # drop the "<repo>-<commit>/" folder
            if any(matches(relative, pattern) for pattern in VENDORED):
                files[relative] = zf.read(name)
    for pattern in VENDORED:
        if not any(matches(name, pattern) for name in files):
            fail(f"the upstream archive has no file matching {pattern}")

    if UPSTREAM.exists():
        for old in sorted(UPSTREAM.rglob("*"), reverse=True):
            old.rmdir() if old.is_dir() else old.unlink()
    for relative, data in sorted(files.items()):
        target = UPSTREAM / relative
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)

    lines = [
        f"# Unchanged files of https://github.com/{UPSTREAM_REPO}",
        f"# commit {UPSTREAM_COMMIT}",
        f"# archive {UPSTREAM_URL}",
        f"# archive SHA-256 {UPSTREAM_SHA256}",
        "# Written by build_plugin.py --vendor; the build checks every file against this list.",
    ]
    lines += [f"{sha256(data)}  {relative}" for relative, data in sorted(files.items())]
    MANIFEST.write_text("\n".join(lines) + "\n", encoding="ascii")
    print(f"Vendored {len(files)} files into {UPSTREAM.relative_to(HERE)}")


# --------------------------------------------------------------------------- checks


def check_upstream() -> None:
    if not MANIFEST.is_file():
        fail(f"{MANIFEST.relative_to(HERE)} is missing; run --vendor first")
    expected = {}
    for line in MANIFEST.read_text(encoding="ascii").splitlines():
        if line and not line.startswith("#"):
            digest, relative = line.split("  ", 1)
            expected[relative] = digest
    present = {
        path.relative_to(UPSTREAM).as_posix()
        for path in UPSTREAM.rglob("*")
        if path.is_file() and path != MANIFEST and "__pycache__" not in path.parts
    }
    if present != set(expected):
        fail(f"server/upstream differs from FILES.sha256: extra {sorted(present - set(expected))}, "
             f"missing {sorted(set(expected) - present)}")
    for relative, digest in expected.items():
        if sha256((UPSTREAM / relative).read_bytes()) != digest:
            fail(f"server/upstream/{relative} was changed (SHA-256 differs from FILES.sha256)")


def literal_assignment(path: Path, name: str):
    """The value of a top-level NAME = <literal> (frozenset({...}) allowed) in a Python file."""
    for node in ast.parse(path.read_text(encoding="utf-8")).body:
        if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == name for t in node.targets):
            value = node.value
            if isinstance(value, ast.Call) and getattr(value.func, "id", "") == "frozenset":
                value = value.args[0]
            return ast.literal_eval(value)
    fail(f"{path.name} has no {name} = ...")


def check_plugin() -> None:
    manifest = json.loads((PLUGIN / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    if manifest.get("name") != "revit-team":
        fail("plugin.json name must stay revit-team: the agents' tool names depend on it")
    mcp = json.loads((PLUGIN / ".mcp.json").read_text(encoding="utf-8"))
    if list(mcp.get("mcpServers", {})) != ["revit"]:
        fail(".mcp.json must define exactly one server, named revit: the agents' tool names depend on it")

    start = (SERVER / "start.cmd").read_bytes()
    if b"\n" in start.replace(b"\r\n", b""):
        fail("server/start.cmd must have CRLF line endings")
    version = re.search(rb'set "PLUGIN_VERSION=([^"]+)"', start)
    if not version or version.group(1).decode() != manifest.get("version"):
        fail("server/start.cmd PLUGIN_VERSION must equal plugin.json version")

    if (PLUGIN / "bin").exists():
        fail("a top-level bin/ folder stops Cowork from installing the plugin")

    all_tools = set(literal_assignment(UPSTREAM / "tools" / "catalog.py", "TOOL_DESCRIPTIONS"))
    removed = set(literal_assignment(SERVER / "revit_team_mcp.py", "REMOVED_TOOLS"))
    if not removed <= all_tools:
        fail(f"REMOVED_TOOLS names tools the server doesn't have: {sorted(removed - all_tools)}")
    served = all_tools - removed
    for agent in sorted((PLUGIN / "agents").glob("*.md")):
        named = set(re.findall(re.escape(TOOL_PREFIX) + r"([a-z_]+)", agent.read_text(encoding="utf-8")))
        if not named:
            fail(f"agents/{agent.name} names no Revit tool")
        unknown = named - all_tools
        if unknown:
            fail(f"agents/{agent.name} names tools the server doesn't have: {sorted(unknown)}")
        if agent.name != "report-writer.md" and named & removed:
            fail(f"agents/{agent.name} gives a removed tool: {sorted(named & removed)}")
    print(f"Checked: upstream files, manifests, start.cmd, agents ({len(served)} Revit tools served)")


# --------------------------------------------------------------------------- build


def build() -> None:
    check_upstream()
    check_plugin()
    files = sorted(
        path for path in PLUGIN.rglob("*")
        if path.is_file() and "__pycache__" not in path.parts and path.suffix != ".pyc"
    )
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in files:
            info = zipfile.ZipInfo(path.relative_to(PLUGIN).as_posix(), ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, path.read_bytes())
    OUTPUT.write_bytes(buffer.getvalue())
    print(f"Wrote {OUTPUT.relative_to(HERE.parent.parent)} ({len(files)} files)")
    print(f"SHA-256 {sha256(buffer.getvalue())}")


if __name__ == "__main__":
    if sys.argv[1:] == ["--vendor"]:
        vendor()
    elif sys.argv[1:]:
        fail("usage: build_plugin.py [--vendor]")
    else:
        build()
