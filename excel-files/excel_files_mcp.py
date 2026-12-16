"""Starts excel-mcp-server 2.5.4 (haris-musa/excel-mcp-server) for Claude Desktop.

The server itself is installed unchanged from PyPI. At start-up this launcher adds:

- find_workbooks, a read-only tool that finds Excel files on this PC by words from
  their file name or folder, so a user can say "the Mosque file in Documents"
  instead of typing a full path;
- the user's real Desktop, Documents, Downloads and OneDrive folders and the local
  drives, in the server's instructions to Claude;
- clearer messages when a path is wrong, a file is not found, or a workbook cannot
  be saved because it is open in Excel.

It only lists file names; it never opens, changes or sends anything else.
The setup passes the user's folders in EXCEL_FILES_MCP_FOLDERS as "Name=Path|Name=Path".
With any other server version the launcher adds nothing and starts the server as is.
"""

import os
import re
import string
import sys
import time
from collections import deque
from datetime import datetime
from pathlib import Path
from typing import Annotated, Any

EXPECTED_VERSION = "2.5.4"
FOLDERS_VARIABLE = "EXCEL_FILES_MCP_FOLDERS"
SEARCH_SECONDS = 20.0
MAX_MATCHES = 25
MAX_CLOSE_MATCHES = 10
MAX_CANDIDATES = 5000
OLD_FORMATS = frozenset({".xls", ".xlsb"})
SKIPPED_FOLDERS = frozenset(
    {
        "appdata",
        "application data",
        "local settings",
        "windows",
        "windows.old",
        "program files",
        "program files (x86)",
        "programdata",
        "system volume information",
        "recovery",
        "perflogs",
        "msocache",
        "config.msi",
        "onedrivetemp",
        "node_modules",
        "__pycache__",
    }
)
FIND_HINT = "Call find_workbooks with words from the file name to get its full path."
NETWORK_HINT = (
    "Files on network folders cannot be opened here: ask the user to copy the file "
    "to their Documents folder first."
)
OPEN_IN_EXCEL_HINT = (
    "If the workbook is open in Excel or another program, ask the user to save and "
    "close it there, then try again."
)


def user_folders() -> list[tuple[str, Path]]:
    """The user's main folders, as the setup found them, that exist now."""
    folders: list[tuple[str, Path]] = []
    for item in os.environ.get(FOLDERS_VARIABLE, "").split("|"):
        name, separator, path = item.partition("=")
        if separator and name.strip() and path.strip():
            folders.append((name.strip(), Path(path.strip())))
    if not folders:
        home = Path.home()
        folders = [(name, home / name) for name in ("Desktop", "Documents", "Downloads")]
    return [(name, path) for name, path in folders if path.is_dir()]


def local_drives() -> list[Path]:
    """Fixed and removable drives (C:\\, E:\\ ...). Network and CD drives are left out."""
    if os.name != "nt":
        return []
    import ctypes

    kernel32 = ctypes.windll.kernel32
    kernel32.GetDriveTypeW.argtypes = [ctypes.c_wchar_p]
    kernel32.GetDriveTypeW.restype = ctypes.c_uint
    mask = kernel32.GetLogicalDrives()
    drives = []
    for index, letter in enumerate(string.ascii_uppercase):
        root = f"{letter}:\\"
        if mask & (1 << index) and kernel32.GetDriveTypeW(root) in (2, 3):  # removable, fixed
            drives.append(Path(root))
    return drives


def words(text: str) -> list[str]:
    """Letters and digits only, lower case: 'Mosque_138-Final.xlsx' -> mosque, 138, final, xlsx."""
    return re.findall(r"[^\W_]+", text.casefold())


def is_network_path(text: str) -> bool:
    return text.replace("/", "\\").startswith("\\\\")


def install() -> None:
    """Add the tool, instructions and messages to the server before it starts."""
    import excel_mcp.cli as cli
    import excel_mcp.server as server_module
    import excel_mcp.workspace as workspace_module
    from pydantic import Field

    from excel_mcp.errors import (
        InvalidArgumentError,
        PathNotAllowedError,
        WorkbookError,
        WorkbookNotFoundError,
    )
    from excel_mcp.paths import EXCEL_SUFFIXES, PathPolicy
    from excel_mcp.server.registry import ToolRegistry

    folders = user_folders()
    drives = local_drives()
    wanted_suffixes = EXCEL_SUFFIXES | OLD_FORMATS

    # 1. Instructions: name the user's real folders, and say how to find a workbook.
    original_instructions = server_module._instructions

    def instructions(settings: Any, paths: Any, only: Any) -> str:
        first, _, rest = original_instructions(settings, paths, only).partition("\n")
        extra = []
        if folders:
            listed = "; ".join(f"{name} = {path}" for name, path in folders)
            extra.append(f"This PC's folders: {listed}.")
        if drives:
            extra.append("Local drives: " + ", ".join(str(drive) for drive in drives) + ".")
        extra += [
            "When the user names a workbook without its full path (for example 'the budget "
            "file in Documents'), call find_workbooks with words from its name and folder, "
            "then use the full path it returns. If several files match, ask the user which "
            "one. Do not guess paths.",
            "Old .xls and .xlsb files cannot be opened: ask the user to open the file in "
            "Excel and save it as .xlsx (File > Save As).",
            "If a workbook cannot be saved because it is open in Excel, ask the user to save "
            "and close it there, then try again.",
        ]
        return "\n".join([first, *extra, rest] if rest else [first, *extra])

    server_module._instructions = instructions

    # 2. Messages: point Claude at find_workbooks when a path is wrong or missing.
    original_resolve = PathPolicy._resolve

    def resolve(self: Any, raw_path: str) -> Path:
        try:
            return original_resolve(self, raw_path)
        except PathNotAllowedError as error:
            hint = NETWORK_HINT if "network path" in str(error) else FIND_HINT
            raise PathNotAllowedError(f"{error} {hint}") from None

    PathPolicy._resolve = resolve

    original_resolve_existing = workspace_module.Workspace.resolve_existing

    def resolve_existing(self: Any, raw_path: str) -> Path:
        try:
            return original_resolve_existing(self, raw_path)
        except WorkbookNotFoundError as error:
            raise WorkbookNotFoundError(f"{error} {FIND_HINT}") from None

    workspace_module.Workspace.resolve_existing = resolve_existing

    original_write = workspace_module.write_atomically

    def write_atomically(path: Path, content: bytes) -> None:
        try:
            original_write(path, content)
        except WorkbookError as error:
            if path.exists():
                raise WorkbookError(f"{error} {OPEN_IN_EXCEL_HINT}") from None
            raise

    workspace_module.write_atomically = write_atomically

    # 3. The find_workbooks tool, added after the server's own tools.
    def search_roots(policy: Any, folder: str) -> tuple[list[Path], list[str]]:
        """Where to look, and extra words to match when `folder` is a name, not a path."""
        if folder.strip():
            if is_network_path(folder):
                raise PathNotAllowedError(f"{folder!r} is a network folder. {NETWORK_HINT}")
            given = Path(folder.strip()).expanduser()
            if given.is_absolute():
                if not given.is_dir():
                    raise InvalidArgumentError(
                        f"Folder {folder!r} does not exist. Leave folder empty to search all "
                        "of the user's folders."
                    )
                if policy.confined and not policy.allows(given.resolve()):
                    raise PathNotAllowedError(f"Folder {folder!r} is outside the allowed folders.")
                return [given], []
            # A name such as "Documents" or "Documents/Projects": start in that folder.
            head, *tail = given.parts
            for name, path in folders:
                if name.casefold() == head.casefold() and path.joinpath(*tail).is_dir():
                    return [path.joinpath(*tail)], []
            # Any other name ("other works"): search everywhere, matching it in the path.
            extra_words = words(folder)
        else:
            extra_words = []
        if policy.confined:
            return list(policy.allowed_dirs), extra_words
        return [path for _, path in folders] + [Path.home()] + drives, extra_words

    def skip_folder(name: str) -> bool:
        return name.startswith((".", "$", "~")) or name.casefold() in SKIPPED_FOLDERS

    def find_workbooks(
        name: Annotated[
            str,
            Field(
                description="Words from the workbook's file name, for example 'mosque 138'. "
                "Words can also come from its folder names, for example 'projects budget'."
            ),
        ],
        folder: Annotated[
            str,
            Field(
                description="Optional: a full folder path (E:\\Projects), or a folder the user "
                "named (Documents, Desktop, Downloads, OneDrive, 'other works'). "
                "Empty: search all of the user's folders and local drives."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Find Excel workbooks on this PC by words from their file name or folder, when the
        user has not given a full path. Looks in the user's Desktop, Documents, Downloads and
        OneDrive, then the rest of their profile and the local drives, for up to 20 seconds.
        Returns full paths; files matching every word come first, then the newest.
        If several files match, ask the user which one they mean."""
        policy: PathPolicy = workspace_policy[0]
        roots, folder_words = search_roots(policy, folder)
        query = list(dict.fromkeys(words(name) + folder_words))
        if not query:
            raise InvalidArgumentError("Give at least one word from the file name.")
        deadline = time.monotonic() + SEARCH_SECONDS
        searched: list[str] = []
        unfinished: list[str] = []
        finished: set[str] = set()
        candidates: list[tuple[int, int, float, str, int]] = []

        for root in roots:
            key = os.path.normcase(str(root))
            if key in finished or not root.is_dir():
                continue
            if time.monotonic() > deadline:
                unfinished.append(str(root))
                continue
            searched.append(str(root))
            queue = deque([str(root)])
            complete = True
            while queue:
                if time.monotonic() > deadline:
                    complete = False
                    break
                current = queue.popleft()
                try:
                    with os.scandir(current) as entries:
                        for entry in entries:
                            try:
                                is_junction = getattr(entry, "is_junction", lambda: False)()
                                if entry.is_dir(follow_symlinks=False) and not is_junction:
                                    if not skip_folder(entry.name) and (
                                        os.path.normcase(entry.path) not in finished
                                    ):
                                        queue.append(entry.path)
                                    continue
                                if not entry.is_file(follow_symlinks=False):
                                    continue
                                suffix = os.path.splitext(entry.name)[1].lower()
                                if suffix not in wanted_suffixes or entry.name.startswith(
                                    ("~$", ".~")
                                ):
                                    continue
                                path_text = " ".join(words(entry.path))
                                hits = sum(1 for word in query if word in path_text)
                                if not hits or len(candidates) >= MAX_CANDIDATES:
                                    continue
                                name_text = " ".join(words(os.path.splitext(entry.name)[0]))
                                in_name = sum(1 for word in query if word in name_text)
                                info = entry.stat()
                                candidates.append(
                                    (hits, in_name, info.st_mtime, entry.path, info.st_size)
                                )
                            except OSError:
                                continue
                except OSError:
                    continue
            if complete:
                finished.add(key)
            else:
                unfinished.append(str(root))

        # Keep the files that match the most words: every word if any do, else the closest.
        best = max((hits for hits, *_ in candidates), default=0)
        chosen = [item for item in candidates if item[0] == best]
        if best == len(query):
            limit, quality = MAX_MATCHES, "all words"
        else:
            limit, quality = MAX_CLOSE_MATCHES, "some words only (closest names)"
        chosen.sort(key=lambda item: (-item[1], -item[2]))
        matches = []
        for _, _, modified, path, size in chosen[:limit]:
            if policy.confined and not policy.allows(Path(path)):
                continue
            match: dict[str, Any] = {
                "path": path,
                "bytes": size,
                "modified": datetime.fromtimestamp(modified).strftime("%Y-%m-%d %H:%M"),
            }
            if Path(path).suffix.lower() in OLD_FORMATS:
                match["can_open"] = False
            matches.append(match)

        result: dict[str, Any] = {
            "matched": quality if matches else "nothing",
            "matches": matches,
        }
        if len(chosen) > limit:
            result["more"] = len(chosen) - limit
        if not matches or unfinished:
            result["searched"] = searched
        if unfinished:
            result["not_finished"] = unfinished
            result["note"] = (
                "The time limit was reached before every folder was searched. If the file "
                "is not listed, ask the user which folder or drive it is in."
            )
        if any(match.get("can_open") is False for match in matches):
            result["old_format"] = (
                ".xls and .xlsb files cannot be opened here: ask the user to open the file "
                "in Excel and save it as .xlsx (File > Save As)."
            )
        return result

    workspace_policy: list[Any] = []
    original_create_server = server_module.create_server

    def create_server(settings: Any) -> Any:
        server = original_create_server(settings)
        workspace_policy[:] = [PathPolicy(settings.allowed_dirs)]
        ToolRegistry(server, settings.read_only).reader("Find workbooks")(find_workbooks)
        return server

    cli.create_server = create_server


def main() -> None:
    import excel_mcp
    import excel_mcp.cli as cli

    if excel_mcp.__version__ == EXPECTED_VERSION:
        install()
    else:
        print(
            f"excel_files_mcp: excel-mcp-server {excel_mcp.__version__} found, "
            f"{EXPECTED_VERSION} expected; starting it without find_workbooks.",
            file=sys.stderr,
        )
    cli.main()


if __name__ == "__main__":
    main()
