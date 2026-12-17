"""Starts office-powerpoint-mcp-server 2.0.7 (GongRzhe/Office-PowerPoint-MCP-Server) for Claude Desktop.

The server itself is installed unchanged from PyPI. At start-up this launcher:

- fixes the server's bug #19: a presentation made or opened with create_presentation,
  create_presentation_from_template or open_presentation becomes the current one, so the
  other tools work on it without being given its id;
- makes save_presentation careful: it needs a full path ending in .pptx (.pptm for a deck
  with macros), never saves into a folder that does not exist (Claude asks the user, then
  calls create_folder), never replaces another file that exists unless the user agreed
  (overwrite), writes a temporary file first so a failed save cannot damage the old file,
  and says so plainly when PowerPoint has the file open;
- removes manage_fonts (it writes font files anywhere and is not needed for slides) and
  get_server_info (its numbers are out of date), and checks manage_image's output_path;
- adds find_presentations and find_folders, read-only tools that find presentations and
  folders anywhere on this PC by words from their names, and create_folder;
- adds live_* tools that work on a presentation open in the PowerPoint app, through
  PowerPoint's own automation (COM). The user watches each change appear and can undo it
  with Ctrl+Z, and nothing is saved until they save it (or ask Claude to). A file Claude
  opens there opens with its macros turned off;
- puts the user's real folders and the local drives in the server's instructions to Claude.

It runs from its own folder, so a .env file in the folder Claude Desktop starts it from is
not read, and it keeps the server's start-up messages off stdout, where they would mix
with the messages to Claude.

Every call to PowerPoint runs on one thread and is given up after PPT_SECONDS, so a dialog
box left open in PowerPoint makes a tool say "PowerPoint is busy" instead of freezing
Claude. find_presentations and find_folders only list names; they never open or send
anything. Nothing here uses the network.
The setup passes the user's folders in POWERPOINT_MCP_FOLDERS as "Name=Path|Name=Path".
With any other server version the launcher adds nothing and starts the server as is.
"""

import contextlib
import functools
import os
import queue
import re
import shutil
import string
import sys
import tempfile
import threading
import time
from collections import deque
from collections.abc import Callable, Iterator
from datetime import datetime
from pathlib import Path
from typing import Annotated, Any
from urllib.parse import unquote, urlparse

from pydantic import Field

EXPECTED_VERSION = "2.0.7"
SERVER_MODULE = "ppt_mcp_server"
FOLDERS_VARIABLE = "POWERPOINT_MCP_FOLDERS"
FIRST_SEARCH_SECONDS = 25.0  # longest the first search waits before answering with what it has
SEARCH_SECONDS = 8.0  # the same for later searches, which also have the last scan's results
INDEX_MAX_AGE = 60.0  # a finished scan is reused this long (seconds), then walked again
MAX_INDEXED = 200_000
MAX_FOLDERS = 300_000
MAX_MATCHES = 25
MAX_CLOSE_MATCHES = 10
MAX_FOLDER_MATCHES = 15
PPT_SECONDS = 30.0  # longest wait for PowerPoint to answer one request
OPEN_SECONDS = 90.0  # the same for opening or saving a presentation (big or OneDrive files)
RETRY_SECONDS = 8.0  # how long to keep retrying when PowerPoint says it is busy
MAX_REPLACEMENTS = 5000
MAX_TABLE_CELLS = 600
MAX_READ_SLIDES = 60
MAX_SHAPE_TEXT = 4000  # characters of one shape's text that live_read returns
MAX_READ_CELLS = 400
ON_WINDOWS = os.name == "nt"
PPT_SUFFIXES = frozenset(
    {".pptx", ".pptm", ".ppt", ".potx", ".potm", ".pot", ".ppsx", ".ppsm", ".pps", ".odp"}
)
FILE_TOOL_SUFFIXES = frozenset({".pptx", ".pptm"})  # what the server's own tools can open
OOXML_SUFFIXES = frozenset({".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm"})
MACRO_SUFFIXES = frozenset({".pptm", ".potm", ".ppsm", ".ppt", ".pot", ".pps"})  # can hold macros
TEMPLATE_SUFFIXES = frozenset({".potx", ".potm", ".pot", ".pptx", ".pptm"})
IMAGE_SUFFIXES = frozenset(
    {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".svg"}
)
ENHANCED_IMAGE_SUFFIXES = frozenset({".png", ".jpg", ".jpeg"})
MACRO_CONTENT_TYPE = "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # an encrypted (password) Office file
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
FIND_HINT = "Call find_presentations with words from the file name to get its full path."
NEW_FOLDER_HINT = (
    "If the user named a folder that exists, call find_folders to get its full path. "
    "Otherwise ask the user whether to create this folder, giving its full path; only if "
    "they agree, call create_folder, then try again."
)
OPEN_IN_POWERPOINT_HINT = (
    "The presentation is probably open in PowerPoint, which locks the file. Use the live_ "
    "tools (live_open_presentation, then live_read, live_add_slide, live_set_text...) to "
    "change it in the open PowerPoint window, where the user sees each change, or ask the "
    "user to close it in PowerPoint first."
)
BUSY_HINT = (
    "A dialog box may be open in PowerPoint (for example Save As, a sign-in or a "
    "'file in use' message), or the user may be in the middle of something there. Ask the "
    "user to look at PowerPoint, close any dialog box, then try again."
)


# --------------------------------------------------------------------------- folders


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


def onedrive_roots() -> list[Path]:
    """OneDrive folders on this PC, used to match a local path to a deck PowerPoint shows by URL."""
    roots = []
    for variable in ("OneDriveCommercial", "OneDriveConsumer", "OneDrive"):
        value = os.environ.get(variable, "")
        if value and Path(value).is_dir():
            roots.append(Path(value))
    for name, path in user_folders():
        if name.casefold().startswith("onedrive"):
            roots.append(path)
    return roots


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


# --------------------------------------------------------------------------- search


def words(text: str) -> list[str]:
    """Letters and digits only, lower case: 'Site_Visit-v2.pptx' -> site, visit, v2, pptx."""
    return re.findall(r"[^\W_]+", text.casefold())


def key_of(path: str) -> str:
    return os.path.normcase(os.path.normpath(path))


def skip_folder(name: str) -> bool:
    return name.startswith((".", "$", "~")) or name.casefold() in SKIPPED_FOLDERS


Entry = tuple[str, int, float, str, str]  # path, bytes, modified, words of path, of name


def entry(path: str, size: int, modified: float) -> Entry:
    name = os.path.splitext(os.path.basename(path))[0]
    return path, size, modified, " ".join(words(path)), " ".join(words(name))


def walk_presentations(
    root: Path,
    skip: set[str],
    deadline: float | None = None,
    on_folder: Callable[[str], None] | None = None,
) -> Iterator[tuple[str, int, float]]:
    """Every presentation under root, nearest folders first: (path, bytes, modified).

    Leaves out system and program folders, hidden folders, junctions, folders whose key is
    in skip, and Office's own ~$ lock files. Each folder it will look in is passed to
    on_folder. Raises TimeoutError at deadline.
    """
    pending = deque([str(root)])
    while pending:
        if deadline is not None and time.monotonic() > deadline:
            raise TimeoutError
        current = pending.popleft()
        try:
            entries = os.scandir(current)
        except OSError:
            continue
        with entries:
            for item in entries:
                try:
                    if item.is_dir(follow_symlinks=False):
                        if getattr(item, "is_junction", lambda: False)():
                            continue
                        if not skip_folder(item.name) and key_of(item.path) not in skip:
                            pending.append(item.path)
                            if on_folder is not None:
                                on_folder(item.path)
                        continue
                    if item.name.startswith(("~$", ".~")):
                        continue
                    if os.path.splitext(item.name)[1].lower() not in PPT_SUFFIXES:
                        continue
                    if not item.is_file(follow_symlinks=False):
                        continue
                    info = item.stat(follow_symlinks=False)
                    yield item.path, info.st_size, info.st_mtime
                except OSError:
                    continue


class PcIndex:
    """The presentations and folders on this PC's local drives, found by one scan in the
    background.

    The first search starts the scan. It walks the user's own folders first, one after
    another (usually a few seconds), then the rest of their profile and every local drive
    at the same time, and it keeps going after that search has answered, so a later search
    sees the whole PC. A finished scan is reused for INDEX_MAX_AGE seconds; after that the
    next search starts a new one, using the old results until the new scan finds more.
    """

    def __init__(self, folders: Callable[[], list[Path]], others: Callable[[], list[Path]]):
        self._folders = folders
        self._others = others
        self._lock = threading.Lock()
        self._old: dict[str, Entry] = {}
        self._new: dict[str, Entry] = {}
        self._old_dirs: dict[str, str] = {}
        self._new_dirs: dict[str, str] = {}
        self._thread: threading.Thread | None = None
        self._finished_at: float | None = None
        self._folders_done = threading.Event()
        self._unfinished: list[str] = []
        self.full = False  # stopped adding files at MAX_INDEXED
        self.folders_full = False  # stopped adding folders at MAX_FOLDERS
        self.searched_before = False  # a scan has finished once: its results are there

    def refresh(self) -> None:
        """Start a scan unless one is running or the last one is recent."""
        with self._lock:
            if self._thread is not None and self._thread.is_alive():
                return
            if (
                self._finished_at is not None
                and time.monotonic() - self._finished_at < INDEX_MAX_AGE
            ):
                return
            self._new = {}
            self._new_dirs = {}
            self._folders_done.clear()
            self._thread = threading.Thread(
                target=self._scan, name="find-presentations", daemon=True
            )
            self._thread.start()

    def learn_folder(self, path: str) -> None:
        """A folder made just now (create_folder), so find_folders finds it at once."""
        with self._lock:
            self._new_dirs[key_of(path)] = path
            self._old_dirs[key_of(path)] = path

    def _add_folder(self, path: str) -> None:
        with self._lock:
            if len(self._new_dirs) >= MAX_FOLDERS:
                self.folders_full = True
                return
            self._new_dirs[key_of(path)] = path

    def _add(self, found: Iterator[tuple[str, int, float]]) -> None:
        for path, size, modified in found:
            item = entry(path, size, modified)
            with self._lock:
                if len(self._new) >= MAX_INDEXED:
                    self.full = True
                    return
                self._new[key_of(path)] = item

    def _finish(self, root: Path) -> None:
        with self._lock:
            self._unfinished = [
                path for path in self._unfinished if key_of(path) != key_of(str(root))
            ]

    def _scan(self) -> None:
        try:
            folders, others = self._folders(), self._others()
            with self._lock:
                self._unfinished = [str(root) for root in folders + others]
            done: set[str] = set()
            for root in folders:
                if key_of(str(root)) not in done and root.is_dir():
                    self._add_folder(str(root))
                    self._add(walk_presentations(root, done, on_folder=self._add_folder))
                    done.add(key_of(str(root)))
                self._finish(root)
            self._folders_done.set()
            # The profile and each drive on a thread of its own, so a slow disk does not hold
            # up the others. Each one leaves out what another one searches.
            keys = done | {key_of(str(root)) for root in others}

            def scan(root: Path) -> None:
                if root.is_dir():
                    self._add(
                        walk_presentations(
                            root, keys - {key_of(str(root))}, on_folder=self._add_folder
                        )
                    )
                self._finish(root)

            threads = [threading.Thread(target=scan, args=(root,), daemon=True) for root in others]
            for thread in threads:
                thread.start()
            for thread in threads:
                thread.join()
        finally:
            self._folders_done.set()
            with self._lock:
                self._old, self._new = self._new, {}
                self._old_dirs, self._new_dirs = self._new_dirs, {}
                self._finished_at = time.monotonic()
                self.searched_before = True
                self._unfinished = []

    def wait(self, until: float, enough: Callable[[], bool]) -> None:
        """Wait until the scan finishes or the time is up, or, once the user's own folders
        are done, until enough() says there is a good enough answer already."""
        checked = 0.0
        while time.monotonic() < until:
            thread = self._thread
            if thread is None or not thread.is_alive():
                return
            if self._folders_done.is_set() and time.monotonic() - checked >= 1.0:
                checked = time.monotonic()
                if enough():
                    return
            time.sleep(0.2)

    def snapshot(self) -> tuple[list[Entry], list[str], bool]:
        """(files found so far, folders still being searched, whether a scan is running)."""
        with self._lock:
            files = dict(self._old)
            files.update(self._new)
            running = self._thread is not None and self._thread.is_alive()
            return list(files.values()), list(self._unfinished) if running else [], running

    def folders(self) -> list[str]:
        with self._lock:
            found = dict(self._old_dirs)
            found.update(self._new_dirs)
            return list(found.values())


def match_presentations(
    entries: list[Entry], query: list[str]
) -> list[tuple[int, int, float, str, int]]:
    """(words matched in the path, words matched in the file name, modified, path, bytes)."""
    found = []
    for path, size, modified, path_text, name_text in entries:
        hits = sum(1 for word in query if word in path_text)
        if hits:
            in_name = sum(1 for word in query if word in name_text)
            found.append((hits, in_name, modified, path, size))
    return found


def match_folders(paths: list[str], query: list[str]) -> list[tuple[int, int, int, str]]:
    """(words matched in the folder's own name, exact name, words in its name, path)."""
    found = []
    for path in paths:
        name_words = words(os.path.basename(os.path.normpath(path)) or path)
        name_text = " ".join(name_words)
        hits = sum(1 for word in query if word in name_text)
        if hits:
            found.append((hits, int(name_words == query), len(name_words), path))
    return found


def probably_open_in_powerpoint(path: str) -> bool:
    """Office keeps a hidden lock file named ~$ plus the file name (Word drops up to 2
    letters of long names) next to a file it has open. A crash can leave one behind, hence
    'probably'."""
    folder, name = os.path.split(path)
    return any(os.path.exists(os.path.join(folder, "~$" + name[cut:])) for cut in (0, 1, 2))


# --------------------------------------------------------------------------- PowerPoint (COM)


class PptError(Exception):
    """A problem to tell Claude about in plain words."""


class NotOpen(PptError):
    """The presentation is not open in PowerPoint."""


def truthy(value: Any) -> bool:
    """PowerPoint answers yes/no as msoTrue (-1) / msoFalse (0)."""
    try:
        return int(value) != 0
    except (TypeError, ValueError):
        return bool(value)


def tri(value: bool) -> int:
    return -1 if value else 0  # msoTrue / msoFalse


class PptThread:
    """Runs every call to PowerPoint on one thread, as COM requires, and stops waiting after
    PPT_SECONDS so that a dialog box open in PowerPoint cannot freeze Claude.

    A request still waiting in line when its time is up is dropped and never runs. One that
    PowerPoint has already started finishes whenever PowerPoint answers, and the message
    says so.
    """

    REJECTED = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
    GONE = (-2147023174, -2147417848, -2147023170)  # server unavailable, disconnected, RPC failed

    def __init__(self) -> None:
        self._jobs: queue.Queue = queue.Queue()
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._running_since: float | None = None
        self._running_limit = PPT_SECONDS
        self.changing = False  # set by a job once it starts changing the presentation

    def call(self, job: Callable[[], Any], what: str, seconds: float | None = None) -> Any:
        seconds = seconds or PPT_SECONDS
        if not ON_WINDOWS:
            raise PptError("Live editing needs Microsoft PowerPoint on Windows.")
        with self._lock:
            if self._thread is None:
                self._thread = threading.Thread(target=self._loop, name="powerpoint", daemon=True)
                self._thread.start()
            since, limit = self._running_since, self._running_limit
        if since is not None and time.monotonic() - since > limit:
            raise PptError(
                "PowerPoint has not answered an earlier request yet, so this one was not sent. "
                + BUSY_HINT
            )
        task: dict[str, Any] = {
            "job": job,
            "done": threading.Event(),
            "lock": threading.Lock(),
            "started": False,
            "cancelled": False,
            "seconds": seconds,
        }
        self._jobs.put(task)
        if not task["done"].wait(seconds):
            with task["lock"]:
                started = task["started"]
                task["cancelled"] = not started
            if started:
                raise PptError(
                    f"PowerPoint did not answer within {int(seconds)} seconds while trying to "
                    f"{what}. PowerPoint may still finish it when it answers: check the "
                    f"presentation (live_read) before trying again. {BUSY_HINT}"
                )
            raise PptError(
                f"PowerPoint did not answer within {int(seconds)} seconds, so nothing was "
                f"changed ({what}). {BUSY_HINT}"
            )
        if "error" in task:
            raise task["error"]
        return task["result"]

    def _loop(self) -> None:
        import pythoncom

        pythoncom.CoInitialize()
        while True:
            task = self._jobs.get()
            with task["lock"]:
                if task["cancelled"]:
                    continue
                task["started"] = True
            self._running_limit = task["seconds"]
            self._running_since = time.monotonic()
            try:
                task["result"] = self._run(task["job"])
            except BaseException as error:  # handed back to the waiting tool call
                task["error"] = self._explain(error)
            finally:
                self._running_since = None
                task["done"].set()

    def _run(self, job: Callable[[], Any]) -> Any:
        """Run job; while PowerPoint only says "busy" and nothing has been changed yet, try again."""
        import pywintypes

        give_up = time.monotonic() + RETRY_SECONDS
        while True:
            self.changing = False
            try:
                return job()
            except pywintypes.com_error as error:
                if (
                    error.args[0] in self.REJECTED
                    and not self.changing
                    and time.monotonic() < give_up
                ):
                    time.sleep(0.5)
                    continue
                raise

    def _explain(self, error: BaseException) -> BaseException:
        import pywintypes

        if not isinstance(error, pywintypes.com_error):
            return error
        code = error.args[0]
        if code in self.REJECTED:
            if self.changing:
                return PptError(
                    "PowerPoint stopped answering part way through this change. Check the "
                    "presentation (live_read); live_undo takes back a partial change. " + BUSY_HINT
                )
            return PptError("PowerPoint is busy, so nothing was changed. " + BUSY_HINT)
        if code in self.GONE:
            return PptError(
                "PowerPoint was closed or stopped responding. Open the presentation again with "
                "live_open_presentation."
            )
        details = error.args[2] if len(error.args) > 2 else None
        message = details[2] if isinstance(details, tuple) and len(details) > 2 else None
        return PptError(f"PowerPoint said: {message or error.args[1]}")

    # Called on the PowerPoint thread only.

    def app(self, start: bool = False) -> tuple[Any, bool]:
        """(the running PowerPoint, whether this call started it). (None, False) if
        PowerPoint is not running and start is False. PowerPoint runs once per user, so
        connecting always reaches the PowerPoint on the user's screen."""
        import pythoncom
        import pywintypes
        from win32com.client import dynamic

        try:
            unknown = pythoncom.GetActiveObject(pywintypes.IID("PowerPoint.Application"))
            return dynamic.Dispatch(unknown.QueryInterface(pythoncom.IID_IDispatch)), False
        except pywintypes.com_error:
            pass
        running = powerpoint_window_exists()
        if not (start or running):
            return None, False
        try:
            app = dynamic.Dispatch("PowerPoint.Application")
        except pywintypes.com_error as error:
            if error.args[0] in (-2147221005, -2147221164):  # CO_E_CLASSSTRING, REGDB_E_CLASSNOTREG
                raise PptError(
                    "Microsoft PowerPoint is not installed on this PC, and the live_ tools need "
                    "it. The other tools still read and change .pptx files."
                ) from None
            raise
        return app, not running and int(app.Presentations.Count) == 0


def powerpoint_window_exists() -> bool:
    """Whether a PowerPoint window ("PPTFrameClass") exists, so PowerPoint is running."""
    import ctypes

    return bool(ctypes.windll.user32.FindWindowW("PPTFrameClass", None))


def password_protected(path: str) -> bool:
    """A .pptx with a password is stored as an encrypted OLE file instead of a ZIP."""
    if os.path.splitext(path)[1].lower() not in OOXML_SUFFIXES:
        return False
    try:
        with open(path, "rb") as file:
            return file.read(8) == OLE_SIGNATURE
    except OSError:
        return False


def open_in_app(app: Any, path: str, untitled: bool = False) -> Any:
    """Open a file in PowerPoint, in a window, without a dialog box that would wait for
    someone to click. untitled: a new, unsaved presentation from it (a template)."""
    if password_protected(path):
        raise PptError(
            "The presentation is protected with a password. Ask the user to open it in "
            "PowerPoint and type the password, then use the live_ tools on it."
        )
    # A file opened through automation runs its macros without asking (AutomationSecurity is
    # "low" for it): a .pptm can start one as it loads. Open it with macros forced off.
    security = None
    try:
        security = app.AutomationSecurity
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    except Exception:
        if os.path.splitext(path)[1].lower() in MACRO_SUFFIXES:
            raise PptError(
                "This file type can hold macros, and PowerPoint could not be told to keep them "
                "off, so it was not opened. Ask the user to open it in PowerPoint themselves; "
                "the live_ tools then work on it."
            ) from None
        security = None
    alerts = app.DisplayAlerts
    app.DisplayAlerts = 1  # ppAlertsNone
    try:
        # FileName, ReadOnly, Untitled, WithWindow
        return app.Presentations.Open(path, tri(False), tri(untitled), tri(True))
    finally:
        app.DisplayAlerts = alerts
        if security is not None:
            with contextlib.suppress(Exception):
                app.AutomationSecurity = security


def is_url(text: str) -> bool:
    return text.casefold().startswith(("http://", "https://"))


def presentations_of(app: Any) -> list[Any]:
    return [app.Presentations(index) for index in range(1, int(app.Presentations.Count) + 1)]


def protected_view_names(app: Any) -> list[str]:
    names = []
    try:
        windows = app.ProtectedViewWindows
        for index in range(1, int(windows.Count) + 1):
            try:
                names.append(str(windows(index).Presentation.FullName))
            except Exception:
                continue
    except Exception:
        pass
    return names


def same_file(full_name: str, target: str) -> bool:
    """Whether PowerPoint's FullName for a presentation is the file the user means."""
    if is_url(full_name):
        if is_url(target):
            return unquote(full_name).casefold() == unquote(target).casefold()
        # A OneDrive file: PowerPoint shows its web address. Compare the part under OneDrive.
        url_path = unquote(urlparse(full_name).path).casefold()
        for root in onedrive_roots():
            try:
                tail = Path(target).resolve().relative_to(root.resolve())
            except (ValueError, OSError):
                continue
            if url_path.endswith("/" + tail.as_posix().casefold()):
                return True
        return False
    if is_url(target):
        return False
    return key_of(full_name) == key_of(target)


def find_open(app: Any, presentation: str) -> Any:
    """The open presentation that `presentation` (a full path, or a file name) means."""
    target = presentation.strip().strip('"')
    if not target:
        raise PptError("Give the presentation's full path or its file name.")
    decks = presentations_of(app)
    for deck in decks:
        if same_file(str(deck.FullName), target):
            return deck
    name = re.split(r"[\\/]", target)[-1].casefold()
    has_folder = name != target.casefold()
    same_name = [
        deck
        for deck in decks
        if str(deck.Name).casefold() == name
        or (
            not os.path.splitext(name)[1] and os.path.splitext(str(deck.Name))[0].casefold() == name
        )
    ]
    if has_folder:
        # A full path was given: only a OneDrive deck PowerPoint shows by web address may
        # match by name, and only if it is the only one with that name.
        same_name = [deck for deck in same_name if is_url(str(deck.FullName))]
    if len(same_name) == 1:
        return same_name[0]
    if len(same_name) > 1:
        listed = "; ".join(str(deck.FullName) for deck in same_name)
        raise PptError(
            f"More than one open presentation is called {name}: {listed}. Give the full path."
        )
    for full_name in protected_view_names(app):
        if same_file(full_name, target) or (
            not has_folder and full_name.replace("\\", "/").split("/")[-1].casefold() == name
        ):
            raise PptError(
                "The presentation is open in PowerPoint in Protected View. Ask the user to "
                "click 'Enable Editing' in the yellow bar at the top, then try again."
            )
    open_now = "; ".join(str(deck.FullName) for deck in decks) or "none"
    raise NotOpen(
        f"{presentation} is not open in PowerPoint (open now: {open_now}). Open it with "
        "live_open_presentation first."
    )


def live_deck(ppt: PptThread, presentation: str) -> tuple[Any, Any]:
    app, _ = ppt.app()
    if app is None:
        raise PptError(
            "PowerPoint is not running. Open the presentation with live_open_presentation first."
        )
    return app, find_open(app, presentation)


@contextlib.contextmanager
def change(ppt: PptThread, app: Any) -> Iterator[None]:
    """Start a new entry in PowerPoint's undo list for this tool call's edits, so Ctrl+Z or
    live_undo takes Claude's change back without mixing it with the one before."""
    ppt.changing = True
    try:
        app.StartNewUndoEntry()
    except Exception:
        pass
    yield


def show_slide(deck: Any, number: int) -> None:
    """Show this slide in the presentation's window, so the user sees the change."""
    try:
        if int(deck.Windows.Count) > 0:
            deck.Windows(1).View.GotoSlide(number)
    except Exception:
        pass


def bring_to_front(app: Any, deck: Any) -> None:
    try:
        if int(deck.Windows.Count) > 0:
            window = deck.Windows(1)
            if int(window.WindowState) == 2:  # ppWindowMinimized
                window.WindowState = 1  # ppWindowNormal
            window.Activate()
        app.Activate()
    except Exception:
        pass


def slide_of(deck: Any, number: int) -> Any:
    count = int(deck.Slides.Count)
    if not 1 <= number <= count:
        if count == 0:
            raise PptError("The presentation has no slides yet: add one with live_add_slide.")
        raise PptError(f"There is no slide {number}: the presentation has {count} slide(s).")
    return deck.Slides(number)


PLACEHOLDER_KINDS = {
    1: "title",
    3: "title",
    5: "title",
    2: "body",
    6: "body",
    7: "body",
    17: "body",
    4: "subtitle",
    8: "chart placeholder",
    9: "picture placeholder",
    10: "media placeholder",
    11: "diagram placeholder",
    12: "table placeholder",
    13: "slide number",
    14: "header",
    15: "footer",
    16: "date",
    18: "picture placeholder",
}
SHAPE_KINDS = {
    1: "shape",
    2: "callout",
    3: "chart",
    5: "freeform",
    6: "group",
    7: "embedded object",
    9: "line",
    10: "linked object",
    11: "picture",
    13: "picture",
    15: "word art",
    16: "media",
    17: "text box",
    19: "table",
    24: "smartart",
    28: "picture",
    29: "picture",
    30: "3d model",
}
TITLE_TYPES = (1, 3, 5)
BODY_TYPES = (2, 6, 7, 17)


def placeholder_type(shape: Any) -> int | None:
    try:
        if int(shape.Type) == 14:  # msoPlaceholder
            return int(shape.PlaceholderFormat.Type)
    except Exception:
        pass
    return None


def shape_kind(shape: Any) -> str:
    for flag, kind in (("HasTable", "table"), ("HasChart", "chart"), ("HasSmartArt", "smartart")):
        try:
            if truthy(getattr(shape, flag)):
                return kind
        except Exception:
            continue
    placeholder = placeholder_type(shape)
    if placeholder is not None:
        try:
            if int(shape.PlaceholderFormat.ContainedType) in (11, 13):  # a picture put in it
                return "picture"
        except Exception:
            pass
        return PLACEHOLDER_KINDS.get(placeholder, "placeholder")
    try:
        return SHAPE_KINDS.get(int(shape.Type), "shape")
    except Exception:
        return "shape"


def text_frame(shape: Any) -> Any:
    """The shape's text frame, or None if it cannot hold text (a picture, a chart...)."""
    try:
        if truthy(shape.HasTextFrame):
            return shape.TextFrame
    except Exception:
        pass
    return None


def clean(text: str) -> str:
    """Text as PowerPoint gives it: paragraphs end in \\r, line breaks are \\x0b."""
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n")


def frame_text(frame: Any) -> str:
    """The frame's text, one line per paragraph, two spaces before it per indent level."""
    if not truthy(frame.HasText):
        return ""
    rng = frame.TextRange
    paragraphs = str(rng.Text).replace("\r\n", "\r").split("\r")
    if len(paragraphs) > 1:
        try:
            levels = [int(rng.Paragraphs(i, 1).IndentLevel) for i in range(1, len(paragraphs) + 1)]
            paragraphs = [
                "  " * max(0, level - 1) + text for level, text in zip(levels, paragraphs)
            ]
        except Exception:
            pass
    return clean("\r".join(paragraphs))


def parse_lines(text: str) -> tuple[list[str], list[int]]:
    """Lines and their indent levels: each tab, or two spaces, before a line is one level."""
    lines, levels = [], []
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        stripped = raw.lstrip(" \t")
        lead = raw[: len(raw) - len(stripped)]
        depth = lead.count("\t") + lead.count(" ") // 2
        lines.append(stripped)
        levels.append(min(1 + depth, 9))
    return lines, levels


def put_text(frame: Any, text: str) -> None:
    """Replace the frame's text: one paragraph per line, indented by leading tabs or spaces."""
    lines, levels = parse_lines(text)
    frame.TextRange.Text = "\r".join(lines)
    if any(level > 1 for level in levels):
        for number, level in enumerate(levels, start=1):
            frame.TextRange.Paragraphs(number, 1).IndentLevel = level


def notes_shape(slide: Any) -> Any:
    """The text box of the slide's speaker notes."""
    try:
        shapes = slide.NotesPage.Shapes
        for index in range(1, int(shapes.Placeholders.Count) + 1):
            placeholder = shapes.Placeholders(index)
            if int(placeholder.PlaceholderFormat.Type) == 2:  # ppPlaceholderBody
                return placeholder
    except Exception:
        pass
    raise PptError("This slide has no speaker notes area.")


def placeholder_of(slide: Any, kind: str) -> Any:
    types = {"title": TITLE_TYPES, "subtitle": (4,), "body": BODY_TYPES}[kind]
    placeholders = slide.Shapes.Placeholders
    for index in range(1, int(placeholders.Count) + 1):
        shape = placeholders(index)
        if placeholder_type(shape) in types:
            return shape
    return None


def shape_names(slide: Any) -> str:
    shapes = slide.Shapes
    return (
        "; ".join(f"{index} {shapes(index).Name}" for index in range(1, int(shapes.Count) + 1))
        or "none"
    )


def find_shape(slide: Any, spec: str) -> Any:
    """A shape named by its number (from live_read), its name, or title / subtitle / body."""
    wanted = spec.strip()
    low = wanted.casefold()
    if not wanted:
        raise PptError("Say which shape: its number or name from live_read, or title or body.")
    if low in ("title", "subtitle", "body"):
        shape = placeholder_of(slide, low)
        if shape is None:
            raise PptError(
                f"Slide {int(slide.SlideIndex)} has no {low} placeholder. Its shapes: "
                f"{shape_names(slide)}. Give a shape's number or name."
            )
        return shape
    shapes = slide.Shapes
    count = int(shapes.Count)
    if wanted.isdigit():
        number = int(wanted)
        if not 1 <= number <= count:
            raise PptError(f"Slide {int(slide.SlideIndex)} has {count} shape(s), not {number}.")
        return shapes(number)
    matches = [
        shapes(index) for index in range(1, count + 1) if str(shapes(index).Name).casefold() == low
    ]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise PptError(f"More than one shape is called {wanted!r}: give its number from live_read.")
    raise PptError(
        f"Slide {int(slide.SlideIndex)} has no shape called {wanted!r}. Its shapes: "
        f"{shape_names(slide)}."
    )


def text_frames(shape: Any) -> Iterator[Any]:
    """Every text frame in a shape: its own, a group's items', or a table's cells'."""
    try:
        if truthy(shape.HasTable):
            table = shape.Table
            for row in range(1, int(table.Rows.Count) + 1):
                for column in range(1, int(table.Columns.Count) + 1):
                    yield table.Cell(row, column).Shape.TextFrame
            return
    except Exception:
        pass
    try:
        if int(shape.Type) == 6:  # msoGroup
            items = shape.GroupItems
            for index in range(1, int(items.Count) + 1):
                yield from text_frames(items(index))
            return
    except Exception:
        pass
    frame = text_frame(shape)
    if frame is not None:
        yield frame


def utf16_length(text: str) -> int:
    """PowerPoint counts characters in UTF-16 units (an emoji is 2)."""
    return len(text.encode("utf-16-le")) // 2


def find_in_frame(
    frame: Any, text: str, match_case: bool, whole_word: bool, limit: int
) -> list[Any]:
    """The places `text` is in the frame (TextRange objects), up to limit."""
    found: list[Any] = []
    if not truthy(frame.HasText):
        return found
    whole = frame.TextRange
    total = int(whole.Length)
    after = 0
    while len(found) < limit and after < total:
        hit = whole.Find(text, after, tri(match_case), tri(whole_word))
        if hit is None:
            break
        offset = int(hit.Start) - int(whole.Start)
        if offset < after:  # went round to the start again
            break
        found.append(hit)
        after = offset + max(1, int(hit.Length))
    return found


def replace_in_frame(
    frame: Any, find: str, replace: str, match_case: bool, whole_word: bool, limit: int
) -> int:
    """Replace `find` with `replace` in the frame, keeping each place's formatting."""
    done = 0
    after = 0
    step = utf16_length(replace)
    while done < limit and truthy(frame.HasText):
        whole = frame.TextRange
        if after >= int(whole.Length):
            break
        hit = whole.Find(find, after, tri(match_case), tri(whole_word))
        if hit is None:
            break
        offset = int(hit.Start) - int(whole.Start)
        if offset < after:
            break
        hit.Text = replace
        done += 1
        after = offset + step
    return done


def check_find_text(text: str) -> None:
    if not text:
        raise PptError("The text to look for is empty.")
    if "\n" in text or "\r" in text:
        raise PptError("The text to look for must be within one paragraph (no line breaks).")


def ppt_color(hex_color: str) -> int:
    """'1F4E79' or '#1F4E79' -> the number PowerPoint uses (blue, green and red, reversed)."""
    value = hex_color.strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
        raise PptError(f"Color {hex_color!r} is not a hex color such as 1F4E79.")
    red, green, blue = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    return red + green * 256 + blue * 65536


ALIGNMENTS = {"left": 1, "center": 2, "right": 3, "justify": 4}  # ppAlignLeft ...


def layouts_of(deck: Any) -> list[tuple[str, Any]]:
    """(name, layout) for every slide layout of every slide master in the presentation."""
    found = []
    designs = deck.Designs
    for design in range(1, int(designs.Count) + 1):
        layouts = designs(design).SlideMaster.CustomLayouts
        for index in range(1, int(layouts.Count) + 1):
            layout = layouts(index)
            found.append((str(layout.Name), layout))
    return found


def pick_layout(deck: Any, wanted: str, after: int) -> Any:
    """The layout named (or numbered) in wanted; with none, one like the slide before."""
    wanted = wanted.strip()
    if wanted:
        layouts = layouts_of(deck)
        if wanted.isdigit() and 1 <= int(wanted) <= len(layouts):
            return layouts[int(wanted) - 1][1]
        low = wanted.casefold()
        for name, layout in layouts:
            if name.casefold() == low:
                return layout
        close = [layout for name, layout in layouts if low in name.casefold()]
        if len(close) == 1:
            return close[0]
        raise PptError(
            f"There is no layout called {wanted!r}. Layouts: "
            + "; ".join(name for name, _ in layouts)
            + "."
        )
    count = int(deck.Slides.Count)
    if count == 0:
        return deck.Designs(1).SlideMaster.CustomLayouts(1)  # a first slide: the title layout
    before = deck.Slides(min(max(after, 1), count))
    layout = before.CustomLayout
    try:
        layouts = layout.Parent.CustomLayouts  # its slide master's layouts
        if int(layouts.Count) > 1 and str(layouts(1).Name) == str(layout.Name):
            return layouts(2)  # after a title slide, a content slide
    except Exception:
        pass
    return layout


def content_box(deck: Any) -> tuple[float, float, float, float]:
    """Left, top, width and height (points) of the area below a slide's title."""
    width = float(deck.PageSetup.SlideWidth)
    height = float(deck.PageSetup.SlideHeight)
    return width * 0.06, height * 0.24, width * 0.88, height * 0.68


def check_new_file(path: str, suffixes: frozenset[str], overwrite: bool, what: str) -> str:
    """A full path to write `what` to: right suffix, folder there, no other file replaced."""
    target = path.strip().strip('"')
    if not target:
        raise PptError(f"Give the full path of the {what}.")
    suffix = os.path.splitext(target)[1].lower()
    if suffix not in suffixes:
        raise PptError(f"The {what} must end in {' or '.join(sorted(suffixes))}.")
    if not os.path.isabs(target):
        raise PptError(
            f"Give the full path of the {what}, such as "
            f"{folder_example()}\\{'Presentation' + sorted(suffixes)[0]}."
        )
    folder = os.path.dirname(target)
    if any(skip_folder(part) for part in Path(folder).parts[1:]):
        raise PptError(
            f"{folder} is a system, program or hidden folder. Choose a folder such as Documents."
        )
    if not os.path.isdir(folder):
        raise PptError(f"Folder {folder} does not exist. {NEW_FOLDER_HINT}")
    if os.path.isdir(target):
        raise PptError(f"{target} is a folder.")
    if os.path.exists(target) and not overwrite:
        raise PptError(
            f"{target} already exists. Ask the user whether to replace it, then call again "
            "with overwrite true, or choose another name."
        )
    return target


def folder_example() -> str:
    folders = user_folders()
    for name, path in folders:
        if name.casefold() == "documents":
            return str(path)
    return str(folders[0][1]) if folders else "C:\\Users\\Name\\Documents"


# --------------------------------------------------------------------------- the server's own tools


def server() -> Any:
    return sys.modules[SERVER_MODULE]


# Where each presentation of the server's own tools was opened from or last saved to, so
# saving it there again does not count as replacing another file.
known_paths: dict[str, str] = {}


def make_current(result: Any) -> Any:
    """Bug #19: the presentation just made or opened becomes the current one."""
    if isinstance(result, dict):
        pres_id = result.get("presentation_id")
        if pres_id is not None and pres_id in server().presentations:
            server().set_current_presentation_id(pres_id)
            result["is_current"] = True
    return result


def creating(fn: Callable[..., Any]) -> Callable[..., Any]:
    """create_presentation and create_presentation_from_template, with bug #19 fixed."""

    @functools.wraps(fn)
    def wrapper(**kwargs: Any) -> Any:
        result = make_current(fn(**kwargs))
        if isinstance(result, dict) and result.get("presentation_id") is not None:
            known_paths.pop(result["presentation_id"], None)
        return result

    return wrapper


def opening(fn: Callable[..., Any]) -> Callable[..., Any]:
    """open_presentation: full path, a type the server can open, bug #19 fixed, and a note
    when PowerPoint has the file open."""

    @functools.wraps(fn)
    def open_presentation(**kwargs: Any) -> Any:
        from mcp.server.fastmcp.exceptions import ToolError

        path = str(kwargs.get("file_path", "")).strip().strip('"')
        suffix = os.path.splitext(path)[1].lower()
        if suffix not in FILE_TOOL_SUFFIXES:
            raise ToolError(
                f"These tools open .pptx and .pptm files only, not {suffix or 'this file'}. "
                "Open it in PowerPoint with live_open_presentation and use the live_ tools, or "
                "ask the user to save it as .pptx (File > Save As)."
            )
        if not os.path.isabs(path):
            raise ToolError(f"Give the full path of the presentation. {FIND_HINT}")
        if not os.path.isfile(path):
            raise ToolError(f"{path} does not exist. {FIND_HINT}")
        if password_protected(path):
            raise ToolError(
                "The presentation is protected with a password, so these tools cannot read "
                "it. Ask the user to open it in PowerPoint (live_open_presentation) and type "
                "the password, then use the live_ tools."
            )
        kwargs["file_path"] = path
        result = make_current(fn(**kwargs))
        if isinstance(result, dict) and result.get("presentation_id") in server().presentations:
            known_paths[result["presentation_id"]] = key_of(path)
            if probably_open_in_powerpoint(path):
                result["open_in_powerpoint"] = True
                result["note"] = (
                    "The user probably has this file open in PowerPoint. This is a copy in "
                    "memory: it cannot be saved over the file while PowerPoint has it open, and "
                    "it does not show changes not saved in PowerPoint. To change the deck, use "
                    "the live_ tools instead."
                )
        return result

    return open_presentation


def checking_images(fn: Callable[..., Any]) -> Callable[..., Any]:
    """manage_image: an enhanced image goes to a new .png or .jpg file in a folder that exists."""

    @functools.wraps(fn)
    def manage_image(**kwargs: Any) -> Any:
        from mcp.server.fastmcp.exceptions import ToolError

        output = kwargs.get("output_path")
        if kwargs.get("operation") == "enhance" and output:
            try:
                kwargs["output_path"] = check_new_file(
                    str(output), ENHANCED_IMAGE_SUFFIXES, False, "enhanced image"
                )
            except PptError as error:
                raise ToolError(str(error)) from None
        return fn(**kwargs)

    return manage_image


def saving(_: Callable[..., Any]) -> Callable[..., Any]:
    """save_presentation, replaced: see save_presentation below."""
    return save_presentation


def save_presentation(
    file_path: Annotated[
        str,
        Field(
            description="Full path of the file to write, ending in .pptx (.pptm for a "
            "presentation with macros), for example C:\\Users\\Name\\Documents\\Report.pptx."
        ),
    ],
    presentation_id: Annotated[
        str | None, Field(description="The presentation to save; empty: the current one.")
    ] = None,
    overwrite: Annotated[
        bool,
        Field(
            description="True replaces a different file that already exists at file_path. "
            "Only after the user agreed. Saving back to the file the presentation was opened "
            "from, or last saved to, needs no overwrite."
        ),
    ] = False,
) -> dict[str, Any]:
    """Save a presentation made or changed with these tools to a file. Not for a
    presentation open in PowerPoint: use live_save for that."""
    from mcp.server.fastmcp.exceptions import ToolError

    module = server()
    pres_id = presentation_id or module.get_current_presentation_id()
    if pres_id is None or pres_id not in module.presentations:
        raise ToolError(
            "No presentation is loaded with that id. Create or open one first "
            f"(loaded now: {', '.join(module.presentations) or 'none'})."
        )
    deck = module.presentations[pres_id]
    try:
        macros = deck.part.content_type == MACRO_CONTENT_TYPE
    except Exception:
        macros = False
    suffixes = frozenset({".pptm"} if macros else {".pptx"})
    raw = file_path.strip().strip('"')
    same_as_before = known_paths.get(pres_id) == key_of(raw) if raw else False
    try:
        target = check_new_file(raw, suffixes, overwrite or same_as_before, "presentation file")
    except PptError as error:
        if macros and os.path.splitext(raw)[1].lower() == ".pptx":
            raise ToolError(
                "This presentation has macros, so it must be saved as .pptm, not .pptx."
            ) from None
        raise ToolError(str(error)) from None
    if os.path.exists(target) and probably_open_in_powerpoint(target):
        raise ToolError(f"{target} can't be saved: {OPEN_IN_POWERPOINT_HINT}")
    # Written to a new file next to it first, then put in its place, so a save that fails
    # half way cannot damage the file that is there.
    temporary = None
    try:
        handle, temporary = tempfile.mkstemp(
            prefix=".ppt-mcp-", suffix=".tmp", dir=os.path.dirname(target)
        )
        os.close(handle)
        deck.save(temporary)
        if os.path.exists(target):
            shutil.copymode(target, temporary)  # keep the file's read-only flag or permissions
        os.replace(temporary, target)
    except PermissionError:
        raise ToolError(
            f"{target} can't be written: Windows refused access. {OPEN_IN_POWERPOINT_HINT} "
            "If it is not open anywhere, the folder may be read-only: choose another folder."
        ) from None
    except OSError as error:
        raise ToolError(f"{target} could not be saved: {error.strerror or error}.") from None
    finally:
        if temporary is not None:
            with contextlib.suppress(OSError):
                os.remove(temporary)
    known_paths[pres_id] = key_of(target)
    return {"saved": target, "presentation_id": pres_id}


OVERRIDES: dict[str, Callable[[Callable[..., Any]], Callable[..., Any]]] = {
    "create_presentation": creating,
    "create_presentation_from_template": creating,
    "open_presentation": opening,
    "save_presentation": saving,
    "manage_image": checking_images,
}
REMOVED_TOOLS = frozenset({"manage_fonts", "get_server_info"})


def patch_tool_registration() -> None:
    """The server registers its tools while it is imported. Before that, route each one
    through OVERRIDES and leave out REMOVED_TOOLS."""
    from mcp.server.fastmcp import FastMCP

    original = FastMCP.tool

    @functools.wraps(original)
    def tool(self: Any, name: Any = None, *args: Any, **kwargs: Any) -> Any:
        register = original(self, name, *args, **kwargs)

        def decorator(fn: Callable[..., Any]) -> Callable[..., Any]:
            tool_name = name or fn.__name__
            if tool_name in REMOVED_TOOLS:
                return fn
            override = OVERRIDES.get(tool_name)
            register(override(fn) if override else fn)
            return fn

        return decorator

    FastMCP.tool = tool  # type: ignore[method-assign]


# --------------------------------------------------------------------------- install


def install(module: Any) -> None:
    """Add the instructions and the new tools to the server before it starts."""
    from mcp.server.fastmcp.exceptions import ToolError
    from mcp.types import ToolAnnotations
    from pydantic import Field

    app = module.app
    folders = user_folders()
    drives = local_drives()
    ppt = PptThread()
    index = PcIndex(lambda: [path for _, path in folders], lambda: [Path.home(), *drives])

    # 1. Instructions: the user's real folders, how to find a presentation, live editing.
    lines = ["PowerPoint presentations on this Windows PC."]
    if folders:
        lines.append(
            "This PC's folders: " + "; ".join(f"{name} = {path}" for name, path in folders) + "."
        )
    if drives:
        lines.append("Local drives: " + ", ".join(str(drive) for drive in drives) + ".")
    lines += [
        "Finding a presentation: when the user names one without its full path (for example "
        "'the site visit slides in other works'), or a path that does not exist, call "
        "find_presentations with words from its name and the folder or drive if they said "
        "one, then use the full path it returns. If several files match, ask the user which "
        "one. Do not guess paths.",
        "New presentations go in the folder the user names; with none named, use Documents "
        "and say so. For a folder not listed above, call find_folders to get its full path, "
        "and if several match, ask which one. If no folder of that name exists, ask the user "
        "whether to create it, giving the full path you propose (for example inside "
        "Documents); call create_folder only after they agree.",
        "Live editing: if find_presentations marks a presentation open_in_powerpoint, or the "
        "user has it open, always change it with the live_ tools; when the user wants to "
        "watch the changes, use them too. Start with live_open_presentation (opens it in "
        "PowerPoint, or finds it if it is already open), then live_read, then live_add_slide, "
        "live_set_text, live_replace_text, live_format_text, live_add_text_box, "
        "live_add_table, live_add_picture, live_move_slide and live_delete. Each change "
        "appears in PowerPoint at once, and Ctrl+Z or live_undo takes it back. "
        "live_new_presentation starts a new presentation in PowerPoint, blank or from a "
        "template (.potx). Live changes are not saved until the user saves or asks you to "
        "(live_save): after editing, tell the user the changes are not saved yet.",
        "The other tools (open_presentation, add_slide, manage_text, add_table, add_chart, "
        "save_presentation...) work on a copy of the file in memory, which save_presentation "
        "writes back. They open .pptx and .pptm files only, cannot save a file while "
        "PowerPoint has it open, and do not see changes not saved in PowerPoint. Use them to "
        "make a new presentation the user does not need to watch, and for charts. Give "
        "save_presentation a full path, and never replace another file without asking the "
        "user (overwrite).",
        "Slide numbers in the live_ tools start at 1, as PowerPoint shows them; slide_index "
        "in the other tools starts at 0.",
    ]
    app._mcp_server.instructions = "\n".join(lines)

    # 2. find_presentations, find_folders and create_folder.
    def named_folder(folder: str) -> Path | None:
        """A drive (D, D:, D:\\, 'D drive'), a full path, or one of the user's folders."""
        folder = folder.strip().strip('"')
        drive = re.fullmatch(r"([A-Za-z])(:\\?|:?\s*drive)?", folder, re.IGNORECASE)
        if drive and (len(folder) == 1 or drive.group(2)):
            root = Path(drive.group(1).upper() + ":\\")
            return root if root.is_dir() else None
        given = Path(folder).expanduser()
        if given.is_absolute() or folder.startswith("\\\\"):
            return given if given.is_dir() else None
        head, *tail = given.parts or ("",)
        for name, path in folders:  # "Documents" or "Documents/Projects"
            if name.casefold() == head.casefold() and path.joinpath(*tail).is_dir():
                return path.joinpath(*tail)
        return None

    def search_roots(folder: str) -> tuple[list[Path] | None, list[str], str]:
        """Where to look: (folders to walk now, or None for the whole-PC index; extra words
        to match in the path; for the index, the start the paths must have, if any)."""
        folder = folder.strip().strip('"')
        if not folder:
            return None, [], ""
        drive = re.fullmatch(r"([A-Za-z])(:\\?|:?\s*drive)?", folder, re.IGNORECASE)
        if drive and (len(folder) == 1 or drive.group(2)):  # "D", "D:", "D:\", "D drive"
            root = Path(drive.group(1).upper() + ":\\")
            if not root.is_dir():
                raise ToolError(f"There is no {root} drive on this PC.")
            if root in drives:  # the background scan covers local drives: keep it going
                return None, [], key_of(str(root))
            return [root], [], ""
        given = Path(folder).expanduser()
        if given.is_absolute() or folder.startswith("\\\\"):
            if not given.is_dir():
                raise ToolError(
                    f"Folder {folder!r} does not exist. Leave folder empty to search the whole PC."
                )
            return [given], [], ""
        root = named_folder(folder)
        if root is not None:
            return [root], [], ""
        # Any other name ("other works"): search everywhere, matching it in the path.
        return None, words(folder), ""

    def add_unfinished(
        result: dict[str, Any], unfinished: list[str], running: bool, whole: bool
    ) -> None:
        if running or unfinished:
            result["still_searching"] = unfinished or True
            result["note"] = (
                "The search goes on in the background. If it is not listed, call again in a "
                "minute, or ask the user which folder or drive it is in."
                if whole
                else "The time limit was reached before this folder was fully searched. Give a "
                "folder further down, or more words from the name."
            )

    def find_presentations(
        name: Annotated[
            str,
            Field(
                description="Words from the presentation's file name, for example 'site visit'. "
                "Words from its folder names work too, for example 'projects 2024 review'."
            ),
        ],
        folder: Annotated[
            str,
            Field(
                description="Optional: a full folder path (E:\\Projects), a drive (D:), or a "
                "folder the user named (Documents, Desktop, Downloads, OneDrive, 'other works'). "
                "Empty: search the whole PC."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Find PowerPoint presentations (.pptx, .ppt, .pptm, .potx, .ppsx, .odp) anywhere on
        this PC by words from their file name or folder, when the user has not given a full
        path or the path they gave does not exist. Searches the user's Desktop, Documents,
        Downloads and OneDrive first, then the rest of the PC (all local drives). Returns
        full paths: files matching every word first, then the newest. If several match, ask
        the user which one. open_in_powerpoint: true means the user probably has it open:
        change it with the live_ tools."""
        roots, folder_words, prefix = search_roots(folder)
        query = list(dict.fromkeys(words(name) + folder_words))
        if not query:
            raise ToolError("Give at least one word from the file name.")
        files: list[Entry] = []
        unfinished: list[str] = []
        running = False
        if roots is None:
            wait = SEARCH_SECONDS if index.searched_before else FIRST_SEARCH_SECONDS
            deadline = time.monotonic() + wait
            index.refresh()

            def found_so_far() -> list[Entry]:
                found = index.snapshot()[0]
                return (
                    [item for item in found if key_of(item[0]).startswith(prefix)]
                    if prefix
                    else found
                )

            def enough() -> bool:
                return any(
                    hits == len(query) for hits, *_ in match_presentations(found_so_far(), query)
                )

            index.wait(deadline, enough)
            files = found_so_far()
            _, unfinished, running = index.snapshot()
            if prefix:
                unfinished = [path for path in unfinished if key_of(path).startswith(prefix)]
                running = running and bool(unfinished)
                searched = f"the {prefix.upper()} drive"
            else:
                searched = "the whole PC (the user's folders and all local drives)"
        else:
            deadline = time.monotonic() + FIRST_SEARCH_SECONDS
            for root in roots:
                try:
                    for path, size, modified in walk_presentations(root, set(), deadline):
                        files.append(entry(path, size, modified))
                except TimeoutError:
                    unfinished.append(str(root))
            searched = ", ".join(str(root) for root in roots)

        candidates = [item for item in match_presentations(files, query) if os.path.exists(item[3])]
        best = max((hits for hits, *_ in candidates), default=0)
        chosen = [item for item in candidates if item[0] == best]
        if best == len(query):
            limit, quality = MAX_MATCHES, "all words"
        else:
            limit, quality = MAX_CLOSE_MATCHES, "some words only (closest names)"
        chosen.sort(key=lambda item: (-item[1], -item[2]))
        matches = []
        for _, _, modified, path, size in chosen[:limit]:
            match: dict[str, Any] = {
                "path": path,
                "bytes": size,
                "modified": datetime.fromtimestamp(modified).strftime("%Y-%m-%d %H:%M"),
            }
            if probably_open_in_powerpoint(path):
                match["open_in_powerpoint"] = True
            if os.path.splitext(path)[1].lower() not in FILE_TOOL_SUFFIXES:
                match["live_tools_only"] = True
            matches.append(match)
        result: dict[str, Any] = {"matched": quality if matches else "nothing", "matches": matches}
        if len(chosen) > limit:
            result["more"] = len(chosen) - limit
        result["searched"] = searched
        add_unfinished(result, unfinished, running, roots is None)
        if index.full:
            result["index_full"] = (
                f"Only the first {MAX_INDEXED} presentations on this PC are searched."
            )
        if any(match.get("live_tools_only") for match in matches):
            result["formats"] = (
                "live_tools_only files (.ppt, .potx, .ppsx, .odp...) can't be opened by "
                "open_presentation: open them with live_open_presentation and use the live_ tools."
            )
        return result

    def find_folders(
        name: Annotated[
            str, Field(description="Words from the folder's name, for example 'site reports'.")
        ],
        inside: Annotated[
            str,
            Field(
                description="Optional: look only inside this folder, a full path (D:\\) or one "
                "of the user's folders (Documents). Empty: the whole PC."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Find folders on this PC by words from their name, when the user names a folder
        without its full path: to save a presentation in it, or to look for one in it.
        Searches the user's folders and every local drive. Returns full paths, exact names
        first. If several match, ask the user which one. If none matches, the folder does
        not exist: ask the user before creating it with create_folder."""
        query = words(name)
        if not query:
            raise ToolError("Give at least one word from the folder name.")
        unfinished: list[str] = []
        running = False
        if inside.strip():
            root = named_folder(inside)
            if root is None:
                raise ToolError(
                    f"Folder {inside!r} was not found. Leave inside empty to search the whole PC."
                )
            candidates: list[str] = []
            try:
                for _ in walk_presentations(
                    root, set(), time.monotonic() + SEARCH_SECONDS, on_folder=candidates.append
                ):
                    pass
            except TimeoutError:
                unfinished.append(str(root))
        else:
            wait = SEARCH_SECONDS if index.searched_before else FIRST_SEARCH_SECONDS
            index.refresh()
            index.wait(
                time.monotonic() + wait,
                lambda: any(exact for _, exact, _, _ in match_folders(index.folders(), query)),
            )
            candidates = index.folders() + [str(path) for _, path in folders]
            _, unfinished, running = index.snapshot()
        matched = match_folders(list(dict.fromkeys(candidates)), query)
        best = max((hits for hits, *_ in matched), default=0)
        chosen = [item for item in matched if item[0] == best and os.path.isdir(item[3])]
        # Exact names first, then names with fewer other words, then the shallowest.
        chosen.sort(key=lambda item: (-item[1], item[2], item[3].count(os.sep), item[3].casefold()))
        if not chosen:
            quality = "nothing"
        elif chosen[0][1]:
            quality = "exact name"
        elif best == len(query):
            quality = "all words"
        else:
            quality = "some words only"
        result: dict[str, Any] = {
            "matched": quality,
            "folders": [path for *_, path in chosen[:MAX_FOLDER_MATCHES]],
        }
        if len(chosen) > MAX_FOLDER_MATCHES:
            result["more"] = len(chosen) - MAX_FOLDER_MATCHES
        if index.folders_full and not inside.strip():
            result["capped"] = (
                "This PC has very many folders; give the drive or a parent folder in inside."
            )
        add_unfinished(result, unfinished, running, not inside.strip())
        return result

    def create_folder(
        path: Annotated[
            str,
            Field(
                description="Full path of the new folder, e.g. 'C:\\Users\\Ana\\Documents\\Site Reports'."
            ),
        ],
    ) -> dict[str, Any]:
        """Create a new folder (and any missing folders above it) to save presentations in.
        Only call this after the user has agreed, in this chat, to create this exact folder."""
        text = path.strip().strip('"')
        target = Path(text).expanduser()
        if not target.is_absolute():
            raise ToolError(
                f"Give the full path of the folder, e.g. '{folder_example()}\\New folder'."
            )
        if any(skip_folder(part) for part in target.parts[1:]):
            raise ToolError(
                f"{str(target)!r} is in a system, program or hidden folder. Choose a folder such as Documents."
            )
        if not Path(target.anchor).is_dir():
            raise ToolError(f"Drive {target.anchor} does not exist on this PC.")
        if target.exists():
            if not target.is_dir():
                raise ToolError(f"{str(target)!r} is a file, not a folder.")
            return {"path": str(target), "created": False, "note": "The folder already exists."}
        new_folders = [target] + [parent for parent in target.parents if not parent.exists()]
        try:
            target.mkdir(parents=True)
        except OSError as error:
            raise ToolError(f"Could not create the folder: {error.strerror or error}.") from None
        for folder in new_folders:
            index.learn_folder(str(folder))  # findable at once
        return {"path": str(target), "created": True}

    # 3. Live editing in the PowerPoint app.
    def run(job: Callable[[], Any], what: str, seconds: float | None = None) -> Any:
        try:
            return ppt.call(job, what, seconds)
        except PptError as error:
            raise ToolError(str(error)) from None

    Presentation = Annotated[
        str,
        Field(
            description="The presentation's full path, as find_presentations or "
            "live_list_presentations gives it, or its file name if only one open presentation "
            "has that name (a new, unsaved one: its name, such as Presentation1)."
        ),
    ]
    SlideNumber = Annotated[
        int, Field(description="Slide number (1 = first), as live_read shows it.", ge=1)
    ]
    Points = Annotated[
        float, Field(description="Points (72 = 1 inch, 28.35 = 1 cm). -1: automatic.")
    ]

    def describe_deck(deck: Any) -> dict[str, Any]:
        item: dict[str, Any] = {
            "path": str(deck.FullName),
            "slides": int(deck.Slides.Count),
            "unsaved_changes": not truthy(deck.Saved),
        }
        if truthy(deck.ReadOnly):
            item["read_only"] = True
        if not str(deck.Path):
            item["never_saved"] = True
        return item

    def live_list_presentations() -> dict[str, Any]:
        """List the presentations open in PowerPoint right now, with their full paths, number
        of slides, and whether they have unsaved changes or are read-only. Use it to check
        which presentation the user means before changing it live."""

        def job() -> dict[str, Any]:
            app, _ = ppt.app()
            if app is None:
                return {"powerpoint_running": False, "presentations": []}
            result: dict[str, Any] = {
                "powerpoint_running": True,
                "presentations": [describe_deck(deck) for deck in presentations_of(app)],
            }
            protected = protected_view_names(app)
            if protected:
                result["protected_view"] = protected
                result["protected_view_note"] = (
                    "These are open in Protected View and can't be changed until the user "
                    "clicks 'Enable Editing' in PowerPoint."
                )
            return result

        return run(job, "list the open presentations")

    def live_open_presentation(
        path: Annotated[
            str,
            Field(description="Full path of the presentation (use find_presentations if unsure)."),
        ],
    ) -> dict[str, Any]:
        """Open a presentation in the PowerPoint app so the user can watch Claude's changes as
        they happen, or bring it to the front if it is already open. Starts PowerPoint if
        needed. Works with .pptx, .ppt, .pptm, .ppsx, .potx (the template itself) and .odp.
        Use this before the other live_ tools, and whenever the user has the presentation
        open in PowerPoint."""
        target = path.strip().strip('"')
        if password_protected(target):  # checked before PowerPoint is started for nothing
            raise ToolError(
                "The presentation is protected with a password. Ask the user to open it in "
                "PowerPoint and type the password, then use the live_ tools on it."
            )

        def job() -> dict[str, Any]:
            deck, started = None, False
            app, _ = ppt.app()
            if app is not None:
                try:
                    deck = find_open(app, target)
                except NotOpen:
                    pass
            opened = deck is None
            if deck is None:
                if not os.path.isfile(target):  # checked before starting PowerPoint for nothing
                    raise PptError(f"{target} does not exist. {FIND_HINT}")
                app, started = ppt.app(start=True)
                deck = open_in_app(app, target)
            app.Visible = tri(True)
            bring_to_front(app, deck)
            result = describe_deck(deck)
            result["status"] = "opened in PowerPoint" if opened else "already open in PowerPoint"
            if started:
                result["note"] = "PowerPoint was not running, so it was started."
            if result.get("read_only"):
                result["read_only_note"] = (
                    "Opened read-only (the file is marked read-only, or another program or user "
                    "has it open). Changes can be made, but only saved as a copy (live_save with "
                    "save_as)."
                )
            return result

        return run(job, "open the presentation", OPEN_SECONDS)

    def live_new_presentation(
        template: Annotated[
            str,
            Field(
                description="Optional: full path of a template (.potx) or presentation to start "
                "from; the file itself is not changed. Empty: a blank presentation."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Start a new presentation in the PowerPoint app, blank or from a template (such as
        the company's .potx), so the user watches it being made. It has no file yet: save it
        with live_save and a full save_as path when the user asks."""
        source = template.strip().strip('"')
        if source:
            if os.path.splitext(source)[1].lower() not in TEMPLATE_SUFFIXES:
                raise ToolError("template must be a .potx, .potm, .pot, .pptx or .pptm file.")
            if not os.path.isfile(source):
                raise ToolError(f"{source} does not exist. {FIND_HINT}")
            if password_protected(source):
                raise ToolError(
                    "The template is protected with a password; ask the user for another one."
                )

        def job() -> dict[str, Any]:
            app, started = ppt.app(start=True)
            if source:
                deck = open_in_app(app, source, untitled=True)
            else:
                deck = app.Presentations.Add(tri(True))
            app.Visible = tri(True)
            bring_to_front(app, deck)
            result = {
                "presentation": str(deck.Name),
                "slides": int(deck.Slides.Count),
                "layouts": [name for name, _ in layouts_of(deck)],
                "saved": False,
            }
            if started:
                result["note"] = "PowerPoint was not running, so it was started."
            return result

        return run(job, "start a new presentation", OPEN_SECONDS)

    def describe_shape(number: int, shape: Any) -> dict[str, Any]:
        kind = shape_kind(shape)
        item: dict[str, Any] = {"n": number, "name": str(shape.Name), "kind": kind}
        try:
            item["box"] = [
                round(float(shape.Left)),
                round(float(shape.Top)),
                round(float(shape.Width)),
                round(float(shape.Height)),
            ]
        except Exception:
            pass
        if kind == "table":
            table = shape.Table
            rows, columns = int(table.Rows.Count), int(table.Columns.Count)
            cells, data = 0, []
            for row in range(1, rows + 1):
                if cells >= MAX_READ_CELLS:
                    item["rows_cut"] = f"only the first {row - 1} of {rows} rows are shown"
                    break
                data.append(
                    [
                        clean(str(table.Cell(row, column).Shape.TextFrame.TextRange.Text))
                        for column in range(1, columns + 1)
                    ]
                )
                cells += columns
            item["rows"] = data
            return item
        if kind == "group":
            items = shape.GroupItems
            texts = []
            for index in range(1, int(items.Count) + 1):
                frame = text_frame(items(index))
                if frame is not None:
                    text = frame_text(frame)
                    if text:
                        texts.append(text)
            if texts:
                item["text"] = "\n".join(texts)[:MAX_SHAPE_TEXT]
            return item
        frame = text_frame(shape)
        if frame is not None:
            text = frame_text(frame)
            if len(text) > MAX_SHAPE_TEXT:
                text = text[:MAX_SHAPE_TEXT] + " ...(cut)"
            item["text"] = text
        return item

    def describe_slide(number: int, slide: Any, notes: bool) -> dict[str, Any]:
        item: dict[str, Any] = {"slide": number}
        try:
            item["layout"] = str(slide.CustomLayout.Name)
        except Exception:
            pass
        try:
            if truthy(slide.SlideShowTransition.Hidden):
                item["hidden"] = True
        except Exception:
            pass
        shapes = slide.Shapes
        item["shapes"] = [
            describe_shape(index, shapes(index)) for index in range(1, int(shapes.Count) + 1)
        ]
        if notes:
            try:
                text = frame_text(notes_shape(slide).TextFrame)
                if text:
                    item["notes"] = text[:MAX_SHAPE_TEXT]
            except PptError:
                pass
        return item

    def live_read(
        presentation: Presentation,
        start: Annotated[int, Field(description="First slide to return (1 = first).", ge=1)] = 1,
        count: Annotated[
            int,
            Field(
                description=f"How many slides to return (at most {MAX_READ_SLIDES}).",
                ge=1,
                le=MAX_READ_SLIDES,
            ),
        ] = 20,
        contains: Annotated[
            str,
            Field(description="Optional: return only the slides that have this text (any case)."),
        ] = "",
        notes: Annotated[bool, Field(description="Include each slide's speaker notes.")] = True,
    ) -> dict[str, Any]:
        """Read a presentation open in PowerPoint as it is now, unsaved changes included:
        each slide's layout and shapes (number, name, kind, text, tables, position and size in
        points as [left, top, width, height]) and its speaker notes. Use the slide and shape
        numbers with the other live_ tools. Long presentations come in parts: call again with
        start = next_start. Also lists the slide size and the layouts live_add_slide can use."""

        def job() -> dict[str, Any]:
            _, deck = live_deck(ppt, presentation)
            total = int(deck.Slides.Count)
            result = describe_deck(deck)
            result["slide_size"] = [
                round(float(deck.PageSetup.SlideWidth)),
                round(float(deck.PageSetup.SlideHeight)),
            ]
            result["layouts"] = [name for name, _ in layouts_of(deck)]
            slides = []
            number = start
            wanted = contains.casefold()
            while number <= total and len(slides) < count:
                item = describe_slide(number, deck.Slides(number), notes or bool(wanted))
                if wanted:
                    texts = [shape.get("text", "") for shape in item["shapes"]]
                    texts += [
                        "\n".join(map(" ".join, shape.get("rows", []))) for shape in item["shapes"]
                    ]
                    texts.append(item.get("notes", ""))
                    if wanted not in "\n".join(texts).casefold():
                        number += 1
                        continue
                    if not notes:
                        item.pop("notes", None)
                slides.append(item)
                number += 1
            result["slides_shown"] = slides
            if number <= total:
                result["next_start"] = number
            if wanted and not slides:
                result["note"] = f"{contains!r} is not on slides {start} to {total}."
            return result

        return run(job, "read the presentation", OPEN_SECONDS)

    def live_add_slide(
        presentation: Presentation,
        after: Annotated[
            int,
            Field(description="Put the new slide after this slide number; 0: at the end.", ge=0),
        ] = 0,
        layout: Annotated[
            str,
            Field(
                description="A layout name from live_read's layouts, such as Title and Content, "
                "Two Content, Section Header, Title Only or Blank (or its number in that list). "
                "Empty: like the slide before it (a content slide after a title slide)."
            ),
        ] = "",
        title: Annotated[str, Field(description="The slide's title.")] = "",
        text: Annotated[
            str,
            Field(
                description="Text for the slide's main text area: one bullet per line; start a "
                "line with a tab or two spaces per level to indent it."
            ),
        ] = "",
        notes: Annotated[str, Field(description="Speaker notes for the slide.")] = "",
    ) -> dict[str, Any]:
        """Add a slide to a presentation open in PowerPoint, with its title, bulleted text and
        speaker notes. The user sees it appear. Use live_add_table, live_add_picture or
        live_add_text_box to put more on it."""

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            count = int(deck.Slides.Count)
            if after > count:
                raise PptError(f"There is no slide {after}: the presentation has {count} slide(s).")
            position = (after or count) + 1
            chosen = pick_layout(deck, layout, after or count)
            result: dict[str, Any] = {}
            with change(ppt, app):
                slide = deck.Slides.AddSlide(position, chosen)
                if title:
                    target = placeholder_of(slide, "title")
                    if target is None:
                        result["title_note"] = (
                            "This layout has no title, so the title was left out."
                        )
                    else:
                        put_text(target.TextFrame, title)
                if text:
                    target = placeholder_of(slide, "body")
                    if target is None:
                        target = placeholder_of(slide, "subtitle")
                    if target is None:
                        left, top, width, height = content_box(deck)
                        target = slide.Shapes.AddTextbox(1, left, top, width, height)
                        target.TextFrame.WordWrap = tri(True)
                        result["text_note"] = (
                            "This layout has no text area, so the text went in a new text box."
                        )
                    put_text(target.TextFrame, text)
                if notes:
                    put_text(notes_shape(slide).TextFrame, notes)
                show_slide(deck, position)
            result.update(
                {
                    "done": f"Added slide {position} ({chosen.Name}).",
                    "slide": position,
                    "saved": False,
                }
            )
            return result

        return run(job, "add a slide")

    def live_set_text(
        presentation: Presentation,
        slide: SlideNumber,
        shape: Annotated[
            str,
            Field(
                description="title, subtitle or body (the slide's placeholders), notes (the "
                "speaker notes), or a shape's number or name from live_read."
            ),
        ],
        text: Annotated[
            str,
            Field(
                description="The new text, replacing all text in that shape. One paragraph per "
                "line; start a line with a tab or two spaces per level to indent it. Empty: clear it."
            ),
        ],
    ) -> dict[str, Any]:
        """Replace all the text of one shape on a slide (its title, main text, a text box, a
        shape) or of the slide's speaker notes, in a presentation open in PowerPoint. To change
        a few words, use live_replace_text."""

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            target_slide = slide_of(deck, slide)
            if shape.strip().casefold() == "notes":
                target = notes_shape(target_slide)
            else:
                target = find_shape(target_slide, shape)
            frame = text_frame(target)
            if frame is None:
                raise PptError(
                    f"{target.Name} ({shape_kind(target)}) has no text. Choose a text shape from live_read."
                )
            with change(ppt, app):
                put_text(frame, text)
                show_slide(deck, slide)
            return {"done": f"Text of {target.Name} on slide {slide} replaced.", "saved": False}

        return run(job, "change the text")

    def live_replace_text(
        presentation: Presentation,
        find_text: Annotated[str, Field(description="Text to find (within one paragraph).")],
        replace_text: Annotated[
            str, Field(description="The new text. Empty deletes the found text.")
        ],
        slide: Annotated[
            int, Field(description="Only on this slide; 0: on every slide.", ge=0)
        ] = 0,
        match_case: bool = False,
        whole_word: bool = False,
        include_notes: Annotated[bool, Field(description="Also in the speaker notes.")] = True,
    ) -> dict[str, Any]:
        """Replace (or, with empty replace_text, delete) text everywhere in a presentation open
        in PowerPoint, or on one slide: in titles, text, text boxes, shapes, groups and table
        cells, keeping their formatting. Ctrl+Z or live_undo takes it back."""
        try:
            check_find_text(find_text)
        except PptError as error:
            raise ToolError(str(error)) from None

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            numbers = [slide] if slide else list(range(1, int(deck.Slides.Count) + 1))
            replaced, slides_changed = 0, []
            with change(ppt, app):
                for number in numbers:
                    current = slide_of(deck, number)
                    shapes = current.Shapes
                    frames = [
                        frame
                        for index in range(1, int(shapes.Count) + 1)
                        for frame in text_frames(shapes(index))
                    ]
                    if include_notes:
                        with contextlib.suppress(PptError):
                            frames.append(notes_shape(current).TextFrame)
                    here = 0
                    for frame in frames:
                        here += replace_in_frame(
                            frame,
                            find_text,
                            replace_text,
                            match_case,
                            whole_word,
                            MAX_REPLACEMENTS - replaced - here,
                        )
                    if here:
                        slides_changed.append(number)
                        replaced += here
                    if replaced >= MAX_REPLACEMENTS:
                        break
                if slides_changed:
                    show_slide(deck, slides_changed[0])
            result: dict[str, Any] = {
                "replaced": replaced,
                "slides": slides_changed,
                "saved": False,
            }
            if not replaced:
                result["note"] = f"{find_text!r} was not found."
            return result

        return run(job, "replace text", OPEN_SECONDS)

    def live_format_text(
        presentation: Presentation,
        slide: Annotated[
            int, Field(description="Slide number; 0: every slide (then give text).", ge=0)
        ],
        shape: Annotated[
            str,
            Field(
                description="Optional: only in this shape (title, subtitle, body, notes, or a "
                "number or name from live_read). Empty: every shape on the slide(s)."
            ),
        ] = "",
        text: Annotated[
            str,
            Field(
                description="Optional: format only this text where it is found. Empty: all text in the shape."
            ),
        ] = "",
        bold: bool | None = None,
        italic: bool | None = None,
        underline: bool | None = None,
        font_name: str = "",
        font_size: Annotated[float, Field(description="Points, such as 24.", ge=0)] = 0,
        color: Annotated[str, Field(description="Text color as hex, such as 1F4E79.")] = "",
        alignment: Annotated[
            str, Field(description="left, center, right or justify (whole paragraphs).")
        ] = "",
    ) -> dict[str, Any]:
        """Format text in a presentation open in PowerPoint: bold, italic, underline, font,
        size, color or paragraph alignment. Name the text, or the shape, or both."""
        if not shape.strip() and not text:
            raise ToolError("Give shape, or text, or both.")
        if not slide and not text:
            raise ToolError("To format on every slide, give the text to format.")
        if alignment and alignment.strip().casefold() not in ALIGNMENTS:
            raise ToolError("alignment must be left, center, right or justify.")
        try:
            color_value = ppt_color(color) if color else None
            if text:
                check_find_text(text)
        except PptError as error:
            raise ToolError(str(error)) from None

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            numbers = [slide] if slide else list(range(1, int(deck.Slides.Count) + 1))
            ranges, slides_changed = [], []
            for number in numbers:
                current = slide_of(deck, number)
                if shape.strip().casefold() == "notes":
                    frames = [notes_shape(current).TextFrame]
                elif shape.strip():
                    frames = list(text_frames(find_shape(current, shape)))
                else:
                    shapes = current.Shapes
                    frames = [
                        frame
                        for index in range(1, int(shapes.Count) + 1)
                        for frame in text_frames(shapes(index))
                    ]
                found = []
                for frame in frames:
                    if text:
                        found += find_in_frame(frame, text, False, False, MAX_REPLACEMENTS)
                    elif truthy(frame.HasText):
                        found.append(frame.TextRange)
                if found:
                    slides_changed.append(number)
                    ranges += found
            if not ranges:
                return {"formatted": 0, "note": "Nothing to format: the text or shape has no text."}
            with change(ppt, app):
                for rng in ranges:
                    font = rng.Font
                    if bold is not None:
                        font.Bold = tri(bold)
                    if italic is not None:
                        font.Italic = tri(italic)
                    if underline is not None:
                        font.Underline = tri(underline)
                    if font_name:
                        font.Name = font_name
                    if font_size:
                        font.Size = font_size
                    if color_value is not None:
                        font.Color.RGB = color_value
                    if alignment:
                        rng.ParagraphFormat.Alignment = ALIGNMENTS[alignment.strip().casefold()]
                show_slide(deck, slides_changed[0])
            return {"formatted": len(ranges), "slides": slides_changed, "saved": False}

        return run(job, "format text", OPEN_SECONDS)

    def live_add_text_box(
        presentation: Presentation,
        slide: SlideNumber,
        text: Annotated[
            str,
            Field(
                description="The text: one paragraph per line; a tab or two spaces per level indents a line."
            ),
        ],
        left: Points = -1,
        top: Points = -1,
        width: Points = -1,
        height: Points = -1,
        font_size: Annotated[
            float, Field(description="Points; 0: PowerPoint's default.", ge=0)
        ] = 0,
    ) -> dict[str, Any]:
        """Add a text box to a slide in a presentation open in PowerPoint. Without a position
        it goes in the area below the title; live_read gives the slide size and where the
        other shapes are."""

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            target = slide_of(deck, slide)
            box = content_box(deck)
            place = [
                given if given >= 0 else default
                for given, default in zip((left, top, width, height), box)
            ]
            with change(ppt, app):
                shape = target.Shapes.AddTextbox(1, *place)  # msoTextOrientationHorizontal
                frame = shape.TextFrame
                frame.WordWrap = tri(True)
                put_text(frame, text)
                if font_size:
                    frame.TextRange.Font.Size = font_size
                if height < 0:
                    frame.AutoSize = 1  # ppAutoSizeShapeToFitText
                show_slide(deck, slide)
            return {"done": f"Added text box {shape.Name} to slide {slide}.", "saved": False}

        return run(job, "add a text box")

    def live_add_table(
        presentation: Presentation,
        slide: SlideNumber,
        rows: Annotated[
            list[list[str]],
            Field(
                description="The table's rows, each a list of cell texts. The first row is the header if header is true."
            ),
        ],
        header: Annotated[bool, Field(description="Show the first row as a header row.")] = True,
        left: Points = -1,
        top: Points = -1,
        width: Points = -1,
    ) -> dict[str, Any]:
        """Add a table to a slide in a presentation open in PowerPoint, styled by the
        presentation's theme. Without a position it fills the area below the title."""
        if not rows or not any(rows):
            raise ToolError("Give at least one row.")
        columns = max(len(row) for row in rows)
        if len(rows) * columns > MAX_TABLE_CELLS:
            raise ToolError(
                f"At most {MAX_TABLE_CELLS} cells in one table; a slide shows far fewer well."
            )

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            target = slide_of(deck, slide)
            box_left, box_top, box_width, _ = content_box(deck)
            place_left = left if left >= 0 else box_left
            place_top = top if top >= 0 else box_top
            place_width = width if width >= 0 else box_width
            with change(ppt, app):
                shape = target.Shapes.AddTable(
                    len(rows), columns, place_left, place_top, place_width, 20 * len(rows)
                )
                table = shape.Table
                for r, row in enumerate(rows, start=1):
                    for c, value in enumerate(row, start=1):
                        table.Cell(r, c).Shape.TextFrame.TextRange.Text = str(value)
                if not header:
                    table.FirstRow = False
                show_slide(deck, slide)
            return {
                "done": f"Added a {len(rows)} x {columns} table ({shape.Name}) to slide {slide}.",
                "saved": False,
            }

        return run(job, "add a table", OPEN_SECONDS)

    def live_add_picture(
        presentation: Presentation,
        slide: SlideNumber,
        image_path: Annotated[
            str,
            Field(
                description="Full path of the picture (.png, .jpg, .gif, .bmp, .tif, .svg, .emf)."
            ),
        ],
        left: Points = -1,
        top: Points = -1,
        width: Annotated[
            float,
            Field(
                description="Points; the height follows, keeping the picture's shape. -1: automatic."
            ),
        ] = -1,
    ) -> dict[str, Any]:
        """Put a picture from a file on this PC (a logo, a photo, a chart image) on a slide in
        a presentation open in PowerPoint. The picture is copied into the presentation.
        Without a position or size it is centred in the area below the title and made to fit."""
        source = image_path.strip().strip('"')
        if os.path.splitext(source)[1].lower() not in IMAGE_SUFFIXES:
            raise ToolError(
                "image_path must be a picture: " + ", ".join(sorted(IMAGE_SUFFIXES)) + "."
            )
        if not os.path.isabs(source) or not os.path.isfile(source):
            raise ToolError(f"{source} does not exist. Give the full path of the picture.")

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            target = slide_of(deck, slide)
            box_left, box_top, box_width, box_height = content_box(deck)
            with change(ppt, app):
                # FileName, LinkToFile (no), SaveWithDocument (yes), Left, Top
                picture = target.Shapes.AddPicture(source, tri(False), tri(True), box_left, box_top)
                picture.LockAspectRatio = tri(True)
                if width > 0:
                    picture.Width = width
                elif float(picture.Width) > box_width or float(picture.Height) > box_height:
                    if float(picture.Width) / box_width >= float(picture.Height) / box_height:
                        picture.Width = box_width
                    else:
                        picture.Height = box_height
                picture.Left = (
                    left if left >= 0 else box_left + (box_width - float(picture.Width)) / 2
                )
                picture.Top = (
                    top if top >= 0 else box_top + (box_height - float(picture.Height)) / 2
                )
                show_slide(deck, slide)
            return {"done": f"Added picture {picture.Name} to slide {slide}.", "saved": False}

        return run(job, "add a picture", OPEN_SECONDS)

    def live_move_slide(
        presentation: Presentation,
        slide: SlideNumber,
        to: Annotated[
            int,
            Field(
                description="The slide's new number. With copy: where the copy goes (0: right after it).",
                ge=0,
            ),
        ] = 0,
        copy: Annotated[
            bool, Field(description="Duplicate the slide instead of moving it.")
        ] = False,
    ) -> dict[str, Any]:
        """Move a slide to another place in a presentation open in PowerPoint, or duplicate it."""

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            target = slide_of(deck, slide)
            count = int(deck.Slides.Count)
            with change(ppt, app):
                if copy:
                    duplicate = target.Duplicate()(1)
                    if to:
                        if not 1 <= to <= count + 1:
                            raise PptError(f"to must be 1 to {count + 1}.")
                        duplicate.MoveTo(to)
                    position = int(duplicate.SlideIndex)
                    done = f"Copied slide {slide}; the copy is slide {position}."
                else:
                    if not 1 <= to <= count:
                        raise PptError(f"to must be a slide number, 1 to {count}.")
                    target.MoveTo(to)
                    position = to
                    done = f"Moved slide {slide} to {to}."
                show_slide(deck, position)
            return {"done": done, "saved": False}

        return run(job, "move a slide")

    def live_delete(
        presentation: Presentation,
        slide: SlideNumber,
        to_slide: Annotated[
            int, Field(description="Delete slides slide to to_slide; 0: only one.", ge=0)
        ] = 0,
        shape: Annotated[
            str,
            Field(
                description="Optional: delete only this shape on the slide (a number or name from live_read)."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Delete whole slides, or one shape on a slide, from a presentation open in
        PowerPoint. Ctrl+Z or live_undo brings it back. To delete words, use
        live_replace_text with empty replace_text."""

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            target = slide_of(deck, slide)
            if shape.strip():
                if to_slide:
                    raise PptError("Give shape or to_slide, not both.")
                if shape.strip().casefold() == "notes":
                    raise PptError(
                        "To clear the notes, use live_set_text with shape notes and empty text."
                    )
                victim = find_shape(target, shape)
                name = str(victim.Name)
                with change(ppt, app):
                    victim.Delete()
                    show_slide(deck, slide)
                return {"deleted": f"{name} on slide {slide}", "saved": False}
            count = int(deck.Slides.Count)
            last = to_slide or slide
            if not slide <= last <= count:
                raise PptError(
                    f"Slides {slide} to {last} are not in the presentation (it has {count})."
                )
            with change(ppt, app):
                for number in range(last, slide - 1, -1):
                    deck.Slides(number).Delete()
                if int(deck.Slides.Count):
                    show_slide(deck, min(slide, int(deck.Slides.Count)))
            return {
                "deleted": f"slides {slide} to {last}" if last > slide else f"slide {slide}",
                "saved": False,
            }

        return run(job, "delete")

    def live_undo(
        presentation: Presentation,
        times: Annotated[int, Field(description="How many changes to take back.", ge=1, le=20)] = 1,
    ) -> dict[str, Any]:
        """Undo the last change(s) in a presentation open in PowerPoint, like pressing Ctrl+Z
        there. Each live_ tool call is one change. If the user has changed something since,
        their change is undone first: check with live_read."""

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            bring_to_front(app, deck)  # PowerPoint undoes in the window in front
            bars = app.CommandBars
            done = 0
            for _ in range(times):
                if not truthy(bars.GetEnabledMso("Undo")):
                    break
                bars.ExecuteMso("Undo")
                done += 1
            return {"undone": done}

        return run(job, "undo")

    def live_save(
        presentation: Presentation,
        save_as: Annotated[
            str,
            Field(
                description="Optional: a full path to save to instead, ending in .pptx "
                "(PowerPoint then shows that file), .pptm, or .pdf (a PDF copy; the "
                "presentation stays as it is). Needed for a new presentation."
            ),
        ] = "",
        overwrite: Annotated[
            bool, Field(description="Replace a file that already exists at save_as.")
        ] = False,
    ) -> dict[str, Any]:
        """Save a presentation open in PowerPoint, or save it under another name, or make a
        PDF of it. Only when the user asks to save."""
        target = ""
        if save_as.strip():
            try:
                target = check_new_file(
                    save_as, frozenset({".pptx", ".pptm", ".pdf"}), overwrite, "file"
                )
            except PptError as error:
                raise ToolError(str(error)) from None

        def job() -> dict[str, Any]:
            app, deck = live_deck(ppt, presentation)
            if not target:
                if not str(deck.Path):
                    raise PptError(
                        "This presentation has never been saved: give save_as with a full path."
                    )
                if truthy(deck.ReadOnly):
                    raise PptError("The presentation is open read-only: save a copy with save_as.")
                deck.Save()
                return {"saved": str(deck.FullName)}
            if target.lower().endswith(".pdf"):
                before = str(deck.FullName)
                try:
                    deck.ExportAsFixedFormat(target, 2)  # ppFixedFormatTypePDF
                except Exception:
                    deck.SaveCopyAs(target, 32)  # ppSaveAsPDF
                result: dict[str, Any] = {"pdf": target}
                if str(deck.FullName) != before:
                    result["note"] = f"PowerPoint now shows the presentation as {deck.FullName}."
                return result
            alerts = app.DisplayAlerts
            app.DisplayAlerts = 1  # ppAlertsNone: no "replace the file?" question
            try:
                # ppSaveAsOpenXMLPresentation (24) / ppSaveAsOpenXMLPresentationMacroEnabled (25)
                deck.SaveAs(target, 25 if target.lower().endswith(".pptm") else 24)
            finally:
                app.DisplayAlerts = alerts
            return {
                "saved": str(deck.FullName),
                "note": "PowerPoint now shows the presentation under this name.",
            }

        return run(job, "save the presentation", OPEN_SECONDS)

    # Register after the server's own tools.
    def annotations(title: str, read_only: bool = False, destructive: bool = False) -> Any:
        return ToolAnnotations(
            title=title,
            readOnlyHint=read_only,
            destructiveHint=destructive,
            openWorldHint=False,
        )

    tools = [
        (find_presentations, annotations("Find Presentations", read_only=True)),
        (find_folders, annotations("Find Folders", read_only=True)),
        (create_folder, annotations("Create Folder")),
        (
            live_list_presentations,
            annotations("List Presentations Open in PowerPoint", read_only=True),
        ),
        (live_open_presentation, annotations("Open Presentation in PowerPoint")),
        (live_new_presentation, annotations("New Presentation in PowerPoint")),
        (live_read, annotations("Read Open Presentation", read_only=True)),
        (live_add_slide, annotations("Add Slide in PowerPoint")),
        (live_set_text, annotations("Set Text in PowerPoint", destructive=True)),
        (live_replace_text, annotations("Replace Text in PowerPoint", destructive=True)),
        (live_format_text, annotations("Format Text in PowerPoint")),
        (live_add_text_box, annotations("Add Text Box in PowerPoint")),
        (live_add_table, annotations("Add Table in PowerPoint")),
        (live_add_picture, annotations("Add Picture in PowerPoint")),
        (live_move_slide, annotations("Move or Copy Slide in PowerPoint")),
        (live_delete, annotations("Delete in PowerPoint", destructive=True)),
        (live_undo, annotations("Undo in PowerPoint", destructive=True)),
        (live_save, annotations("Save Presentation in PowerPoint", destructive=True)),
    ]
    for function, hints in tools:
        app.add_tool(function, annotations=hints)


def main() -> None:
    from importlib.metadata import version

    # Settings are read from a .env file in the current folder: use the launcher's own.
    os.chdir(Path(__file__).resolve().parent)
    # The server prints start-up messages; on stdout they would mix with the messages to Claude.
    with contextlib.redirect_stdout(sys.stderr):
        found = version("office-powerpoint-mcp-server")
        expected = found == EXPECTED_VERSION
        if expected:
            patch_tool_registration()
        import ppt_mcp_server as module

        if expected:
            try:
                install(module)
            except Exception as error:  # the server's own tools still work without the additions
                print(
                    f"ppt_live_mcp: could not add find_presentations and the live_ tools: {error!r}"
                )
        else:
            print(
                f"ppt_live_mcp: office-powerpoint-mcp-server {found} found, {EXPECTED_VERSION} "
                "expected; starting it without the fixes, find_presentations and the live_ tools.",
            )
    module.app.run(transport="stdio")


if __name__ == "__main__":
    main()
