"""Starts office-word-mcp-server 1.1.11 (GongRzhe/Office-Word-MCP-Server) for Claude Desktop.

The server itself is installed unchanged from PyPI. At start-up this launcher adds:

- find_documents, a read-only tool that finds Word documents anywhere on this PC by
  words from their file name or folder: the user's own folders first, then the rest of
  their profile and every local drive. A user can say "the tender report on the D drive"
  instead of typing a full path;
- live_* tools that work on a document open in the Word app, through Word's own
  automation (COM). The user watches each change appear in Word, can undo it with
  Ctrl+Z, and nothing is saved until they save it (or ask Claude to);
- the user's real folders and the local drives, in the server's instructions to Claude;
- a clearer message when a file tool cannot save a document because Word has it open;
- a convert_to_pdf that never quits the user's Word: docx2pdf, which the server uses,
  calls Quit on the Word it gets, and that can be the user's own Word.

It also turns off fastmcp's start-up banner and update check (which contacts pypi.org)
and python-dotenv's .env loading, and keeps the server's start-up messages off stdout,
where they would mix with the messages to Claude.

Every call to Word runs on one thread and is given up after WORD_SECONDS, so a dialog
box left open in Word makes a tool say "Word is busy" instead of freezing Claude.
find_documents only lists file names; it never opens or sends anything.
The setup passes the user's folders in WORD_MCP_FOLDERS as "Name=Path|Name=Path".
With any other server version the launcher adds nothing and starts the server as is.
"""

import contextlib
import os
import queue
import re
import string
import sys
import threading
import time
from collections import deque
from collections.abc import Callable, Iterator
from datetime import datetime
from pathlib import Path
from typing import Annotated, Any, Literal
from urllib.parse import unquote, urlparse

EXPECTED_VERSION = "1.1.11"
FOLDERS_VARIABLE = "WORD_MCP_FOLDERS"
FIRST_SEARCH_SECONDS = 25.0  # longest the first search waits before answering with what it has
SEARCH_SECONDS = 8.0  # the same for later searches, which also have the last scan's results
INDEX_MAX_AGE = 60.0  # a finished scan is reused this long (seconds), then walked again
MAX_INDEXED = 200_000
MAX_MATCHES = 25
MAX_CLOSE_MATCHES = 10
WORD_SECONDS = 30.0  # longest wait for Word to answer one request
OPEN_SECONDS = 90.0  # the same for opening a document or making a PDF (big or OneDrive files)
RETRY_SECONDS = 8.0  # how long to keep retrying when Word says it is busy
MAX_REPLACEMENTS = 5000
MAX_TABLE_CELLS = 2000
ON_WINDOWS = os.name == "nt"
WORD_SUFFIXES = frozenset({".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf", ".odt"})
FILE_TOOL_SUFFIXES = frozenset({".docx"})  # what the server's own file tools can open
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
OPEN_IN_WORD_HINT = (
    "The document is probably open in Word, which locks the file. Use the live_ tools "
    "(live_open_document, then live_read, live_insert_text, live_replace_text...) to edit "
    "it in the open Word window, where the user sees each change, or ask the user to "
    "close it in Word first."
)
BUSY_HINT = (
    "A dialog box may be open in Word (for example Save As, a sign-in or 'file in use' "
    "message), or the user may be in the middle of something there. Ask the user to look "
    "at Word, close any dialog box, then try again."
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
    """OneDrive folders on this PC, used to match a local path to a document Word shows by URL."""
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
    """Letters and digits only, lower case: 'Tender_Report-v2.docx' -> tender, report, v2, docx."""
    return re.findall(r"[^\W_]+", text.casefold())


def key_of(path: str) -> str:
    return os.path.normcase(os.path.normpath(path))


def skip_folder(name: str) -> bool:
    return name.startswith((".", "$", "~")) or name.casefold() in SKIPPED_FOLDERS


Entry = tuple[str, int, float, str, str]  # path, bytes, modified, words of path, of name


def entry(path: str, size: int, modified: float) -> Entry:
    name = os.path.splitext(os.path.basename(path))[0]
    return path, size, modified, " ".join(words(path)), " ".join(words(name))


def walk_documents(
    root: Path, skip: set[str], deadline: float | None = None
) -> Iterator[tuple[str, int, float]]:
    """Every Word document under root, nearest folders first: (path, bytes, modified).

    Leaves out system and program folders, hidden folders, junctions, folders whose key is
    in skip, and Word's own ~$ lock files. Raises TimeoutError at deadline.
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
                        continue
                    if item.name.startswith(("~$", ".~")):
                        continue
                    if os.path.splitext(item.name)[1].lower() not in WORD_SUFFIXES:
                        continue
                    if not item.is_file(follow_symlinks=False):
                        continue
                    info = item.stat(follow_symlinks=False)
                    yield item.path, info.st_size, info.st_mtime
                except OSError:
                    continue


class DocumentIndex:
    """The Word documents on this PC's local drives, found by one scan in the background.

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
        self._thread: threading.Thread | None = None
        self._finished_at: float | None = None
        self._folders_done = threading.Event()
        self._unfinished: list[str] = []
        self.full = False  # stopped adding files at MAX_INDEXED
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
            self._folders_done.clear()
            self._thread = threading.Thread(target=self._scan, name="find-documents", daemon=True)
            self._thread.start()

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
                    self._add(walk_documents(root, done))
                    done.add(key_of(str(root)))
                self._finish(root)
            self._folders_done.set()
            # The profile and each drive on a thread of its own, so a slow disk does not hold
            # up the others. Each one leaves out what another one searches.
            keys = done | {key_of(str(root)) for root in others}

            def scan(root: Path) -> None:
                if root.is_dir():
                    self._add(walk_documents(root, keys - {key_of(str(root))}))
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


def match_documents(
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


def probably_open_in_word(path: str) -> bool:
    """Word keeps a hidden lock file named ~$ plus the file name (minus up to 2 letters)
    next to a document it has open. A crash can leave one behind, hence 'probably'."""
    folder, name = os.path.split(path)
    return any(os.path.exists(os.path.join(folder, "~$" + name[cut:])) for cut in (0, 1, 2))


# --------------------------------------------------------------------------- Word (COM)


class WordError(Exception):
    """A problem to tell Claude about in plain words."""


class NotOpen(WordError):
    """The document is not open in Word."""


class WordThread:
    """Runs every call to Word on one thread, as COM requires, and stops waiting after
    WORD_SECONDS so that a dialog box open in Word cannot freeze Claude.

    A request still waiting in line when its time is up is dropped and never runs. One
    that Word has already started finishes whenever Word answers, and the message says so.
    """

    REJECTED = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
    GONE = (-2147023174, -2147417848, -2147023170)  # server unavailable, disconnected, RPC failed

    def __init__(self) -> None:
        self._jobs: queue.Queue = queue.Queue()
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._running_since: float | None = None
        self._running_limit = WORD_SECONDS
        self.changing = False  # set by a job once it starts changing the document
        self.own_app: Any = None  # a Word this server started, kept while it runs

    def call(self, job: Callable[[], Any], what: str, seconds: float | None = None) -> Any:
        seconds = seconds or WORD_SECONDS
        if not ON_WINDOWS:
            raise WordError("Live editing needs Microsoft Word on Windows.")
        with self._lock:
            if self._thread is None:
                self._thread = threading.Thread(target=self._loop, name="word", daemon=True)
                self._thread.start()
            since, limit = self._running_since, self._running_limit
        if since is not None and time.monotonic() - since > limit:
            raise WordError(
                "Word has not answered an earlier request yet, so this one was not sent. "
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
                raise WordError(
                    f"Word did not answer within {int(seconds)} seconds while trying to "
                    f"{what}. Word may still finish it when it answers: check the document "
                    f"(live_read) before trying again. {BUSY_HINT}"
                )
            raise WordError(
                f"Word did not answer within {int(seconds)} seconds, so nothing was "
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
        """Run job; while Word only says "busy" and nothing has been changed yet, try again."""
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
                return WordError(
                    "Word stopped answering part way through this change. Check the document "
                    "(live_read); live_undo takes back a partial change. " + BUSY_HINT
                )
            return WordError("Word is busy, so nothing was changed. " + BUSY_HINT)
        if code in self.GONE:
            self.own_app = None
            return WordError(
                "Word was closed or stopped responding. Open the document again with "
                "live_open_document."
            )
        details = error.args[2] if len(error.args) > 2 else None
        message = details[2] if isinstance(details, tuple) and len(details) > 2 else None
        return WordError(f"Word said: {message or error.args[1]}")

    # Called on the Word thread only.

    def app(self, start: bool = False, visible: bool = True) -> tuple[Any, bool]:
        """(the running Word, whether this call started it). (None, False) if Word is not
        running and start is False."""
        import pythoncom
        import pywintypes
        from win32com.client import dynamic

        try:
            unknown = pythoncom.GetActiveObject(pywintypes.IID("Word.Application"))
            return dynamic.Dispatch(unknown.QueryInterface(pythoncom.IID_IDispatch)), False
        except pywintypes.com_error:
            pass
        if self.own_app is not None:
            try:
                _ = self.own_app.Name  # still there?
                return self.own_app, False
            except pywintypes.com_error:
                self.own_app = None
        if not (start or word_window_exists()):
            return None, False
        # A Word the user started is only listed for other programs once it has lost focus.
        # Creating "Word.Application" usually connects to it all the same; if this gives a
        # new, hidden Word instead, it has no window and nothing open.
        try:
            app = dynamic.Dispatch("Word.Application")
        except pywintypes.com_error as error:
            if error.args[0] in (-2147221005, -2147221164):  # CO_E_CLASSSTRING, REGDB_E_CLASSNOTREG
                raise WordError(
                    "Microsoft Word is not installed on this PC, and the live_ tools need it. "
                    "The other tools still read and change .docx files."
                ) from None
            raise
        if bool(app.Visible) or int(app.Documents.Count) > 0:
            return app, False
        if not start:
            app.Quit(0)
            raise WordError(
                "Word is open but could not be reached. Ask the user to click once in another "
                "window (Word becomes reachable after it loses focus), then try again."
            )
        app.Visible = visible
        self.own_app = app
        return app, True


def word_window_exists() -> bool:
    """Whether a Word window ("OpusApp") exists, so Word is running."""
    import ctypes

    return bool(ctypes.windll.user32.FindWindowW("OpusApp", None))


def open_document(app: Any, path: str, read_only: bool) -> Any:
    """Open a file in Word without any dialog box that would wait for someone to click."""
    import pywintypes

    alerts = app.DisplayAlerts
    app.DisplayAlerts = 0  # wdAlertsNone: no 'file in use' or conversion questions
    try:
        # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument,
        # PasswordTemplate, Revert, WritePasswordDocument. A wrong password makes a
        # protected file fail at once instead of waiting for someone to type one.
        return app.Documents.Open(path, False, read_only, not read_only, "-", "-", False, "-")
    except pywintypes.com_error as error:
        details = error.args[2] if len(error.args) > 2 else None
        message = str(details[2] if isinstance(details, tuple) and len(details) > 2 else "")
        if "password" in message.casefold():
            raise WordError(
                "The document is protected with a password. Ask the user to open it in Word "
                "and type the password, then use the live_ tools on it."
            ) from None
        raise
    finally:
        app.DisplayAlerts = alerts


def is_url(text: str) -> bool:
    return text.casefold().startswith(("http://", "https://"))


def documents_of(app: Any) -> list[Any]:
    return [app.Documents(index) for index in range(1, app.Documents.Count + 1)]


def protected_view_names(app: Any) -> list[str]:
    names = []
    try:
        windows = app.ProtectedViewWindows
        for index in range(1, windows.Count + 1):
            try:
                names.append(str(windows(index).Document.FullName))
            except Exception:
                continue
    except Exception:
        pass
    return names


def same_document(full_name: str, target: str) -> bool:
    """Whether Word's FullName for a document is the file the user means."""
    if is_url(full_name):
        if is_url(target):
            return unquote(full_name).casefold() == unquote(target).casefold()
        # A OneDrive file: Word shows its web address. Compare the part under OneDrive.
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


def find_open(app: Any, document: str) -> Any:
    """The open Word document that `document` (a full path, or a file name) means."""
    target = document.strip().strip('"')
    if not target:
        raise WordError("Give the document's full path or its file name.")
    docs = documents_of(app)
    for doc in docs:
        if same_document(str(doc.FullName), target):
            return doc
    name = re.split(r"[\\/]", target)[-1].casefold()
    has_folder = name != target.casefold()
    same_name = [
        doc
        for doc in docs
        if str(doc.Name).casefold() == name
        or (not os.path.splitext(name)[1] and os.path.splitext(str(doc.Name))[0].casefold() == name)
    ]
    if has_folder:
        # A full path was given: only a OneDrive document Word shows by web address may
        # match by name, and only if it is the only one with that name.
        same_name = [doc for doc in same_name if is_url(str(doc.FullName))]
    if len(same_name) == 1:
        return same_name[0]
    if len(same_name) > 1:
        listed = "; ".join(str(doc.FullName) for doc in same_name)
        raise WordError(
            f"More than one open document is called {name}: {listed}. Give the full path."
        )
    for full_name in protected_view_names(app):
        if same_document(full_name, target) or (
            not has_folder and full_name.replace("\\", "/").split("/")[-1].casefold() == name
        ):
            raise WordError(
                "The document is open in Word in Protected View. Ask the user to click "
                "'Enable Editing' in the yellow bar at the top of the document, then try again."
            )
    open_now = "; ".join(str(doc.FullName) for doc in docs) or "none"
    raise NotOpen(
        f"{document} is not open in Word (open now: {open_now}). Open it with "
        "live_open_document first."
    )


def live_document(word: WordThread, document: str) -> tuple[Any, Any]:
    app, _ = word.app()
    if app is None:
        raise WordError("Word is not running. Open the document with live_open_document first.")
    return app, find_open(app, document)


@contextlib.contextmanager
def change(word: WordThread, app: Any, doc: Any, label: str) -> Iterator[None]:
    """Group one tool call's edits into a single entry in Word's undo list ("Claude: ..."),
    so Ctrl+Z or live_undo takes the whole change back at once."""
    word.changing = True
    record = None
    try:
        record = app.UndoRecord
        if record.IsRecordingCustomRecord:
            record.EndCustomRecord()
        record.StartCustomRecord(("Claude: " + label)[:60])
    except Exception:
        record = None
    try:
        yield
    finally:
        if record is not None:
            try:
                record.EndCustomRecord()
            except Exception:
                pass


def show(doc: Any, rng: Any) -> None:
    """Scroll Word to the change without moving the user's cursor."""
    try:
        doc.Windows(1).ScrollIntoView(rng, True)
    except Exception:
        pass


def clean(text: str) -> str:
    """A paragraph's text as Word gives it, without the paragraph and cell marks."""
    text = text.rstrip("\r\x07")
    return text.replace("\x0b", "\n").replace("\x07", "").replace("\r", "\n")


def find_ranges(
    doc: Any, text: str, match_case: bool, whole_word: bool, limit: int
) -> list[tuple[int, int]]:
    """(start, end) of each place `text` is in the document, up to limit."""
    if not text:
        raise WordError("The text to look for is empty.")
    if len(text) > 255:
        raise WordError(
            "Word can look for at most 255 characters at a time: use a shorter, unique part of the text."
        )
    if "\n" in text or "\r" in text:
        raise WordError("The text to look for must be within one paragraph (no line breaks).")
    found = []
    rng = doc.Content
    finder = rng.Find
    prepare(finder, text, match_case, whole_word)
    last = -1
    while len(found) < limit and finder.Execute():
        if rng.Start <= last:
            break
        last = rng.Start
        found.append((rng.Start, rng.End))
        rng.Collapse(0)  # wdCollapseEnd
    return found


def find_anchor(doc: Any, text: str, limit: int) -> list[tuple[int, int]]:
    """Where text is, written exactly so if it is there, else in any case."""
    return find_ranges(doc, text, True, False, limit) or find_ranges(doc, text, False, False, limit)


def prepare(finder: Any, text: str, match_case: bool, whole_word: bool) -> None:
    """Set every Find option, because Word keeps the user's last ones from its Find box."""
    finder.ClearFormatting()
    finder.Text = text.replace("^", "^^")  # ^ starts a special character in Word's Find
    finder.Forward = True
    finder.Wrap = 0  # wdFindStop
    finder.Format = False
    finder.MatchCase = match_case
    finder.MatchWholeWord = whole_word
    finder.MatchWildcards = False
    finder.MatchSoundsLike = False
    finder.MatchAllWordForms = False


def paragraph_number(doc: Any, position: int) -> int:
    """The number of the paragraph that holds this position (1 = first)."""
    # Up to and including the character at position, so a position at the very start of
    # a paragraph counts that paragraph too.
    return int(doc.Range(0, position + 1).Paragraphs.Count)


BUILT_IN_STYLES = {
    "normal": -1,
    "heading 1": -2,
    "heading 2": -3,
    "heading 3": -4,
    "heading 4": -5,
    "heading 5": -6,
    "heading 6": -7,
    "heading 7": -8,
    "heading 8": -9,
    "heading 9": -10,
    "title": -63,
    "subtitle": -75,
    "list bullet": -49,
    "list number": -50,
    "list paragraph": -180,
    "quote": -181,
    "intense quote": -182,
    "no spacing": -158,
}


def apply_style(rng: Any, style: str) -> None:
    """Built-in styles by their English name work in Word of any language."""
    code = BUILT_IN_STYLES.get(style.strip().casefold())
    try:
        rng.Style = code if code is not None else style.strip()
    except Exception as error:
        raise WordError(
            f"Style {style!r} is not in this document. Leave style empty, or use a style "
            "shown by live_read."
        ) from error


def is_heading(paragraph: Any) -> bool:
    try:
        return int(paragraph.OutlineLevel) < 10  # wdOutlineLevelBodyText = 10
    except Exception:
        return False


def target_paragraph(doc: Any, anchor_text: str, paragraph: int) -> tuple[Any, str]:
    """The paragraph named by its text or its number, and a note if the text is there twice."""
    if anchor_text and paragraph:
        raise WordError("Give anchor_text or paragraph, not both.")
    if paragraph:
        count = int(doc.Paragraphs.Count)
        if not 1 <= paragraph <= count:
            raise WordError(f"There is no paragraph {paragraph}: the document has {count}.")
        return doc.Paragraphs(paragraph), ""
    if not anchor_text:
        raise WordError(
            "Say where: give anchor_text (text in the paragraph) or a paragraph number."
        )
    places = find_anchor(doc, anchor_text, 50)
    if not places:
        raise WordError(
            f"{anchor_text!r} was not found in the document. Check the text with live_read."
        )
    note = ""
    if len(places) > 1:
        note = f" ({anchor_text!r} is in the document {len(places)} times; the first was used.)"
    start, end = places[0]
    return doc.Range(start, end).Paragraphs(1), note


def insert_paragraphs(
    doc: Any, lines: list[str], where: str, anchor_text: str, paragraph: int
) -> tuple[Any, str]:
    """Insert lines as new paragraphs; return their range and a note."""
    body = "\r".join(line.replace("\r", "") for line in lines)
    note = ""
    content_end = int(doc.Content.End)
    if where in ("after", "before"):
        neighbour, note = target_paragraph(doc, anchor_text, paragraph)
    elif where == "start":
        neighbour = doc.Paragraphs(1)
    else:  # end
        neighbour = doc.Paragraphs(int(doc.Paragraphs.Count))
    if where in ("before", "start"):
        position = int(neighbour.Range.Start)
        rng = doc.Range(position, position)
        rng.InsertBefore(body + "\r")
        new = doc.Range(int(rng.Start), int(rng.End) - 1)
    elif int(neighbour.Range.End) >= content_end:
        # After the last paragraph: Word's final paragraph mark cannot move, so split
        # before it.
        position = int(neighbour.Range.End) - 1
        rng = doc.Range(position, position)
        rng.InsertAfter("\r" + body)
        new = doc.Range(int(rng.Start) + 1, int(rng.End))
    else:
        position = int(neighbour.Range.End)
        rng = doc.Range(position, position)
        rng.InsertAfter(body + "\r")
        new = doc.Range(int(rng.Start), int(rng.End) - 1)
    return new, note


def word_color(hex_color: str) -> int:
    """'1F4E79' or '#1F4E79' -> the number Word uses (blue, green and red, reversed)."""
    value = hex_color.strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
        raise WordError(f"Color {hex_color!r} is not a hex color such as 1F4E79.")
    red, green, blue = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    return red + green * 256 + blue * 65536


HIGHLIGHTS = {
    "none": 0,
    "yellow": 7,
    "bright green": 4,
    "green": 11,
    "turquoise": 3,
    "pink": 5,
    "blue": 2,
    "red": 6,
    "gray": 16,
    "grey": 16,
}
ALIGNMENTS = {"left": 0, "center": 1, "right": 2, "justify": 3}


def pdf_converter(word: WordThread) -> Callable[[dict, bool], None]:
    """A stand-in for docx2pdf's Windows converter. docx2pdf quits the Word it gets when it
    is done, and that can be the user's own Word with their documents open. This one uses
    the document if it is already open (unsaved changes included), opens it read-only
    otherwise, closes only what it opened, and quits Word only if it started Word itself."""

    def windows(paths: dict, keep_active: bool) -> None:
        if paths["batch"]:
            pairs = [
                (source, Path(paths["output"]) / (source.stem + ".pdf"))
                for source in sorted(Path(paths["input"]).glob("*.docx"))
            ]
        else:
            pairs = [(Path(paths["input"]).resolve(), Path(paths["output"]).resolve())]

        def job() -> None:
            app, started = word.app(start=True, visible=False)
            try:
                for source, target in pairs:
                    try:
                        doc = find_open(app, str(source))
                        opened = False
                    except NotOpen:
                        doc = open_document(app, str(source), read_only=True)
                        opened = True
                    try:
                        doc.ExportAsFixedFormat(str(target), 17)  # wdExportFormatPDF
                    finally:
                        if opened:
                            doc.Close(0)
            finally:
                if started and int(app.Documents.Count) == 0:
                    app.Quit(0)
                    word.own_app = None

        try:
            word.call(job, "make a PDF", OPEN_SECONDS)
        except WordError as error:
            raise RuntimeError(str(error)) from None

    return windows


# --------------------------------------------------------------------------- install


def install() -> None:
    """Add the tools, instructions and messages to the server before it starts."""
    import docx.document
    from fastmcp.exceptions import ToolError
    from mcp.types import ToolAnnotations
    from pydantic import Field

    from word_document_server import main as server_main
    from word_document_server.tools import (
        comment_tools,
        content_tools,
        document_tools,
        extended_document_tools,
        footnote_tools,
        format_tools,
        protection_tools,
    )
    from word_document_server.utils import file_utils

    mcp = server_main.mcp
    folders = user_folders()
    drives = local_drives()
    word = WordThread()
    index = DocumentIndex(lambda: [path for _, path in folders], lambda: [Path.home(), *drives])

    # 1. Instructions: the user's real folders, how to find a document, and live editing.
    lines = ["Word documents on this Windows PC."]
    if folders:
        lines.append(
            "This PC's folders: " + "; ".join(f"{name} = {path}" for name, path in folders) + "."
        )
    if drives:
        lines.append("Local drives: " + ", ".join(str(drive) for drive in drives) + ".")
    lines += [
        "Finding a document: when the user names one without its full path (for example 'the "
        "tender report in other works'), or a path that does not exist, call find_documents "
        "with words from its name and the folder or drive if they said one, then use the full "
        "path it returns. If several files match, ask the user which one. Do not guess paths.",
        "Live editing: if find_documents marks a document open_in_word, or the user has it "
        "open, always edit it with the live_ tools; when the user wants to watch or review the "
        "changes, use them too. Start with live_open_document (opens the document in Word, or "
        "finds it if it is already open), then live_read, then live_insert_text, "
        "live_replace_text, live_format_text, live_insert_table, live_delete_paragraphs and "
        "live_add_comment. Each change appears in Word at once, and Ctrl+Z or live_undo takes "
        "it back. Live changes are not saved until the user saves or asks you to (live_save): "
        "after editing, tell the user the changes are not saved yet.",
        "The other tools (add_paragraph, search_and_replace, get_document_text...) read and "
        "change the saved file. They cannot change a document while it is open in Word, and "
        "they do not see changes that are not saved yet. They open .docx files only; .doc, "
        ".docm, .rtf and .odt files can be edited with the live_ tools.",
        "To make a PDF of a document open in Word, use live_save with a .pdf path.",
    ]
    mcp.instructions = "\n".join(lines)

    # 2. Messages: say why a file cannot be saved when Word has it open.
    original_check = file_utils.check_file_writeable

    def check_file_writeable(filepath: str) -> tuple[bool, str]:
        writeable, message = original_check(filepath)
        if not writeable and os.path.exists(filepath):
            message = f"{message} {OPEN_IN_WORD_HINT}"
        return writeable, message

    original_ensure = file_utils.ensure_docx_extension

    def ensure_docx_extension(filename: str) -> str:
        # The server adds .docx to 'Report.DOCX' because it compares case-sensitively.
        return filename if filename.lower().endswith(".docx") else original_ensure(filename)

    modules = (
        file_utils,
        document_tools,
        content_tools,
        format_tools,
        protection_tools,
        footnote_tools,
        extended_document_tools,
        comment_tools,
    )
    for module in modules:
        if getattr(module, "check_file_writeable", None) is original_check:
            module.check_file_writeable = check_file_writeable
        if getattr(module, "ensure_docx_extension", None) is original_ensure:
            module.ensure_docx_extension = ensure_docx_extension

    original_save = docx.document.Document.save

    def save(self: Any, path_or_stream: Any) -> None:
        try:
            original_save(self, path_or_stream)
        except PermissionError as error:
            raise PermissionError(f"{error}. {OPEN_IN_WORD_HINT}") from None

    docx.document.Document.save = save

    # 3. convert_to_pdf: never quit the user's Word or close their documents.
    if os.name == "nt":
        try:
            import docx2pdf

            docx2pdf.windows = pdf_converter(word)
        except ImportError:
            pass

    # 4. find_documents.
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
        head, *tail = given.parts
        for name, path in folders:  # "Documents" or "Documents/Projects"
            if name.casefold() == head.casefold() and path.joinpath(*tail).is_dir():
                return [path.joinpath(*tail)], [], ""
        # Any other name ("other works"): search everywhere, matching it in the path.
        return None, words(folder), ""

    def find_documents(
        name: Annotated[
            str,
            Field(
                description="Words from the document's file name, for example 'tender report'. "
                "Words from its folder names work too, for example 'projects 2024 report'."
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
        """Find Word documents (.docx, .doc, .docm, .dotx, .rtf, .odt) anywhere on this PC by
        words from their file name or folder, when the user has not given a full path or the
        path they gave does not exist. Searches the user's Desktop, Documents, Downloads and
        OneDrive first, then the rest of the PC (all local drives). Returns full paths: files
        matching every word first, then the newest. If several match, ask the user which one.
        open_in_word: true means the user probably has it open in Word: edit it with the
        live_ tools."""
        roots, folder_words, prefix = search_roots(folder)
        query = list(dict.fromkeys(words(name) + folder_words))
        if not query:
            raise ToolError("Give at least one word from the file name.")
        result: dict[str, Any] = {}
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
                    hits == len(query) for hits, *_ in match_documents(found_so_far(), query)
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
                    for path, size, modified in walk_documents(root, set(), deadline):
                        files.append(entry(path, size, modified))
                except TimeoutError:
                    unfinished.append(str(root))
            searched = ", ".join(str(root) for root in roots)

        candidates = [item for item in match_documents(files, query) if os.path.exists(item[3])]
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
            if probably_open_in_word(path):
                match["open_in_word"] = True
            if os.path.splitext(path)[1].lower() not in FILE_TOOL_SUFFIXES:
                match["live_tools_only"] = True
            matches.append(match)
        result["matched"] = quality if matches else "nothing"
        result["matches"] = matches
        if len(chosen) > limit:
            result["more"] = len(chosen) - limit
        result["searched"] = searched
        if running or unfinished:
            result["still_searching"] = unfinished or True
            result["note"] = (
                "The search goes on in the background. If the file is not listed, call "
                "find_documents again in a minute, or ask the user which folder or drive it is in."
                if roots is None
                else "The time limit was reached before this folder was fully searched. Give a "
                "folder further down, or more words from the file name."
            )
        if index.full:
            result["index_full"] = (
                f"Only the first {MAX_INDEXED} documents on this PC are searched."
            )
        if any(match.get("live_tools_only") for match in matches):
            result["formats"] = (
                "live_tools_only files (.doc, .docm, .rtf, .odt...) can't be opened by the file "
                "tools: open them with live_open_document and use the live_ tools."
            )
        return result

    # 5. Live editing in the Word app.
    def run(job: Callable[[], Any], what: str, seconds: float | None = None) -> Any:
        try:
            return word.call(job, what, seconds)
        except WordError as error:
            raise ToolError(str(error)) from None

    Document = Annotated[
        str,
        Field(
            description="The document's full path, as find_documents or live_list_documents "
            "gives it, or its file name if only one open document has that name."
        ),
    ]
    Where = Annotated[
        Literal["end", "start", "after", "before"],
        Field(
            description="end or start of the document, or after / before the paragraph given "
            "by anchor_text or paragraph."
        ),
    ]
    AnchorText = Annotated[
        str,
        Field(
            description="For after/before: text in the paragraph (up to 255 characters, within "
            "one paragraph). The first place it is found is used (written exactly so, if it is there)."
        ),
    ]
    ParagraphNumber = Annotated[
        int,
        Field(
            description="For after/before: the paragraph number from live_read (1 = first).", ge=0
        ),
    ]

    def live_list_documents() -> dict[str, Any]:
        """List the documents open in Word right now, with their full paths, whether they
        have unsaved changes, are read-only or are tracking changes. Use it to check which
        document the user means before editing it live."""

        def job() -> dict[str, Any]:
            app, _ = word.app()
            if app is None:
                return {"word_running": False, "documents": []}
            documents = []
            for doc in documents_of(app):
                item = {
                    "path": str(doc.FullName),
                    "unsaved_changes": not bool(doc.Saved),
                    "paragraphs": int(doc.Paragraphs.Count),
                }
                if bool(doc.ReadOnly):
                    item["read_only"] = True
                if bool(doc.TrackRevisions):
                    item["track_changes"] = True
                documents.append(item)
            result: dict[str, Any] = {"word_running": True, "documents": documents}
            protected = protected_view_names(app)
            if protected:
                result["protected_view"] = protected
                result["protected_view_note"] = (
                    "These are open in Protected View and can't be edited until the user "
                    "clicks 'Enable Editing' in Word."
                )
            return result

        return run(job, "list the open documents")

    def live_open_document(
        path: Annotated[
            str, Field(description="Full path of the document (use find_documents if unsure).")
        ],
    ) -> dict[str, Any]:
        """Open a document in the Word app so the user can watch Claude's changes as they
        happen, or bring it to the front if it is already open. Starts Word if needed.
        Works with .docx, .doc, .docm, .rtf and .odt. Use this before the other live_ tools,
        and whenever the user has the document open in Word."""
        target = path.strip().strip('"')

        def job() -> dict[str, Any]:
            doc, started = None, False
            app, _ = word.app()
            if app is not None:
                try:
                    doc = find_open(app, target)
                except NotOpen:
                    pass
            opened = doc is None
            if doc is None:
                if not os.path.isfile(target):  # checked before starting Word for nothing
                    raise WordError(
                        f"{target} does not exist. Call find_documents to find the document."
                    )
                app, started = word.app(start=True)
                doc = open_document(app, target, read_only=False)
            app.Visible = True
            try:
                if int(app.WindowState) == 2:  # wdWindowStateMinimize
                    app.WindowState = 0  # wdWindowStateNormal
                doc.Activate()
                app.Activate()
            except Exception:
                pass
            result: dict[str, Any] = {
                "path": str(doc.FullName),
                "status": "opened in Word" if opened else "already open in Word",
                "paragraphs": int(doc.Paragraphs.Count),
                "unsaved_changes": not bool(doc.Saved),
            }
            if started:
                result["note"] = "Word was not running, so it was started."
            if bool(doc.ReadOnly):
                result["read_only"] = True
                result["read_only_note"] = (
                    "Opened read-only (the file is marked read-only, or another program or user "
                    "has it open). Changes can be made, but only saved as a copy (live_save with "
                    "save_as)."
                )
            if bool(doc.TrackRevisions):
                result["track_changes"] = True
            return result

        return run(job, "open the document", OPEN_SECONDS)

    def live_read(
        document: Document,
        start: Annotated[
            int, Field(description="First paragraph number to return (1 = first).", ge=1)
        ] = 1,
        count: Annotated[
            int, Field(description="How many paragraphs to return (at most 400).", ge=1, le=400)
        ] = 150,
        contains: Annotated[
            str,
            Field(
                description="Optional: return only the paragraphs that contain this text (any case)."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Read a document open in Word as it is now, unsaved changes included: numbered
        paragraphs with their style. Use the numbers with the other live_ tools. Long
        documents come in parts: call again with start = next_start. With contains, returns
        only the paragraphs that have that text."""

        def describe(number: int, paragraph: Any) -> dict[str, Any]:
            item: dict[str, Any] = {"n": number, "text": clean(str(paragraph.Range.Text))}
            try:
                item["style"] = str(paragraph.Style.NameLocal)
            except Exception:
                pass
            try:
                if bool(paragraph.Range.Information(12)):  # wdWithInTable
                    item["in_table"] = True
            except Exception:
                pass
            return item

        def job() -> dict[str, Any]:
            _, doc = live_document(word, document)
            total = int(doc.Paragraphs.Count)
            result: dict[str, Any] = {
                "path": str(doc.FullName),
                "paragraphs_total": total,
                "tables": int(doc.Tables.Count),
                "unsaved_changes": not bool(doc.Saved),
            }
            if bool(doc.TrackRevisions):
                result["track_changes"] = True
            if contains:
                places = find_ranges(doc, contains, False, False, count)
                numbers = sorted({paragraph_number(doc, begin) for begin, _ in places})
                result["paragraphs"] = [
                    describe(number, doc.Paragraphs(number)) for number in numbers
                ]
                if not numbers:
                    result["note"] = f"{contains!r} is not in the document."
                return result
            if start > total:
                result["paragraphs"] = []
                return result
            paragraphs = []
            paragraph = doc.Paragraphs(start)
            number = start
            while paragraph is not None and number < start + count:
                paragraphs.append(describe(number, paragraph))
                number += 1
                paragraph = paragraph.Next() if number <= total else None
            result["paragraphs"] = paragraphs
            if number <= total:
                result["next_start"] = number
            return result

        return run(job, "read the document")

    def live_insert_text(
        document: Document,
        text: Annotated[
            str, Field(description="The text to add. Each line becomes its own paragraph.")
        ],
        where: Where = "end",
        anchor_text: AnchorText = "",
        paragraph: ParagraphNumber = 0,
        style: Annotated[
            str,
            Field(
                description="Optional paragraph style, such as Heading 1, Heading 2, Normal, "
                "List Bullet, List Number, Title, Quote. Empty: like the paragraph next to it "
                "(Normal next to a heading)."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Add paragraphs to a document open in Word, at the end or start, or after or before
        a paragraph. The user sees them appear in Word."""

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            lines = text.replace("\r\n", "\n").split("\n")
            with change(word, app, doc, "add text"):
                new, note = insert_paragraphs(doc, lines, where, anchor_text, paragraph)
                if style:
                    apply_style(new, style)
                elif is_heading(new.Paragraphs(1)) and "".join(lines):
                    # Text added next to a heading took the heading's style: make it body text.
                    new.Style = -1  # wdStyleNormal
                show(doc, new)
                first = paragraph_number(doc, int(new.Start))
            last = first + len(lines) - 1
            return {
                "done": f"Added {len(lines)} paragraph(s) as paragraph {first}"
                + (f" to {last}" if last > first else "")
                + "."
                + note,
                "saved": False,
            }

        return run(job, "add text")

    def live_replace_text(
        document: Document,
        find_text: Annotated[
            str, Field(description="Text to find (up to 255 characters, within one paragraph).")
        ],
        replace_text: Annotated[
            str, Field(description="The new text. Empty deletes the found text.")
        ],
        match_case: bool = False,
        whole_word: bool = False,
        replace_all: Annotated[
            bool, Field(description="True: every place. False: only the first.")
        ] = True,
    ) -> dict[str, Any]:
        """Replace (or, with empty replace_text, delete) text in a document open in Word. The
        user sees each change in Word; Ctrl+Z or live_undo takes it back."""

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            places = find_ranges(doc, find_text, match_case, whole_word, 1)
            if not places:
                return {"replaced": 0, "note": f"{find_text!r} was not found."}
            replaced = 0
            with change(word, app, doc, "replace text"):
                rng = doc.Content
                finder = rng.Find
                prepare(finder, find_text, match_case, whole_word)
                done_to = 0
                first_change = None
                while replaced < MAX_REPLACEMENTS and finder.Execute():
                    if int(rng.Start) < done_to:  # never go back over text already replaced
                        break
                    rng.Text = replace_text
                    done_to = int(rng.End)
                    if first_change is None:
                        first_change = doc.Range(int(rng.Start), int(rng.End))
                    replaced += 1
                    if not replace_all:
                        break
                    rng.Collapse(0)  # wdCollapseEnd: go on after the new text
                if first_change is not None:
                    show(doc, first_change)
            return {"replaced": replaced, "saved": False}

        return run(job, "replace text")

    def live_format_text(
        document: Document,
        text: Annotated[
            str,
            Field(
                description="Format every place this text is found (up to 255 characters). Or use paragraph."
            ),
        ] = "",
        paragraph: Annotated[
            int, Field(description="Or: format this whole paragraph (number from live_read).", ge=0)
        ] = 0,
        to_paragraph: Annotated[
            int, Field(description="With paragraph: format through this paragraph too.", ge=0)
        ] = 0,
        bold: bool | None = None,
        italic: bool | None = None,
        underline: bool | None = None,
        font_name: str = "",
        font_size: Annotated[float, Field(description="Points, such as 12.", ge=0)] = 0,
        color: Annotated[str, Field(description="Text color as hex, such as 1F4E79.")] = "",
        highlight: Annotated[
            str,
            Field(
                description="yellow, bright green, green, turquoise, pink, blue, red, gray or none."
            ),
        ] = "",
        style: Annotated[
            str, Field(description="Paragraph style for the whole paragraph(s), such as Heading 2.")
        ] = "",
        alignment: Annotated[
            str, Field(description="left, center, right or justify (whole paragraphs).")
        ] = "",
    ) -> dict[str, Any]:
        """Format text in a document open in Word: bold, italic, underline, font, size, color,
        highlight, paragraph style or alignment. Name the text, or give paragraph numbers."""
        if bool(text) == bool(paragraph):
            raise ToolError("Give text or paragraph (one of them).")
        if highlight and highlight.strip().casefold() not in HIGHLIGHTS:
            raise ToolError(f"highlight must be one of: {', '.join(HIGHLIGHTS)}.")
        if alignment and alignment.strip().casefold() not in ALIGNMENTS:
            raise ToolError("alignment must be left, center, right or justify.")
        try:
            color_value = word_color(color) if color else None
        except WordError as error:
            raise ToolError(str(error)) from None

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            if text:
                places = find_ranges(doc, text, False, False, MAX_REPLACEMENTS)
                if not places:
                    return {"formatted": 0, "note": f"{text!r} was not found."}
                ranges = [doc.Range(begin, end) for begin, end in places]
            else:
                total = int(doc.Paragraphs.Count)
                last = to_paragraph or paragraph
                if not 1 <= paragraph <= last <= total:
                    raise WordError(
                        f"Paragraphs {paragraph} to {last} are not in the document (it has {total})."
                    )
                ranges = [
                    doc.Range(
                        int(doc.Paragraphs(paragraph).Range.Start),
                        int(doc.Paragraphs(last).Range.End),
                    )
                ]
            with change(word, app, doc, "format text"):
                for rng in ranges:
                    if style:
                        apply_style(rng, style)
                    font = rng.Font
                    if bold is not None:
                        font.Bold = bold
                    if italic is not None:
                        font.Italic = italic
                    if underline is not None:
                        font.Underline = 1 if underline else 0  # wdUnderlineSingle / None
                    if font_name:
                        font.Name = font_name
                    if font_size:
                        font.Size = font_size
                    if color_value is not None:
                        font.Color = color_value
                    if highlight:
                        rng.HighlightColorIndex = HIGHLIGHTS[highlight.strip().casefold()]
                    if alignment:
                        rng.ParagraphFormat.Alignment = ALIGNMENTS[alignment.strip().casefold()]
                show(doc, ranges[0])
            return {"formatted": len(ranges), "saved": False}

        return run(job, "format text")

    def live_delete_paragraphs(
        document: Document,
        paragraph: Annotated[
            int, Field(description="First paragraph to delete (number from live_read).", ge=1)
        ],
        to_paragraph: Annotated[
            int, Field(description="Last paragraph to delete; 0 = only the first one.", ge=0)
        ] = 0,
    ) -> dict[str, Any]:
        """Delete whole paragraphs from a document open in Word. To delete words inside a
        paragraph, use live_replace_text with empty replace_text."""

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            total = int(doc.Paragraphs.Count)
            last = to_paragraph or paragraph
            if not 1 <= paragraph <= last <= total:
                raise WordError(
                    f"Paragraphs {paragraph} to {last} are not in the document (it has {total})."
                )
            with change(word, app, doc, "delete paragraphs"):
                rng = doc.Range(
                    int(doc.Paragraphs(paragraph).Range.Start), int(doc.Paragraphs(last).Range.End)
                )
                rng.Delete()
                show(doc, rng)
            return {
                "deleted": f"paragraphs {paragraph} to {last}"
                if last > paragraph
                else f"paragraph {paragraph}",
                "saved": False,
            }

        return run(job, "delete paragraphs")

    def live_insert_table(
        document: Document,
        rows: Annotated[
            list[list[str]],
            Field(
                description="The table's rows, each a list of cell texts. The first row is the header if header is true."
            ),
        ],
        where: Where = "end",
        anchor_text: AnchorText = "",
        paragraph: ParagraphNumber = 0,
        header: Annotated[
            bool, Field(description="Make the first row bold and repeat it on each page.")
        ] = True,
    ) -> dict[str, Any]:
        """Add a table with borders to a document open in Word, at the end or start, or after
        or before a paragraph."""
        if not rows or not any(rows):
            raise ToolError("Give at least one row.")
        columns = max(len(row) for row in rows)
        if len(rows) * columns > MAX_TABLE_CELLS:
            raise ToolError(f"At most {MAX_TABLE_CELLS} cells at a time.")

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            with change(word, app, doc, "add table"):
                new, note = insert_paragraphs(doc, [""], where, anchor_text, paragraph)
                new.Style = -1  # wdStyleNormal
                spot = doc.Range(int(new.Start), int(new.Start))
                table = doc.Tables.Add(spot, len(rows), columns)
                table.Borders.Enable = True
                for r, row in enumerate(rows, start=1):
                    for c, value in enumerate(row, start=1):
                        table.Cell(r, c).Range.Text = str(value)
                if header and len(rows) > 1:
                    table.Rows(1).Range.Font.Bold = True
                    table.Rows(1).HeadingFormat = True
                show(doc, table.Range)
            return {"done": f"Added a {len(rows)} x {columns} table." + note, "saved": False}

        return run(job, "add a table")

    def live_add_comment(
        document: Document,
        text: Annotated[
            str,
            Field(
                description="Text in the document to comment on (up to 255 characters). The first place it is found is used (written exactly so, if it is there)."
            ),
        ],
        comment: Annotated[str, Field(description="The comment.")],
    ) -> dict[str, Any]:
        """Add a comment (shown in Word's margin) to text in a document open in Word."""

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            places = find_anchor(doc, text, 1)
            if not places:
                raise WordError(f"{text!r} was not found in the document.")
            with change(word, app, doc, "add comment"):
                rng = doc.Range(*places[0])
                doc.Comments.Add(rng, comment)
                show(doc, rng)
            return {"done": "Comment added.", "saved": False}

        return run(job, "add a comment")

    def live_track_changes(
        document: Document,
        on: Annotated[bool, Field(description="True: turn Track Changes on. False: turn it off.")],
    ) -> dict[str, Any]:
        """Turn Word's Track Changes on or off for a document open in Word. With it on, every
        change (also Claude's) is marked in color for the user to accept or reject in Word
        (Review tab)."""

        def job() -> dict[str, Any]:
            _, doc = live_document(word, document)
            doc.TrackRevisions = on
            return {"track_changes": bool(doc.TrackRevisions)}

        return run(job, "change Track Changes")

    def live_undo(
        document: Document,
        times: Annotated[int, Field(description="How many changes to take back.", ge=1, le=20)] = 1,
    ) -> dict[str, Any]:
        """Undo the last change(s) in a document open in Word, like pressing Ctrl+Z there.
        Each live_ tool call is one change. If the user has typed since, their typing is
        undone first: check with live_read."""

        def job() -> dict[str, Any]:
            _, doc = live_document(word, document)
            done = 0
            for _ in range(times):
                if not doc.Undo(1):
                    break
                done += 1
            return {"undone": done}

        return run(job, "undo")

    def live_save(
        document: Document,
        save_as: Annotated[
            str,
            Field(
                description="Optional: a full path to save to instead, ending in .docx (Word "
                "then shows that file) or .pdf (a PDF copy; the document stays as it is)."
            ),
        ] = "",
        overwrite: Annotated[
            bool, Field(description="Replace a file that already exists at save_as.")
        ] = False,
    ) -> dict[str, Any]:
        """Save a document open in Word, or save it under another name, or make a PDF of it.
        Only when the user asks to save."""
        target = save_as.strip().strip('"')
        if target:
            suffix = os.path.splitext(target)[1].lower()
            if suffix not in (".docx", ".pdf"):
                raise ToolError("save_as must end in .docx or .pdf.")
            if not os.path.isabs(target):
                raise ToolError(
                    "save_as must be a full path, such as C:\\Users\\...\\Documents\\report.docx."
                )
            if not os.path.isdir(os.path.dirname(target)):
                raise ToolError(f"Folder {os.path.dirname(target)} does not exist.")
            if os.path.exists(target) and not overwrite:
                raise ToolError(
                    f"{target} already exists. Ask the user whether to replace it (overwrite)."
                )

        def job() -> dict[str, Any]:
            app, doc = live_document(word, document)
            if not target:
                if not str(doc.Path):
                    raise WordError(
                        "This document has never been saved: give save_as with a full path."
                    )
                if bool(doc.ReadOnly):
                    raise WordError("The document is open read-only: save a copy with save_as.")
                doc.Save()
                return {"saved": str(doc.FullName)}
            if target.lower().endswith(".pdf"):
                doc.ExportAsFixedFormat(target, 17)  # wdExportFormatPDF
                return {"pdf": target}
            alerts = app.DisplayAlerts
            app.DisplayAlerts = 0
            try:
                doc.SaveAs2(target, 16)  # wdFormatDocumentDefault (.docx)
            finally:
                app.DisplayAlerts = alerts
            return {
                "saved": str(doc.FullName),
                "note": "Word now shows the document under this new name.",
            }

        return run(job, "save the document", OPEN_SECONDS)

    # Register after the server's own tools.
    def annotations(title: str, read_only: bool = False, destructive: bool = False) -> Any:
        return ToolAnnotations(
            title=title,
            readOnlyHint=read_only,
            destructiveHint=destructive,
            openWorldHint=False,
        )

    tools = [
        (find_documents, annotations("Find Word Documents", read_only=True)),
        (live_list_documents, annotations("List Documents Open in Word", read_only=True)),
        (live_open_document, annotations("Open Document in Word")),
        (live_read, annotations("Read Open Document", read_only=True)),
        (live_insert_text, annotations("Add Text in Word")),
        (live_replace_text, annotations("Replace Text in Word", destructive=True)),
        (live_format_text, annotations("Format Text in Word")),
        (live_delete_paragraphs, annotations("Delete Paragraphs in Word", destructive=True)),
        (live_insert_table, annotations("Add Table in Word")),
        (live_add_comment, annotations("Add Comment in Word")),
        (live_track_changes, annotations("Track Changes in Word")),
        (live_undo, annotations("Undo in Word", destructive=True)),
        (live_save, annotations("Save Document in Word", destructive=True)),
    ]
    for function, hints in tools:
        mcp.tool(annotations=hints)(function)


def main() -> None:
    # Before fastmcp and the server load: no banner, no update check against pypi.org,
    # no .env files picked up from the folders above the install.
    os.environ["FASTMCP_SHOW_SERVER_BANNER"] = "false"
    os.environ["FASTMCP_CHECK_FOR_UPDATES"] = "off"
    os.environ["PYTHON_DOTENV_DISABLED"] = "1"
    from importlib.metadata import version

    # The server prints start-up messages; on stdout they would mix with the messages to Claude.
    with contextlib.redirect_stdout(sys.stderr):
        from word_document_server import main as server_main

        server_main.register_tools()
        found = version("office-word-mcp-server")
        if found == EXPECTED_VERSION:
            try:
                install()
            except Exception as error:  # the server's own tools still work without the additions
                print(f"word_live_mcp: could not add find_documents and the live_ tools: {error!r}")
        else:
            print(
                f"word_live_mcp: office-word-mcp-server {found} found, {EXPECTED_VERSION} "
                "expected; starting it without find_documents and the live_ tools.",
            )
    server_main.mcp.run(transport="stdio", show_banner=False)


if __name__ == "__main__":
    main()
