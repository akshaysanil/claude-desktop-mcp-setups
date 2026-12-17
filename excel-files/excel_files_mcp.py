"""Starts excel-mcp-server 2.5.4 (haris-musa/excel-mcp-server) for Claude Desktop.

The server itself is installed unchanged from PyPI. At start-up this launcher adds:

- find_workbooks and find_folders, read-only tools that find Excel files and folders on
  this PC's local drives by words from their names, so a user can say "the Mosque file in
  other works" instead of typing a full path. One walk of the drives serves every search
  and keeps going in the background after a search stops waiting for it, so the next
  search sees the whole PC. It keeps names, sizes and dates in memory only.
- create_folder, and a check that refuses to save a workbook into a folder that does not
  exist, so Claude asks the user before a new folder is made.
- Live editing on Windows: when a workbook is open in the user's own Excel, the main tools
  (read_range, write_range, format_range, ...) work in that Excel window, so the user
  watches each change; the other tools ask for the workbook to be closed first.
  open_in_excel and save_in_excel open and save a workbook there. Excel is never started
  hidden, and every call to it has a time limit.
- the user's real Desktop, Documents, Downloads and OneDrive folders and the local
  drives, in the server's instructions to Claude;
- clearer messages when a path is wrong, a file is not found, or a workbook cannot
  be saved because it is open in another program.

It sends nothing anywhere; it only reads and changes the files and workbooks Claude asks for.
The setup passes the user's folders in EXCEL_FILES_MCP_FOLDERS as "Name=Path|Name=Path".
With any other server version the launcher adds nothing and starts the server as is.
"""

import concurrent.futures
import contextlib
import datetime as dt
import functools
import inspect
import itertools
import os
import queue
import re
import string
import sys
import threading
import time
from collections import deque
from collections.abc import Callable, Iterator
from decimal import Decimal
from pathlib import Path
from typing import Annotated, Any
from urllib.parse import unquote

EXPECTED_VERSION = "2.5.4"
FOLDERS_VARIABLE = "EXCEL_FILES_MCP_FOLDERS"

# ---------------------------------------------------------------------------------------
# Finding files and folders
# ---------------------------------------------------------------------------------------

SEARCH_SECONDS = 25.0  # longest a search waits for the first walk of the drives
REFRESH_SECONDS = 8.0  # longest a later search waits for a new walk (the last one is kept)
INDEX_FRESH_SECONDS = 60.0  # a walk that finished longer ago than this is done again
MAX_INDEXED_FOLDERS = 300_000
MAX_MATCHES = 25
MAX_CLOSE_MATCHES = 10
MAX_FOLDER_MATCHES = 20
MAX_SEARCHED_FOLDERS = 50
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
FIND_FOLDER_HINT = "Call find_folders with words from the folder name to get its full path."
NETWORK_HINT = (
    "Files on network folders cannot be opened here: ask the user to copy the file "
    "to their Documents folder first."
)
OPEN_IN_EXCEL_HINT = (
    "If the workbook is open in Excel or another program, ask the user to save and "
    "close it there, then try again."
)
NEW_FOLDER_HINT = (
    "If the user named a folder that exists, call find_folders to get its full path. "
    "Otherwise ask the user whether to create this folder, giving its full path; only if "
    "they agree, call create_folder, then try again."
)

# ---------------------------------------------------------------------------------------
# Live editing in the user's own Excel (Windows)
# ---------------------------------------------------------------------------------------

LIVE_SECONDS = 60.0  # longest one live tool call may take
STATE_SECONDS = 5.0  # longest the check "is this workbook open in Excel?" may take
BUSY_SECONDS = 10.0  # how long a call is repeated while Excel turns it down as busy
OPEN_SECONDS = 30.0  # how long open_in_excel waits for Excel to show the workbook
# Errors Excel gives while it cannot take calls: a cell is being edited or a dialog is open.
BUSY_ERRORS = frozenset({-2147418111, -2147417846, -2146777998})
DISP_E_EXCEPTION = -2147352567
EXCEL_ERRORS = {
    2000: "#NULL!",
    2007: "#DIV/0!",
    2015: "#VALUE!",
    2023: "#REF!",
    2029: "#NAME?",
    2036: "#NUM!",
    2042: "#N/A",
    2043: "#GETTING_DATA",
    2045: "#SPILL!",
    2046: "#CONNECT!",
    2047: "#BLOCKED!",
    2048: "#UNKNOWN!",
    2049: "#FIELD!",
    2050: "#CALC!",
}
SPILL_ERROR = 2045
XL_NONE = -4142
XL_UNDERLINE_SINGLE = 2
H_ALIGN = {"general": 1, "left": -4131, "center": -4108, "right": -4152, "fill": 5, "justify": -4130}
V_ALIGN = {"top": -4160, "center": -4108, "bottom": -4107, "justify": -4130}
BORDER_LINES = {  # line style, weight
    "thin": (1, 2),
    "medium": (1, -4138),
    "thick": (1, 4),
    "double": (-4119, 4),
    "dashed": (-4115, 2),
    "dotted": (-4118, 2),
}
OUTER_EDGES = (7, 8, 9, 10)  # left, top, bottom, right
INSIDE_VERTICAL, INSIDE_HORIZONTAL = 11, 12
VISIBILITY = {-1: "visible", 0: "hidden", 2: "very_hidden"}
# Tools that read the workbook only, although they are not marked read-only (they write a CSV).
READS_WORKBOOK_ONLY = frozenset({"export_csv"})
LIVE_NOTE = "Done in the workbook open in Excel. Not saved yet; Ctrl+Z cannot undo it."
NOT_RESPONDING = (
    "Excel is not responding: a dialog may be open in Excel, or a cell is being edited. "
    "Ask the user to finish the cell (Enter or Esc) or close the dialog, then try again. "
    "A change sent before may still be made when Excel responds: check with read_range "
    "before repeating it."
)
EXCEL_BUSY = (
    "Excel is busy: a cell is being edited or a dialog is open in Excel. Ask the user to "
    "finish the cell (Enter or Esc) or close the dialog, then try again."
)
LOCKED = (
    "This workbook is open in another program, or in an Excel this server cannot reach "
    "(for example one started as administrator). Ask the user to save and close it, then "
    "try again."
)
GONE = (
    "The workbook is no longer open in Excel. Try again: the other tools work on it now "
    "that it is closed."
)

try:
    if os.name != "nt":
        raise ImportError("live editing needs Windows")
    sys.coinit_flags = 0  # COINIT_MULTITHREADED: no thread here runs a message loop
    import pythoncom
    import pywintypes
    import win32com.client

    COM_ERROR: type[Exception] = pywintypes.com_error
    COM_OBJECT: type = win32com.client.CDispatch
    LIVE_AVAILABLE = True
except ImportError:
    pythoncom = None
    win32com = None
    COM_ERROR = type("NoComError", (Exception,), {})
    COM_OBJECT = type("NoComObject", (), {})
    LIVE_AVAILABLE = False

try:
    from excel_mcp.errors import (
        ExcelMCPError,
        InvalidArgumentError,
        LimitExceededError,
        PathNotAllowedError,
        SheetNotFoundError,
        WorkbookError,
        WorkbookNotFoundError,
    )
    from excel_mcp.formulas import check_formula
    from excel_mcp.links import is_allowed_address
    from excel_mcp.operations.formatting import parse_color
    from excel_mcp.operations.sheets import validate_sheet_name
    from excel_mcp.paths import EXCEL_SUFFIXES, MACRO_SUFFIXES, TEMPLATE_SUFFIXES, PathPolicy
    from excel_mcp.refs import (
        MAX_COLUMN,
        MAX_ROW,
        CellRange,
        cell_name,
        parse_cell,
        parse_clamped_range,
        parse_range,
    )
    from excel_mcp.text_budget import CHARS_PER_CELL
    from excel_mcp.values import _ISO_DATE, _ISO_DATETIME
    from openpyxl.utils import get_column_letter

    SERVER_PARTS = True
except ImportError:  # another server version: start it without the additions
    SERVER_PARTS = False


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


def folder_name(path: str) -> str:
    return os.path.basename(path.rstrip("\\/")) or path


def is_network_path(text: str) -> bool:
    return text.replace("/", "\\").startswith("\\\\")


def skip_folder(name: str) -> bool:
    """System, program and hidden folders, which hold no workbooks of the user's."""
    return name.startswith((".", "$", "~")) or name.casefold() in SKIPPED_FOLDERS


def scan_folder(
    folder: str, suffixes: frozenset[str], skip: frozenset[str] | set[str] = frozenset()
) -> tuple[list[str], list[tuple[str, int, float]]]:
    """One folder's subfolders to walk, and its workbooks as (path, size, modified)."""
    subfolders: list[str] = []
    workbooks: list[tuple[str, int, float]] = []
    try:
        with os.scandir(folder) as entries:
            for entry in entries:
                try:
                    is_junction = getattr(entry, "is_junction", lambda: False)()
                    if entry.is_dir(follow_symlinks=False):
                        if (
                            not is_junction
                            and not skip_folder(entry.name)
                            and os.path.normcase(entry.path) not in skip
                        ):
                            subfolders.append(entry.path)
                        continue
                    if not entry.is_file(follow_symlinks=False) or entry.name.startswith(("~$", ".~")):
                        continue
                    if os.path.splitext(entry.name)[1].lower() in suffixes:
                        info = entry.stat()
                        workbooks.append((entry.path, info.st_size, info.st_mtime))
                except OSError:
                    continue
    except OSError:
        pass
    return subfolders, workbooks


class PcIndex:
    """The folders and workbooks on this PC, from one walk of its drives shared by all searches.

    The user's own folders are walked first, and each local drive in a thread of its own,
    so a big C: drive does not hold up the search of D:. A walk keeps going after a search
    has stopped waiting for it, so a later search sees the whole PC. Names, sizes and dates
    are kept in memory only.
    """

    def __init__(self, first: list[Path], drives: list[Path], suffixes: frozenset[str]) -> None:
        self.first = [path for path in first if path.is_dir()]
        self.drives = drives
        self.suffixes = suffixes
        self.folders: dict[str, str] = {}
        self.files: dict[str, tuple[str, int, float]] = {}
        self.folders_capped = False
        self._lock = threading.Lock()
        self._walkers: list[threading.Thread] = []
        self._remaining = 0
        self._finished_at: float | None = None

    @property
    def walked_once(self) -> bool:
        return self._finished_at is not None

    def ready(self) -> list[str]:
        """Start a walk if none is recent, and wait for it as long as a search may.

        Returns what the first walk has not finished yet. Once a walk has finished, a later
        search waits only briefly for a new one and uses the last one for the rest.
        """
        first_time = not self.walked_once
        self._refresh()
        seconds = SEARCH_SECONDS if first_time else REFRESH_SECONDS
        deadline = time.monotonic() + seconds
        for walker in list(self._walkers):
            walker.join(max(0.0, deadline - time.monotonic()))
        if self.walked_once:
            return []
        return [walker.name for walker in self._walkers if walker.is_alive()]

    def all_files(self) -> list[tuple[str, int, float]]:
        with self._lock:
            return list(self.files.values())

    def all_folders(self) -> list[str]:
        with self._lock:
            return list(self.folders.values())

    def learn(self, folders: list[str], files: list[tuple[str, int, float]]) -> None:
        with self._lock:
            if len(self.folders) < MAX_INDEXED_FOLDERS:
                for folder in folders:
                    self.folders[os.path.normcase(folder)] = folder
            else:
                self.folders_capped = True
            for item in files:
                self.files[os.path.normcase(item[0])] = item

    def forget(self, path: str) -> None:
        with self._lock:
            self.files.pop(os.path.normcase(path), None)
            self.folders.pop(os.path.normcase(path), None)

    def _refresh(self) -> None:
        with self._lock:
            if any(walker.is_alive() for walker in self._walkers):
                return
            finished = self._finished_at
            if finished is not None and time.monotonic() - finished < INDEX_FRESH_SECONDS:
                return
            own = {os.path.normcase(str(path)) for path in self.first}
            jobs = [("your folders", self.first)] + [(str(drive), [drive]) for drive in self.drives]
            self._walkers = [
                threading.Thread(target=self._walk, args=(roots, own), name=label, daemon=True)
                for label, roots in jobs
            ]
            self._remaining = len(self._walkers)
            for walker in self._walkers:
                walker.start()

    def _walk(self, roots: list[Path], own: set[str]) -> None:
        """Walk roots breadth first. Each of the user's own folders is walked as a root of its
        own, so the walks of home and of the drives skip them."""
        try:
            for root in roots:
                if not root.is_dir():
                    continue
                if root.parent != root:  # a drive's root is not a folder anyone names
                    self.learn([str(root)], [])
                pending = deque([str(root)])
                while pending:
                    subfolders, workbooks = scan_folder(pending.popleft(), self.suffixes, own)
                    self.learn(subfolders, workbooks)
                    pending.extend(subfolders)
        finally:
            with self._lock:
                self._remaining -= 1
                if self._remaining == 0:
                    self._finished_at = time.monotonic()


def folder_matches(path: str, query: list[str]) -> bool:
    name_text = " ".join(words(folder_name(path)))
    return all(word in name_text for word in query)


# ---------------------------------------------------------------------------------------
# Live editing: talking to the user's Excel
# ---------------------------------------------------------------------------------------


def com_code(error: BaseException) -> int:
    """The error code of a COM error; for an error Excel raised, Excel's own code."""
    args = getattr(error, "args", ())
    code = args[0] if args and isinstance(args[0], int) else 0
    info = args[2] if len(args) > 2 else None
    if code == DISP_E_EXCEPTION and isinstance(info, tuple) and len(info) > 5 and info[5]:
        return info[5]
    return code


def com_message(error: BaseException) -> str:
    args = getattr(error, "args", ())
    info = args[2] if len(args) > 2 else None
    if isinstance(info, tuple) and len(info) > 2 and info[2]:
        return " ".join(str(info[2]).split())
    if len(args) > 1 and args[1]:
        return str(args[1])
    return "unknown error"


class _Patience(threading.local):
    busy_seconds = BUSY_SECONDS


_patience = _Patience()


def _retry(call: Callable[[], Any]) -> Any:
    """Make a call to Excel, repeating it while Excel turns it down as busy.

    Excel turns a call down before doing anything, so repeating it never does it twice.
    """
    deadline = time.monotonic() + _patience.busy_seconds
    while True:
        try:
            return call()
        except COM_ERROR as error:
            if com_code(error) not in BUSY_ERRORS:
                raise
            if time.monotonic() >= deadline:
                raise WorkbookError(EXCEL_BUSY) from None
            time.sleep(0.25)


class Com:
    """An Excel object whose calls are repeated while Excel is busy; what it returns is
    wrapped the same way."""

    __slots__ = ("_target",)

    def __init__(self, target: Any) -> None:
        object.__setattr__(self, "_target", target)

    def __getattr__(self, name: str) -> Any:
        target = object.__getattribute__(self, "_target")
        return _wrap(_retry(lambda: getattr(target, name)))

    def __setattr__(self, name: str, value: Any) -> None:
        target = object.__getattribute__(self, "_target")
        _retry(lambda: setattr(target, name, _unwrap(value)))

    def __call__(self, *args: Any, **kwargs: Any) -> Any:
        target = object.__getattribute__(self, "_target")
        plain_args = [_unwrap(value) for value in args]
        plain_kwargs = {key: _unwrap(value) for key, value in kwargs.items()}
        return _wrap(_retry(lambda: target(*plain_args, **plain_kwargs)))


def _wrap(value: Any) -> Any:
    if isinstance(value, COM_OBJECT) or (callable(value) and not isinstance(value, type)):
        return Com(value)
    return value


def _unwrap(value: Any) -> Any:
    return object.__getattribute__(value, "_target") if isinstance(value, Com) else value


def synced_folders(folders: list[tuple[str, Path]]) -> list[tuple[Path, str]]:
    """Folders OneDrive keeps in sync with OneDrive or SharePoint on the web, with their web
    address when Windows records it. Excel names a workbook in them by its web address."""
    found: list[tuple[Path, str]] = []
    try:
        import winreg

        providers = r"Software\SyncEngines\Providers\OneDrive"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, providers) as key:
            for index in itertools.count():
                try:
                    name = winreg.EnumKey(key, index)
                except OSError:
                    break
                try:
                    with winreg.OpenKey(key, name) as provider:
                        mount = winreg.QueryValueEx(provider, "MountPoint")[0]
                        try:
                            address = winreg.QueryValueEx(provider, "UrlNamespace")[0]
                        except OSError:
                            address = ""
                except OSError:
                    continue
                if mount:
                    found.append((Path(mount), str(address or "")))
    except (ImportError, OSError):
        pass
    for name, path in folders:
        if name.casefold().startswith("onedrive"):
            found.append((path, ""))
    return found


def is_locked(path: Path) -> bool:
    """Whether another program holds the file open so that it cannot be changed."""
    try:
        handle = os.open(str(path), os.O_RDWR | getattr(os, "O_BINARY", 0))
    except PermissionError:
        return os.access(str(path), os.W_OK)  # writable, yet it could not be opened to write
    except OSError:
        return False
    os.close(handle)
    return False


class ExcelBridge:
    """Talks to the Excel the user already has open, from one thread of its own.

    It never starts Excel. Every request has a time limit; a request Excel does not answer
    (a dialog is open in it) is reported, and requests after it fail at once until Excel
    answers again, so nothing waits for minutes.
    """

    def __init__(self, folders: list[tuple[str, Path]]) -> None:
        self.folders = folders
        self._synced: list[tuple[Path, str]] | None = None
        self._jobs: queue.SimpleQueue = queue.SimpleQueue()
        self._thread: threading.Thread | None = None
        self._start_lock = threading.Lock()
        self._busy_since: float | None = None

    # Running requests on the Excel thread.

    def call(self, task: Callable[[], Any], seconds: float, busy_seconds: float = BUSY_SECONDS) -> Any:
        with self._start_lock:
            if self._thread is None:
                self._thread = threading.Thread(target=self._serve, name="excel-live", daemon=True)
                self._thread.start()
        future: concurrent.futures.Future = concurrent.futures.Future()
        self._jobs.put((task, future, busy_seconds))
        # Wait for the requests before this one, unless one of them is stuck.
        while not (future.running() or future.done()):
            since = self._busy_since
            if since is not None and time.monotonic() - since > LIVE_SECONDS and future.cancel():
                raise WorkbookError(NOT_RESPONDING)
            time.sleep(0.02)
        try:
            return future.result(timeout=seconds)
        except concurrent.futures.TimeoutError:
            raise WorkbookError(NOT_RESPONDING) from None

    def _serve(self) -> None:
        self._initialize()
        while True:
            task, future, busy_seconds = self._jobs.get()
            if not future.set_running_or_notify_cancel():
                continue
            self._busy_since = time.monotonic()
            _patience.busy_seconds = busy_seconds
            try:
                future.set_result(task())
            except COM_ERROR as error:
                future.set_exception(WorkbookError(f"Excel refused: {com_message(error)}"))
            except BaseException as error:  # handed to the waiting tool call
                future.set_exception(error)
            finally:
                self._busy_since = None

    def _initialize(self) -> None:
        pythoncom.CoInitializeEx(pythoncom.COINIT_MULTITHREADED)

    # Finding the workbook (on the Excel thread).

    def find(self, path: Path) -> Any:
        """The workbook at `path` if it is open in the user's Excel, else None."""
        rot = pythoncom.GetRunningObjectTable()
        context = pythoncom.CreateBindCtx(0)
        monikers = rot.EnumRunning()
        while True:
            batch = monikers.Next(1)
            if not batch:
                break
            try:
                name = batch[0].GetDisplayName(context, None)
            except COM_ERROR:
                continue
            if not self.same_file(name, path):
                continue
            try:
                found = rot.GetObject(batch[0]).QueryInterface(pythoncom.IID_IDispatch)
                workbook = Com(win32com.client.Dispatch(found))
                if workbook.Worksheets.Count >= 0:  # an Excel workbook, not another program's file
                    return workbook
            except (COM_ERROR, AttributeError, WorkbookError):
                continue
        if not is_locked(path):  # Excel keeps every workbook it has open locked
            return None
        # Not listed by its name: ask the user's Excel for its workbooks. Never starts Excel.
        try:
            excel = Com(win32com.client.GetActiveObject("Excel.Application"))
        except COM_ERROR:
            return None
        books = excel.Workbooks
        for index in range(1, books.Count + 1):
            book = books(index)
            if self.same_file(book.FullName, path):
                return book
        return None

    def same_file(self, name: str, path: Path) -> bool:
        if "://" not in name:
            return os.path.normcase(os.path.abspath(name)) == os.path.normcase(str(path))
        if self._synced is None:
            self._synced = synced_folders(self.folders)
        address = unquote(name).replace("\\", "/").casefold()
        for root, web in self._synced:
            try:
                relative = path.relative_to(root).as_posix().casefold()
            except ValueError:
                continue
            if web:
                if address == unquote(web).rstrip("/").casefold() + "/" + relative:
                    return True
            elif address.endswith("/" + relative):
                return True
        return False

    # What the tools use.

    def state(self, path: Path) -> dict[str, bool] | None:
        """{saved, read_only} if the workbook is open in the user's Excel, else None."""

        def task() -> dict[str, bool] | None:
            workbook = self.find(path)
            if workbook is None:
                return None
            return {"saved": bool(workbook.Saved), "read_only": bool(workbook.ReadOnly)}

        try:
            return self.call(task, STATE_SECONDS, busy_seconds=0.0)
        except WorkbookError as error:
            # Excel did not answer. If something holds this file, say why; else it is closed.
            if is_locked(path):
                raise WorkbookError(str(error)) from None
            return None

    def run(self, path: Path, job: Callable[[Any], Any], seconds: float = LIVE_SECONDS) -> Any:
        def task() -> Any:
            workbook = self.find(path)
            if workbook is None:
                raise WorkbookError(GONE)
            return job(workbook)

        return self.call(task, seconds)


@contextlib.contextmanager
def alerts_off(workbook: Any) -> Iterator[None]:
    """Let Excel take its default answer instead of asking the user (merging, deleting)."""
    excel = workbook.Application
    before = excel.DisplayAlerts
    excel.DisplayAlerts = False
    try:
        yield
    finally:
        excel.DisplayAlerts = before


def is_error_code(value: int) -> bool:
    return (value & 0xFFFFFFFF) >> 16 == 0x800A


def from_excel(value: Any) -> Any:
    """A cell value from Excel as JSON: dates as ISO 8601, errors as their text."""
    if value is None or isinstance(value, (bool, str)):
        return value
    if isinstance(value, int):
        if is_error_code(value):
            return EXCEL_ERRORS.get(value & 0xFFFF, "#ERROR!")
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() and abs(value) < 2**53 else value
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, dt.datetime):
        moment = (value.replace(tzinfo=None) + dt.timedelta(microseconds=500_000)).replace(microsecond=0)
        return moment.date().isoformat() if moment.time() == dt.time() else moment.isoformat()
    return str(value)


def grid(value: Any, rows: int, cols: int) -> list[list[Any]]:
    """Range.Value as rows: Excel gives one cell as a plain value."""
    if rows == 1 and cols == 1 and not isinstance(value, tuple):
        return [[value]]
    return [list(row) for row in value]


def formulas_of(cells: Any) -> Any:
    try:
        return cells.Formula2
    except AttributeError:  # Excel 2019 and older
        return cells.Formula


def set_formulas(cells: Any, value: Any) -> None:
    try:
        cells.Formula2 = value
    except AttributeError:
        cells.Formula = value


def sheet_names(workbook: Any) -> list[str]:
    sheets = workbook.Sheets
    return [sheets(index).Name for index in range(1, sheets.Count + 1)]


def worksheet(workbook: Any, name: str) -> Any:
    """A worksheet by name; Excel ignores case in sheet names, so this does too."""
    sheets = workbook.Worksheets
    names = [sheets(index).Name for index in range(1, sheets.Count + 1)]
    if name in names:
        return sheets(names.index(name) + 1)
    folded = [existing.casefold() for existing in names]
    if name.casefold() in folded:
        return sheets(folded.index(name.casefold()) + 1)
    raise SheetNotFoundError(name, names)


def used_range(sheet: Any) -> "CellRange":
    return parse_range(str(sheet.UsedRange.Address).replace("$", ""))


def to_bgr(color: str) -> int:
    """'#1F4E78' as the number Excel uses for a color (blue, green, red)."""
    hex_color = parse_color(color)[2:]
    red, green, blue = (int(hex_color[index : index + 2], 16) for index in (0, 2, 4))
    return red | green << 8 | blue << 16


def plan_value(value: Any, names: list[str]) -> tuple[str, Any]:
    """How to write one value: ("value", v), ("formula", text) or ("text", text).

    Formulas go through the server's own check, which refuses network, program and
    other-workbook references.
    """
    if not isinstance(value, str):
        return "value", value
    if value.startswith("="):
        check_formula(value, names)
        return "formula", value
    try:
        if _ISO_DATE.fullmatch(value):
            day = dt.date.fromisoformat(value)
            return "value", dt.datetime(day.year, day.month, day.day)
        if _ISO_DATETIME.fullmatch(value):
            return "value", dt.datetime.fromisoformat(value)
    except ValueError:
        raise InvalidArgumentError(f"{value!r} looks like a date but is not valid.") from None
    return "text", value


def as_typed(kind: str, payload: Any) -> Any:
    """What to send for a cell. Text that Excel would read as a formula gets a leading
    apostrophe, which keeps it text (it is not part of the value)."""
    if kind == "text" and payload.startswith(("+", "-", "@")):
        return "'" + payload
    return payload


def live_describe_workbook(workbook: Any, **_: Any) -> dict[str, Any]:
    sheets = workbook.Worksheets
    active = workbook.ActiveSheet.Name
    summaries = []
    for index in range(1, sheets.Count + 1):
        sheet = sheets(index)
        name = sheet.Name
        summary: dict[str, Any] = {"name": name, "used_range": str(used_range(sheet))}
        visibility = VISIBILITY.get(sheet.Visible, "visible")
        if visibility != "visible":
            summary["visibility"] = visibility
        if name == active:
            summary["active"] = True
        objects = {
            "tables": sheet.ListObjects.Count,
            "charts": sheet.ChartObjects().Count,
            "pivot_tables": sheet.PivotTables().Count,
        }
        objects = {kind: count for kind, count in objects.items() if count}
        if objects:
            summary["objects"] = objects
        summaries.append(summary)
    result: dict[str, Any] = {"sheets": summaries}
    charts = workbook.Charts
    if charts.Count:
        result["chart_sheets"] = [charts(index).Name for index in range(1, charts.Count + 1)]
    names = workbook.Names
    defined = []
    for index in range(1, min(names.Count, 500) + 1):
        item = names(index)
        if not item.Visible:
            continue
        sheet_part, _, name = str(item.Name).rpartition("!")
        entry = {"name": name, "refers_to": str(item.RefersTo)}
        if sheet_part:
            entry["sheet"] = sheet_part.strip("'")
        defined.append(entry)
    if defined:
        result["defined_names"] = defined
    result["open_in_excel"] = True
    result["unsaved_changes"] = not workbook.Saved
    if workbook.ReadOnly:
        result["read_only"] = True
    return result


def live_read_range(
    workbook: Any,
    sheet: str,
    range: str | None = None,
    mode: str = "values",
    max_cells: int = 2000,
    **_: Any,
) -> dict[str, Any]:
    target_sheet = worksheet(workbook, sheet)
    target = (
        parse_clamped_range(range, lambda: used_range(target_sheet)) if range else used_range(target_sheet)
    )
    if target.cols > max_cells:
        raise LimitExceededError(
            f"Range {target} has {target.cols} columns; at most {max_cells} cells can be "
            "read per call. Read fewer columns."
        )
    last_row = min(target.max_row, target.min_row + max_cells // target.cols - 1)
    page = CellRange(target.min_row, target.min_col, last_row, target.max_col)
    cells = target_sheet.Range(str(page))
    values = grid(cells.Value, page.rows, page.cols)
    if mode == "formulas":
        formulas = grid(formulas_of(cells), page.rows, page.cols)
        rows = [
            [
                text if isinstance(text, str) and text.startswith("=") else from_excel(value)
                for text, value in zip(formula_row, value_row, strict=True)
            ]
            for formula_row, value_row in zip(formulas, values, strict=True)
        ]
    else:
        rows = [[from_excel(value) for value in row] for row in values]
    kept: list[list[Any]] = []
    characters, limit = 0, max_cells * CHARS_PER_CELL
    for row in rows:
        size = sum(len(value) for value in row if isinstance(value, str))
        if characters + size > limit:
            if not kept:
                raise LimitExceededError(
                    f"Row {page.min_row} of {target} holds more than {limit:,} characters of "
                    "text, the limit per page. Read fewer columns."
                )
            break
        characters += size
        kept.append(row)
    last_row = page.min_row + len(kept) - 1
    for row in kept:
        while row and row[-1] is None:
            row.pop()
    while kept and not kept[-1]:
        kept.pop()
    result: dict[str, Any] = {
        "range": str(CellRange(page.min_row, page.min_col, last_row, page.max_col)),
        "values": kept,
    }
    if last_row < target.max_row:
        result["next_range"] = str(CellRange(last_row + 1, target.min_col, target.max_row, target.max_col))
    return result


def live_find_cells(
    workbook: Any,
    query: str,
    sheet: str | None = None,
    exact: bool = False,
    case_sensitive: bool = False,
    mode: str = "values",
    max_results: int = 100,
    limits: Any = None,
    **_: Any,
) -> dict[str, Any]:
    if sheet:
        sheets = [worksheet(workbook, sheet)]
    else:
        collection = workbook.Worksheets
        sheets = [collection(index) for index in range(1, collection.Count + 1)]
    needle = query if case_sensitive else query.casefold()
    matches: dict[str, dict[str, Any]] = {}
    count = 0
    for target in sheets:
        area = used_range(target)
        if limits is not None and area.size > limits.max_loaded_cells:
            raise LimitExceededError(
                f"Sheet {target.Name!r} uses {area.size:,} cells, too many to search at once."
            )
        cells = target.Range(str(area))
        values = grid(cells.Value, area.rows, area.cols)
        formulas = grid(formulas_of(cells), area.rows, area.cols) if mode == "formulas" else None
        name = target.Name
        for row_offset, row in enumerate(values):
            for col_offset, raw in enumerate(row):
                shown = from_excel(raw)
                if formulas is not None:
                    text_formula = formulas[row_offset][col_offset]
                    if isinstance(text_formula, str) and text_formula.startswith("="):
                        shown = text_formula
                if shown is None:
                    continue
                text = str(shown) if case_sensitive else str(shown).casefold()
                if not (text == needle if exact else needle in text):
                    continue
                if count == max_results:
                    return {"matches": matches, "truncated": True}
                matches.setdefault(name, {})[cell_name(area.min_row + row_offset, area.min_col + col_offset)] = shown
                count += 1
    return {"matches": matches}


def live_write_range(
    workbook: Any,
    sheet: str,
    at: str,
    rows: list[list[Any]],
    links: list[Any] | None = None,
    limits: Any = None,
    **_: Any,
) -> dict[str, Any]:
    links = links or []
    start_row, start_col = parse_cell(at)
    if not any(rows):
        raise InvalidArgumentError("rows must contain at least one value.")
    count = sum(len(row) for row in rows)
    if limits is not None and count > limits.max_cells:
        raise LimitExceededError(f"{count:,} cells exceeds the limit of {limits.max_cells:,} per call.")
    width = max(len(row) for row in rows)
    written = CellRange(start_row, start_col, start_row + len(rows) - 1, start_col + width - 1)
    if written.max_row > MAX_ROW or written.max_col > MAX_COLUMN:
        raise InvalidArgumentError(f"Writing {written} would go past the worksheet limits.")
    for link in links:
        row, col = parse_cell(link.cell)
        if not (written.min_row <= row <= written.max_row and written.min_col <= col <= written.max_col):
            raise InvalidArgumentError(f"Link cell {link.cell} is outside the written {written}.")
        target = link.target.strip()
        if len(target) > 2079 or any(ord(char) < 32 for char in target):
            raise InvalidArgumentError("A link target must be one line of at most 2,079 characters.")
        if not target.startswith("#") and not is_allowed_address(target):
            raise InvalidArgumentError(
                f"Link {target!r} is not allowed: use a full http://, https:// or mailto: address "
                "without credentials, or '#Sheet!A1' for a place in this workbook."
            )
    target_sheet = worksheet(workbook, sheet)
    # Every value is checked before anything in the workbook changes.
    names = sheet_names(workbook)
    plan = [[plan_value(value, names) for value in row] for row in rows]

    blocked: list[str] = []
    same_width = all(len(row) == width for row in plan)
    blocks = [(start_row, plan)] if same_width else [(start_row + offset, [row]) for offset, row in enumerate(plan) if row]
    for first_row, block in blocks:
        area = CellRange(first_row, start_col, first_row + len(block) - 1, start_col + len(block[0]) - 1)
        cells = target_sheet.Range(str(area))
        kinds = {kind for row in block for kind, _ in row}
        # Values in one call; formulas one by one (Formula2 spills them as Excel does).
        cells.Value = tuple(
            tuple(None if kind == "formula" else as_typed(kind, payload) for kind, payload in row) for row in block
        )
        for row_offset, row in enumerate(block):
            for col_offset, (kind, payload) in enumerate(row):
                if kind == "formula":
                    set_formulas(target_sheet.Cells(first_row + row_offset, start_col + col_offset), payload)
        if not ({"formula", "text"} & kinds):
            continue
        stored = grid(cells.Value, area.rows, area.cols)
        for row_offset, row in enumerate(block):
            for col_offset, (kind, payload) in enumerate(row):
                value = stored[row_offset][col_offset]
                if kind == "text" and value != payload:
                    # Excel read the text as a number, date or TRUE: store it as text.
                    target_sheet.Cells(first_row + row_offset, start_col + col_offset).Value = "'" + payload
                elif kind == "formula" and isinstance(value, int) and not isinstance(value, bool):
                    if is_error_code(value) and value & 0xFFFF == SPILL_ERROR:
                        blocked.append(cell_name(first_row + row_offset, start_col + col_offset))
    hyperlinks = target_sheet.Hyperlinks
    for link in links:
        anchor = target_sheet.Range(link.cell)
        target = link.target.strip()
        address, place = ("", target[1:]) if target.startswith("#") else (target, "")
        if link.tooltip:
            hyperlinks.Add(anchor, address, place, link.tooltip)
        else:
            hyperlinks.Add(anchor, address, place)
    result: dict[str, Any] = {"sheet": target_sheet.Name, "range": str(written), "cells_written": count}
    if blocked:
        result["blocked"] = blocked
    result["note"] = LIVE_NOTE
    return result


def live_clear_range(
    workbook: Any, sheet: str, range: str, clear: str = "contents", limits: Any = None, **_: Any
) -> dict[str, Any]:
    target = parse_range(range)
    if limits is not None:
        target = target.within(limits.max_cells)
    cells = worksheet(workbook, sheet).Range(str(target))
    if clear == "contents":
        cells.ClearContents()
    elif clear == "formats":
        cells.ClearFormats()
        cells.FormatConditions.Delete()
    elif clear == "rules":
        cells.FormatConditions.Delete()
        cells.Validation.Delete()
    else:
        cells.Clear()
        cells.FormatConditions.Delete()
        cells.Validation.Delete()
        cells.Hyperlinks.Delete()
    return {"sheet": sheet, "range": str(target), "note": LIVE_NOTE}


def live_format_range(
    workbook: Any, sheet: str, range: str, style: Any, limits: Any = None, **_: Any
) -> dict[str, Any]:
    target = parse_range(range)
    if limits is not None:
        target = target.within(limits.max_cells)
    fields = style.model_dump(exclude_none=True) if hasattr(style, "model_dump") else dict(style)
    if not fields:
        raise InvalidArgumentError("style must set at least one property.")
    colors = {key: to_bgr(fields[key]) for key in ("font_color", "fill_color", "border_color") if key in fields}
    cells = worksheet(workbook, sheet).Range(str(target))
    font_fields = {"bold", "italic", "underline", "strikethrough", "font_name", "font_size", "font_color"}
    if font_fields & fields.keys():
        font = cells.Font
        if "bold" in fields:
            font.Bold = fields["bold"]
        if "italic" in fields:
            font.Italic = fields["italic"]
        if "underline" in fields:
            font.Underline = XL_UNDERLINE_SINGLE if fields["underline"] else XL_NONE
        if "strikethrough" in fields:
            font.Strikethrough = fields["strikethrough"]
        if "font_name" in fields:
            font.Name = fields["font_name"]
        if "font_size" in fields:
            font.Size = fields["font_size"]
        if "font_color" in colors:
            font.Color = colors["font_color"]
    if "fill_color" in colors:
        cells.Interior.Color = colors["fill_color"]
    if "number_format" in fields:
        cells.NumberFormat = fields["number_format"]
    if "horizontal_alignment" in fields:
        cells.HorizontalAlignment = H_ALIGN[fields["horizontal_alignment"]]
    if "vertical_alignment" in fields:
        cells.VerticalAlignment = V_ALIGN[fields["vertical_alignment"]]
    if "wrap_text" in fields:
        cells.WrapText = fields["wrap_text"]
    if "border_style" in fields:
        edges = list(OUTER_EDGES)
        if target.cols > 1:
            edges.append(INSIDE_VERTICAL)
        if target.rows > 1:
            edges.append(INSIDE_HORIZONTAL)
        borders = cells.Borders
        for edge in edges:
            border = borders(edge)
            if fields["border_style"] == "none":
                border.LineStyle = XL_NONE
                continue
            line, weight = BORDER_LINES[fields["border_style"]]
            border.LineStyle = line
            border.Weight = weight
            border.Color = colors.get("border_color", 0)
    if "locked" in fields:
        cells.Locked = fields["locked"]
    if "formula_hidden" in fields:
        cells.FormulaHidden = fields["formula_hidden"]
    return {"sheet": sheet, "range": str(target), "note": LIVE_NOTE}


def live_merge_cells(
    workbook: Any, sheet: str, range: str, action: str = "merge", limits: Any = None, **_: Any
) -> dict[str, Any]:
    target = parse_range(range)
    if limits is not None:
        target = target.within(limits.max_cells)
    if action == "merge" and target.size < 2:
        raise InvalidArgumentError("Merging needs at least two cells.")
    cells = worksheet(workbook, sheet).Range(str(target))
    with alerts_off(workbook):  # Excel would ask before dropping all but the top-left value
        if action == "merge":
            cells.Merge()
        else:
            cells.UnMerge()
    return {"sheet": sheet, "range": str(target), "note": LIVE_NOTE}


def _lines(axis: str, start: int, count: int) -> str:
    end = start + count - 1
    if end > (MAX_ROW if axis == "rows" else MAX_COLUMN):
        raise InvalidArgumentError(f"{axis.capitalize()} {start} to {end} go past the worksheet's last one.")
    if axis == "rows":
        return f"{start}:{end}"
    return f"{get_column_letter(start)}:{get_column_letter(end)}"


def live_insert_rows_or_columns(
    workbook: Any, sheet: str, axis: str, start: int, count: int = 1, **_: Any
) -> dict[str, Any]:
    lines = _lines(axis, start, count)
    with alerts_off(workbook):
        worksheet(workbook, sheet).Range(lines).Insert()
    return {"sheet": sheet, "range": lines, "note": LIVE_NOTE}


def live_delete_rows_or_columns(
    workbook: Any, sheet: str, axis: str, start: int, count: int = 1, **_: Any
) -> dict[str, Any]:
    lines = _lines(axis, start, count)
    with alerts_off(workbook):
        worksheet(workbook, sheet).Range(lines).Delete()
    return {"sheet": sheet, "range": lines, "note": LIVE_NOTE}


def live_create_sheet(workbook: Any, new_name: str, position: int | None = None, **_: Any) -> dict[str, Any]:
    names = sheet_names(workbook)
    validate_sheet_name(new_name, names)
    if position is not None and position < 1:
        raise InvalidArgumentError("position is 1-based.")
    sheets = workbook.Sheets
    if position is None or position > len(names):
        created = workbook.Worksheets.Add(After=sheets(sheets.Count))
    else:
        created = workbook.Worksheets.Add(Before=sheets(position))
    try:
        created.Name = new_name
    except (WorkbookError, COM_ERROR):
        with alerts_off(workbook):
            created.Delete()
        raise
    return {"sheet": new_name, "note": LIVE_NOTE}


def live_rename_sheet(workbook: Any, sheet: str, new_name: str, **_: Any) -> dict[str, Any]:
    target = worksheet(workbook, sheet)
    current = target.Name
    validate_sheet_name(new_name, [name for name in sheet_names(workbook) if name != current])
    target.Name = new_name
    return {"sheet": new_name, "note": LIVE_NOTE}


def live_delete_sheet(workbook: Any, sheet: str, **_: Any) -> dict[str, Any]:
    target = worksheet(workbook, sheet)
    with alerts_off(workbook):  # Excel would ask "delete this sheet?"
        target.Delete()
    return {"sheet": sheet, "note": LIVE_NOTE}


LIVE_TOOLS: dict[str, Callable[..., dict[str, Any]]] = {
    "describe_workbook": live_describe_workbook,
    "read_range": live_read_range,
    "find_cells": live_find_cells,
    "write_range": live_write_range,
    "clear_range": live_clear_range,
    "format_range": live_format_range,
    "merge_cells": live_merge_cells,
    "insert_rows_or_columns": live_insert_rows_or_columns,
    "delete_rows_or_columns": live_delete_rows_or_columns,
    "create_sheet": live_create_sheet,
    "rename_sheet": live_rename_sheet,
    "delete_sheet": live_delete_sheet,
}
LIVE_TOOL_NAMES = ", ".join(LIVE_TOOLS)
CLOSE_FIRST = (
    "This workbook is open in Excel, and {tool} cannot change it there. Ask the user to save "
    "and close it in Excel, then try again. While it is open, these tools work on it live: "
    + LIVE_TOOL_NAMES
    + "."
)
UNSAVED = (
    "This workbook is open in Excel with unsaved changes, and {tool} reads the saved file. "
    "Use read_range, describe_workbook or find_cells, which read the open workbook, or ask "
    "the user to save it (or, if they agree, call save_in_excel) and try again."
)
OWN_TOOLS = frozenset({"find_workbooks", "find_folders", "create_folder", "open_in_excel", "save_in_excel"})


def install() -> None:
    """Add the tools, instructions and messages to the server before it starts."""
    import excel_mcp.cli as cli
    import excel_mcp.server as server_module
    import excel_mcp.workspace as workspace_module
    from excel_mcp.server.registry import ToolRegistry
    from pydantic import Field

    folders = user_folders()
    drives = local_drives()
    home = Path.home()
    wanted_suffixes = EXCEL_SUFFIXES | OLD_FORMATS
    index = PcIndex([path for _, path in folders] + [home], drives, wanted_suffixes)
    bridge = ExcelBridge(folders) if LIVE_AVAILABLE else None
    state: dict[str, Any] = {}  # the server's path policy and limits, set in create_server

    # 1. Instructions: the user's real folders, how to find workbooks and folders, live editing.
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
            "Finding a workbook: when the user names one without its full path (for example "
            "'the budget file in Documents'), call find_workbooks with words from its name, and "
            "the folder they name, if any (a full path, or just its name: every folder of that "
            "name on this PC is searched). Use the full path it returns. If several files match, "
            "ask the user which one. Do not guess paths.",
            "New workbooks go in the folder the user names; with none named, use Documents and "
            "say so. For a folder not listed above, call find_folders to get its full path, and "
            "if several match, ask which one. If no folder of that name exists, ask the user "
            "whether to create it, giving the full path you propose (for example inside "
            "Documents); call create_folder only after they agree. Never create a folder the "
            "user has not agreed to.",
        ]
        if bridge is not None:
            extra.append(
                "Workbooks open in Excel: while a workbook is open in Excel on this PC, "
                f"{LIVE_TOOL_NAMES} work in that Excel window, and the user sees each change. "
                "Changes are not saved until the user saves, or asks you to (save_in_excel), and "
                "Ctrl+Z cannot undo them: say so the first time. Other changes need the workbook "
                "closed: ask the user to save and close it. When the user wants to watch you "
                "work, call open_in_excel first."
            )
        extra += [
            "Old .xls and .xlsb files cannot be opened: ask the user to open the file in "
            "Excel and save it as .xlsx (File > Save As).",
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

    # 3. Saving: never into a folder that does not exist (the user is asked first).
    original_write = workspace_module.write_atomically

    def write_atomically(path: Path, content: bytes) -> None:
        if not path.parent.is_dir():
            raise WorkbookError(f"Folder {path.parent} does not exist. {NEW_FOLDER_HINT}")
        try:
            original_write(path, content)
        except WorkbookError as error:
            if path.exists():
                raise WorkbookError(f"{error} {OPEN_IN_EXCEL_HINT}") from None
            raise
        if path.suffix.lower() in wanted_suffixes:  # a new workbook is findable at once
            with contextlib.suppress(OSError):
                info = path.stat()
                index.learn([], [(str(path), info.st_size, info.st_mtime)])

    workspace_module.write_atomically = write_atomically

    # 4. Live editing: a tool given a workbook that is open in Excel works in that Excel.
    def resolve_quietly(raw_path: Any) -> Path | None:
        if not isinstance(raw_path, str) or "policy" not in state:
            return None
        try:
            return state["policy"].resolve(raw_path)
        except ExcelMCPError:
            return None  # the tool itself reports the problem with the path

    def guard(function: Callable[..., Any], read_only: bool) -> Callable[..., Any]:
        name = function.__name__
        if bridge is None or name in OWN_TOOLS or "path" not in inspect.signature(function).parameters:
            return function
        live = LIVE_TOOLS.get(name)
        reads_only = read_only or name in READS_WORKBOOK_ONLY

        @functools.wraps(function)
        def wrapper(**arguments: Any) -> Any:
            path = resolve_quietly(arguments.get("path"))
            if path is None or not path.is_file():
                return function(**arguments)
            opened = bridge.state(path)
            if opened is None:
                if not reads_only and is_locked(path):
                    raise WorkbookError(LOCKED)
                return function(**arguments)
            if live is not None:
                values = {key: value for key, value in arguments.items() if key != "path"}
                limits = state["limits"]
                return bridge.run(path, lambda workbook: live(workbook, limits=limits, **values))
            if reads_only and opened["saved"]:
                return function(**arguments)  # the file on disk is what Excel shows
            raise WorkbookError((UNSAVED if reads_only else CLOSE_FIRST).format(tool=name))

        return wrapper

    original_register = ToolRegistry._register

    def register(self: Any, title: str, annotations: Any, *, advertises_output: bool) -> Any:
        decorate = original_register(self, title, annotations, advertises_output=advertises_output)

        def guarded(function: Callable[..., Any]) -> Callable[..., Any]:
            decorate(guard(function, bool(annotations.read_only_hint)))
            return function

        return guarded

    ToolRegistry._register = register

    # 5. Finding workbooks and folders.
    def named_folder(text: str) -> Path | None:
        """The folder `text` gives as a path, or under one of the user's folders
        ('Documents/Projects'). None for a bare folder name such as 'other works'."""
        policy = state["policy"]
        text = text.strip().strip('"')
        if is_network_path(text):
            raise PathNotAllowedError(f"{text!r} is a network folder. {NETWORK_HINT}")
        if re.fullmatch(r"[A-Za-z]:[\\/]?", text):
            text = text[0].upper() + ":\\"
        given = Path(text).expanduser()
        if given.is_absolute():
            if not given.is_dir():
                raise InvalidArgumentError(f"Folder {text!r} does not exist. {FIND_FOLDER_HINT}")
            if policy.confined and not policy.allows(given.resolve()):
                raise PathNotAllowedError(f"Folder {text!r} is outside the allowed folders.")
            return given
        head, *tail = [part for part in re.split(r"[\\/]+", text) if part] or [""]
        for name, path in folders:
            if name.casefold() == head.casefold() and path.joinpath(*tail).is_dir():
                return path.joinpath(*tail)
        return None

    def walk(roots: list[Path], deadline: float) -> tuple[list[str], list[tuple[str, int, float]], list[str]]:
        """Walk these folders now (not from the index): their folders, workbooks, and the
        roots the time limit stopped."""
        found_folders: list[str] = []
        found_files: list[tuple[str, int, float]] = []
        unfinished: list[str] = []
        for root in roots:
            pending = deque([str(root)])
            while pending:
                if time.monotonic() > deadline:
                    unfinished.append(str(root))
                    break
                subfolders, workbooks = scan_folder(pending.popleft(), wanted_suffixes)
                index.learn(subfolders, workbooks)
                found_folders += subfolders
                found_files += workbooks
                pending.extend(subfolders)
        return found_folders, found_files, unfinished

    def outermost(paths: list[str]) -> list[str]:
        """Leave out folders inside another one of the list, so nothing is searched twice."""
        kept: list[str] = []
        for path in sorted(paths, key=len):
            key = os.path.normcase(path).rstrip("\\/") + os.sep
            if not any(key.startswith(os.path.normcase(other).rstrip("\\/") + os.sep) for other in kept):
                kept.append(path)
        return kept

    own_roots = [os.path.normcase(str(path)) for _, path in folders] + [os.path.normcase(str(home))]

    def rank_folders(paths: list[str], query: list[str]) -> list[str]:
        def key(path: str) -> tuple[bool, bool, bool, int, str]:
            name_words = words(folder_name(path))
            exact = name_words == query
            starts = all(any(word.startswith(part) for word in name_words) for part in query)
            mine = any(os.path.normcase(path).startswith(root) for root in own_roots)
            return (not exact, not starts, not mine, path.count(os.sep), path.casefold())

        return sorted(dict.fromkeys(paths), key=key)

    def existing_folders(paths: list[str], limit: int) -> list[str]:
        """The first `limit` of these folders that still exist (the index can be minutes old)."""
        kept: list[str] = []
        for path in paths:
            if len(kept) == limit:
                break
            if os.path.isdir(path):
                kept.append(path)
            else:
                index.forget(path)
        return kept

    def folders_named(text: str, unfinished: list[str]) -> list[str]:
        """Folders on this PC with this name ('other works', 'Projects/2024'), best first."""
        parts = [part for part in re.split(r"[\\/]+", text.strip()) if part]
        query = words(parts[-1]) if parts else []
        above = words(" ".join(parts[:-1]))
        if not query:
            return []
        unfinished += index.ready()
        found = [
            path
            for path in index.all_folders()
            if folder_matches(path, query) and all(word in " ".join(words(path)) for word in above)
        ]
        return existing_folders(rank_folders(found, query), MAX_SEARCHED_FOLDERS * 2)

    def pick_files(
        candidates: list[tuple[str, int, float]], query: list[str], bases: list[str]
    ) -> dict[str, Any]:
        """Rank workbooks: those matching every word first, then the newest."""
        policy = state["policy"]
        scored = []
        for path, size, modified in candidates:
            searched_part = path
            for base in bases:
                if os.path.normcase(path).startswith(os.path.normcase(base.rstrip("\\/")) + os.sep):
                    searched_part = path[len(base) :]
                    break
            path_text = " ".join(words(searched_part))
            hits = sum(1 for word in query if word in path_text)
            if query and not hits:
                continue
            name_text = " ".join(words(os.path.splitext(os.path.basename(path))[0]))
            in_name = sum(1 for word in query if word in name_text)
            scored.append((hits, in_name, modified, path, size))
        best = max((hits for hits, *_ in scored), default=0)
        chosen = [item for item in scored if item[0] == best]
        if best == len(query):
            limit, quality = MAX_MATCHES, "all words" if query else "every workbook in the folder"
        else:
            limit, quality = MAX_CLOSE_MATCHES, "some words only (closest names)"
        chosen.sort(key=lambda item: (-item[1], -item[2]))
        matches = []
        skipped = 0
        for _, _, modified, path, size in chosen:
            if len(matches) == limit:
                break
            if not os.path.isfile(path):
                index.forget(path)
                skipped += 1
                continue
            if policy.confined and not policy.allows(Path(path)):
                continue
            match: dict[str, Any] = {
                "path": path,
                "bytes": size,
                "modified": dt.datetime.fromtimestamp(modified).strftime("%Y-%m-%d %H:%M"),
            }
            if Path(path).suffix.lower() in OLD_FORMATS:
                match["can_open"] = False
            matches.append(match)
        result: dict[str, Any] = {"matched": quality if matches else "nothing", "matches": matches}
        more = len(chosen) - len(matches) - skipped
        if more > 0:
            result["more"] = more
        if any(match.get("can_open") is False for match in matches):
            result["old_format"] = (
                ".xls and .xlsb files cannot be opened here: ask the user to open the file "
                "in Excel and save it as .xlsx (File > Save As)."
            )
        return result

    def add_unfinished(result: dict[str, Any], unfinished: list[str]) -> None:
        if unfinished:
            result["not_finished"] = list(dict.fromkeys(unfinished))
            result["note"] = (
                "The time limit was reached before these were searched completely; the search "
                "goes on in the background. If the file or folder is not listed, call again in "
                "a minute, or ask the user which folder or drive it is in."
            )

    def find_workbooks(
        name: Annotated[
            str,
            Field(
                description="Words from the workbook's file name, for example 'mosque 138'. "
                "Empty with a folder: list the workbooks in that folder."
            ),
        ] = "",
        folder: Annotated[
            str,
            Field(
                description="Optional: the folder the user says the file is in. A full path "
                "(E:\\Projects), one of the user's folders (Documents, Desktop, Downloads, "
                "OneDrive, 'Documents/Projects'), or just a folder's name ('other works'): "
                "every folder of that name on this PC is searched. Empty: the whole PC."
            ),
        ] = "",
    ) -> dict[str, Any]:
        """Find Excel workbooks on this PC by words from their file name, when the user has not
        given a full path. With a folder, looks only in that folder (and its subfolders); a
        folder given by name is looked for everywhere first. Without one, searches the user's
        folders and every local drive. Returns full paths; files matching every word come
        first, then the newest. If several files match, ask the user which one they mean."""
        query = words(name)
        deadline = time.monotonic() + SEARCH_SECONDS
        unfinished: list[str] = []
        if folder.strip():
            root = named_folder(folder)
            if root is not None:
                roots = [str(root)]
                in_named: list[str] = []
            else:
                in_named = outermost(folders_named(folder, unfinished))[:MAX_SEARCHED_FOLDERS]
                roots = in_named
            if roots:
                # Looking up the folder by name may have used the time: walk it for a while still.
                walk_deadline = max(deadline, time.monotonic() + 15.0)
                _, candidates, stopped = walk([Path(path) for path in roots], walk_deadline)
                unfinished += stopped
                result = pick_files(candidates, query, roots)
                if in_named:
                    result["folders_searched"] = in_named
            else:
                # No folder of that name: look for its words anywhere in the files' paths.
                query = list(dict.fromkeys(query + words(folder)))
                result = pick_files(index.all_files(), query, [])
                result["folder_not_found"] = (
                    f"No folder named {folder!r} was found on this PC, so these are workbooks with "
                    "the words anywhere in their path. Ask the user where the folder is if none "
                    "of them is the right one."
                )
        else:
            if not query:
                raise InvalidArgumentError("Give words from the file name, or a folder to look in.")
            unfinished += index.ready()
            result = pick_files(index.all_files(), query, [])
        add_unfinished(result, unfinished)
        return result

    def find_folders(
        name: Annotated[
            str,
            Field(description="Words from the folder's name, for example 'site reports'."),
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
        without its full path: to create a workbook in it, or to look for a file in it.
        Searches the user's folders and every local drive. Returns full paths, exact names
        first. If several match, ask the user which one. If none matches, the folder does
        not exist: ask the user before creating it with create_folder."""
        query = words(name)
        if not query:
            raise InvalidArgumentError("Give at least one word from the folder name.")
        unfinished: list[str] = []
        known = [str(path) for label, path in folders if words(label) == query]
        if inside.strip():
            root = named_folder(inside)
            if root is None:
                raise InvalidArgumentError(f"Folder {inside!r} was not found. {FIND_FOLDER_HINT}")
            candidates, _, unfinished = walk([root], time.monotonic() + SEARCH_SECONDS)
            known = []
        else:
            unfinished += index.ready()
            candidates = index.all_folders()
        matched = [path for path in candidates if folder_matches(path, query)]
        ranked = rank_folders(known + matched, query)
        listed = existing_folders(ranked, MAX_FOLDER_MATCHES)
        exact = [path for path in listed if words(folder_name(path)) == query]
        result: dict[str, Any] = {
            "matched": "exact name" if exact else "names with these words" if listed else "nothing",
            "folders": listed,
        }
        if len(ranked) > MAX_FOLDER_MATCHES:
            result["more"] = len(ranked) - MAX_FOLDER_MATCHES
        if index.folders_capped and not inside.strip():
            result["capped"] = "This PC has very many folders; give the drive or a parent folder in `inside`."
        add_unfinished(result, unfinished)
        return result

    def create_folder(
        path: Annotated[
            str,
            Field(description="Full path of the new folder, e.g. 'C:\\Users\\Ana\\Documents\\Site Reports'."),
        ],
    ) -> dict[str, Any]:
        """Create a new folder (and any missing folders above it) to put workbooks in. Only
        call this after the user has agreed, in this chat, to create this exact folder."""
        policy = state["policy"]
        text = path.strip().strip('"')
        if is_network_path(text):
            raise PathNotAllowedError(f"{text!r} is a network folder; folders are only created on this PC.")
        if not Path(text).expanduser().is_absolute():
            raise PathNotAllowedError(
                f"Give the full path of the folder, e.g. '{folders[0][1] if folders else 'C:'}\\New folder'."
            )
        target = policy._resolve(text)  # checks devices, links to network shares, confinement
        if any(skip_folder(part) for part in target.parts[1:]):
            raise PathNotAllowedError(
                f"{str(target)!r} is in a system, program or hidden folder. Choose a folder such as Documents."
            )
        if not Path(target.anchor).is_dir():
            raise InvalidArgumentError(f"Drive {target.anchor} does not exist on this PC.")
        if target.exists():
            if not target.is_dir():
                raise InvalidArgumentError(f"{str(target)!r} is a file, not a folder.")
            return {"path": str(target), "created": False, "note": "The folder already exists."}
        new_folders = [target] + [parent for parent in target.parents if not parent.exists()]
        try:
            target.mkdir(parents=True)
        except OSError as error:
            raise WorkbookError(f"Could not create the folder: {error.strerror}.") from None
        index.learn([str(folder) for folder in new_folders], [])  # findable at once
        return {"path": str(target), "created": True}

    # 6. Opening and saving a workbook in the user's Excel.
    def existing_workbook(raw_path: str) -> Path:
        path = state["policy"].resolve(raw_path)
        if not path.is_file():
            raise WorkbookNotFoundError(f"Workbook {path} does not exist. {FIND_HINT}")
        return path

    def open_in_excel(path: Annotated[str, Field(description="Full path of the workbook.")]) -> dict[str, Any]:
        """Open a workbook in Excel on the user's screen, so they can watch while you work on
        it live. Use it when the user wants to see the changes, or asks to open the file."""
        assert bridge is not None
        target = existing_workbook(path)
        suffix = target.suffix.lower()
        if suffix in MACRO_SUFFIXES:
            raise InvalidArgumentError(
                "Macro-enabled workbooks are not opened from here: ask the user to open it in "
                "Excel themselves. The live tools then work on it."
            )
        if suffix in TEMPLATE_SUFFIXES:
            raise InvalidArgumentError(
                "Excel opens a template as a new, unsaved copy, so it cannot be opened here: ask "
                "the user to open it in Excel themselves."
            )
        if bridge.state(target) is not None:
            bridge.run(target, lambda workbook: workbook.Activate(), STATE_SECONDS)
            return {"path": str(target), "open_in_excel": True, "note": "It was already open in Excel."}
        os.startfile(str(target))  # type: ignore[attr-defined]  # Windows only, like the bridge
        deadline = time.monotonic() + OPEN_SECONDS
        while time.monotonic() < deadline:
            time.sleep(1.0)
            with contextlib.suppress(WorkbookError):
                if bridge.state(target) is not None:
                    return {"path": str(target), "open_in_excel": True}
        return {
            "path": str(target),
            "open_in_excel": False,
            "note": "Excel was asked to open it but has not shown it yet. If Excel shows "
            "'Protected View' or 'Enable Editing', ask the user to click Enable Editing; if it "
            "opened in another program, ask them to open it in Excel. Then try again.",
        }

    def save_in_excel(path: Annotated[str, Field(description="Full path of the workbook.")]) -> dict[str, Any]:
        """Save a workbook that is open in Excel, keeping the changes made in it (by you or the
        user). Only when the user asks for it or agrees."""
        assert bridge is not None
        target = existing_workbook(path)
        if bridge.state(target) is None:
            return {
                "path": str(target),
                "saved": False,
                "note": "It is not open in Excel; changes made while it was closed are saved already.",
            }

        def save(workbook: Any) -> dict[str, Any]:
            if workbook.ReadOnly:
                raise WorkbookError(
                    "Excel opened this workbook read-only, so it cannot be saved under its name. "
                    "Ask the user to save it in Excel (File > Save As)."
                )
            with alerts_off(workbook):
                workbook.Save()
            return {"path": str(target), "saved": True}

        return bridge.run(target, save)

    original_create_server = server_module.create_server

    def create_server(settings: Any) -> Any:
        state["policy"] = PathPolicy(settings.allowed_dirs)
        state["limits"] = settings.limits
        server = original_create_server(settings)
        tools = ToolRegistry(server, settings.read_only)
        tools.reader("Find workbooks")(find_workbooks)
        tools.reader("Find folders")(find_folders)
        if not settings.read_only:
            tools.writer("Create folder")(create_folder)
        if bridge is not None:
            tools.writer("Open in Excel")(open_in_excel)
            if not settings.read_only:
                tools.writer("Save in Excel")(save_in_excel)
        return server

    cli.create_server = create_server


def main() -> None:
    import excel_mcp
    import excel_mcp.cli as cli

    if excel_mcp.__version__ == EXPECTED_VERSION and SERVER_PARTS:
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
