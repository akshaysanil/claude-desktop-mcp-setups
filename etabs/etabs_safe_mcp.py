"""Launcher for the ETABS MCP server by Vassilis K. Papanikolaou (rclab-auth/csi-mcp 1.0.0, MIT licence).

The upstream files (server/csi_com.py, csi_docs.py, csi_tools.py, etabs_mcp.py) are installed unchanged.
This launcher adds three guards before the server starts, then runs etabs_mcp.py as upstream would:

1. connect(mode="start", program_path=...) may only start an ETABS.exe inside the CSI install folder
   (C:\\Program Files\\Computers and Structures, or ETABS_DIR). Upstream starts whatever program the path names.
2. Every file path handed to the ETABS API (call_api, open_model, save_model, edit_table...) is checked:
   no network (\\\\server\\share) or device paths and no alternate data streams, and nothing but opening a
   model may touch Windows, Program Files, ProgramData or the Startup folders (checked on the real path, so
   8.3 short names and junctions don't get round it). Saving (File.Save) needs a full path ending in .edb.
   An argument whose parameter is named like FileName or csvFilePath must be a full path when it has a folder
   part, and may not name a program or script (.exe, .bat, .ps1...).
3. CSV files written by get_table / get_results (csv_path) must be .csv files and pass the same check.

It also adds the company design standard (company_standard.py and company_standard.json): server instructions,
a company_standards tool (check / apply) and a warning when concrete design runs under another code.

Run by Claude Desktop as:  python.exe -I etabs_safe_mcp.py
"""

import builtins
import ntpath
import os
import re
import runpy
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SERVER = os.path.join(HERE, 'server')
sys.path.insert(0, SERVER)

import csi_com  # noqa: E402  (upstream module, must come after the sys.path change)

CsiError = csi_com.CsiError

_ABS_PATH = re.compile(r'^(?:[A-Za-z]:[\\/]|[\\/]{2})')


def _norm(path):
    # Windows ignores trailing dots and spaces in each folder name ("C:\Windows. \x" is C:\Windows\x)
    path = ntpath.normpath(path)
    drive, tail = ntpath.splitdrive(path)
    tail = '\\'.join(part.rstrip('. ') for part in tail.split('\\'))
    return ntpath.normcase(drive + tail)


def _protected_dirs():
    dirs = []
    for var in ('SystemRoot', 'windir', 'ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432', 'ProgramData'):
        value = os.environ.get(var)
        if value:
            dirs.append(_norm(value))
    appdata = os.environ.get('APPDATA')
    if appdata:
        dirs.append(_norm(ntpath.join(appdata, 'Microsoft', 'Windows', 'Start Menu')))
    return dirs


PROTECTED = _protected_dirs()


def _inside(path, folder):
    return path == folder or path.startswith(folder.rstrip('\\') + '\\')


def check_path(value, where, reading=False):
    """Raise CsiError if a file path given to ETABS is unsafe. Returns the path unchanged."""
    if '\x00' in value:
        raise CsiError(f'{where}: the path contains a null character')
    if value.startswith(('\\\\', '//')):
        raise CsiError(f'{where}: network and device paths (\\\\server\\share) are not allowed. '
                       f'Copy the file to a local or mapped drive (for example D:\\Projects) first.')
    if not re.match(r'^[A-Za-z]:[\\/]', value):
        raise CsiError(f'{where}: give a full path that starts with a drive letter, for example D:\\Projects\\model.edb')
    if ':' in value[2:]:
        raise CsiError(f'{where}: the path contains ":" after the drive letter')
    if not reading:
        for candidate in {_norm(value), _norm(os.path.realpath(value))}:
            for folder in PROTECTED:
                if _inside(candidate, folder):
                    raise CsiError(f'{where}: writing inside {folder} (a Windows or program folder) is not allowed. '
                                   f'Use a project folder instead, for example D:\\Projects.')
    return value


def _strings(args):
    values = args.values() if isinstance(args, dict) else (args or [])
    for v in values:
        if isinstance(v, str):
            yield v
        elif isinstance(v, (list, tuple)):
            for item in v:
                if isinstance(item, str):
                    yield item


def _named_strings(path, args):
    """(parameter name, value) for every string argument. Positional lists get their names from the type library."""
    if isinstance(args, dict):
        pairs = args.items()
    elif args:
        _, spec, _ = csi_com.find_method(str(path))
        names = [pf[1] for pf in spec.paramflags if not pf[0] & csi_com.PARAM_RETVAL]
        pairs = zip(names, args)
    else:
        return
    for name, v in pairs:
        for item in (v if isinstance(v, (list, tuple)) else [v]):
            if isinstance(item, str):
                yield str(name), item


# A parameter named like FileName or csvFilePath takes a file (DatabaseTables.GetTableForDisplayCSVFile and
# similar write one wherever they are told). Programs and scripts may never be named there.
_FILE_PARAM = re.compile(r'file|path', re.IGNORECASE)
_RUNNABLE = ('.bat', '.cmd', '.com', '.exe', '.scr', '.pif', '.cpl', '.dll', '.msi', '.msc', '.hta', '.lnk', '.url',
             '.reg', '.inf', '.ps1', '.psm1', '.vbs', '.vbe', '.js', '.jse', '.wsf', '.wsh', '.jar', '.py', '.pyw')

_upstream_invoke = csi_com.invoke


def guarded_invoke(path, args=None):
    parts = [p for p in str(path).split('.') if p]
    method = parts[-1].lower() if parts else ''
    reading = method.startswith('open')
    for name, value in _named_strings(path, args):
        file_arg = bool(_FILE_PARAM.search(name)) and value != ''
        if file_arg and value.rstrip('. ').lower().endswith(_RUNNABLE):
            raise CsiError(f'{path}: {name} may not name a program or script file ({value})')
        # A file argument with any folder part must be a full path: check_path refuses \Users\..., C:x and ..\x,
        # which Windows would resolve against the current folder and the guard could not see.
        if _ABS_PATH.match(value) or (file_arg and re.search(r'[\\/:]', value)):
            check_path(value, str(path), reading=reading)
    if method == 'save' and len(parts) >= 2 and parts[-2].lower() == 'file':
        for value in _strings(args):
            if value:
                check_path(value, 'File.Save')
            if value and not value.lower().endswith('.edb'):
                raise CsiError('File.Save: the file name must end in .edb, for example D:\\Projects\\Tower.edb')
    return _upstream_invoke(path, args)


_upstream_connect = csi_com.connect


def guarded_connect(mode, pid=None, program_path=None, visible=True, units='kN_m_C'):
    if mode == 'start' and program_path:
        allowed = [_norm(csi_com.CSI)]
        if os.environ.get('ETABS_DIR'):
            allowed.append(_norm(os.environ['ETABS_DIR']))
        real = _norm(os.path.realpath(program_path))
        if ntpath.basename(real) != 'etabs.exe' or not any(_inside(real, a) for a in allowed):
            raise CsiError('connect: program_path must be ETABS.exe inside the ETABS install folder '
                           f'({csi_com.CSI}). Leave program_path empty to start the newest installed ETABS.')
    return _upstream_connect(mode, pid, program_path, visible, units)


# Patch before csi_tools is imported: it copies invoke and checked by name ("from csi_com import ...").
csi_com.invoke = guarded_invoke
csi_com.connect = guarded_connect

import csi_tools  # noqa: E402

# The company design standard. Imported after the patches above, so its own API calls pass the same guards.
sys.path.insert(0, HERE)
import company_standard  # noqa: E402

csi_tools.FastMCP = company_standard.fastmcp_class(csi_tools.FastMCP)


def _guarded_open(file, mode='r', *args, **kwargs):
    if any(flag in mode for flag in 'wax+'):
        name = os.fspath(file)
        if not str(name).lower().endswith('.csv'):
            raise CsiError('csv_path must be a .csv file, for example D:\\Projects\\Tower\\drifts.csv')
        check_path(str(name), 'csv_path')
    return builtins.open(file, mode, *args, **kwargs)


# csi_tools writes its CSV files with open(); this shadows open() for that module only.
csi_tools.open = _guarded_open

# Large tables go to %TEMP%\etabs-mcp by default. Give that folder its long name (TEMP is often an 8.3 short
# name such as C:\Users\JOHNSM~1\...), so the CSV files Claude reports have a readable path.
if not os.environ.get('CSI_MCP_OUT'):
    os.environ['CSI_MCP_OUT'] = os.path.join(os.path.realpath(tempfile.gettempdir()), 'etabs-mcp')

if __name__ == '__main__':
    entry = os.path.join(SERVER, 'etabs_mcp.py')
    sys.argv = [entry]
    runpy.run_path(entry, run_name='__main__')
