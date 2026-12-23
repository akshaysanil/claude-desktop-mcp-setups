"""Company design standard for the ETABS MCP server (our addition; the upstream server files stay unchanged).

company_standard.json, next to this file, holds the standard: the concrete frame design code and its fixed
preferences, the preferences that change per project, and the standard materials. This module adds:

- server instructions, so Claude knows the standard from the start of every conversation;
- a company_standards tool: action "check" compares the open model with the standard and changes nothing;
  action "apply" sets the code, the preferences and the materials, then reads them back;
- a warning on run_design("concrete") when the model's design code is not the standard one.

The ETABS API has no preference object for ACI 318-11 (DesignConcrete.ACI318_11 does not exist, only 08, 14, 19
and 25), so preferences are set through the database table "Concrete Frame Design Preferences - <code>", the
same table as the View/Revise Preferences dialog. Its field keys are found at run time by matching the names in
the JSON against the table's field key, name and description; field_keys in the JSON can name a key outright.
Nothing is guessed: a name that matches no field, or more than one, stops "apply" before anything is changed.
"""

import functools
import json
import math
import os
import re
from typing import Any, Literal

import csi_com
from csi_com import CsiError, checked, invoke, run

HERE = os.path.dirname(os.path.abspath(__file__))
STANDARD_FILE = os.path.join(HERE, 'company_standard.json')

MAT_TYPES = {'Concrete': 2, 'Rebar': 6}
MAT_FIELDS = {'Concrete': ('fc', 'unit_weight', 'E', 'poisson', 'thermal'),
              'Rebar': ('fy', 'fu', 'fye', 'fue', 'unit_weight', 'E', 'thermal')}
N_MM_C = csi_com.UNITS['N_mm_C']
KN_M3_TO_N_MM3 = 1e-6      # 1 kN/m3 = 1e-6 N/mm3; MPa is already N/mm2


def _is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def load(path=STANDARD_FILE):
    """Read and check company_standard.json. Raises CsiError with a readable message."""
    try:
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
    except FileNotFoundError:
        raise CsiError(f'{path} is missing. Run setup again.')
    except (OSError, ValueError) as e:
        raise CsiError(f'{path} could not be read: {e}')

    problems = []
    design = data.get('concrete_frame_design')
    if not isinstance(design, dict) or not isinstance(design.get('code'), str) or not design['code'].strip():
        problems.append('concrete_frame_design.code must name the design code, e.g. "ACI 318-11"')
        design = {}
    prefs = design.get('preferences', {})
    if not isinstance(prefs, dict) or not all(isinstance(v, (str, int, float)) and not isinstance(v, bool)
                                              for v in prefs.values()):
        problems.append('concrete_frame_design.preferences must map preference names to text or numbers')
    project = design.get('project_preferences', [])
    if not isinstance(project, list) or not all(isinstance(p, str) for p in project):
        problems.append('concrete_frame_design.project_preferences must be a list of preference names')
    elif isinstance(prefs, dict) and set(project) & set(prefs):
        problems.append(f'{sorted(set(project) & set(prefs))} are listed as both fixed and per-project preferences')
    if not isinstance(design.get('field_keys', {}), dict):
        problems.append('concrete_frame_design.field_keys must map preference names to field keys')

    names = set()
    for i, m in enumerate(data.get('materials') or []):
        where = f'materials[{i}]'
        if not isinstance(m, dict) or m.get('type') not in MAT_TYPES or not isinstance(m.get('name'), str) or not m['name']:
            problems.append(f'{where} needs a name and a type of {list(MAT_TYPES)}')
            continue
        if m['name'] in names:
            problems.append(f'material {m["name"]} is listed twice')
        names.add(m['name'])
        for k in MAT_FIELDS[m['type']]:
            if not _is_number(m.get(k)) or m[k] <= 0:
                problems.append(f'material {m["name"]}: {k} must be a positive number')
        if m['type'] == 'Concrete' and not isinstance(m.get('lightweight', False), bool):
            problems.append(f'material {m["name"]}: lightweight must be true or false')
    if not names:
        problems.append('materials must list at least one material')
    if data.get('concrete_material') not in (None, *names):
        problems.append(f'concrete_material {data.get("concrete_material")!r} is not one of the materials')
    use = data.get('rebar_use') or {}
    for k, v in (use.items() if isinstance(use, dict) else []):
        if v is not None and v not in names:
            problems.append(f'rebar_use.{k} {v!r} is not one of the materials')

    if problems:
        raise CsiError(f'{path} has problems: ' + '; '.join(problems))
    return data


def _table_key(code):
    return f'Concrete Frame Design Preferences - {code}'


def _norm(text):
    return re.sub(r'[^a-z0-9]', '', str(text).lower())


def _out(result, name):
    """An output by name, ignoring case (the type library and the help spell some names differently)."""
    for k, v in result['outputs'].items():
        if k.lower() == name.lower():
            return v
    return None


def _same(model_value, wanted):
    if _is_number(wanted):
        try:
            return math.isclose(float(model_value), float(wanted), rel_tol=1e-3, abs_tol=1e-12)
        except (TypeError, ValueError):
            return False
    return _norm(model_value) == _norm(wanted)


def _pretty(value):
    return float(f'{value:.6g}') if isinstance(value, float) else value


# ---------------------------------------------------------------------------------------------- preferences

def _table_fields(code):
    out = checked('DatabaseTables.GetAllFieldsInTable', {'TableKey': _table_key(code)})
    keys = _out(out, 'FieldKey') or []
    names = _out(out, 'FieldName') or [''] * len(keys)
    descs = _out(out, 'Description') or [''] * len(keys)
    return [{'key': k, 'name': n, 'description': d} for k, n, d in zip(keys, names, descs)]


def _match_fields(std, fields):
    """{preference name: field key} for every fixed and per-project preference, and the names left unmatched."""
    design = std['concrete_frame_design']
    explicit = design.get('field_keys') or {}
    keys = {f['key'] for f in fields}
    matched, unmatched = {}, []
    for label in [*design.get('preferences', {}), *design.get('project_preferences', [])]:
        if label in explicit:
            if explicit[label] in keys:
                matched[label] = explicit[label]
            else:
                unmatched.append(f'{label} (field_keys names {explicit[label]!r}, which the table does not have)')
            continue
        want = _norm(label)
        hits = [f['key'] for f in fields if want in {_norm(f['key']), _norm(f['name']), _norm(f['description'])}]
        if len(hits) == 1:
            matched[label] = hits[0]
        else:
            unmatched.append(f'{label} ({"no field" if not hits else "several fields: " + ", ".join(hits)})')
    return matched, unmatched


def _read_table(code):
    out = checked('DatabaseTables.GetTableForEditingArray', {'TableKey': _table_key(code), 'GroupName': 'All'})
    fields = list(_out(out, 'FieldsKeysIncluded') or [])
    rows = csi_com.rows_from_flat(fields, _out(out, 'TableData') or [], _out(out, 'NumberRecords') or 0)
    return _out(out, 'TableVersion'), fields, rows


def _fields_help(fields):
    return [{k: v for k, v in f.items() if v} for f in fields]


# ---------------------------------------------------------------------------------------------- materials

def _with_n_mm(work):
    """Run work() in N, mm, C units (MPa strengths), then put the user's units back."""
    before = invoke('GetPresentUnits')['ret']
    checked('SetPresentUnits', [N_MM_C])
    try:
        return work()
    finally:
        if before and before != N_MM_C:
            invoke('SetPresentUnits', [before])


def _material_names():
    return set(_out(invoke('PropMaterial.GetNameList'), 'MyName') or [])


def _read_material(m):
    """The material's values in the JSON's units, or None if the model has no such material."""
    name = m['name']
    if name not in _material_names():
        return None
    mat_type = _out(invoke('PropMaterial.GetMaterial', {'Name': name}), 'MatType')
    got = {'type': next((t for t, n in MAT_TYPES.items() if n == mat_type), f'other (MatType {mat_type})')}
    if got['type'] != m['type']:
        return got
    w = _out(checked('PropMaterial.GetWeightAndMass', {'Name': name}), 'W')
    got['unit_weight'] = w / KN_M3_TO_N_MM3 if _is_number(w) else w
    if m['type'] == 'Concrete':
        iso = checked('PropMaterial.GetMPIsotropic', {'Name': name})
        conc = checked('PropMaterial.GetOConcrete_1', {'Name': name})
        got.update(E=_out(iso, 'E'), poisson=_out(iso, 'U'), thermal=_out(iso, 'A'),
                   fc=_out(conc, 'Fc'), lightweight=bool(_out(conc, 'IsLightweight')))
    else:
        uni = checked('PropMaterial.GetMPUniaxial', {'Name': name})
        bar = checked('PropMaterial.GetORebar_1', {'Name': name})
        got.update(E=_out(uni, 'E'), thermal=_out(uni, 'A'), fy=_out(bar, 'Fy'), fu=_out(bar, 'Fu'),
                   fye=_out(bar, 'EFy'), fue=_out(bar, 'EFu'))
    return got


def _material_report(m, got):
    if got is None:
        return {'name': m['name'], 'status': 'missing'}
    if got['type'] != m['type']:
        return {'name': m['name'], 'status': 'wrong type', 'model': got['type'], 'standard': m['type']}
    keys = MAT_FIELDS[m['type']] + (('lightweight',) if m['type'] == 'Concrete' else ())
    diffs = {k: {'model': _pretty(got.get(k)), 'standard': m.get(k, False)} for k in keys
             if not (got.get(k) == m.get(k, False) if k == 'lightweight' else _same(got.get(k), m[k]))}
    return {'name': m['name'], 'status': 'differs' if diffs else 'ok', **({'differences': diffs} if diffs else {})}


def _write_material(m, exists):
    name = m['name']
    if not exists:
        checked('PropMaterial.SetMaterial', {'Name': name, 'MatType': MAT_TYPES[m['type']]})
    checked('PropMaterial.SetWeightAndMass', {'Name': name, 'MyOption': 1, 'Value': m['unit_weight'] * KN_M3_TO_N_MM3})
    if m['type'] == 'Concrete':
        checked('PropMaterial.SetMPIsotropic', {'Name': name, 'E': m['E'], 'U': m['poisson'], 'A': m['thermal']})
        # keep ETABS's own stress-strain settings and change only the strength
        o = checked('PropMaterial.GetOConcrete_1', {'Name': name})
        checked('PropMaterial.SetOConcrete_1', {
            'Name': name, 'Fc': m['fc'], 'IsLightweight': bool(m.get('lightweight', False)),
            **{k: _out(o, k) for k in ('FcsFactor', 'SSType', 'SSHysType', 'StrainAtFc', 'StrainUltimate',
                                       'FinalSlope', 'FrictionAngle', 'DilatationalAngle')}})
    else:
        checked('PropMaterial.SetMPUniaxial', {'Name': name, 'E': m['E'], 'A': m['thermal']})
        o = checked('PropMaterial.GetORebar_1', {'Name': name})
        checked('PropMaterial.SetORebar_1', {
            'Name': name, 'Fy': m['fy'], 'Fu': m['fu'], 'EFy': m['fye'], 'EFu': m['fue'],
            **{k: _out(o, k) for k in ('SSType', 'SSHysType', 'StrainAtHardening', 'StrainUltimate',
                                       'FinalSlope', 'UseCaltransSSDefaults')}})


# ---------------------------------------------------------------------------------------------- check / apply

def check(std):
    design = std['concrete_frame_design']
    code = design['code']
    model_code = _out(invoke('DesignConcrete.GetCode'), 'CodeName')
    report = {'design_code': {'model': model_code, 'standard': code, 'ok': _same(model_code, code)}}

    try:
        fields = _table_fields(code)
        matched, unmatched = _match_fields(std, fields)
        _, _, rows = _read_table(code)
        row = rows[0] if rows else {}
        prefs = []
        for label, wanted in design.get('preferences', {}).items():
            key = matched.get(label)
            value = row.get(key) if key else None
            prefs.append({'preference': label, 'model': value, 'standard': wanted,
                          'ok': key is not None and _same(value, wanted)})
        report['preferences'] = prefs
        report['project_values_in_model'] = {label: row.get(matched[label]) if label in matched else None
                                             for label in design.get('project_preferences', [])}
        if unmatched:
            report['preferences_not_found'] = unmatched
            report['table_fields'] = _fields_help(fields)
    except CsiError as e:
        report['preferences_error'] = (f'Could not read the "{_table_key(code)}" table: {e}. '
                                       f'This ETABS version may not offer {code}.')

    report['materials'] = _with_n_mm(lambda: [_material_report(m, _read_material(m)) for m in std['materials']])
    report['all_ok'] = (report['design_code']['ok'] and 'preferences_error' not in report
                        and 'preferences_not_found' not in report
                        and all(p['ok'] for p in report.get('preferences', []))
                        and all(m['status'] == 'ok' for m in report['materials']))
    return report


def apply(std, project_values, keep_project_values):
    design = std['concrete_frame_design']
    code = design['code']
    project = design.get('project_preferences', [])
    project_values = dict(project_values or {})

    # 1. Every check first, so nothing is half-changed by a mistake we could have seen.
    unknown = sorted(set(project_values) - set(project))
    if unknown:
        raise CsiError(f'project_values has unknown names {unknown}; the per-project preferences are {project}')
    missing = [p for p in project if p not in project_values]
    if missing and not keep_project_values:
        raise CsiError(f'Ask the user for this project\'s {missing} and pass them in project_values. '
                       f'They change from project to project, so they are never filled in. Nothing was changed.')
    if invoke('GetModelIsLocked')['ret']:
        raise CsiError('The model is locked because it has analysis results, so nothing was changed. Unlocking '
                       'deletes those results: ask the user first, then call_api("SetModelIsLocked", [false]).')
    tables = _out(invoke('DatabaseTables.GetAllTables'), 'TableKey') or []
    if _table_key(code) not in tables:
        raise CsiError(f'This ETABS version has no "{_table_key(code)}" table, so it does not offer {code}. '
                       f'Nothing was changed.')
    fields = _table_fields(code)
    matched, unmatched = _match_fields(std, fields)
    if unmatched:
        raise CsiError('Nothing was changed: these preferences could not be matched to a field of the '
                       f'"{_table_key(code)}" table: {unmatched}. Add them to field_keys in company_standard.json. '
                       f'Table fields: {json.dumps(_fields_help(fields))}')
    wrong = []
    _with_n_mm(lambda: wrong.extend(f'{m["name"]} is {got["type"]} in the model, not {m["type"]}'
                                    for m in std['materials']
                                    for got in [_read_material(m)] if got and got['type'] != m['type']))
    if wrong:
        raise CsiError(f'Nothing was changed: {wrong}. Rename or remove those materials first (ask the user).')

    # 2. Design code
    changed = []
    if not _same(_out(invoke('DesignConcrete.GetCode'), 'CodeName'), code):
        checked('DesignConcrete.SetCode', {'CodeName': code})
        changed.append(f'concrete frame design code set to {code}')

    # 3. Preferences, through the database table (one row)
    version, table_fields, rows = _read_table(code)
    if len(rows) != 1:
        raise CsiError(f'"{_table_key(code)}" has {len(rows)} rows, expected 1. '
                       f'Changed so far: {changed or "nothing"}.')
    row = rows[0]
    wanted = {**design.get('preferences', {}), **project_values}
    absent = [label for label in wanted if matched[label] not in table_fields]
    if absent:
        raise CsiError(f'The editable "{_table_key(code)}" table has no column for {absent}. '
                       f'Changed so far: {changed or "nothing"}.')
    edits = {label: value for label, value in wanted.items() if not _same(row.get(matched[label]), value)}
    if edits:
        for label, value in edits.items():
            row[matched[label]] = str(value)
        flat = [str(row.get(f, '')) for f in table_fields]
        try:
            checked('DatabaseTables.SetTableForEditingArray', [_table_key(code), version, table_fields, 1, flat])
        except Exception:
            invoke('DatabaseTables.CancelTableEditing')
            raise
        log = invoke('DatabaseTables.ApplyEditedTables', {'FillImportLog': True})
        if (_out(log, 'NumFatalErrors') or 0) or (_out(log, 'NumErrorMsgs') or 0) or log['ret'] not in (0, None):
            raise CsiError(f'ETABS did not accept the preferences. Changed so far: {changed or "nothing"}. '
                           f'Import log: {_out(log, "ImportLog")}')
        changed.append('design preferences set: ' + ', '.join(f'{k} = {v}' for k, v in edits.items()))

    # 4. Materials (values in N, mm, C; the user's units are put back)
    def materials():
        names = _material_names()
        for m in std['materials']:
            if _material_report(m, _read_material(m))['status'] != 'ok':
                _write_material(m, m['name'] in names)
                changed.append(f'material {m["name"]} {"updated" if m["name"] in names else "created"}')
    _with_n_mm(materials)

    # 5. Read everything back
    return {'changed': changed or ['nothing: the model already matched the standard'], 'check': check(std)}


# ---------------------------------------------------------------------------------------------- MCP glue

def _summary(std):
    design = std['concrete_frame_design']
    lines = [f'- Concrete frame design code: {design["code"]}.']
    if design.get('preferences'):
        lines.append('- Fixed design preferences (same on every project): '
                     + '; '.join(f'{k} = {v}' for k, v in design['preferences'].items()) + '.')
    if design.get('project_preferences'):
        lines.append(f'- Per-project preferences: {", ".join(design["project_preferences"])}. These change from '
                     'project to project. ALWAYS ask the user for them on each model; never assume them, reuse them '
                     'from another model or fill in typical values.')
    for m in std['materials']:
        if m['type'] == 'Concrete':
            lines.append(f'- Concrete material {m["name"]}: f\'c = {m["fc"]} MPa, {m["unit_weight"]} kN/m3, '
                         f'E = {m["E"]} MPa, Poisson {m["poisson"]}, thermal {m["thermal"]} /C.')
        else:
            lines.append(f'- Rebar material {m["name"]}: Fy = {m["fy"]}, Fu = {m["fu"]}, Fye = {m["fye"]}, '
                         f'Fue = {m["fue"]} MPa, {m["unit_weight"]} kN/m3, E = {m["E"]} MPa.')
    if std.get('concrete_material'):
        lines.append(f'- Use {std["concrete_material"]} for concrete frames, walls and slabs unless the user says '
                     'otherwise.')
    use = std.get('rebar_use') or {}
    for part in ('longitudinal', 'ties'):
        if use.get(part):
            lines.append(f'- Rebar for {part}: {use[part]}.')
        else:
            lines.append(f'- Rebar for {part}: not decided by the company yet; ask the user which rebar material '
                         'to use.')
    return '\n'.join(lines)


def instructions(std, error):
    if error:
        return (f'The company design standard could not be loaded: {error} Tell the user, and do not apply any '
                'design code, preferences or materials on your own.')
    return ('This ETABS server applies the company design standard below.\n'
            + _summary(std) + '\n'
            'How to use it:\n'
            '- The first time you work with a model in a conversation, call company_standards(action="check") '
            'without being asked. If anything differs, tell the user in a few lines and offer to apply the standard.\n'
            '- "apply" changes the model, so call it only after the user agrees, new model or not; the user may want '
            'to keep an existing model\'s values. Ask for the per-project preferences in the same question, then call '
            'company_standards(action="apply", project_values={...}).\n'
            '- Before run_design("concrete"), make sure the check passes or the user has agreed to the difference.\n'
            '- Only company_standards writes these settings; do not change them with call_api or edit_table unless '
            'the user asks.')


try:
    STANDARD, LOAD_ERROR = load(), None
except CsiError as e:
    STANDARD, LOAD_ERROR = None, str(e)


def _require():
    if LOAD_ERROR:
        raise CsiError(LOAD_ERROR)
    return STANDARD


def register(mcp):
    project = ', '.join((STANDARD or {}).get('concrete_frame_design', {}).get('project_preferences', [])) or 'none'

    @mcp.tool(description='Company design standard (see the server instructions). action "check" compares the open '
                          'model with it and changes nothing. action "apply" sets the concrete frame design code, the '
                          'fixed preferences and the standard materials (changes the model), then checks again. '
                          f'apply needs project_values for this project\'s per-project preferences ({project}): ask '
                          'the user for them, never fill them in. keep_project_values=True leaves the values the model '
                          'already has (only when the user says so). Ask the user before applying, new model or '
                          'not.')
    async def company_standards(action: Literal['check', 'apply'] = 'check',
                                project_values: dict[str, Any] | None = None,
                                keep_project_values: bool = False) -> dict:
        def work():
            std = _require()
            csi_com.model()
            if action == 'apply':
                return apply(std, project_values, keep_project_values)
            return check(std)
        return await run(work)


def wrap_run_design(fn):
    """run_design as upstream, plus a warning when concrete design runs under another code than the standard."""
    @functools.wraps(fn)
    async def run_design(*args, **kwargs):
        result = await fn(*args, **kwargs)
        kind = kwargs.get('kind', args[0] if args else None)
        if kind == 'concrete' and STANDARD and isinstance(result, dict):
            code = STANDARD['concrete_frame_design']['code']
            model_code = await run(lambda: _out(invoke('DesignConcrete.GetCode'), 'CodeName'))
            if not _same(model_code, code):
                result['company_standard_warning'] = (
                    f'This design used {model_code}, not the company standard {code}. Tell the user; '
                    'company_standards(action="check") shows all differences.')
        return result
    return run_design


def fastmcp_class(base, intro=''):
    """FastMCP with the company standard's instructions (after intro, the launcher's own rules), the
    company_standards tool and the run_design warning."""
    class CompanyFastMCP(base):
        def __init__(self, *args, **kwargs):
            kwargs.setdefault('instructions', '\n\n'.join(t for t in (intro, instructions(STANDARD, LOAD_ERROR)) if t))
            super().__init__(*args, **kwargs)
            register(self)

        def tool(self, *args, **kwargs):
            decorator = super().tool(*args, **kwargs)

            def wrap(fn):
                return decorator(wrap_run_design(fn) if getattr(fn, '__name__', '') == 'run_design' else fn)
            return wrap

    return CompanyFastMCP
