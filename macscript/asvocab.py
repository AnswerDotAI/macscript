"""Inspect live `appscript` terminology tables (macOS) and bundled or raw `.sdef` XML scripting dictionaries (cross-platform).

`macscript.asvocab` is not re-exported from `macscript`; import from it directly. Bundled `.sdef.gz` dictionaries (`sdefs()`) work on any platform with zero external dependencies.

```python
from macscript.asvocab import *

sdefs()
sd('word')
sd('word', 'document', 'margin')
sdfind('word', 'bookmark')
```

`sd` raises `KeyError` when a command, class, record-type, enumeration, or suite name is not found in the `.sdef` file.
"""
# - order: 2
# - title: Scripting Vocabulary

import gzip, re
from functools import cache, lru_cache
from importlib.resources import files
from pathlib import Path
from xml.etree import ElementTree as etree

__all__ = ['vocab', 'props', 'sdefs', 'sdef_path', 'app_name', 'sd', 'sdfind']

_kinds = {b'p': 'property', b'e': 'element', b'c': 'command'}
_SDEFS = files('macscript')/'sdefs'
_APP_NAMES = {'word': 'Microsoft Word', 'excel': 'Microsoft Excel', 'powerpoint': 'Microsoft PowerPoint',
    'system_events': 'System Events', 'standard_additions': 'StandardAdditions', 'chrome': 'Google Chrome', 'textedit': 'TextEdit'}
_ALIASES = {**{v.lower(): k for k, v in _APP_NAMES.items()}, 'msword': 'word', 'xl': 'excel', 'ppt': 'powerpoint',
    'se': 'system_events', 'standard additions': 'standard_additions', 'osax': 'standard_additions', 'text edit': 'textedit'}


"""## Live terminology and properties (macOS)"""


def vocab(app, pat: str = '') -> list[tuple[str, str]]:
    "Search live `appscript` proxy `app`'s terminology for names matching case-insensitive regex `pat`, returning sorted `(kind, name)` rows (`kind` is `'property'`, `'element'`, `'command'`, `'class'`, or `'enum'`)."
    from aem import AEEnum
    r = re.compile(pat, re.I)
    ad = app.AS_appdata
    res = [(_kinds[v[0]], n) for n,v in ad.referencebyname().items() if r.search(n)]
    res += [('enum' if isinstance(v, AEEnum) else 'class', n) for n,v in ad.typebyname().items() if r.search(n)]
    return sorted(res)


def props(
    ref,                    # Live `appscript` object reference
    pat: str | None = None, # Optional case-insensitive regex filtering property names
    maxlen: int = 80,       # Truncate each property's `repr` past this many characters
    timeout: int = 15,      # AppleEvent timeout in seconds
) -> dict[str, str]:        # `{property_name: truncated_repr}` mapping
    "Return `ref.properties.get()` as a readable `{name: truncated_repr}` dict, optionally filtered by `pat`."
    r = re.compile(pat, re.I) if pat else None
    res = {}
    for key, v in ref.properties.get(timeout=timeout).items():
        n = str(key).removeprefix('k.')
        if r and not r.search(n): continue
        s = repr(v)
        res[n] = s if len(s) <= maxlen else s[:maxlen] + '...'
    return res


class _Doc(str):
    def __repr__(self): return str(self)


class _Rows(list):
    def __repr__(self):
        if not self: return '(no matches)'
        w1 = max(len(k) for k,_,_ in self)
        w2 = min(max(len(n) for _,n,_ in self), 36)
        return '\n'.join(f'{k:<{w1}}  {n:<{w2}}  {d}' if d else f'{k:<{w1}}  {n}' for k,n,d in self)


def _app_key(app: str) -> str:
    k = re.sub(r'[\s_-]+', ' ', app.strip().lower()).removesuffix('.app').removesuffix('.osax')
    return _ALIASES.get(k, k.replace(' ', '_'))


"""## SDEF documentation

Read bundled `.sdef.gz` dictionaries (`sdefs()`), local `.sdef`/`.sdef.gz` paths, or raw XML without launching applications.
"""


@cache
def sdefs() -> list[str]:
    "Return sorted names of bundled `.sdef.gz` application dictionaries."
    return sorted(p.name.removesuffix('.sdef.gz') for p in _SDEFS.iterdir() if p.name.endswith('.sdef.gz'))


def sdef_path(app: str | Path) -> Path:
    "Return the `.sdef` or `.sdef.gz` path for bundled app name/alias `app`, or an existing file path."
    if isinstance(app, Path): return app
    if (k := _app_key(app)) in sdefs(): return _SDEFS/f'{k}.sdef.gz'
    if (p := Path(app).expanduser()).exists(): return p
    raise KeyError(f'Unknown bundled sdef {app!r}; available: {", ".join(sdefs())}')


def app_name(app: str) -> str:
    "Return the macOS application or scripting addition name for bundled alias `app`, or `app.strip()` unchanged."
    return _APP_NAMES.get(_app_key(app), app.strip())


@lru_cache(maxsize=64)
def _sdef(src):
    raw = src if isinstance(src, bytes) else src.encode() if isinstance(src, str) and src.lstrip().startswith('<') else sdef_path(src).read_bytes()
    return etree.fromstring(gzip.decompress(raw) if raw[:2] == b'\x1f\x8b' else raw)


def _typ(e):
    if e.get('type'): return ('list of ' if e.get('list')=='yes' else '') + e.get('type')
    return ' | '.join(('list of ' if t.get('list')=='yes' else '')+t.get('type','') for t in e.findall('type'))


def _desc(e): return f' -- {e.get("description")}' if e.get('description') else ''


def _filt(lines, r): return lines if r is None else [lines[0], *(l for l in lines[1:] if r.search(l))]


def _fmt_cmd(c, r=None):
    lines = [f'command {c.get("name")}{_desc(c)}']
    dp = c.find('direct-parameter')
    if dp is not None: lines.append(f'  direct: {_typ(dp)}{_desc(dp)}')
    for p in c.findall('parameter'):
        opt = ' (optional)' if p.get('optional')=='yes' else ''
        lines.append(f'  {p.get("name")}: {_typ(p)}{opt}{_desc(p)}')
    res = c.find('result')
    if res is not None: lines.append(f'  result: {_typ(res)}{_desc(res)}')
    return _filt(lines, r)


def _fmt_cls(c, exts=(), r=None):
    tag = 'class' if c.tag == 'class-extension' else c.tag
    inh = f' < {c.get("inherits")}' if c.get('inherits') else ''
    lines = [f'{tag} {c.get("name") or c.get("extends")}{inh}{_desc(c)}']
    nodes = (c, *exts)
    for n in nodes:
        for e in n.findall('element'): lines.append(f'  element: {e.get("type")}')
        for p in (*n.findall('property'), *(x for x in n.findall('contents') if x.get('hidden') != 'yes')):
            acc = ' (r/o)' if p.get('access')=='r' else ''
            lines.append(f'  {p.get("name") or "contents"}: {_typ(p)}{acc}{_desc(p)}')
    cmds = list(dict.fromkeys(x.get('command') or x.get('name') for n in nodes for x in n.findall('responds-to') if x.get('command') or x.get('name')))
    if cmds: lines.append(f'  responds to: {", ".join(cmds)}')
    return _filt(lines, r)


def _fmt_enum(c, r=None):
    lines = [f'enumeration {c.get("name")}{_desc(c)}']
    for e in c.findall('enumerator'): lines.append(f'  {e.get("name")}{_desc(e)}')
    return _filt(lines, r)


_fmts = {'command': _fmt_cmd, 'class': _fmt_cls, 'record-type': _fmt_cls, 'enumeration': _fmt_enum}
_suite_tags = (('command','commands'), ('class','classes'), ('record-type','records'), ('class-extension','extends'), ('enumeration','enumerations'))
_children = ('parameter', 'property', 'enumerator', 'element', 'contents')


def _fmt_suites(root):
    lines = []
    for s in root.iter('suite'):
        cnts = ', '.join(f'{n} {lbl}' for tag, lbl in _suite_tags if (n := len(s.findall(tag))))
        lines.append(f'{s.get("name")} ({cnts}){_desc(s)}')
    return _Doc('\n'.join(lines))


def _fmt_suite(s, r=None):
    lines = [f'suite {s.get("name")}{_desc(s)}']
    for tag, lbl in _suite_tags:
        names = [e.get('extends' if tag=='class-extension' else 'name') for e in s.findall(tag)]
        if r: names = [n for n in names if n and r.search(n)]
        if names: lines.append(f'  {lbl}: {", ".join(names)}')
    return _Doc('\n'.join(lines))


def _match_name(val, names): return val is not None and val.lower() in names


def sd(
    app: str | Path | bytes | None = None, # Bundled app name/alias, `.sdef`/`.sdef.gz` path, raw XML, or `None` to list bundled apps
    name: str | None = None,               # Command, class, record-type, enumeration, or suite name (`_` and spaces interchangeable), or `None` to list suites
    pat: str | None = None,                # Optional case-insensitive regex filtering member lines or suite items
) -> str:
    "Return `.sdef` documentation: `sd()` lists bundled apps; `sd(app)` lists suites; `sd(app, name, pat)` shows a command, class, record-type, enumeration, or suite."
    if app is None: return _Doc('\n'.join(sdefs()))
    root = _sdef(app)
    if name is None: return _fmt_suites(root)
    names = {name.lower(), name.replace('_', ' ').lower()}
    r = re.compile(pat, re.I) if pat else None
    exts = {}
    for e in root.iter('class-extension'): exts.setdefault((e.get('extends') or '').lower(), []).append(e)
    nodes = [e for tag in _fmts for e in root.iter(tag) if _match_name(e.get('name'), names)]
    if nodes:
        out = [_fmt_cls(e, exts.get((e.get('name') or '').lower(), ()), r) if e.tag=='class' else _fmts[e.tag](e, r=r) for e in nodes]
        if r and len(out) > 1: out = [ls for ls in out if len(ls) > 1] or out
        return _Doc('\n\n'.join('\n'.join(ls) for ls in out))
    ext_nodes = [e for k in names for e in exts.get(k, ())]
    if ext_nodes: return _Doc('\n'.join(_fmt_cls(ext_nodes[0], ext_nodes[1:], r)))
    suites = [s for s in root.iter('suite') if _match_name(s.get('name'), names)]
    if suites: return _Doc('\n\n'.join(_fmt_suite(s, r) for s in suites))
    raise KeyError(f'{name!r} not found in sdef; try sdfind')


def sdfind(
    app: str | Path | bytes, # Bundled app name/alias, `.sdef`/`.sdef.gz` path, or raw XML
    pat: str = '',           # Case-insensitive regex matched against names and descriptions
    kind: str | None = None, # Optional kind filter (`'command'`, `'class'`, `'record-type'`, `'enumeration'`, `'property'`, `'parameter'`, `'enumerator'`, `'element'`)
    maxlen: int = 80,        # Truncate descriptions past this many characters
) -> list[tuple[str, str, str]]:
    "Search `app`'s `.sdef` names and descriptions by regex, returning aligned `(kind, name, description)` rows with child nodes as `parent.name`."
    r = re.compile(pat, re.I)
    res, root = _Rows(), _sdef(app)
    parents = {c: p for p in root.iter() for c in p}
    for e in root.iter():
        if e.tag == 'contents' and e.get('hidden') == 'yes': continue
        tag = 'property' if e.tag == 'contents' else e.tag
        if (tag not in _fmts and e.tag not in _children) or (kind and tag != kind): continue
        n = (e.get('type') if e.tag == 'element' else e.get('name')) or ('contents' if e.tag == 'contents' else '')
        d = e.get('description') or ''
        if not (r.search(n) or r.search(d)): continue
        if e.tag in _children and (pn := parents[e].get('name') or parents[e].get('extends')): n = f'{pn}.{n}'
        res.append((tag, n, d if len(d)<=maxlen else d[:maxlen]+'...'))
    return res
