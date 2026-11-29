"""Inspect live `appscript` terminology tables and `.sdef` XML documentation for any scriptable macOS application.

`macscript.asvocab` is not re-exported from `macscript`; import from it directly.

```python
from appscript import app
from macscript.asvocab import *

finder = app('Finder')
vocab(finder, 'selection|window')
props(finder, 'name')
```

`sd` raises `KeyError` when a command, class, or enumeration name is not found in the `.sdef` file.
"""
# - order: 2
# - title: Scripting Vocabulary

import re
from functools import cache
from aem import AEEnum
from xml.etree import ElementTree as etree

__all__ = ['vocab', 'props', 'sd', 'sdfind']

_kinds = {b'p': 'property', b'e': 'element', b'c': 'command'}


"""## Live terminology and properties"""


def vocab(
    app,          # Live `appscript.app(...)` application proxy
    pat: str = '',# Case-insensitive regex filtering terminology names
) -> list[tuple[str, str]]: # Sorted `(kind, name)` rows where `kind` is `'property'`, `'element'`, `'command'`, `'class'`, or `'enum'`
    "Search `app`'s live terminology for names matching regex `pat`."
    r = re.compile(pat, re.I)
    ad = app.AS_appdata
    res = [(_kinds[v[0]], n) for n,v in ad.referencebyname().items() if r.search(n)]
    res += [('enum' if isinstance(v, AEEnum) else 'class', n) for n,v in ad.typebyname().items() if r.search(n)]
    return sorted(res)


def props(
    ref,                 # Live `appscript` object reference
    pat: str | None = None, # Optional case-insensitive regex filtering property names
    maxlen: int = 80,    # Truncate each property's `repr` past this many characters
    timeout: int = 15,   # AppleEvent timeout in seconds
) -> dict[str, str]:     # `{property_name: truncated_repr}` mapping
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

@cache
def _sdef(path): return etree.parse(str(path))

def _typ(e):
    if e.get('type'): return e.get('type')
    return ' | '.join(('list of ' if t.get('list') else '')+t.get('type','') for t in e.findall('type'))

def _desc(e): return f' -- {e.get("description")}' if e.get('description') else ''

def _fmt_cmd(c):
    lines = [f'command {c.get("name")}{_desc(c)}']
    dp = c.find('direct-parameter')
    if dp is not None: lines.append(f'  direct: {_typ(dp)}{_desc(dp)}')
    for p in c.findall('parameter'):
        opt = ' (optional)' if p.get('optional')=='yes' else ''
        lines.append(f'  {p.get("name")}: {_typ(p)}{opt}{_desc(p)}')
    r = c.find('result')
    if r is not None: lines.append(f'  result: {_typ(r)}{_desc(r)}')
    return lines

def _fmt_cls(c):
    inh = f' < {c.get("inherits")}' if c.get('inherits') else ''
    lines = [f'class {c.get("name")}{inh}{_desc(c)}']
    for e in c.findall('element'): lines.append(f'  element: {e.get("type")}')
    for p in c.findall('property'):
        acc = ' (r/o)' if p.get('access')=='r' else ''
        lines.append(f'  {p.get("name")}: {p.get("type")}{acc}{_desc(p)}')
    return lines

def _fmt_enum(c):
    lines = [f'enumeration {c.get("name")}']
    for e in c.findall('enumerator'): lines.append(f'  {e.get("name")}{_desc(e)}')
    return lines

_fmts = {'command': _fmt_cmd, 'class': _fmt_cls, 'enumeration': _fmt_enum}
_children = ('parameter', 'property', 'enumerator')

"""## SDEF documentation

Pass an explicit path to an application's `.sdef` XML file to read full type signatures and descriptions without launching the application.
"""


def sd(
    name: str, # Command, class, or enumeration name (underscore and space spellings both work)
    path,      # Path to the application's `.sdef` XML file
) -> str:      # Pretty-printed string with full types, parameters, properties, and descriptions
    "Return full `.sdef` documentation for `name`, including types and descriptions."
    n = name.replace('_', ' ')
    nodes = [e for tag in _fmts for e in _sdef(path).iter(tag) if e.get('name') in (n, name)]
    if not nodes: raise KeyError(f'{name!r} not found in sdef; try sdfind')
    return _Doc('\n\n'.join('\n'.join(_fmts[e.tag](e)) for e in nodes))


def sdfind(
    pat: str,         # Case-insensitive regex matched against element names and descriptions
    path,             # Path to the application's `.sdef` XML file
    maxlen: int = 80, # Truncate descriptions past this many characters
) -> list[tuple[str, str, str]]: # `(kind, name, description)` rows with child nodes shown as `parent.name`
    "Search `.sdef` names and descriptions for regex `pat`."
    r = re.compile(pat, re.I)
    res = []
    root = _sdef(path)
    parents = {c: p for p in root.iter() for c in p}
    for e in root.iter():
        if e.tag not in _fmts and e.tag not in _children: continue
        n, d = e.get('name') or '', e.get('description') or ''
        if not (r.search(n) or r.search(d)): continue
        if e.tag in _children: n = f'{parents[e].get("name")}.{n}'
        res.append((e.tag, n, d if len(d)<=maxlen else d[:maxlen]+'...'))
    return res
