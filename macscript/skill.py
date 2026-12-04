"""Search macOS AppleScript `.sdef` dictionaries on any OS (`macscript.asvocab`) and automate macOS apps via `appscript` (`macscript.word`, macOS only).

notation: /why

### Vocabularies (`macscript.asvocab`, cross-platform, zero deps)

- bundled `.sdef.gz` dicts: XInclude-expanded (Word, Excel, PowerPoint, Finder, System Events, StandardAdditions, Safari, Notes, Mail, etc.); list all via `sdefs()` or `sd()`
- aliases: `word`/`Microsoft Word`, `xl`/`excel`, `ppt`/`powerpoint`, `se`/`System Events`, `osax`/`StandardAdditions`, `chrome`/`Google Chrome`
- navigate: `sd(app)` lists suites; `sd(app, suite[, pat])` lists terms; `sd(app, name[, pat])` shows command, class (merged `class-extension`s, `inherits`, `responds-to`), `record-type`, or enum (`_` and spaces interchangeable)
- large classes (Word `document` has >100 properties): filter with regex `pat` in `sd(app, name, pat)` rather than dumping everything
- search: `sdfind(app, pat, kind=None)` searches names and descriptions, returning aligned rows (`doc(sdfind)` for `kind` values)
- external `.sdef`: pass a `.sdef`/`.sdef.gz` `Path` or raw XML `str`/`bytes` directly as `app`
- naming: `.sdef` shows AppleScript names with spaces; `appscript` maps spaces to `_`

### Live macOS automation (macOS only)

- live inspection: `vocab(app_proxy, pat)` searches loaded `appscript` terminology; `props(ref, pat)` reads object properties
- Word (`doc(macscript.word)`): `word()` binds with `terms='sdef'`; `save_docx` returns a fresh doc ref    /saving under a new path invalidates the old Word ref
- dialogs & screenshots: dialog helpers use System Events so they work while Word is modal-blocked (Accessibility permission); screenshots capture occluded current-Space windows (Screen Recording permission)
- Linux safety: `macscript.asvocab` `.sdef` helpers and `macscript.skill` import without macOS deps; `macscript.word`, `vocab`, and `props` require macOS
"""

from .asvocab import sdefs, sdef_path, sd, sdfind, vocab, props

__all__ = ['sdefs', 'sdef_path', 'sd', 'sdfind', 'vocab', 'props']
