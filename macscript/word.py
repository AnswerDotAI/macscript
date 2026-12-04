"""Create, edit, export, screenshot, and drive dialogs in Microsoft Word on macOS through `appscript` and System Events.

`macscript.word` is not re-exported from `macscript`; import from it directly. Document calls default to `TIMEOUT` (15 seconds); System Events dialog queries default to `UI_TIMEOUT` (3 seconds).

```python
from macscript.word import *

doc = new_doc()
set_text(doc, 'Hello from Python!')
print(doc_text(doc))
doc = save_docx(doc, 'hello.docx')
close_doc(doc)
```

Screenshot helpers raise `ValueError` when no Microsoft Word window is on screen, Screen Recording permission is missing, or PNG writing fails; `sd` raises `KeyError` for unknown scripting names.
"""
# - order: 1
# - title: Microsoft Word

from functools import cache
from pathlib import Path
from appscript import app, k, mactypes
import Quartz, time
from Foundation import NSURL
from . import asvocab

__all__ = ['TIMEOUT', 'UI_TIMEOUT', 'new_doc', 'open_doc', 'set_text', 'doc_text', 'save_docx', 'save_pdf',
    'close_doc', 'word', 'win_pic', 'win_id', 'win2png', 'dlg_read', 'dlg_click', 'dismiss_dlgs', 'word_proc',
    'sd', 'sdfind']

TIMEOUT = 15    # default seconds for every AppleEvent; Word blocked on a modal is the failure this bounds
UI_TIMEOUT = 3  # System Events UI queries answer near-instantly or never; this bounds the never
SDEF = asvocab.sdef_path('word')


def _val(x):
    "Normalize Word return conventions: `missing value` to None, CR line endings to LF."
    if x == k.missing_value: return None
    if isinstance(x, str): return x.replace('\r', '\n')
    return x


"""## Documents

`save_docx` returns a fresh document reference because saving under a new path invalidates the previous Word document reference. `close_doc` discards unsaved changes unless `save=True`.
"""


def new_doc(timeout: int | None = None):
    "Create an empty Word document and return its reference."
    return word().make(new=k.document, timeout=timeout or TIMEOUT)


def open_doc(path: str | Path, timeout: int | None = None):
    "Open `path` in Microsoft Word and return the document reference."
    p = Path(path).expanduser().resolve()
    word().open(mactypes.Alias(str(p)), timeout=timeout or TIMEOUT)
    return word().documents[p.name]


def set_text(doc, text: str, timeout: int | None = None) -> None:
    "Replace `doc`'s body text."
    doc.text_object.content.set(text, timeout=timeout or TIMEOUT)


def doc_text(doc, timeout: int | None = None) -> str | None:
    "Return `doc`'s body text with CR line endings normalized to LF, or `None` if missing."
    return _val(doc.text_object.content.get(timeout=timeout or TIMEOUT))


def save_docx(doc, path: str | Path, timeout: int | None = None):
    "Save `doc` as `.docx` to `path` and return its fresh document reference."
    p = Path(path).expanduser().resolve()
    doc.save_as(file_name=str(p), file_format=k.format_document_default, timeout=timeout or TIMEOUT)
    return word().documents[p.name]


def save_pdf(doc, path: str | Path, timeout: int | None = None) -> Path:
    "Export `doc` as PDF to `path` and return the resolved `Path`."
    p = Path(path).expanduser().resolve()
    doc.save_as(file_name=str(p), file_format=k.format_PDF, timeout=timeout or TIMEOUT)
    return p


def close_doc(doc, save: bool = False, timeout: int | None = None) -> None:
    "Close `doc`, discarding unsaved changes unless `save=True`."
    doc.close(saving=k.yes if save else k.no, timeout=timeout or TIMEOUT)


@cache
def word():
    "Return the cached Microsoft Word `appscript` proxy (`terms='sdef'` is required for full Word terminology)."
    return app('Microsoft Word', terms='sdef')


"""## Screenshots

`win_pic` captures Word's frontmost document window on the current Space (including occluded windows) to a PNG file. Requires Screen Recording permission.
"""


def win_pic(path: str | Path) -> Path:
    "Capture Word's frontmost document window (occluded is fine) to a PNG at `path`."
    return win2png(win_id(), path)


def win_id() -> int:
    "Return the CGWindow ID of Microsoft Word's frontmost document window on the current Space."
    wins = Quartz.CGWindowListCopyWindowInfo(Quartz.kCGWindowListOptionOnScreenOnly|Quartz.kCGWindowListExcludeDesktopElements, Quartz.kCGNullWindowID)
    ids = [w['kCGWindowNumber'] for w in wins if w['kCGWindowOwnerName']=='Microsoft Word' and w['kCGWindowLayer']==0]
    if not ids: raise ValueError('No Microsoft Word window on screen')
    return ids[0]


def win2png(wid: int, path: str | Path) -> Path:
    "Capture the window with CGWindow ID `wid` (occluded is fine; off-Space windows are not capturable) to a PNG at `path`."
    # CGWindowListCreateImage is deprecated (successor: ScreenCaptureKit, async/delegate API) but works through macOS 26
    img = Quartz.CGWindowListCreateImage(Quartz.CGRectNull, Quartz.kCGWindowListOptionIncludingWindow, wid, Quartz.kCGWindowImageBoundsIgnoreFraming)
    if img is None or Quartz.CGImageGetWidth(img) <= 1: raise ValueError(f'could not capture window {wid} (gone, or Screen Recording not permitted)')
    p = Path(path).expanduser().resolve()
    dst = Quartz.CGImageDestinationCreateWithURL(NSURL.fileURLWithPath_(str(p)), 'public.png', 1, None)
    Quartz.CGImageDestinationAddImage(dst, img, None)
    if not Quartz.CGImageDestinationFinalize(dst): raise ValueError(f'could not write png to {p}')
    return p


"""## Dialogs

Dialog helpers talk to System Events so they still work while Word's own event queue is blocked by a modal dialog. Requires Accessibility permission.
"""


def dlg_read(timeout: int | None = None) -> tuple[list[str], str] | None:
    "Read the front modal dialog window as `(button_names, message_text)`, or `None` if no dialog is frontmost."
    to = timeout or UI_TIMEOUT
    wp = word_proc()
    names = wp.windows.name.get(timeout=to)
    if not names or names[0] not in ('', k.missing_value): return None
    w = wp.windows[1]
    btns = w.buttons.name.get(timeout=to)
    txt = '\n'.join(_val(t) for t in w.static_texts.value.get(timeout=to) if t and t != 'Microsoft Word')
    return btns, txt


def dlg_click(label: str, timeout: int | None = None) -> None:
    "Click button `label` on Word's front dialog window."
    word_proc().windows[1].buttons[label].click(timeout=timeout or UI_TIMEOUT)


def dismiss_dlgs(wait: float = 1) -> list[str]:
    "Poll up to `wait` seconds per chained dialog, dismissing Word's modal dialogs (clicking `OK`, else `No`, else the first button) and returning their message texts."
    msgs = []
    while True:
        end = time.time() + wait
        while not (d := dlg_read()) and time.time() < end: time.sleep(0.1)
        if not d: return msgs
        btns, txt = d
        msgs.append(txt)
        dlg_click('OK' if 'OK' in btns else 'No' if 'No' in btns else btns[0])


@cache
def word_proc():
    "Return the cached System Events proxy for Word's process, used for driving dialogs while Word's event queue is blocked."
    return app('System Events').processes['Microsoft Word']


"""## Word scripting dictionary

Word's `.sdef` dictionary is bundled, so you can search commands, classes, and enumerations without launching Word.
"""


def sd(name: str | None = None, pat: str | None = None) -> str:
    "Return Word scripting documentation (`sd()` lists suites; `sd(name, pat)` shows a command, class, record-type, enum, or suite)."
    return asvocab.sd('word', name, pat)


def sdfind(pat: str = '', kind: str | None = None, maxlen: int = 80) -> list[tuple[str, str, str]]:
    """Search Word's bundled `.sdef` scripting names and descriptions by regex, returning aligned `(kind, name, description)` rows.

    ```{python}
    assert 'save as' in str(sd('save_as'))
    assert any(name == 'save as' for _, name, _ in sdfind('save as'))
    ```
    """
    return asvocab.sdfind('word', pat, kind=kind, maxlen=maxlen)
