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
from importlib.resources import files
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
SDEF = files('macscript')/'word.sdef'


def _val(x):
    "Normalize Word return conventions: `missing value` to None, CR line endings to LF."
    if x == k.missing_value: return None
    if isinstance(x, str): return x.replace('\r', '\n')
    return x


"""## Documents

`save_docx` returns a fresh document reference because saving under a new path invalidates the previous Word document reference. `close_doc` discards unsaved changes unless `save=True`.
"""


def new_doc(
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
):                              # New Word document reference
    "Create an empty Word document and return its reference."
    return word().make(new=k.document, timeout=timeout or TIMEOUT)


def open_doc(
    path: str | Path,           # Path to a document file on disk
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
):                              # Opened Word document reference
    "Open `path` in Microsoft Word and return the document reference."
    p = Path(path).expanduser().resolve()
    word().open(mactypes.Alias(str(p)), timeout=timeout or TIMEOUT)
    return word().documents[p.name]


def set_text(
    doc,                        # Word document reference
    text: str,                  # Replacement body text
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
) -> None:
    "Replace `doc`'s body text."
    doc.text_object.content.set(text, timeout=timeout or TIMEOUT)


def doc_text(
    doc,                        # Word document reference
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
) -> str | None:                # Normalized body text (LF line endings), or `None` if missing
    "Return `doc`'s body text with CR line endings normalized to LF."
    return _val(doc.text_object.content.get(timeout=timeout or TIMEOUT))


def save_docx(
    doc,                        # Word document reference
    path: str | Path,           # Destination `.docx` path
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
):                              # Fresh Word document reference (prior reference becomes stale after rename)
    "Save `doc` as `.docx` to `path` and return its fresh document reference."
    p = Path(path).expanduser().resolve()
    doc.save_as(file_name=str(p), file_format=k.format_document_default, timeout=timeout or TIMEOUT)
    return word().documents[p.name]


def save_pdf(
    doc,                        # Word document reference
    path: str | Path,           # Destination `.pdf` path
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
) -> Path:                      # Resolved output PDF path
    "Export `doc` as PDF to `path` and return the resolved `Path`."
    p = Path(path).expanduser().resolve()
    doc.save_as(file_name=str(p), file_format=k.format_PDF, timeout=timeout or TIMEOUT)
    return p


def close_doc(
    doc,                        # Word document reference
    save: bool = False,         # Save pending changes before closing?
    timeout: int | None = None, # AppleEvent timeout in seconds (defaults to `TIMEOUT`)
) -> None:
    "Close `doc`, discarding unsaved changes unless `save=True`."
    doc.close(saving=k.yes if save else k.no, timeout=timeout or TIMEOUT)


@cache
def word(): # Cached `appscript` proxy for Microsoft Word
    "Return the cached Microsoft Word `appscript` proxy (`terms='sdef'` is required for full Word terminology)."
    return app('Microsoft Word', terms='sdef')


"""## Screenshots

`win_pic` captures Word's frontmost document window on the current Space (including occluded windows) to a PNG file. Requires Screen Recording permission.
"""


def win_pic(
    path: str | Path, # Output PNG path
) -> Path:            # Resolved output PNG path
    "Capture Word's frontmost document window (occluded is fine) to a PNG at `path`."
    return win2png(win_id(), path)


def win_id() -> int: # CGWindow ID of Word's frontmost document window on the current Space
    "Return the CGWindow ID of Microsoft Word's frontmost document window on the current Space."
    wins = Quartz.CGWindowListCopyWindowInfo(Quartz.kCGWindowListOptionOnScreenOnly|Quartz.kCGWindowListExcludeDesktopElements, Quartz.kCGNullWindowID)
    ids = [w['kCGWindowNumber'] for w in wins if w['kCGWindowOwnerName']=='Microsoft Word' and w['kCGWindowLayer']==0]
    if not ids: raise ValueError('No Microsoft Word window on screen')
    return ids[0]


def win2png(
    wid: int,         # CGWindow ID from `win_id`
    path: str | Path, # Output PNG path
) -> Path:            # Resolved output PNG path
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


def dlg_read(
    timeout: int | None = None, # System Events timeout in seconds (defaults to `UI_TIMEOUT`)
) -> tuple[list[str], str] | None: # `(button_names, message_text)`, or `None` when the front window is not a dialog
    "Read the front modal dialog window as `(button_names, message_text)`, or `None` if no dialog is frontmost."
    to = timeout or UI_TIMEOUT
    wp = word_proc()
    names = wp.windows.name.get(timeout=to)
    if not names or names[0] not in ('', k.missing_value): return None
    w = wp.windows[1]
    btns = w.buttons.name.get(timeout=to)
    txt = '\n'.join(_val(t) for t in w.static_texts.value.get(timeout=to) if t and t != 'Microsoft Word')
    return btns, txt


def dlg_click(
    label: str,                 # Button label to click on the front dialog window
    timeout: int | None = None, # System Events timeout in seconds (defaults to `UI_TIMEOUT`)
) -> None:
    "Click button `label` on Word's front dialog window."
    word_proc().windows[1].buttons[label].click(timeout=timeout or UI_TIMEOUT)


def dismiss_dlgs(
    wait: float = 1, # Seconds to poll for each chained dialog
) -> list[str]:      # Message texts from each dismissed dialog
    "Dismiss Word's modal dialogs (clicking `OK`, else `No`, else the first button) and return their message texts."
    msgs = []
    while True:
        end = time.time() + wait
        while not (d := dlg_read()) and time.time() < end: time.sleep(0.1)
        if not d: return msgs
        btns, txt = d
        msgs.append(txt)
        dlg_click('OK' if 'OK' in btns else 'No' if 'No' in btns else btns[0])


@cache
def word_proc(): # Cached System Events process proxy for Microsoft Word
    "Return the cached System Events proxy for Word's process, used for driving dialogs while Word's event queue is blocked."
    return app('System Events').processes['Microsoft Word']


"""## Word scripting dictionary

Word's `.sdef` dictionary is bundled, so you can search commands, classes, and enumerations without launching Word.
"""


def sd(
    name: str, # Word command, class, or enumeration name (underscore and space spellings both work)
) -> str:      # Pretty-printed scripting documentation
    "Return full scripting documentation for a Word command, class, or enumeration."
    return asvocab.sd(name, SDEF)


def sdfind(
    pat: str,         # Case-insensitive regex matched against Word scripting names and descriptions
    maxlen: int = 80, # Truncate descriptions past this many characters
) -> list[tuple[str, str, str]]: # `(kind, name, description)` rows
    """Search Word's bundled `.sdef` scripting names and descriptions by regex.

    ```{python}
    assert 'save as' in str(sd('save_as'))
    assert any(name == 'save as' for _, name, _ in sdfind('save as'))
    ```
    """
    return asvocab.sdfind(pat, SDEF, maxlen)
