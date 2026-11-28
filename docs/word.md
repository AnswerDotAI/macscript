---
title: Microsoft Word
description: Create, edit, export, screenshot, and drive dialogs in Microsoft Word from Python
order: 1
module: macscript.word
---

`macscript.word` drives Microsoft Word on macOS through `appscript` and System Events. Document calls accept a `timeout` in seconds (default 15); dialog queries default to 3 seconds.

`macscript.word` is not re-exported from `macscript`; import from it directly:

```python
from macscript.word import *
```

## Documents

`save_docx()` returns a fresh document reference because saving under a new path invalidates the previous Word document reference. `close_doc()` discards unsaved changes unless `save=True`.

```python
doc = new_doc()
set_text(doc, 'Hello from Python!')
print(doc_text(doc))
doc = save_docx(doc, 'hello.docx')
close_doc(doc)
```

{{< doc new_doc >}}

{{< doc open_doc >}}

{{< doc set_text >}}

{{< doc doc_text >}}

{{< doc save_docx >}}

{{< doc save_pdf >}}

{{< doc close_doc >}}

{{< doc word >}}

## Screenshots

`win_pic()` captures Word's frontmost document window on the current Space (including occluded windows) to a PNG file. Requires Screen Recording permission.

{{< doc win_pic >}}

{{< doc win_id >}}

{{< doc win2png >}}

## Dialogs

Dialog helpers talk to System Events so they still work while Word's own event queue is blocked by a modal dialog. Requires Accessibility permission.

{{< doc dlg_read >}}

{{< doc dlg_click >}}

{{< doc dismiss_dlgs >}}

{{< doc word_proc >}}

## Word scripting dictionary

Word's `.sdef` dictionary is bundled, so you can search commands, classes, and enumerations without launching Word.

{{< doc sd >}}

{{< doc sdfind >}}
