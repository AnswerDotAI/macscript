---
title: Scripting Vocabulary
description: Inspect live appscript terminology and sdef XML documentation for any macOS application
order: 2
module: macscript.asvocab
---

`macscript.asvocab` inspects any scriptable macOS application via its live `appscript` terminology tables or its `.sdef` XML file. Import `appscript.app` and `macscript.asvocab` explicitly (top-level `macscript` does not re-export submodules):

```python
from appscript import app
from macscript.asvocab import *

finder = app('Finder')
vocab(finder, 'selection|window')
props(finder, 'name')
```

## Live terminology and properties

{{< doc vocab >}}

{{< doc props >}}

## SDEF documentation

Pass an explicit path to an application's `.sdef` file to read full type signatures and descriptions without launching the app.

{{< doc sd >}}

{{< doc sdfind >}}
