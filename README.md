# Word Document Merger

A small macOS desktop app for combining `.docx` Word documents into a single file, in an order you control.

![The Word Document Merger window, showing seven numbered chapter files queued for merging](docs/screenshot.png)

*Rendered from this codebase; on macOS the app uses the system typeface and a standard window frame.*

## Contents

- [What it does](#what-it-does)
- [Start the app](#start-the-app)
- [Use it](#use-it)
- [How ordering works](#how-ordering-works)
- [What is preserved](#what-is-preserved)
- [Safety](#safety)
- [Troubleshooting](#troubleshooting)
- [Project layout](#project-layout)
- [Run the tests](#run-the-tests)

## What it does

Word has no comfortable way to stitch a set of chapter files into one document. This app takes a list of `.docx` files, lets you arrange them, and writes a single merged document — keeping styles, tables, lists, images, headers and footers rather than pasting plain text.

## Start the app

Double-click **Launch Word Merger.command**.

The first launch creates a private Python environment in `.venv` and installs the two document libraries; later launches start directly. The launcher picks a Python with Tk 8.6 or newer and avoids Apple's legacy Tk 8.5, which can produce an empty dark window on recent macOS versions. If an older environment is found, it is rebuilt automatically.

If macOS blocks the launcher on first use, Control-click it, choose **Open**, then confirm.

## Use it

1. Choose **Add files…** or **Add folder…**. New documents arrive sorted by name.
2. Arrange them. Drag a row, or select rows and use **Move up** / **Move down**.
3. Remove anything you don't want: select the row and choose **Remove**, or press Delete.
4. Set the output path with **Choose…**, or edit the box directly.
5. Leave **Start each document on a new page** ticked unless you want the documents to run on continuously.
6. Choose **Merge documents** and check the confirmation, which lists the documents in the exact order they will be combined.

![The confirmation dialog listing the merge order before anything is written](docs/screenshot-confirm.png)

When it finishes, **Show in Finder** reveals the merged file.

## How ordering works

The numbered rows on screen *are* the merge list. Documents are combined from top to bottom, and a document that is not on the list is never included — the confirmation dialog exists so you can verify both of those before anything is written.

Two details make that reliable:

- **Numbers sort by value, not by text.** `2. Abstract` comes before `10. Discussion`. Plain alphabetical sorting compares one character at a time and puts `10` first, which quietly scrambles numbered chapter sets.
- **A click cannot reorder the list.** Dragging only begins once the pointer has genuinely moved, so the small movement in an ordinary click leaves the order alone. Clicking blank space below the last row does not grab a document, and Shift- or Command-click is left alone for selecting.

The status line reports every change — what was added, what was removed, and where a dragged document landed. If you choose **Remove** with nothing selected, it says so rather than doing nothing silently.

## What is preserved

The first document is the foundation. Its page setup, headers, footers and styles apply to the merged result, so put the document with your preferred template first.

From every document, the merger copies related Word package parts rather than concatenating text: styles, numbered and bulleted lists, tables, images, footnotes and diagrams all survive. Where two documents define a style with the same name, the first document's definition wins.

Word's format sets some limits. A document with several sections keeps its own section properties for all but its last section; the last one gives way to the master document's page setup.

## Safety

- Source files are never opened for writing, so the originals cannot be damaged.
- Output is written to a temporary file in the destination folder and moved into place only once it is complete, so an error cannot leave a half-written document behind.
- An existing file of the same name is replaced only after you confirm.
- Word's own lock files (`~$…`) are ignored when adding documents, and refused if one reaches the merge.

## Troubleshooting

**The launcher says it needs Python with Tk 8.6.** Install a current Python from python.org or Homebrew, then run the launcher again.

**A `.doc` file will not add.** Only the modern `.docx` format is supported. Open the file in Word and save it as `.docx` first.

**"Close Word and remove its temporary file from the list."** A `~$…` file was picked up. Close the document in Word and add the real file.

**The merged document has odd page setup.** Page setup comes from the first document in the list. Move the document with the layout you want to the top.

**The window opens empty or dark.** That is Apple's legacy Tk 8.5. Delete the `.venv` folder and run the launcher again, which rebuilds it against a newer runtime.

## Project layout

```
app.py                        Window, document list, ordering and drag behaviour
merge_engine.py               Merging, validation and natural-order sorting
tests/test_merge_engine.py    Merge order, content preservation, validation
tests/test_list_behaviour.py  Sorting, dragging and removal in the document list
Launch Word Merger.command    macOS launcher; builds .venv on first run
requirements.txt              Pinned document libraries
docs/                         README images
```

`merge_engine.py` has no interface code and can be imported from another Python program:

```python
from merge_engine import merge_documents

merge_documents(["1. Intro.docx", "2. Method.docx"], "Combined.docx", page_breaks=True)
```

## Run the tests

From this directory:

```sh
.venv/bin/python -m unittest discover -s tests -v
```

The list tests replace the list widget with a stub, so they run without opening a window. They skip automatically on a Python built without Tk.
