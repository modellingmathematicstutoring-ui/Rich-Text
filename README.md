# Rich Text Writer

A small writing site for formatted Word documents, plus a desktop version.

## Web version — no installation

Open **`index.html`** — that's the whole site, in one file. Double-click the
downloaded file, or serve it via GitHub Pages, and it runs in any modern
browser.

- **Sign in** with any username (plus an optional PIN to keep the profile
  private on shared computers). Each profile keeps its own documents.
- **Home page** shows every document as a card: title, word count, last
  edited, and a preview. Click to open.
- **Editor** with fonts, sizes, bold/italic/underline/strikethrough, text
  color, alignment, undo/redo, and clear formatting. Everything saves
  automatically as you type — nothing is lost when you close the tab.
- **Import .docx**: open an existing Word file on the home page and its text
  and formatting are loaded into a new document, so you can edit it without
  erasing anything.
- **Save .docx** downloads the current document as a real Word file.

No server, no dependencies, no internet needed: the `.docx` reader and writer
are built in (a minimal ZIP reader/writer + OOXML in vanilla JavaScript).

Note on sign-in: this is a browser-local profile, not a server account —
documents are stored in that browser (via localStorage), so they appear on
the same browser/computer you used. Real cross-device accounts would require
a backend server, which static hosting like GitHub Pages can't provide.

## Desktop version

A lightweight desktop editor for writing formatted Word (.docx) documents.
Built with Python's built-in Tkinter UI (no GUI framework to install) and
`python-docx` for reading and writing Word files.

## Features

- Font family and size pickers
- Bold, italic, underline, and strikethrough toggles
- Text color picker
- Left / center / right paragraph alignment
- Clear formatting (reset to defaults)
- Open, edit, and save `.docx` files produced by Word or Google Docs
- Undo/redo, word and character count, unsaved-changes prompt

## Run

```bash
pip install -r requirements.txt
python app.py
```

Requirements: Python 3.9+.

- **Windows / macOS**: Tkinter ships with the standard Python installer.
- **Linux (Debian/Ubuntu)**: install Tk first with `sudo apt install python3-tk`.

## Keyboard shortcuts

| Action           | Shortcut    |
| ---------------- | ----------- |
| Bold             | Ctrl+B      |
| Italic           | Ctrl+I      |
| Underline        | Ctrl+U      |
| Clear formatting | Ctrl+Space  |
| New / Open / Save| Ctrl+N/O/S  |
| Select all       | Ctrl+A      |
| Undo / Redo      | Ctrl+Z / Y  |

Formatting applies to the selected text, or — with nothing selected — to
everything you type next.

## Limitations

- Tables, images, headers/footers, and styles are not preserved when opening an
  existing document; its plain paragraphs and character formatting are.
- Full (justified) alignment is not offered because Tk's text widget does not
  support it.

## Tests

```bash
python -m unittest discover -s tests
```

The tests cover the document-model ⇄ `.docx` round trip (formatting, colors,
sizes, alignment, empty paragraphs).
