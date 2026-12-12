# Rich Text Writer

Two ways to write formatted Word documents:

## Web version — no installation

Open **`index.html`** — that's it. It runs in any modern browser (just
double-click the downloaded file, or serve it via GitHub Pages). Write in the
page, use the toolbar for fonts, sizes, bold/italic/underline/strikethrough,
text color, and alignment, then click **Save .docx** to download a genuine
Word file. Work is autosaved in your browser between visits.

No server, no dependencies, no internet needed: the `.docx` generator is
built in (a minimal ZIP writer + OOXML in vanilla JavaScript).

The web version creates new documents; to *open and edit* existing `.docx`
files, use the desktop version below.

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
