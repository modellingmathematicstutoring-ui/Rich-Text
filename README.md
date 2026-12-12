# Rich Text Writer

A small writing site for formatted Word documents, plus a desktop version.

## Web version — no installation

Open **`index.html`** — that's the whole site, in one file. Double-click the
downloaded file, or serve it via GitHub Pages, and it runs in any modern
browser.

- **Sign in** with an email and password — documents sync to your account and
  follow you to any device (Firebase, free tier). Until you configure it, or
  via "continue without an account", a local browser profile works instead.
- **Home page** shows every document as a card: title, word count, last
  edited, and a preview. Click to open.
- **Editor** with fonts (including **Nunito**), sizes, bold/italic/underline/
  strikethrough, text color, left/center/right/**justify** alignment, undo/redo,
  clear formatting, and a built-in **find** function (Ctrl+F). Everything saves
  automatically as you type — nothing is lost when you close the tab.
- **Tabs (pages)**: each document can have multiple pages, Google-Docs style.
  Add, rename (double-click a tab), and close pages; downloaded .docx files
  separate pages with real page breaks.
- **Import .docx**: open an existing Word file on the home page and its text
  and formatting are loaded into a new document, so you can edit it without
  erasing anything.
- **Save .docx** downloads the current document as a real Word file.

No server, no dependencies, no internet needed: the `.docx` reader and writer
are built in (a minimal ZIP reader/writer + OOXML in vanilla JavaScript).

Note on sign-in: cloud accounts use **Firebase** (email/password + Firestore).
To enable it, create a project at [console.firebase.google.com](https://console.firebase.google.com),
enable **Authentication → Email/Password** and a **Firestore** database, then
paste the project's web config values into `FIREBASE_CONFIG` at the top of the
script in `index.html`. Set Firestore rules so users can only touch their own
documents:

```
rules_version = '2';
service cloud.firestore {
  match /databases/{database}/documents {
    match /users/{uid}/docs/{docId} {
      allow read, write: if request.auth != null && request.auth.uid == uid;
    }
  }
}
```

Without a configured Firebase project the site falls back to browser-local
profiles (username + optional PIN, stored in localStorage).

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
