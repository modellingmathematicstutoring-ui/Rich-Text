"""Rich Doc Writer: a small desktop editor for formatted Word (.docx) documents.

Run with:  python app.py
"""

import os
import tkinter as tk
from tkinter import colorchooser, filedialog, font as tkfont, messagebox, ttk

from docx_io import docx_to_model, model_to_docx
from model import DEFAULT_FORMAT, new_document

DOCX_FILETYPES = [("Word document", "*.docx"), ("All files", "*.*")]


class RichDocWriter:
    def __init__(self, root):
        self.root = root
        self.path = None
        self.dirty = False
        self.typing_fmt = dict(DEFAULT_FORMAT)
        self.formats = {}
        self._fmt_by_key = {}
        self._status_lock = False

        root.title("Untitled — Rich Doc Writer")
        root.geometry("900x650")
        root.protocol("WM_DELETE_WINDOW", self.on_close)

        self._build_menu()
        self._build_toolbar()
        self._build_editor()
        self._build_statusbar()
        self._bind_keys()

        self._sync_buttons()
        self._update_status()

    # ---------- UI construction ----------

    def _build_menu(self):
        menu = tk.Menu(self.root)
        filemenu = tk.Menu(menu, tearoff=0)
        filemenu.add_command(label="New", accelerator="Ctrl+N", command=self.on_new)
        filemenu.add_command(label="Open…", accelerator="Ctrl+O", command=self.on_open)
        filemenu.add_command(label="Save", accelerator="Ctrl+S", command=self.on_save)
        filemenu.add_command(label="Save As…", command=self.on_save_as)
        filemenu.add_separator()
        filemenu.add_command(label="Exit", command=self.on_close)
        menu.add_cascade(label="File", menu=filemenu)

        editmenu = tk.Menu(menu, tearoff=0)
        editmenu.add_command(label="Undo", accelerator="Ctrl+Z", command=lambda: self.text.edit_undo())
        editmenu.add_command(label="Redo", accelerator="Ctrl+Y", command=lambda: self.text.edit_redo())
        editmenu.add_separator()
        editmenu.add_command(label="Select All", accelerator="Ctrl+A", command=self._select_all)
        editmenu.add_command(label="Clear formatting", accelerator="Ctrl+Space", command=self.clear_formatting)
        menu.add_cascade(label="Edit", menu=editmenu)
        self.root.config(menu=menu)

    def _build_toolbar(self):
        bar = ttk.Frame(self.root, padding=(6, 4))
        bar.pack(fill="x")

        self.family_var = tk.StringVar(value=DEFAULT_FORMAT["family"])
        families = sorted(set(tkfont.families()) | {DEFAULT_FORMAT["family"]})
        self.family_box = ttk.Combobox(bar, textvariable=self.family_var, values=families,
                                       width=22, state="readonly")
        self.family_box.pack(side="left", padx=(0, 4))
        self.family_box.bind("<<ComboboxSelected>>", lambda e: self.set_attr("family", self.family_var.get()))

        self.size_var = tk.StringVar(value=str(DEFAULT_FORMAT["size"]))
        self.size_box = ttk.Combobox(bar, textvariable=self.size_var,
                                     values=[str(s) for s in (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72)],
                                     width=4)
        self.size_box.pack(side="left", padx=(0, 8))
        self.size_box.bind("<<ComboboxSelected>>", lambda e: self._apply_size_entry())
        self.size_box.bind("<Return>", lambda e: self._apply_size_entry())

        self.buttons = {}
        for feature, label, style in (
            ("bold", "B", ("TkDefaultFont", 11, "bold")),
            ("italic", "I", ("TkDefaultFont", 11, "italic")),
            ("underline", "U", ("TkDefaultFont", 11, "underline")),
            ("strike", "S", ("TkDefaultFont", 11, "overstrike")),
        ):
            btn = tk.Button(bar, text=label, font=style, width=3, relief="raised",
                            command=lambda f=feature: self.toggle(f))
            btn.pack(side="left", padx=1)
            self.buttons[feature] = btn

        tk.Button(bar, text="Color…", relief="raised", command=self.pick_color).pack(side="left", padx=(8, 1))

        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)

        self.align_var = tk.StringVar(value="left")
        for align, label in (("left", "⯇"), ("center", "≡"), ("right", "⯈")):
            rb = tk.Radiobutton(bar, text=label, variable=self.align_var, value=align,
                                indicatoron=0, width=3, command=lambda a=align: self.set_align(a))
            rb.pack(side="left", padx=1)

        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        tk.Button(bar, text="Clear formatting", relief="raised",
                  command=self.clear_formatting).pack(side="left", padx=1)

    def _build_editor(self):
        frame = ttk.Frame(self.root)
        frame.pack(fill="both", expand=True)

        self.text = tk.Text(frame, wrap="word", undo=True, autoseparators=True, maxundo=-1,
                            font=(DEFAULT_FORMAT["family"], DEFAULT_FORMAT["size"]),
                            spacing1=2, spacing3=2)
        scroll = ttk.Scrollbar(frame, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.text.pack(side="left", fill="both", expand=True)

        for align in ("left", "center", "right"):
            self.text.tag_configure(f"align-{align}", justify=align)

        self.text.insert("1.0", "")
        self._apply_model(new_document())

        self.text.bind("<<Modified>>", self._on_modified, add=True)
        self.text.bind("<<Selection>>", lambda e: self._sync_buttons(), add=True)

    def _build_statusbar(self):
        self.status = ttk.Label(self.root, anchor="w", padding=(6, 2))
        self.status.pack(fill="x")

    # ---------- format tags ----------

    def ensure_tag(self, fmt):
        key = (fmt["family"], int(fmt["size"]), bool(fmt["bold"]), bool(fmt["italic"]),
               bool(fmt["underline"]), bool(fmt["strike"]), fmt["color"])
        if key in self._fmt_by_key:
            return self._fmt_by_key[key]
        name = f"fmt{len(self.formats)}"
        self.text.tag_configure(
            name,
            font=(fmt["family"], int(fmt["size"]),
                  "bold" if fmt["bold"] else "normal",
                  "italic" if fmt["italic"] else "roman"),
            underline=bool(fmt["underline"]),
            overstrike=bool(fmt["strike"]),
            foreground=fmt["color"],
        )
        self.formats[name] = dict(fmt, **{"size": int(fmt["size"]), "bold": bool(fmt["bold"]),
                                          "italic": bool(fmt["italic"]),
                                          "underline": bool(fmt["underline"]),
                                          "strike": bool(fmt["strike"])})
        self._fmt_by_key[key] = name
        return name

    def _apply_fmt_to_range(self, start, end, fmt):
        tag = self.ensure_tag(fmt)
        for t in self.formats:
            self.text.tag_remove(t, start, end)
        self.text.tag_add(tag, start, end)
        self._mark_dirty()

    def _fmt_at(self, index):
        for t in self.text.tag_names(index):
            if t in self.formats:
                return dict(self.formats[t])
        return dict(DEFAULT_FORMAT)

    def _iter_segments(self, start, end):
        if self.text.compare(start, ">", end):
            start, end = end, start
        s_line, s_col = (int(x) for x in self.text.index(start).split("."))
        e_line, e_col = (int(x) for x in self.text.index(end).split("."))
        for line in range(s_line, e_line + 1):
            line_len = len(self.text.get(f"{line}.0", f"{line}.0 lineend"))
            col = s_col if line == s_line else 0
            last = min(e_col, line_len) if line == e_line else line_len
            while col < last:
                fmt = self._fmt_at(f"{line}.{col}")
                seg_start = col
                while col < last and self._fmt_at(f"{line}.{col}") == fmt:
                    col += 1
                yield fmt, f"{line}.{seg_start}", f"{line}.{col}"

    def _has_selection(self):
        return bool(self.text.tag_ranges("sel"))

    def toggle(self, feature):
        if self._has_selection():
            for fmt, s, e in list(self._iter_segments("sel.first", "sel.last")):
                new = dict(fmt)
                new[feature] = not fmt[feature]
                self._apply_fmt_to_range(s, e, new)
        else:
            self.typing_fmt[feature] = not self.typing_fmt[feature]
        self._sync_buttons()

    def set_attr(self, feature, value):
        if feature == "size":
            try:
                value = max(4, min(400, int(value)))
            except (TypeError, ValueError):
                return
        if self._has_selection():
            for fmt, s, e in list(self._iter_segments("sel.first", "sel.last")):
                new = dict(fmt)
                new[feature] = value
                self._apply_fmt_to_range(s, e, new)
        else:
            self.typing_fmt[feature] = value
        self._sync_buttons()

    def pick_color(self):
        _, hexcolor = colorchooser.askcolor(color=self.typing_fmt["color"], parent=self.root)
        if hexcolor:
            self.set_attr("color", hexcolor)

    def clear_formatting(self):
        if self._has_selection():
            for _, s, e in list(self._iter_segments("sel.first", "sel.last")):
                self._apply_fmt_to_range(s, e, dict(DEFAULT_FORMAT))
        else:
            self.typing_fmt = dict(DEFAULT_FORMAT)
        self.family_var.set(DEFAULT_FORMAT["family"])
        self.size_var.set(str(DEFAULT_FORMAT["size"]))
        self._sync_buttons()

    def set_align(self, align):
        start_line = int(self.text.index("sel.first linestart").split(".")[0]) if self._has_selection() \
            else int(self.text.index("insert linestart").split(".")[0])
        end_line = int(self.text.index("sel.last linestart").split(".")[0]) if self._has_selection() else start_line
        for tag in ("align-left", "align-center", "align-right"):
            self.text.tag_remove(tag, f"{start_line}.0", f"{end_line + 1}.0")
        if align != "left":
            self.text.tag_add(f"align-{align}", f"{start_line}.0", f"{end_line + 1}.0")
        self.align_var.set(align)
        self._mark_dirty()

    # ---------- typing format ----------

    def _bind_keys(self):
        self.text.bind("<Key>", self._on_key, add=True)
        self.text.bind("<<Paste>>", self._on_paste, add=True)

        def override(widget_keysym, callback):
            self.text.bind(widget_keysym, lambda e: (callback(), "break")[1])

        override("<Control-b>", lambda: self.toggle("bold"))
        override("<Control-i>", lambda: self.toggle("italic"))
        override("<Control-u>", lambda: self.toggle("underline"))
        self.text.bind("<Control-s>", lambda e: (self.on_save(), "break")[1])
        self.text.bind("<Control-o>", lambda e: (self.on_open(), "break")[1])
        self.text.bind("<Control-n>", lambda e: (self.on_new(), "break")[1])
        self.text.bind("<Control-space>", lambda e: (self.clear_formatting(), "break")[1])

    CTRL_KEYS = {"b", "i", "u", "s", "o", "n", "a", "z", "y", "c", "v", "x", "f", "g"}

    def _on_key(self, event):
        if not event.char or event.char in "\n\r\t" or (event.state & 0x0004):
            return
        self.text.after_idle(self._tag_typed_char)

    def _tag_typed_char(self):
        if self._has_selection():
            return
        end = self.text.index("insert")
        start = self.text.index("insert -1c")
        char = self.text.get(start, end)
        if char and char != "\n":
            self._apply_fmt_to_range(start, end, dict(self.typing_fmt))
            self._sync_buttons()

    def _on_paste(self, _event):
        anchor = self.text.index("insert")
        self.text.after_idle(lambda: self._tag_pasted(anchor))

    def _tag_pasted(self, anchor):
        if self._has_selection() or not self.text.compare("insert", ">", anchor):
            return
        self._apply_fmt_to_range(anchor, "insert", dict(self.typing_fmt))

    def _apply_size_entry(self):
        self.set_attr("size", self.size_var.get())
        self.size_var.set(str(self.typing_fmt["size"]))

    def _sync_buttons(self):
        fmt = self._fmt_at("sel.first") if self._has_selection() else self.typing_fmt
        for feature, btn in self.buttons.items():
            btn.configure(relief="sunken" if fmt[feature] else "raised")
        if not self._has_selection():
            self.family_var.set(fmt["family"])
            self.size_var.set(str(fmt["size"]))

    # ---------- model <-> widget ----------

    def _extract_model(self):
        from model import Paragraph, Run

        paras = []
        last_line = int(self.text.index("end-1c").split(".")[0])
        for line in range(1, last_line + 1):
            line_text = self.text.get(f"{line}.0", f"{line}.0 lineend")
            align = "left"
            for t in self.text.tag_names(f"{line}.0"):
                if t.startswith("align-"):
                    align = t[len("align-"):]
            runs = []
            col = 1
            while col <= len(line_text):
                fmt = self._fmt_at(f"{line}.{col}")
                chars = []
                while col <= len(line_text) and self._fmt_at(f"{line}.{col}") == fmt:
                    chars.append(self.text.get(f"{line}.{col}"))
                    col += 1
                runs.append(Run("".join(chars), dict(fmt)))
            paras.append(Paragraph(align, runs))
        return paras

    def _apply_model(self, model):
        self.text.delete("1.0", "end")
        for name in list(self.formats):
            self.text.tag_delete(name)
        self.formats.clear()
        self._fmt_by_key.clear()
        for i, para in enumerate(model, start=1):
            for run in para.runs:
                if not run.text:
                    continue
                tag = self.ensure_tag(run.fmt)
                self.text.insert("end", run.text, (tag,))
            if para.align != "left":
                self.text.tag_add(f"align-{para.align}", f"{i}.0", f"{i}.0 lineend")
            if i < len(model):
                self.text.insert("end", "\n")
        self.text.edit_reset()
        self.text.edit_modified(False)

    # ---------- file actions ----------

    def _confirm_discard(self):
        if not self.dirty:
            return True
        answer = messagebox.askyesnocancel("Unsaved changes",
                                           "Save changes to the current document?", parent=self.root)
        if answer is None:
            return False
        if answer:
            return self.on_save()
        return True

    def on_new(self):
        if not self._confirm_discard():
            return
        self.path = None
        self._apply_model(new_document())
        self.typing_fmt = dict(DEFAULT_FORMAT)
        self.align_var.set("left")
        self._sync_buttons()
        self._update_status()
        self._set_title()

    def on_open(self):
        if not self._confirm_discard():
            return
        path = filedialog.askopenfilename(parent=self.root, filetypes=DOCX_FILETYPES)
        if not path:
            return
        try:
            self._apply_model(docx_to_model(path))
        except Exception as exc:
            messagebox.showerror("Open failed", f"Could not open {path}:\n{exc}", parent=self.root)
            return
        self.path = path
        self.dirty = False
        self._set_title()
        self._update_status()

    def on_save(self):
        if not self.path:
            return self.on_save_as()
        return self._save_to(self.path)

    def on_save_as(self):
        path = filedialog.asksaveasfilename(
            parent=self.root, defaultextension=".docx", filetypes=DOCX_FILETYPES,
            initialfile="Untitled.docx")
        if not path:
            return False
        return self._save_to(path)

    def _save_to(self, path):
        try:
            model_to_docx(self._extract_model(), path)
        except Exception as exc:
            messagebox.showerror("Save failed", f"Could not save to {path}:\n{exc}", parent=self.root)
            return False
        self.path = path
        self.dirty = False
        self._set_title()
        self._update_status()
        return True

    def on_close(self):
        if self._confirm_discard():
            self.root.destroy()

    # ---------- misc ----------

    def _select_all(self):
        self.text.tag_add("sel", "1.0", "end-1c")

    def _set_title(self):
        name = os.path.basename(self.path) if self.path else "Untitled"
        self.root.title(f"{name}{' *' if self.dirty else ''} — Rich Doc Writer")

    def _mark_dirty(self):
        self.dirty = True
        self._set_title()

    def _on_modified(self, _event):
        if self._status_lock:
            return
        self._status_lock = True
        try:
            self.text.edit_modified(False)
            self._mark_dirty()
            self._update_status()
        finally:
            self._status_lock = False

    def _update_status(self):
        content = self.text.get("1.0", "end-1c")
        words = len(content.split())
        chars = len(content)
        target = self.path or "Untitled"
        self.status.config(text=f"{target}   |   {words} words, {chars} characters")


def main():
    root = tk.Tk()
    RichDocWriter(root)
    root.mainloop()


if __name__ == "__main__":
    main()
