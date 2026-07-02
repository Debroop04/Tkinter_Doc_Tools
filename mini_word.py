"""
Mini Word - A simple .docx reader/editor
------------------------------------------
Open, read, edit (bold/italic/underline, alignment, spellcheck), and save
.docx files using a styled tkinter Text widget.

Requirements:
    pip install python-docx pyspellchecker

Run:
    python mini_word.py
"""

import re
import tkinter as tk
from tkinter import filedialog, messagebox, font as tkfont
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from spellchecker import SpellChecker

APP_BG = "#f5f6f8"
TOOLBAR_BG = "#ffffff"
ACCENT = "#5a9bd5"
PAGE_BG = "#ffffff"
PAGE_BORDER = "#d9dadd"

ALIGN_MAP = {
    "align_left": WD_ALIGN_PARAGRAPH.LEFT,
    "align_center": WD_ALIGN_PARAGRAPH.CENTER,
    "align_right": WD_ALIGN_PARAGRAPH.RIGHT,
}

DEFAULT_FONT_FAMILY = "Georgia"


class MiniWord(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self._show_splash()
        self.deiconify()
        self.iconbitmap(r"C:\Excelviewer\icon_word.ico")

        self.title("Mini Word - Untitled")
        self.geometry("950x700")
        self.configure(bg=APP_BG)

        self.filepath = None
        self.spell = SpellChecker()
        self._spellcheck_job = None

        self._build_toolbar()
        self._build_editor()
        self._build_statusbar()

        self.bind_all("<Control-o>", lambda e: self.open_file())
        self.bind_all("<Control-s>", lambda e: self.save_file())
        self.bind_all("<Control-b>", lambda e: self.toggle_tag("bold"))
        self.bind_all("<Control-i>", lambda e: self.toggle_tag("italic"))
        self.bind_all("<Control-u>", lambda e: self.toggle_tag("underline"))


    def _show_splash(self):
        splash = tk.Toplevel(self)
        splash.overrideredirect(True)
        w, h = 420, 260
        splash.geometry(f"{w}x{h}")

        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = (screen_w - w) // 2
        y = (screen_h - h) // 2
        splash.geometry(f"{w}x{h}+{x}+{y}")

        splash.configure(bg="white")
        label = tk.Label(
            splash, text="MiniWord©", font=("Georgia", 30, "bold"),
            fg=ACCENT, bg="white",
        )
        label.pack(expand=True)

        splash.update()
        splash.after(1600, splash.destroy)
        self.wait_window(splash)


    def _build_toolbar(self):
        bar = tk.Frame(self, bg=TOOLBAR_BG, bd=0, highlightthickness=1, highlightbackground="#e0e0e0")
        bar.pack(side=tk.TOP, fill=tk.X)

        pad = {"padx": 4, "pady": 8}

        def make_btn(text, command, **kwargs):
            return tk.Button(
                bar, text=text, command=command, relief=tk.FLAT,
                bg=TOOLBAR_BG, activebackground="#eef3fa",
                fg="#333", bd=0, padx=10, pady=4, cursor="hand2",
                **kwargs,
            )

        make_btn("📂 Open", self.open_file).pack(side=tk.LEFT, **pad)
        make_btn("💾 Save", self.save_file).pack(side=tk.LEFT, **pad)

        sep = tk.Frame(bar, bg="#e0e0e0", width=1)
        sep.pack(side=tk.LEFT, fill=tk.Y, pady=10, padx=6)

        make_btn("B", lambda: self.toggle_tag("bold"), font=("Georgia", 11, "bold")).pack(side=tk.LEFT, **pad)
        make_btn("I", lambda: self.toggle_tag("italic"), font=("Georgia", 11, "italic")).pack(side=tk.LEFT, **pad)
        make_btn("U", lambda: self.toggle_tag("underline"), font=("Georgia", 11, "underline")).pack(side=tk.LEFT, **pad)

        sep2 = tk.Frame(bar, bg="#e0e0e0", width=1)
        sep2.pack(side=tk.LEFT, fill=tk.Y, pady=10, padx=6)

        make_btn("⯇", lambda: self.set_alignment("left")).pack(side=tk.LEFT, **pad)
        make_btn("≡", lambda: self.set_alignment("center")).pack(side=tk.LEFT, **pad)
        make_btn("⯈", lambda: self.set_alignment("right")).pack(side=tk.LEFT, **pad)

        sep3 = tk.Frame(bar, bg="#e0e0e0", width=1)
        sep3.pack(side=tk.LEFT, fill=tk.Y, pady=10, padx=6)

        self.font_family_var = tk.StringVar(value=DEFAULT_FONT_FAMILY)
        installed_fonts = sorted(set(tkfont.families()))
        font_menu = tk.OptionMenu(bar, self.font_family_var, *installed_fonts, command=self.apply_font_family)
        font_menu.config(relief=tk.FLAT, bg="#f0f0f0", highlightthickness=0, width=18)
        font_menu.pack(side=tk.LEFT, padx=6, pady=8)

        self.font_size_var = tk.StringVar(value="12")
        size_box = tk.Spinbox(
            bar, from_=8, to=72, width=4, textvariable=self.font_size_var,
            command=self.apply_font_size, relief=tk.FLAT, bg="#f0f0f0",
        )
        size_box.pack(side=tk.LEFT, padx=6, pady=8)

        self.path_label = tk.Label(bar, text="No file open", fg="#999", bg=TOOLBAR_BG)
        self.path_label.pack(side=tk.RIGHT, padx=12)

    def _build_editor(self):
        # Outer area gives the "page on a desk" look
        outer = tk.Frame(self, bg=APP_BG)
        outer.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=40, pady=20)

        page = tk.Frame(outer, bg=PAGE_BG, highlightthickness=1, highlightbackground=PAGE_BORDER)
        page.pack(fill=tk.BOTH, expand=True)

        self.base_font = tkfont.Font(family="Georgia", size=12)

        self.text = tk.Text(
            page, wrap="word", undo=True, font=self.base_font,
            bg=PAGE_BG, fg="#222", relief=tk.FLAT,
            padx=60, pady=40, insertbackground=ACCENT,
            spacing1=2, spacing3=4,
        )
        self.text.pack(fill=tk.BOTH, expand=True)

        
        self.text.tag_configure("bold", font=("Georgia", 12, "bold"))
        self.text.tag_configure("italic", font=("Georgia", 12, "italic"))
        self.text.tag_configure("underline", underline=True)
        self.text.tag_configure("misspelled", underline=True, foreground="#e03131")

    
        self.text.tag_configure("align_left", justify="left")
        self.text.tag_configure("align_center", justify="center")
        self.text.tag_configure("align_right", justify="right")

        self.text.bind("<KeyRelease>", self._on_key_release)

    def _build_statusbar(self):
        bar = tk.Frame(self, bg="#eceef1", height=24)
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        self.status_label = tk.Label(bar, text="Ready", bg="#eceef1", fg="#888", anchor="w")
        self.status_label.pack(side=tk.LEFT, padx=10)



    def _on_key_release(self, event=None):
        # Debounce: cancel any pending check and schedule a new one shortly after typing pauses
        if self._spellcheck_job is not None:
            self.after_cancel(self._spellcheck_job)
        self._spellcheck_job = self.after(600, self.run_spellcheck)

    def run_spellcheck(self):
        self.text.tag_remove("misspelled", "1.0", tk.END)
        content = self.text.get("1.0", tk.END)

        for match in re.finditer(r"[A-Za-z']+", content):
            word = match.group()
            clean_word = word.strip("'")
            if not clean_word:
                continue
            if clean_word.lower() not in self.spell:
                start = f"1.0+{match.start()}c"
                end = f"1.0+{match.end()}c"
                self.text.tag_add("misspelled", start, end)



    def toggle_tag(self, tag_name):
        try:
            start, end = self.text.tag_ranges("sel")[:2]
        except (ValueError, IndexError):
            return  # nothing selected

        if tag_name == "underline":
            current_tags = self.text.tag_names(start)
            if "underline" in current_tags:
                self.text.tag_remove("underline", start, end)
            else:
                self.text.tag_add("underline", start, end)
            return

    
        _, _, bold, italic = self._current_format_at(start)
        if tag_name == "bold":
            self._apply_combined_format(start, end, bold=not bold)
        elif tag_name == "italic":
            self._apply_combined_format(start, end, italic=not italic)

    def _font_tag_name(self, family, size, bold, italic):
        safe_family = family.replace(" ", "_")
        weight = "bold" if bold else "normal"
        slant = "italic" if italic else "roman"
        tag_name = f"fnt_{size}_{weight}_{slant}_{safe_family}"
        if tag_name not in self.text.tag_names():
            self.text.tag_configure(tag_name, font=(family, size, weight, slant))
        return tag_name

    def _current_format_at(self, index):
        """Look at tags already on a character to figure out its family/size/bold/italic."""
        tags = self.text.tag_names(index)
        family, size = DEFAULT_FONT_FAMILY, int(self.font_size_var.get() or 12)
        bold = "bold" in tags
        italic = "italic" in tags
        for t in tags:
            if t.startswith("fnt_"):
                rest = t[len("fnt_"):]
                size_str, weight, slant, safe_family = rest.split("_", 3)
                size = int(size_str)
                bold = weight == "bold"
                italic = slant == "italic"
                family = safe_family.replace("_", " ")
        return family, size, bold, italic

    def _apply_combined_format(self, start, end, **overrides):
        family, size, bold, italic = self._current_format_at(start)
        family = overrides.get("family", family)
        size = overrides.get("size", size)
        bold = overrides.get("bold", bold)
        italic = overrides.get("italic", italic)


        for tag in list(self.text.tag_names()):
            if tag in ("bold", "italic") or tag.startswith("fnt_") or tag.startswith("size_"):
                self.text.tag_remove(tag, start, end)

        tag_name = self._font_tag_name(family, size, bold, italic)
        self.text.tag_add(tag_name, start, end)

    def apply_font_family(self, family):
        try:
            start, end = self.text.tag_ranges("sel")[:2]
        except (ValueError, IndexError):
            return  # nothing selected
        self._apply_combined_format(start, end, family=family)

    def apply_font_size(self):
        try:
            size = int(self.font_size_var.get())
        except ValueError:
            return
        try:
            start, end = self.text.tag_ranges("sel")[:2]
        except (ValueError, IndexError):
            return
        self._apply_combined_format(start, end, size=size)

    def set_alignment(self, align):
        try:
            start, end = self.text.tag_ranges("sel")[:2]
        except (ValueError, IndexError):
            # No selection — apply to the current line the cursor is on
            start = self.text.index("insert linestart")
            end = self.text.index("insert lineend")

        first_line = int(str(start).split(".")[0])
        last_line = int(str(end).split(".")[0])

        for line_num in range(first_line, last_line + 1):
            line_start = f"{line_num}.0"
            line_end = f"{line_num}.end"
            for tag in ("align_left", "align_center", "align_right"):
                self.text.tag_remove(tag, line_start, line_end)
            self.text.tag_add(f"align_{align}", line_start, line_end)



    def open_file(self):
        path = filedialog.askopenfilename(filetypes=[("Word documents", "*.docx"), ("All files", "*.*")])
        if not path:
            return
        try:
            document = docx.Document(path)
        except Exception as e:
            messagebox.showerror("Error opening file", str(e))
            return

        self.text.delete("1.0", tk.END)
        for tag in self.text.tag_names():
            if tag != "sel":
                self.text.tag_remove(tag, "1.0", tk.END)

        align_reverse = {
            WD_ALIGN_PARAGRAPH.CENTER: "align_center",
            WD_ALIGN_PARAGRAPH.RIGHT: "align_right",
            WD_ALIGN_PARAGRAPH.LEFT: "align_left",
        }

        for para in document.paragraphs:
            line_start_index = self.text.index(tk.END + "-1c")
            for run in para.runs:
                start_index = self.text.index(tk.END + "-1c")
                self.text.insert(tk.END, run.text)
                end_index = self.text.index(tk.END + "-1c")

                family = run.font.name or DEFAULT_FONT_FAMILY
                size = int(run.font.size.pt) if run.font.size else 12
                bold = bool(run.bold)
                italic = bool(run.italic)

                tag_name = self._font_tag_name(family, size, bold, italic)
                self.text.tag_add(tag_name, start_index, end_index)

                if run.underline:
                    self.text.tag_add("underline", start_index, end_index)

            line_end_index = self.text.index(tk.END + "-1c")
            align_tag = align_reverse.get(para.alignment, "align_left")
            self.text.tag_add(align_tag, line_start_index, line_end_index)

            self.text.insert(tk.END, "\n")

        self.filepath = path
        self.title(f"Mini Word - {path}")
        self.path_label.config(text=path)
        self.status_label.config(text="Opened successfully")
        self.run_spellcheck()

    def save_file(self):
        if not self.filepath:
            self.save_file_as()
            return
        self._write_docx(self.filepath)

    def save_file_as(self):
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word documents", "*.docx")])
        if not path:
            return
        self.filepath = path
        self.title(f"Mini Word - {path}")
        self.path_label.config(text=path)
        self._write_docx(path)

    def _write_docx(self, path):
        document = docx.Document()

        content = self.text.get("1.0", tk.END)
        lines = content.split("\n")

        char_index = 0
        for line_num, line in enumerate(lines, start=1):
            para = document.add_paragraph()


            line_tags = self.text.tag_names(f"{line_num}.0")
            for tag_name, wd_align in ALIGN_MAP.items():
                if tag_name in line_tags:
                    para.alignment = wd_align
                    break

            for ch in line:
                char_pos = f"1.0+{char_index}c"
                tags = self.text.tag_names(char_pos)
                family, size, bold, italic = self._current_format_at(char_pos)

                run = para.add_run(ch)
                run.bold = bold
                run.italic = italic
                run.underline = "underline" in tags
                run.font.name = family
                run.font.size = docx.shared.Pt(size)
                char_index += 1
            char_index += 1  # account for the newline

        try:
            document.save(path)
            self.status_label.config(text=f"Saved to {path}")
            messagebox.showinfo("Saved", f"Saved to {path}")
        except Exception as e:
            messagebox.showerror("Error saving file", str(e))


if __name__ == "__main__":
    app = MiniWord()
    app.mainloop()