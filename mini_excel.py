"""
Mini Excel - A simple spreadsheet viewer/editor
------------------------------------------------
Open, view, edit, and save .xlsx files using a grid UI.

Requirements:
    pip install openpyxl

Run:
    python mini_excel.py
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import tkinter.font as tkfont
from tkinter import colorchooser
import openpyxl
from openpyxl.styles import Font as XLFont
from openpyxl.utils import get_column_letter

MAX_ROWS = 200   
MAX_COLS = 26    


class MiniExcel(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()  
        self._show_splash()
        self.deiconify()
        self.title("Mini Excel - Untitled")
        self.geometry("1000x600")

        self.filepath = None
        self.workbook = None
        self.active_sheet_name = None
        self.entries = {}  
        self.fonts = {}    
        self.current_cell = None  
        self.cell_colors = {}  

        self._build_menu()
        self._build_toolbar()
        self._build_sheet_tabs()
        self._build_grid_area()

        # Start with a blank sheet
        self.workbook = openpyxl.Workbook()
        self.active_sheet_name = self.workbook.active.title
        self._refresh_sheet_tabs()
        self._render_sheet()

    def _show_splash(self):
        splash = tk.Toplevel(self)
        splash.overrideredirect(True)  
        splash.geometry("800x450")

    # Center it on screen
        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = (screen_w - 800) // 2
        y = (screen_h - 450) // 2
        splash.geometry(f"800x450+{x}+{y}")

        splash.configure(bg="white")

        label = tk.Label( splash,text="MiniExcel©",font=("Arial", 28, "bold"),fg="#5a9bd5",bg="white",)
        label.pack(expand=True)

        splash.update()                       
        splash.after(1800, splash.destroy)     
        self.wait_window(splash)  
    # ---------- UI BUILDING ----------

    def _build_menu(self):
        menubar = tk.Menu(self)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Open...", command=self.open_file, accelerator="Ctrl+O")
        file_menu.add_command(label="Save", command=self.save_file, accelerator="Ctrl+S")
        file_menu.add_command(label="Save As...", command=self.save_file_as)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.quit)
        menubar.add_cascade(label="File", menu=file_menu)

        sheet_menu = tk.Menu(menubar, tearoff=0)
        sheet_menu.add_command(label="Add Sheet", command=self.add_sheet)
        sheet_menu.add_command(label="Rename Sheet", command=self.rename_sheet)
        sheet_menu.add_command(label="Delete Sheet", command=self.delete_sheet)
        menubar.add_cascade(label="Sheet", menu=sheet_menu)

        self.config(menu=menubar)

        self.bind_all("<Control-o>", lambda e: self.open_file())
        self.bind_all("<Control-s>", lambda e: self.save_file())

    def _build_toolbar(self):
        bar = tk.Frame(self, bd=1, relief=tk.RAISED)
        bar.pack(side=tk.TOP, fill=tk.X)

        tk.Button(bar, text="Open", command=self.open_file).pack(side=tk.LEFT, padx=2, pady=2)
        tk.Button(bar, text="Save", command=self.save_file).pack(side=tk.LEFT, padx=2, pady=2)
        tk.Button(bar, text="Add Row", command=self.add_row).pack(side=tk.LEFT, padx=2, pady=2)
        tk.Button(bar, text="Add Col", command=self.add_col).pack(side=tk.LEFT, padx=2, pady=2)

        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=4, pady=2)

        tk.Button(
            bar, text="B", font=("Arial", 10, "bold"), width=3, command=self.toggle_bold
        ).pack(side=tk.LEFT, padx=1, pady=2)
        tk.Button(
            bar, text="I", font=("Arial", 10, "italic"), width=3, command=self.toggle_italic
        ).pack(side=tk.LEFT, padx=1, pady=2)
        tk.Button(
            bar, text="U", font=("Arial", 10, "underline"), width=3, command=self.toggle_underline
        ).pack(side=tk.LEFT, padx=1, pady=2)
        tk.Button(bar, text="A", fg="red", width=3, command=self.choose_font_color).pack(side=tk.LEFT, padx=1, pady=2)

        self.path_label = tk.Label(bar, text="No file open", fg="gray")
        self.path_label.pack(side=tk.RIGHT, padx=8)

    def _build_sheet_tabs(self):
        self.tabs_frame = tk.Frame(self)
        self.tabs_frame.pack(side=tk.TOP, fill=tk.X)

    def _build_grid_area(self):
        container = tk.Frame(self)
        container.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(container)
        vbar = tk.Scrollbar(container, orient=tk.VERTICAL, command=self.canvas.yview)
        hbar = tk.Scrollbar(container, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)

        vbar.pack(side=tk.RIGHT, fill=tk.Y)
        hbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.grid_frame = tk.Frame(self.canvas)
        self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        self.grid_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )

    # ---------- FILE OPS ----------

    def open_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            self.workbook = openpyxl.load_workbook(path)
        except Exception as e:
            messagebox.showerror("Error opening file", str(e))
            return

        self.filepath = path
        self.active_sheet_name = self.workbook.sheetnames[0]
        self.title(f"Mini Excel - {path}")
        self.path_label.config(text=path)
        self._refresh_sheet_tabs()
        self._render_sheet()

    def save_file(self):
        if not self.filepath:
            self.save_file_as()
            return
        self._commit_entries_to_workbook()
        try:
            self.workbook.save(self.filepath)
            messagebox.showinfo("Saved", f"Saved to {self.filepath}")
        except Exception as e:
            messagebox.showerror("Error saving file", str(e))

    def save_file_as(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not path:
            return
        self.filepath = path
        self.title(f"Mini Excel - {path}")
        self.path_label.config(text=path)
        self.save_file()


    def _refresh_sheet_tabs(self):
        for widget in self.tabs_frame.winfo_children():
            widget.destroy()

        for name in self.workbook.sheetnames:
            style = {"relief": tk.SUNKEN} if name == self.active_sheet_name else {"relief": tk.RAISED}
            btn = tk.Button(
                self.tabs_frame, text=name, command=lambda n=name: self.switch_sheet(n), **style
            )
            btn.pack(side=tk.LEFT, padx=1, pady=2)

    def switch_sheet(self, name):
        self._commit_entries_to_workbook()
        self.active_sheet_name = name
        self._refresh_sheet_tabs()
        self._render_sheet()

    def add_sheet(self):
        self._commit_entries_to_workbook()
        new_name = f"Sheet{len(self.workbook.sheetnames) + 1}"
        self.workbook.create_sheet(new_name)
        self.active_sheet_name = new_name
        self._refresh_sheet_tabs()
        self._render_sheet()

    def rename_sheet(self):
        ws = self.workbook[self.active_sheet_name]
        new_name = tk.simpledialog.askstring("Rename Sheet", "New sheet name:", initialvalue=ws.title)
        if new_name:
            ws.title = new_name
            self.active_sheet_name = new_name
            self._refresh_sheet_tabs()

    def delete_sheet(self):
        if len(self.workbook.sheetnames) <= 1:
            messagebox.showwarning("Cannot delete", "Workbook must have at least one sheet.")
            return
        if messagebox.askyesno("Delete Sheet", f"Delete '{self.active_sheet_name}'?"):
            del self.workbook[self.active_sheet_name]
            self.active_sheet_name = self.workbook.sheetnames[0]
            self._refresh_sheet_tabs()
            self._render_sheet()



    def _set_current_cell(self, r, c):
        self.current_cell = (r, c)
    
    def _move_cell(self, r, c):
      target = self.entries.get((r, c))
      if target is not None:
        target.focus_set()
        target.icursor(tk.END)
      return "break"  

    def _toggle_font_attr(self, attr):
        if not self.current_cell or self.current_cell not in self.fonts:
            return
        f = self.fonts[self.current_cell]
        if attr == "weight":
            f.configure(weight="normal" if f.cget("weight") == "bold" else "bold")
        elif attr == "slant":
            f.configure(slant="roman" if f.cget("slant") == "italic" else "italic")
        elif attr == "underline":
            f.configure(underline=0 if f.cget("underline") else 1)

    def toggle_bold(self):
        self._toggle_font_attr("weight")

    def toggle_italic(self):
        self._toggle_font_attr("slant")

    def toggle_underline(self):
        self._toggle_font_attr("underline")

    def choose_font_color(self):
      if not self.current_cell:
        return
      color = colorchooser.askcolor(title="Choose font color")[1]  
      if color:
        entry = self.entries[self.current_cell]
        entry.config(fg=color)
        self.cell_colors = getattr(self, "cell_colors", {})
        self.cell_colors[self.current_cell] = color


    def _current_dims(self):
        ws = self.workbook[self.active_sheet_name]
        max_row = max(ws.max_row, 20)
        max_col = max(ws.max_column, 10)
        return max_row, max_col

    def add_row(self):
        ws = self.workbook[self.active_sheet_name]
        self._commit_entries_to_workbook()
        ws.cell(row=ws.max_row + 1, column=max(ws.max_column, 1), value=None)
        self._render_sheet()

    def add_col(self):
        ws = self.workbook[self.active_sheet_name]
        self._commit_entries_to_workbook()
        ws.cell(row=max(ws.max_row, 1), column=ws.max_column + 1, value=None)
        self._render_sheet()

    def _render_sheet(self):
        for widget in self.grid_frame.winfo_children():
            widget.destroy()
        self.entries = {}
        self.fonts = {}

        ws = self.workbook[self.active_sheet_name]
        max_row, max_col = self._current_dims()


        tk.Label(self.grid_frame, text="", width=4, relief=tk.RIDGE, bg="#ddd").grid(row=0, column=0)

       
        for c in range(1, max_col + 1):
            letter = get_column_letter(c)
            tk.Label(
                self.grid_frame, text=letter, width=12, relief=tk.FLAT, bg="#ddd",
                highlightthickness=1, highlightbackground="#bbb",
            ).grid(row=0, column=c)

        # Row headers + cells
        for r in range(1, max_row + 1):
            tk.Label(
                self.grid_frame, text=str(r), width=4, relief=tk.FLAT, bg="#ddd",
                highlightthickness=1, highlightbackground="#bbb",
            ).grid(row=r, column=0)

            for c in range(1, max_col + 1):
                cell = ws.cell(row=r, column=c)
                value = cell.value
                text = "" if value is None else str(value)

                cell_font = cell.font
                tk_font = tkfont.Font(
                    family="Arial",
                    size=10,
                    weight="bold" if cell_font and cell_font.bold else "normal",
                    slant="italic" if cell_font and cell_font.italic else "roman",
                    underline=1 if cell_font and cell_font.underline else 0,
                )

                color_hex = None
                if cell_font and cell_font.color and cell_font.color.rgb and isinstance(cell_font.color.rgb, str):
                   color_hex = "#" + cell_font.color.rgb[-6:]  # ARGB -> RGB
                if color_hex:
                      self.cell_colors[(r, c)] = color_hex

                entry = tk.Entry(
                    self.grid_frame,
                    width=12,
                    relief=tk.FLAT,
                    borderwidth=0,
                    highlightthickness=1,
                    highlightbackground="#ccc",
                    highlightcolor="#5a9bd5",
                    font=tk_font,
                )
                entry.insert(0, text)
                entry.config(fg=color_hex or "black")
                entry.grid(row=r, column=c, sticky="nsew", padx=0, pady=0, ipady=2)
                entry.bind("<FocusIn>", lambda e, rr=r, cc=c: self._set_current_cell(rr, cc))
                entry.bind("<Up>", lambda e, rr=r, cc=c: self._move_cell(rr - 1, cc))
                entry.bind("<Down>", lambda e, rr=r, cc=c: self._move_cell(rr + 1, cc))
                entry.bind("<Left>", lambda e, rr=r, cc=c: self._move_cell(rr, cc - 1))
                entry.bind("<Right>", lambda e, rr=r, cc=c: self._move_cell(rr, cc + 1))
                self.entries[(r, c)] = entry
                self.fonts[(r, c)] = tk_font

    def _commit_entries_to_workbook(self):
        """Push current entry widget values back into the openpyxl sheet object."""
        if not self.workbook or not self.active_sheet_name:
            return
        ws = self.workbook[self.active_sheet_name]
        for (r, c), entry in self.entries.items():
            text = entry.get()
            cell = ws.cell(row=r, column=c)
            if text == "":
                cell.value = None
            else:
                # Try to store numbers as numbers, everything else as text
                value = text
                try:
                    if "." in text:
                        value = float(text)
                    else:
                        value = int(text)
                except ValueError:
                    value = text
                cell.value = value

            # Apply formatting from the matching tkinter font
            tk_font = self.fonts.get((r, c))
            if tk_font is not None:
                color = self.cell_colors.get((r, c))
                cell.font = XLFont(
                    bold=(tk_font.cget("weight") == "bold"),
                    italic=(tk_font.cget("slant") == "italic"),
                    underline="single" if tk_font.cget("underline") else "none",
                    color=color.lstrip("#") if color else None,
                )


if __name__ == "__main__":
    import tkinter.simpledialog  
    app = MiniExcel()
    app.mainloop()