import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import re
import copy
import os

try:
    import openpyxl
    from openpyxl.utils import get_column_letter, column_index_from_string
    from openpyxl.styles import Font
except ImportError:
    raise SystemExit("請先安裝套件：pip install openpyxl")


class ExcelFormulaEvaluator:
    @staticmethod
    def col_to_idx(letters: str) -> int:
        idx = 0
        for ch in letters.upper():
            idx = idx * 26 + (ord(ch) - 64)
        return idx - 1

    @staticmethod
    def idx_to_col(idx: int) -> str:
        name = ""
        n = idx
        while n >= 0:
            name = chr((n % 26) + 65) + name
            n = n // 26 - 1
        return name

    @classmethod
    def parse_ref(cls, ref: str):
        m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref.strip())
        if not m:
            return None
        return int(m.group(2)) - 1, cls.col_to_idx(m.group(1))

    @classmethod
    def eval_cell(cls, data, r, c, visited=None):
        if visited is None:
            visited = set()
        if r < 0 or c < 0 or r >= len(data) or c >= len(data[0]):
            return 0
        if (r, c) in visited:
            return 0
        raw = data[r][c]
        if raw == "" or raw is None:
            return 0
        if isinstance(raw, str) and raw.startswith("="):
            visited = set(visited)
            visited.add((r, c))
            val = cls.evaluate(raw, data, visited)
            return val if isinstance(val, (int, float)) else 0
        try:
            return float(raw)
        except ValueError:
            return 0

    @classmethod
    def get_range(cls, rng: str, data, visited):
        parts = [p.strip() for p in rng.split(":")]
        if len(parts) == 1:
            ref = cls.parse_ref(parts[0])
            return [cls.eval_cell(data, ref[0], ref[1], visited)] if ref else []
        a, b = cls.parse_ref(parts[0]), cls.parse_ref(parts[1])
        if not a or not b:
            return []
        vals = []
        for r in range(min(a[0], b[0]), max(a[0], b[0]) + 1):
            for c in range(min(a[1], b[1]), max(a[1], b[1]) + 1):
                vals.append(cls.eval_cell(data, r, c, visited))
        return vals

    @classmethod
    def evaluate(cls, formula: str, data, visited=None):
        if not isinstance(formula, str) or not formula.startswith("="):
            return formula
        if visited is None:
            visited = set()
        expr = formula[1:].strip()

        def repl_fn(match):
            fn = match.group(1).upper()
            args = match.group(2).split(",")
            vals = []
            for a in args:
                vals.extend(cls.get_range(a, data, visited))
            if not vals:
                return "0"
            if fn == "SUM":
                return str(sum(vals))
            if fn in ("AVERAGE", "AVG"):
                return str(sum(vals) / len(vals))
            if fn == "MIN":
                return str(min(vals))
            if fn == "MAX":
                return str(max(vals))
            if fn == "COUNT":
                return str(len(vals))
            return "0"

        try:
            expr = re.sub(r"\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(([^)]+)\)", repl_fn, expr, flags=re.I)

            def repl_ref(match):
                ref = cls.parse_ref(match.group(0))
                if not ref:
                    return "0"
                return str(cls.eval_cell(data, ref[0], ref[1], visited))

            expr = re.sub(r"\b([A-Za-z]+)(\d+)\b", repl_ref, expr)
            if not re.fullmatch(r"[0-9+\-*/().\s]+", expr):
                return "#ERR"
            res = eval(expr, {"__builtins__": {}}, {})
            if isinstance(res, float):
                return int(res) if res.is_integer() else round(res, 10)
            return res
        except Exception:
            return "#ERR"


class MiniExcelApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Mini Excel")
        self.geometry("1120x700")
        self.minsize(760, 480)

        self.sheets = []  # [{"name": "Sheet1", "data": [[...]], "styles": {(r,c): {"bold":False, "italic":False}}}]
        self.active_idx = 0
        self.current_path = None
        self.undo_stack = []
        self.redo_stack = []

        self.rows_default = 40
        self.cols_default = 16
        self.cell_w = 96
        self.cell_h = 26
        self.hdr_w = 48
        self.hdr_h = 26

        self.sel_r = 0
        self.sel_c = 0
        self.anchor_r = 0
        self.anchor_c = 0
        self.editing = False
        self.edit_entry = None
        self.highlight_cells = set()

        self._build_menu()
        self._build_toolbar()
        self._build_formula_bar()
        self._build_grid()
        self._build_sheet_bar()
        self._bind_shortcuts()

        self.new_workbook()

    def _build_menu(self):
        menubar = tk.Menu(self)
        file_m = tk.Menu(menubar, tearoff=0)
        file_m.add_command(label="新增 (Ctrl+N)", command=self.new_workbook)
        file_m.add_command(label="開啟 (Ctrl+O)", command=self.open_file)
        file_m.add_command(label="儲存 (Ctrl+S)", command=self.save_file)
        file_m.add_command(label="另存新檔...", command=self.save_file_as)
        file_m.add_separator()
        file_m.add_command(label="結束", command=self.quit)
        menubar.add_cascade(label="檔案", menu=file_m)

        edit_m = tk.Menu(menubar, tearoff=0)
        edit_m.add_command(label="復原 (Ctrl+Z)", command=self.undo)
        edit_m.add_command(label="重做 (Ctrl+Y)", command=self.redo)
        edit_m.add_separator()
        edit_m.add_command(label="剪下 (Ctrl+X)", command=self.cut_selection)
        edit_m.add_command(label="複製 (Ctrl+C)", command=self.copy_selection)
        edit_m.add_command(label="貼上 (Ctrl+V)", command=self.paste_selection)
        edit_m.add_separator()
        edit_m.add_command(label="新增列", command=self.add_row)
        edit_m.add_command(label="刪除目前列", command=self.delete_row)
        edit_m.add_command(label="新增欄", command=self.add_col)
        edit_m.add_command(label="刪除目前欄", command=self.delete_col)
        menubar.add_cascade(label="編輯", menu=edit_m)

        self.config(menu=menubar)

    def _build_toolbar(self):
        bar = tk.Frame(self, bg="#107c41", pady=5, padx=8)
        bar.pack(fill=tk.X)

        def btn(text, cmd):
            b = tk.Button(bar, text=text, command=cmd, bg="#169952", fg="white",
                          activebackground="#0d6334", activeforeground="white",
                          relief=tk.FLAT, padx=10, pady=3, font=("Microsoft JhengHei UI", 9))
            b.pack(side=tk.LEFT, padx=2)
            return b

        btn("開啟", self.open_file)
        btn("儲存", self.save_file)
        btn("復原", self.undo)
        btn("重做", self.redo)
        tk.Frame(bar, width=10, bg="#107c41").pack(side=tk.LEFT)
        btn("B", lambda: self.toggle_style("bold")).config(font=("Segoe UI", 9, "bold"))
        btn("I", lambda: self.toggle_style("italic")).config(font=("Segoe UI", 9, "italic"))
        tk.Frame(bar, width=10, bg="#107c41").pack(side=tk.LEFT)
        btn("+列", self.add_row)
        btn("-列", self.delete_row)
        btn("+欄", self.add_col)
        btn("-欄", self.delete_col)

        self.search_var = tk.StringVar()
        se = tk.Entry(bar, textvariable=self.search_var, width=18, font=("Microsoft JhengHei UI", 9))
        se.pack(side=tk.RIGHT, padx=4)
        se.bind("<Return>", lambda e: self.do_search())
        tk.Label(bar, text="搜尋:", bg="#107c41", fg="white", font=("Microsoft JhengHei UI", 9)).pack(side=tk.RIGHT)

    def _build_formula_bar(self):
        fb = tk.Frame(self, bg="#f8f8f8", bd=1, relief=tk.SOLID, pady=3, padx=6)
        fb.pack(fill=tk.X)

        self.ref_var = tk.StringVar(value="A1")
        tk.Label(fb, textvariable=self.ref_var, width=7, bg="#ececec", relief=tk.SUNKEN,
                 font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Label(fb, text=" fx ", bg="#f8f8f8", fg="#555", font=("Georgia", 11, "italic", "bold")).pack(side=tk.LEFT)

        self.formula_var = tk.StringVar()
        self.formula_entry = tk.Entry(fb, textvariable=self.formula_var, font=("Consolas", 10))
        self.formula_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        self.formula_entry.bind("<Return>", self._commit_formula_bar)
        self.formula_entry.bind("<Escape>", lambda e: self.canvas.focus_set())

    def _build_grid(self):
        frame = tk.Frame(self)
        frame.pack(fill=tk.BOTH, expand=True)

        self.vbar = ttk.Scrollbar(frame, orient=tk.VERTICAL)
        self.hbar = ttk.Scrollbar(frame, orient=tk.HORIZONTAL)
        self.canvas = tk.Canvas(frame, bg="white", highlightthickness=0,
                                yscrollcommand=self.vbar.set, xscrollcommand=self.hbar.set)
        self.vbar.config(command=self.canvas.yview)
        self.hbar.config(command=self.canvas.xview)

        self.vbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.hbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.canvas.bind("<Button-1>", self._on_click)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<Double-Button-1>", self._on_double_click)
        self.canvas.bind("<Configure>", lambda e: self.redraw())
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

    def _build_sheet_bar(self):
        sb = tk.Frame(self, bg="#f3f2f1", height=30, bd=1, relief=tk.RAISED)
        sb.pack(fill=tk.X, side=tk.BOTTOM)

        self.tabs_frame = tk.Frame(sb, bg="#f3f2f1")
        self.tabs_frame.pack(side=tk.LEFT, padx=4, pady=2)

        tk.Button(sb, text="+", command=self.add_sheet, width=3, relief=tk.FLAT, bg="#e1e0de").pack(side=tk.LEFT, padx=2)
        tk.Button(sb, text="改名", command=self.rename_sheet, relief=tk.FLAT, bg="#e1e0de", font=("Microsoft JhengHei UI", 8)).pack(side=tk.LEFT, padx=2)
        tk.Button(sb, text="刪除", command=self.delete_sheet, relief=tk.FLAT, bg="#e1e0de", font=("Microsoft JhengHei UI", 8)).pack(side=tk.LEFT, padx=2)

        self.status_var = tk.StringVar(value="就緒")
        tk.Label(sb, textvariable=self.status_var, bg="#f3f2f1", fg="#555", font=("Microsoft JhengHei UI", 9)).pack(side=tk.RIGHT, padx=10)

    def _bind_shortcuts(self):
        self.bind("<Control-n>", lambda e: self.new_workbook())
        self.bind("<Control-o>", lambda e: self.open_file())
        self.bind("<Control-s>", lambda e: self.save_file())
        self.bind("<Control-z>", lambda e: self._if_not_entry(self.undo))
        self.bind("<Control-y>", lambda e: self._if_not_entry(self.redo))
        self.bind("<Control-c>", lambda e: self._if_not_entry(self.copy_selection))
        self.bind("<Control-v>", lambda e: self._if_not_entry(self.paste_selection))
        self.bind("<Control-x>", lambda e: self._if_not_entry(self.cut_selection))
        self.bind("<Control-b>", lambda e: self._if_not_entry(lambda: self.toggle_style("bold")))
        self.bind("<Control-i>", lambda e: self._if_not_entry(lambda: self.toggle_style("italic")))
        self.bind("<Control-f>", lambda e: self._focus_search())

        self.canvas.bind("<Up>", lambda e: self.move_sel(-1, 0, False))
        self.canvas.bind("<Down>", lambda e: self.move_sel(1, 0, False))
        self.canvas.bind("<Left>", lambda e: self.move_sel(0, -1, False))
        self.canvas.bind("<Right>", lambda e: self.move_sel(0, 1, False))
        self.canvas.bind("<Shift-Up>", lambda e: self.move_sel(-1, 0, True))
        self.canvas.bind("<Shift-Down>", lambda e: self.move_sel(1, 0, True))
        self.canvas.bind("<Shift-Left>", lambda e: self.move_sel(0, -1, True))
        self.canvas.bind("<Shift-Right>", lambda e: self.move_sel(0, 1, True))
        self.canvas.bind("<Return>", lambda e: self.move_sel(1, 0, False))
        self.canvas.bind("<Shift-Return>", lambda e: self.move_sel(-1, 0, False))
        self.canvas.bind("<Tab>", lambda e: (self.move_sel(0, 1, False), "break")[1])
        self.canvas.bind("<Shift-Tab>", lambda e: (self.move_sel(0, -1, False), "break")[1])
        self.canvas.bind("<F2>", lambda e: self.start_edit())
        self.canvas.bind("<Delete>", lambda e: self.clear_selection())
        self.canvas.bind("<BackSpace>", lambda e: self.clear_selection())
        self.canvas.bind("<Key>", self._on_canvas_type)

    def _if_not_entry(self, fn):
        if isinstance(self.focus_get(), tk.Entry):
            return
        fn()

    def _focus_search(self):
        self.do_search()
        for child in self.winfo_children():
            if isinstance(child, tk.Frame):
                for sub in child.winfo_children():
                    if isinstance(sub, tk.Entry):
                        sub.focus_set()
                        return

    def sheet(self):
        return self.sheets[self.active_idx]

    def push_undo(self):
        self.undo_stack.append(copy.deepcopy(self.sheets))
        if len(self.undo_stack) > 40:
            self.undo_stack.pop(0)
        self.redo_stack.clear()

    def undo(self):
        if not self.undo_stack:
            return
        self.redo_stack.append(copy.deepcopy(self.sheets))
        self.sheets = self.undo_stack.pop()
        self.active_idx = min(self.active_idx, len(self.sheets) - 1)
        self.render_tabs()
        self.redraw()
        self.status_var.set("已復原")

    def redo(self):
        if not self.redo_stack:
            return
        self.undo_stack.append(copy.deepcopy(self.sheets))
        self.sheets = self.redo_stack.pop()
        self.active_idx = min(self.active_idx, len(self.sheets) - 1)
        self.render_tabs()
        self.redraw()
        self.status_var.set("已重做")

    def new_workbook(self):
        self.sheets = [{
            "name": "Sheet1",
            "data": [["" for _ in range(self.cols_default)] for _ in range(self.rows_default)],
            "styles": {}
        }]
        self.active_idx = 0
        self.current_path = None
        self.sel_r = self.sel_c = self.anchor_r = self.anchor_c = 0
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.title("Mini Excel - 未命名")
        self.render_tabs()
        self.redraw()
        self.canvas.focus_set()

    def selection_bounds(self):
        return (min(self.anchor_r, self.sel_r), max(self.anchor_r, self.sel_r),
                min(self.anchor_c, self.sel_c), max(self.anchor_c, self.sel_c))

    def move_sel(self, dr, dc, extend=False):
        if self.editing:
            self.finish_edit(save=True)
        s = self.sheet()
        self.sel_r = max(0, min(self.sel_r + dr, len(s["data"]) - 1))
        self.sel_c = max(0, min(self.sel_c + dc, len(s["data"][0]) - 1))
        if not extend:
            self.anchor_r, self.anchor_c = self.sel_r, self.sel_c
        self._update_formula_bar()
        self.redraw()

    def _hit_cell(self, x, y):
        cx = self.canvas.canvasx(x)
        cy = self.canvas.canvasy(y)
        if cx < self.hdr_w or cy < self.hdr_h:
            return None
        c = int((cx - self.hdr_w) // self.cell_w)
        r = int((cy - self.hdr_h) // self.cell_h)
        s = self.sheet()
        if 0 <= r < len(s["data"]) and 0 <= c < len(s["data"][0]):
            return r, c
        return None

    def _on_click(self, e):
        if self.editing:
            self.finish_edit(save=True)
        self.canvas.focus_set()
        hit = self._hit_cell(e.x, e.y)
        if hit:
            self.sel_r, self.sel_c = hit
            self.anchor_r, self.anchor_c = hit
            self._update_formula_bar()
            self.redraw()

    def _on_drag(self, e):
        hit = self._hit_cell(e.x, e.y)
        if hit:
            self.sel_r, self.sel_c = hit
            self.redraw()

    def _on_double_click(self, e):
        hit = self._hit_cell(e.x, e.y)
        if hit:
            self.sel_r, self.sel_c = hit
            self.anchor_r, self.anchor_c = hit
            self.start_edit()

    def _on_canvas_type(self, e):
        if self.editing:
            return
        if e.char and e.char.isprintable() and not (e.state & 0x4):  # not Ctrl
            self.start_edit(initial_char=e.char)

    def start_edit(self, initial_char=None):
        if self.editing:
            return
        self.editing = True
        s = self.sheet()
        x = self.hdr_w + self.sel_c * self.cell_w
        y = self.hdr_h + self.sel_r * self.cell_h
        val = str(s["data"][self.sel_r][self.sel_c]) if initial_char is None else initial_char

        self.edit_entry = tk.Entry(self.canvas, font=("Microsoft JhengHei UI", 9), relief=tk.SOLID, bd=1)
        self.edit_entry.insert(0, val)
        self.canvas.create_window(x + 1, y + 1, window=self.edit_entry,
                                  anchor="nw", width=self.cell_w - 2, height=self.cell_h - 2, tags="editor")
        self.edit_entry.focus_set()
        self.edit_entry.icursor(tk.END)

        self.edit_entry.bind("<Return>", lambda e: (self.finish_edit(True), self.move_sel(1, 0)))
        self.edit_entry.bind("<Tab>", lambda e: (self.finish_edit(True), self.move_sel(0, 1), "break")[2])
        self.edit_entry.bind("<Escape>", lambda e: self.finish_edit(False))
        self.edit_entry.bind("<FocusOut>", lambda e: self.finish_edit(True))

    def finish_edit(self, save=True):
        if not self.editing or not self.edit_entry:
            return
        val = self.edit_entry.get()
        self.editing = False
        self.canvas.delete("editor")
        self.edit_entry.destroy()
        self.edit_entry = None
        if save:
            s = self.sheet()
            if s["data"][self.sel_r][self.sel_c] != val:
                self.push_undo()
                s["data"][self.sel_r][self.sel_c] = val
                self.status_var.set(f"已更新 {ExcelFormulaEvaluator.idx_to_col(self.sel_c)}{self.sel_r+1}")
        self._update_formula_bar()
        self.redraw()
        self.canvas.focus_set()

    def _commit_formula_bar(self, e):
        s = self.sheet()
        self.push_undo()
        s["data"][self.sel_r][self.sel_c] = self.formula_var.get()
        self.redraw()
        self.canvas.focus_set()

    def _update_formula_bar(self):
        ref = f"{ExcelFormulaEvaluator.idx_to_col(self.sel_c)}{self.sel_r+1}"
        self.ref_var.set(ref)
        val = self.sheet()["data"][self.sel_r][self.sel_c]
        self.formula_var.set("" if val is None else str(val))

    def clear_selection(self):
        self.push_undo()
        r1, r2, c1, c2 = self.selection_bounds()
        s = self.sheet()
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                s["data"][r][c] = ""
        self._update_formula_bar()
        self.redraw()

    def copy_selection(self):
        r1, r2, c1, c2 = self.selection_bounds()
        s = self.sheet()
        lines = []
        for r in range(r1, r2 + 1):
            lines.append("\t".join(str(s["data"][r][c]) for c in range(c1, c2 + 1)))
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self.status_var.set("已複製")

    def cut_selection(self):
        self.copy_selection()
        self.clear_selection()
        self.status_var.set("已剪下")

    def paste_selection(self):
        try:
            text = self.clipboard_get()
        except tk.TclError:
            return
        self.push_undo()
        s = self.sheet()
        rows = text.splitlines()
        for dr, line in enumerate(rows):
            cols = line.split("\t")
            r = self.sel_r + dr
            while r >= len(s["data"]):
                s["data"].append(["" for _ in range(len(s["data"][0]))])
            for dc, val in enumerate(cols):
                c = self.sel_c + dc
                while c >= len(s["data"][0]):
                    for row in s["data"]:
                        row.append("")
                s["data"][r][c] = val
        self._update_formula_bar()
        self.redraw()
        self.status_var.set("已貼上")

    def toggle_style(self, key):
        self.push_undo()
        r1, r2, c1, c2 = self.selection_bounds()
        s = self.sheet()
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                st = s["styles"].setdefault((r, c), {"bold": False, "italic": False})
                st[key] = not st[key]
        self.redraw()

    def add_row(self):
        self.push_undo()
        s = self.sheet()
        s["data"].append(["" for _ in range(len(s["data"][0]))])
        self.redraw()

    def delete_row(self):
        s = self.sheet()
        if len(s["data"]) <= 1:
            return
        self.push_undo()
        s["data"].pop(self.sel_r)
        self.sel_r = min(self.sel_r, len(s["data"]) - 1)
        self.anchor_r = self.sel_r
        self.redraw()

    def add_col(self):
        self.push_undo()
        s = self.sheet()
        for row in s["data"]:
            row.append("")
        self.redraw()

    def delete_col(self):
        s = self.sheet()
        if len(s["data"][0]) <= 1:
            return
        self.push_undo()
        for row in s["data"]:
            row.pop(self.sel_c)
        self.sel_c = min(self.sel_c, len(s["data"][0]) - 1)
        self.anchor_c = self.sel_c
        self.redraw()

    def do_search(self):
        kw = self.search_var.get().strip().lower()
        self.highlight_cells.clear()
        if kw:
            s = self.sheet()
            for r in range(len(s["data"])):
                for c in range(len(s["data"][0])):
                    disp = str(ExcelFormulaEvaluator.evaluate(s["data"][r][c], s["data"])).lower()
                    if kw in disp:
                        self.highlight_cells.add((r, c))
            self.status_var.set(f"找到 {len(self.highlight_cells)} 筆符合")
        self.redraw()

    def render_tabs(self):
        for w in self.tabs_frame.winfo_children():
            w.destroy()
        for i, s in enumerate(self.sheets):
            bg = "#ffffff" if i == self.active_idx else "#e5e4e2"
            fg = "#107c41" if i == self.active_idx else "#333333"
            weight = "bold" if i == self.active_idx else "normal"
            tk.Button(self.tabs_frame, text=s["name"], bg=bg, fg=fg,
                      font=("Microsoft JhengHei UI", 9, weight),
                      relief=tk.SOLID, bd=1, padx=8,
                      command=lambda idx=i: self.switch_sheet(idx)).pack(side=tk.LEFT, padx=1)

    def switch_sheet(self, idx):
        self.active_idx = idx
        self.sel_r = self.sel_c = self.anchor_r = self.anchor_c = 0
        self.highlight_cells.clear()
        self.render_tabs()
        self._update_formula_bar()
        self.redraw()

    def add_sheet(self):
        self.push_undo()
        name = f"Sheet{len(self.sheets) + 1}"
        self.sheets.append({
            "name": name,
            "data": [["" for _ in range(self.cols_default)] for _ in range(self.rows_default)],
            "styles": {}
        })
        self.switch_sheet(len(self.sheets) - 1)

    def rename_sheet(self):
        s = self.sheet()
        name = simpledialog.askstring("重新命名", "輸入新工作表名稱：", initialvalue=s["name"])
        if name and name.strip():
            s["name"] = name.strip()
            self.render_tabs()

    def delete_sheet(self):
        if len(self.sheets) <= 1:
            messagebox.showinfo("提示", "至少需要保留一個工作表。")
            return
        if messagebox.askyesno("確認", f"確定要刪除「{self.sheet()['name']}」嗎？"):
            self.push_undo()
            self.sheets.pop(self.active_idx)
            self.switch_sheet(max(0, self.active_idx - 1))

    def redraw(self):
        self.canvas.delete("all")
        s = self.sheet()
        rows = len(s["data"])
        cols = len(s["data"][0])
        total_w = self.hdr_w + cols * self.cell_w
        total_h = self.hdr_h + rows * self.cell_h
        self.canvas.config(scrollregion=(0, 0, total_w, total_h))

        r1, r2, c1, c2 = self.selection_bounds()

        # 左上角
        self.canvas.create_rectangle(0, 0, self.hdr_w, self.hdr_h, fill="#e9e8e6", outline="#d0d0d0")

        # 欄標題
        for c in range(cols):
            x1 = self.hdr_w + c * self.cell_w
            fill = "#d5ebd9" if c1 <= c <= c2 else "#f3f2f1"
            self.canvas.create_rectangle(x1, 0, x1 + self.cell_w, self.hdr_h, fill=fill, outline="#d0d0d0")
            self.canvas.create_text(x1 + self.cell_w / 2, self.hdr_h / 2,
                                    text=ExcelFormulaEvaluator.idx_to_col(c),
                                    font=("Segoe UI", 9, "bold"), fill="#333")

        # 列標題與儲存格
        for r in range(rows):
            y1 = self.hdr_h + r * self.cell_h
            rfill = "#d5ebd9" if r1 <= r <= r2 else "#f3f2f1"
            self.canvas.create_rectangle(0, y1, self.hdr_w, y1 + self.cell_h, fill=rfill, outline="#d0d0d0")
            self.canvas.create_text(self.hdr_w / 2, y1 + self.cell_h / 2,
                                    text=str(r + 1), font=("Segoe UI", 9), fill="#333")
            for c in range(cols):
                x1 = self.hdr_w + c * self.cell_w
                bg = "#fff3b0" if (r, c) in self.highlight_cells else ("#e8f5ec" if (r1 <= r <= r2 and c1 <= c <= c2 and not (r == self.sel_r and c == self.sel_c)) else "#ffffff")
                self.canvas.create_rectangle(x1, y1, x1 + self.cell_w, y1 + self.cell_h, fill=bg, outline="#e0e0e0")
                raw = s["data"][r][c]
                if raw != "" and raw is not None:
                    shown = str(ExcelFormulaEvaluator.evaluate(raw, s["data"]))
                    st = s["styles"].get((r, c), {})
                    fstyle = ("bold" if st.get("bold") else "") + (" italic" if st.get("italic") else "")
                    self.canvas.create_text(x1 + 5, y1 + self.cell_h / 2, anchor="w",
                                            text=shown[:18], font=("Microsoft JhengHei UI", 9, fstyle.strip() or "normal"),
                                            fill="#222")

        # 選取外框
        sx1 = self.hdr_w + c1 * self.cell_w
        sy1 = self.hdr_h + r1 * self.cell_h
        sx2 = self.hdr_w + (c2 + 1) * self.cell_w
        sy2 = self.hdr_h + (r2 + 1) * self.cell_h
        self.canvas.create_rectangle(sx1, sy1, sx2, sy2, outline="#107c41", width=2)

    def open_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel 檔案", "*.xlsx"), ("所有檔案", "*.*")])
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=False)
            loaded = []
            for name in wb.sheetnames:
                ws = wb[name]
                max_r = max(self.rows_default, ws.max_row)
                max_c = max(self.cols_default, ws.max_column)
                data = [["" for _ in range(max_c)] for _ in range(max_r)]
                styles = {}
                for r in range(1, ws.max_row + 1):
                    for c in range(1, ws.max_column + 1):
                        cell = ws.cell(r, c)
                        data[r - 1][c - 1] = "" if cell.value is None else cell.value
                        if cell.font and (cell.font.bold or cell.font.italic):
                            styles[(r - 1, c - 1)] = {"bold": bool(cell.font.bold), "italic": bool(cell.font.italic)}
                loaded.append({"name": name, "data": data, "styles": styles})
            self.sheets = loaded
            self.active_idx = 0
            self.current_path = path
            self.sel_r = self.sel_c = self.anchor_r = self.anchor_c = 0
            self.title(f"Mini Excel - {os.path.basename(path)}")
            self.status_var.set(f"已開啟：{os.path.basename(path)}")
            self.render_tabs()
            self._update_formula_bar()
            self.redraw()
        except Exception as e:
            messagebox.showerror("錯誤", f"無法開啟檔案：\n{e}")

    def save_file(self):
        if self.current_path:
            self._write_xlsx(self.current_path)
        else:
            self.save_file_as()

    def save_file_as(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel 檔案", "*.xlsx")])
        if path:
            self.current_path = path
            self._write_xlsx(path)

    def _write_xlsx(self, path):
        try:
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for s in self.sheets:
                ws = wb.create_sheet(title=s["name"][:31])
                for r, row in enumerate(s["data"]):
                    for c, val in enumerate(row):
                        if val != "" and val is not None:
                            cell = ws.cell(r + 1, c + 1)
                            if isinstance(val, str) and not val.startswith("="):
                                try:
                                    cell.value = int(val) if val.isdigit() else float(val)
                                except ValueError:
                                    cell.value = val
                            else:
                                cell.value = val
                            st = s["styles"].get((r, c))
                            if st and (st.get("bold") or st.get("italic")):
                                cell.font = Font(bold=st.get("bold", False), italic=st.get("italic", False))
            wb.save(path)
            self.title(f"Mini Excel - {os.path.basename(path)}")
            self.status_var.set(f"已儲存：{os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("錯誤", f"無法儲存檔案：\n{e}")


if __name__ == "__main__":
    app = MiniExcelApp()
    app.mainloop()
