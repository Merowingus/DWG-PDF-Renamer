#!/usr/bin/env python3
"""
DWG + PDF Renamer — reads SSMPropEditor sheet export (.xls) and
renames matching DWG/PDF files. No AutoCAD COM.
"""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk
except ImportError:
    print("ERROR: tkinter is not available.")
    sys.exit(1)

try:
    import xlrd
except ImportError:
    print("ERROR: xlrd is required. Install with: pip install xlrd==1.2.0")
    sys.exit(1)


def _resource_path(*parts: str) -> Path:
    if getattr(sys, "frozen", False):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parent
    return base.joinpath(*parts)


def _apply_window_icon(root: "tk.Tk") -> None:
    ico = _resource_path("assets", "app_icon.ico")
    if not ico.is_file():
        return
    try:
        root.iconbitmap(default=str(ico))
    except tk.TclError:
        pass


# === Constants === #

# Merowingus Studio palette (same tokens as merowingus.com).
MIDNIGHT = "#011631"
PAGE_BG = "#F4F8FB"
CARD_BG = "#FFFFFF"
TINT = "#EFF8FC"
SELECT_BG = "#DCEFFA"
MUTED = "#4A5A6E"
SUCCESS = "#0B7A3E"
DANGER = "#C2410C"
HEADER_H = 104
UI_FONT = ("Segoe UI", 10)
UI_BOLD = ("Segoe UI Semibold", 10)
EYEBROW_FONT = ("Consolas", 9)
LOG_FONT = ("Consolas", 10)
WIN_SIZE = (860, 900)
WIN_MIN = (760, 720)
# Unicode INFORMATION SOURCE — info "i" in title bar (not the window title string).
INFO_BTN_CHAR = "\u2139"

# Naming fields (from .xls row dict). Order and separator are user-configurable in GUI.
FIELD_DEFS = {
    "sheet_number": {
        "label": "Sheet number",
        "fmt": None,
    },
    "sheet_name": {
        "label": "Name",
        "fmt": None,
    },
    "sheet_title": {
        "label": "Sheet title",
        "fmt": None,
    },
    "revision": {
        "label": "Revision",
        "fmt": "revision",
    },
    "revision_date": {
        "label": "Revision date",
        "fmt": None,
    },
}

# Default: Sheet number, Revision, Sheet title — Name stays in Available until user adds it.
DEFAULT_FIELD_ORDER = [
    "sheet_number",
    "revision",
    "sheet_title",
]

PREVIEW_EXAMPLE_ROW = {
    "sheet_number": "DEMO-12345",
    "sheet_name": "DEMO-1",
    "sheet_title": "BLA BLA BLA SAMPLE DRAWING",
    "revision": "3",
    "revision_date": "2000-01-01",
}

# Required .xls columns (must exist in export).
COL_SPECS_REQUIRED = [
    ("sheet_number", ("sheetnumber",)),
    ("sheet_title", ("sheettitle",)),
    ("revision", ("revisionnumber", "revisionno", "revision")),
    ("file_name", ("filename", "dwgfilename")),
]

# Optional .xls columns (if missing, field is empty in row dict).
COL_SPECS_OPTIONAL = [
    ("sheet_name", ("sheetname",)),
    ("revision_date", ("revisiondate", "revdate", "sheetrevisiondate")),
]


def _norm_header(s: str) -> str:
    return s.strip().lower().replace(" ", "").replace("_", "").replace("-", "")


def format_revision(rev_raw) -> str:
    """Format revision as 01..99, 100; non-numeric values kept as stripped text."""
    if rev_raw is None or (isinstance(rev_raw, str) and not rev_raw.strip()):
        return ""
    if isinstance(rev_raw, (int, float)):
        try:
            if isinstance(rev_raw, float) and rev_raw != int(rev_raw):
                return str(rev_raw).strip()
            return str(int(rev_raw)).zfill(2)
        except (ValueError, OverflowError):
            return str(rev_raw).strip()
    s = str(rev_raw).strip()
    try:
        return str(int(float(s))).zfill(2)
    except ValueError:
        return s


def _cell_str(ws: "xlrd.sheet.Sheet", row: int, col: int) -> str:
    if col < 0:
        return ""
    t = ws.cell_type(row, col)
    v = ws.cell_value(row, col)
    if t == xlrd.XL_CELL_NUMBER:
        if v == int(v):
            return str(int(v))
        return str(v).rstrip("0").rstrip(".") if "." in str(v) else str(v)
    if t == xlrd.XL_CELL_DATE:
        try:
            tup = xlrd.xldate_as_tuple(v, ws.book.datemode)
            return f"{tup[0]:04d}-{tup[1]:02d}-{tup[2]:02d}"
        except Exception:
            return str(v)
    return str(v).strip()


def _find_column_index(
    norm_headers: list[str],
    used: set[int],
    key: str,
    patterns: tuple[str, ...],
) -> int:
    idx = -1
    for p in patterns:
        for i, nh in enumerate(norm_headers):
            if i in used:
                continue
            if nh == p:
                idx = i
                break
        if idx >= 0:
            break
    if idx < 0:
        for p in patterns:
            for i, nh in enumerate(norm_headers):
                if i in used:
                    continue
                if p in nh or nh in p:
                    if key == "revision" and "date" in nh and "number" not in nh:
                        continue
                    if key == "revision_date" and "number" in nh and "date" not in nh:
                        continue
                    idx = i
                    break
            if idx >= 0:
                break
    if idx < 0 and key == "revision":
        for i, nh in enumerate(norm_headers):
            if i in used:
                continue
            if "revision" in nh and "date" not in nh:
                idx = i
                break
    return idx


def _resolve_columns(headers: list[str]) -> dict[str, int | None]:
    norm_headers = [_norm_header(str(h)) for h in headers]
    out: dict[str, int | None] = {}
    used: set[int] = set()

    for key, patterns in COL_SPECS_REQUIRED:
        idx = _find_column_index(norm_headers, used, key, patterns)
        if idx < 0:
            raise ValueError(f"Column not found for '{key}' (export headers missing?)")
        used.add(idx)
        out[key] = idx

    for key, patterns in COL_SPECS_OPTIONAL:
        idx = _find_column_index(norm_headers, used, key, patterns)
        if idx >= 0:
            used.add(idx)
        out[key] = idx if idx >= 0 else None

    return out


def read_xls_rows(xls_path: Path) -> tuple[list[str], list[dict[str, str]]]:
    wb = xlrd.open_workbook(str(xls_path))
    ws = wb.sheet_by_index(0)
    if ws.nrows < 2:
        return [], []
    headers = [_cell_str(ws, 0, c) for c in range(ws.ncols)]
    colmap = _resolve_columns(headers)
    rows_out: list[dict[str, str]] = []
    for r in range(1, ws.nrows):
        sname_col = colmap.get("sheet_name")
        rdate_col = colmap.get("revision_date")
        row = {
            "sheet_number": _cell_str(ws, r, colmap["sheet_number"]),
            "sheet_name": _cell_str(ws, r, sname_col) if sname_col is not None else "",
            "sheet_title": _cell_str(ws, r, colmap["sheet_title"]),
            "revision": _cell_str(ws, r, colmap["revision"]),
            "revision_date": _cell_str(ws, r, rdate_col) if rdate_col is not None else "",
            "file_name": _cell_str(ws, r, colmap["file_name"]),
        }
        if not row["sheet_number"] and not row["file_name"]:
            continue
        rows_out.append(row)
    return headers, rows_out


def find_file(
    folder: Path,
    dwg_filename: str,
    sheet_number: str,
    sheet_title: str,
    ext: str,
) -> Path | None:
    """Three-pass match: exact stem, sheet number prefix, title tokens in stem."""
    ext = ext if ext.startswith(".") else f".{ext}"
    target_stem = Path(dwg_filename).stem
    candidates = list(folder.glob(f"*{ext}"))
    if not candidates:
        return None

    sn = sheet_number.strip()
    st = sheet_title.strip()

    for f in candidates:
        if f.stem.lower() == target_stem.lower():
            return f

    if sn:
        sn_low = sn.lower()
        for f in candidates:
            if f.stem.lower().startswith(sn_low):
                return f

    title_tokens = [t.lower() for t in st.split() if len(t) > 2]
    if title_tokens:
        for f in candidates:
            stem_lower = f.stem.lower()
            if all(t in stem_lower for t in title_tokens):
                return f
    return None


def _short_display(s: str, max_len: int = 72) -> str:
    s = s.replace("\n", " ")
    if len(s) <= max_len:
        return s
    return s[: max_len - 3] + "..."


def build_stem_from_row(
    row: dict[str, str], field_order: list[str], sep: str
) -> str:
    """Join parts with sep exactly as given (no extra spaces). Empty sep = no separator."""
    parts: list[str] = []
    for key in field_order:
        if key not in FIELD_DEFS:
            continue
        raw = row.get(key, "")
        if FIELD_DEFS[key].get("fmt") == "revision":
            val = format_revision(raw)
        else:
            val = str(raw).strip()
        if val:
            parts.append(val)
    return sep.join(parts)


class DrawingRenamerApp:
    def __init__(self) -> None:
        self.root = tk.Tk()
        # Title before any widgets — avoids shell picking up metadata as caption on some builds.
        self.root.title("DWG + PDF Renamer")
        self.root.wm_title("DWG + PDF Renamer")
        _apply_window_icon(self.root)
        self.root.configure(bg=PAGE_BG)
        self.root.minsize(*WIN_MIN)
        height = min(WIN_SIZE[1], max(WIN_MIN[1], self.root.winfo_screenheight() - 90))
        self.root.geometry(f"{WIN_SIZE[0]}x{height}")
        self._img: dict[str, tk.PhotoImage] = {}
        self._init_style()

        self.var_xls = tk.StringVar()
        self.var_dwg_src = tk.StringVar()
        self.var_dwg_dst = tk.StringVar()
        self.var_pdf_src = tk.StringVar()
        self.var_pdf_dst = tk.StringVar()
        self.var_preview = tk.BooleanVar(value=True)
        self.var_sep = tk.StringVar(value=" ")
        self.selected_keys: list[str] = list(DEFAULT_FIELD_ORDER)
        self._avail_keys: list[str] = []

        self._build_ui()
        self._refresh_naming_lists()
        self._update_name_preview()

    def _init_style(self) -> None:
        for name in (
            "card", "btn", "btn_hover", "btn_press", "run", "run_hover", "run_press",
            "entry", "entry_focus", "tint",
        ):
            path = _resource_path("assets", "ui", f"{name}.png")
            self._img[name] = tk.PhotoImage(master=self.root, file=str(path))
        for name in ("header_bg", "header_gear"):
            path = _resource_path("assets", f"{name}.png")
            self._img[name] = tk.PhotoImage(master=self.root, file=str(path))

        st = ttk.Style(self.root)
        img = self._img
        st.element_create("Card.bg", "image", img["card"], border=12, padding=1, sticky="nsew")
        st.element_create("Tint.bg", "image", img["tint"], border=8, padding=1, sticky="nsew")
        st.element_create(
            "Field.bg", "image", img["entry"], ("focus", img["entry_focus"]),
            border=8, padding=1, sticky="nsew",
        )
        for prefix in ("btn", "run"):
            st.element_create(
                f"{prefix}.bg", "image", img[prefix],
                ("pressed", img[f"{prefix}_press"]),
                ("active", img[f"{prefix}_hover"]),
                ("focus", img[f"{prefix}_hover"]),
                border=8, padding=1, sticky="nsew",
            )
        st.layout("Card.TFrame", [("Card.bg", {"sticky": "nsew"})])
        st.layout("Field.TFrame", [("Field.bg", {"sticky": "nsew"})])
        st.layout("Tint.TLabel", [("Tint.bg", {"sticky": "nsew", "children": [
            ("Label.padding", {"sticky": "nsew", "children": [
                ("Label.label", {"sticky": "nsew"})]})]})])
        st.layout("Field.TEntry", [("Field.bg", {"sticky": "nsew", "children": [
            ("Entry.padding", {"sticky": "nsew", "children": [
                ("Entry.textarea", {"sticky": "nsew"})]})]})])
        for style, prefix, bg, fg in (
            ("Card.TButton", "btn", CARD_BG, MIDNIGHT),
            ("Page.TButton", "btn", PAGE_BG, MIDNIGHT),
            ("Run.TButton", "run", PAGE_BG, "white"),
        ):
            st.layout(style, [(f"{prefix}.bg", {"sticky": "nsew", "children": [
                ("Button.padding", {"sticky": "nsew", "children": [
                    ("Button.label", {"sticky": "nsew"})]})]})])
            st.configure(
                style, background=bg, foreground=fg, font=UI_BOLD,
                padding=(12, 6), anchor="center",
            )
            st.map(style, foreground=[("disabled", MUTED)], background=[])
        st.configure("Run.TButton", padding=(26, 9))
        st.configure("Page.TButton", padding=(14, 9))
        st.configure("Card.TFrame", background=PAGE_BG)
        st.configure("Field.TFrame", background=CARD_BG)
        st.configure("Tint.TLabel", background=CARD_BG, foreground=MIDNIGHT,
                     font=LOG_FONT, padding=(10, 7))
        st.configure("Field.TEntry", background=CARD_BG, foreground=MIDNIGHT,
                     padding=(8, 6))
        st.configure("Page.TCheckbutton", background=PAGE_BG, foreground=MIDNIGHT,
                     font=UI_FONT)

    def _build_header(self) -> None:
        cv = tk.Canvas(self.root, height=HEADER_H, bg=MIDNIGHT, highlightthickness=0, bd=0)
        cv.pack(fill=tk.X)
        cv.create_image(0, 0, image=self._img["header_bg"], anchor=tk.NW)
        gear = cv.create_image(0, 2, image=self._img["header_gear"], anchor=tk.NE)
        info = tk.Button(
            cv,
            text=INFO_BTN_CHAR,
            font=("Segoe UI", 13),
            bg="#0E2D44",
            fg="#EAF3FA",
            activebackground="#1F4159",
            activeforeground="white",
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
            command=self._show_about,
        )
        info_id = cv.create_window(0, 50, window=info, anchor=tk.E, width=40, height=40)

        def place(event: "tk.Event") -> None:
            cv.coords(gear, event.width - 76, 2)
            cv.coords(info_id, event.width - 18, 50)

        cv.bind("<Configure>", place)

    def _card(self, title: str, **pack) -> tk.Frame:
        outer = ttk.Frame(self.root, style="Card.TFrame", padding=(14, 10, 14, 12))
        outer.pack(padx=16, **pack)
        tk.Label(
            outer, text=f"// {title}", bg=CARD_BG, fg=MUTED, font=EYEBROW_FONT,
        ).pack(anchor=tk.W, pady=(0, 4))
        body = tk.Frame(outer, bg=CARD_BG)
        body.pack(fill=tk.BOTH, expand=True)
        return body

    def _listbox(self, parent: tk.Widget, title: str, column: int) -> tk.Listbox:
        col = tk.Frame(parent, bg=CARD_BG)
        col.grid(row=0, column=column, sticky="nsew")
        tk.Label(col, text=title, bg=CARD_BG, fg=MUTED, font=("Segoe UI", 9)).pack(
            anchor=tk.W
        )
        field = ttk.Frame(col, style="Field.TFrame", padding=5)
        field.pack(fill=tk.BOTH, expand=True)
        box = tk.Listbox(
            field, height=4, font=UI_FONT, exportselection=False, relief=tk.FLAT, bd=0,
            highlightthickness=0, activestyle="none", bg=CARD_BG, fg=MIDNIGHT,
            selectbackground=SELECT_BG, selectforeground=MIDNIGHT,
        )
        box.pack(fill=tk.BOTH, expand=True)
        box.bind("<FocusIn>", lambda e: field.state(["focus"]))
        box.bind("<FocusOut>", lambda e: field.state(["!focus"]))
        return box

    def _build_ui(self) -> None:
        self._build_header()

        folders = self._card("FOLDERS", fill=tk.X, pady=(12, 0))
        self._row_browse(
            folders, "Sheet Set Export (.xls)", self.var_xls, self.browse_xls, 0
        )
        self._row_browse(
            folders, "DWG Source", self.var_dwg_src, self.browse_dwg_src, 1
        )
        self._row_browse(
            folders, "DWG Destination", self.var_dwg_dst, self.browse_dwg_dst, 2
        )
        self._row_browse(
            folders, "PDF Source", self.var_pdf_src, self.browse_pdf_src, 3
        )
        self._row_browse(
            folders, "PDF Destination", self.var_pdf_dst, self.browse_pdf_dst, 4
        )
        folders.columnconfigure(1, weight=1)

        naming = self._card("RENAME PATTERN", fill=tk.X, pady=(10, 0))
        inner = tk.Frame(naming, bg=CARD_BG)
        inner.pack(fill=tk.X)
        inner.columnconfigure(0, weight=1, uniform="lists")
        inner.columnconfigure(2, weight=1, uniform="lists")
        self.list_avail = self._listbox(inner, "Available fields", 0)
        self.list_avail.bind("<Double-Button-1>", lambda e: self._add_field())

        btn_grid = tk.Frame(inner, bg=CARD_BG)
        btn_grid.grid(row=0, column=1, padx=10)
        for i, (text, cmd) in enumerate((
            ("Add →", self._add_field),
            ("← Remove", self._remove_field),
            ("↑ Up", self._move_up),
            ("↓ Down", self._move_down),
        )):
            ttk.Button(btn_grid, text=text, width=9, style="Card.TButton", command=cmd).grid(
                row=i // 2, column=i % 2, padx=3, pady=3
            )

        self.list_sel = self._listbox(inner, "File name (top to bottom)", 2)
        self.list_sel.bind("<Double-Button-1>", lambda e: self._remove_field())

        sep_row = tk.Frame(naming, bg=CARD_BG)
        sep_row.pack(fill=tk.X, pady=(8, 0))
        tk.Label(sep_row, text="Separator", bg=CARD_BG, fg=MIDNIGHT, font=UI_FONT).pack(
            side=tk.LEFT
        )
        ent_sep = ttk.Entry(
            sep_row, textvariable=self.var_sep, width=6, style="Field.TEntry", font=UI_FONT
        )
        ent_sep.pack(side=tk.LEFT, padx=8)
        ent_sep.bind("<KeyRelease>", lambda e: self._update_name_preview())
        self.lbl_name_preview = ttk.Label(sep_row, text="", style="Tint.TLabel")
        self.lbl_name_preview.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.var_sep.trace_add("write", lambda *a: self._update_name_preview())
        self.var_sep.set(" ")
        ent_sep.icursor(1)

        btns = tk.Frame(self.root, bg=PAGE_BG)
        btns.pack(fill=tk.X, padx=16, pady=10)
        ttk.Button(btns, text="Run", style="Run.TButton", command=self.run_task).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(btns, text="Clear Log", style="Page.TButton", command=self.clear_log).pack(
            side=tk.LEFT
        )
        ttk.Checkbutton(
            btns,
            text="Preview only (no file changes)",
            variable=self.var_preview,
            style="Page.TCheckbutton",
        ).pack(side=tk.RIGHT)

        log_body = self._card("LOG", fill=tk.BOTH, expand=True, pady=(0, 14))
        self.log = scrolledtext.ScrolledText(
            log_body,
            height=5,
            font=LOG_FONT,
            state=tk.DISABLED,
            wrap=tk.WORD,
            relief=tk.FLAT,
            bd=0,
            highlightthickness=0,
            bg=CARD_BG,
            fg=MIDNIGHT,
            spacing1=2,
        )
        self.log.tag_configure("ok", foreground=SUCCESS)
        self.log.tag_configure("bad", foreground=DANGER)
        self.log.pack(fill=tk.BOTH, expand=True)

    def _row_browse(
        self,
        parent: tk.Widget,
        label: str,
        var: tk.StringVar,
        cmd,
        row: int,
    ) -> None:
        tk.Label(
            parent, text=label, width=20, anchor=tk.W, bg=CARD_BG, fg=MIDNIGHT, font=UI_FONT
        ).grid(row=row, column=0, sticky=tk.W, pady=3)
        ttk.Entry(parent, textvariable=var, style="Field.TEntry", font=UI_FONT).grid(
            row=row, column=1, sticky="ew", padx=8, pady=3
        )
        ttk.Button(parent, text="Browse…", style="Card.TButton", command=cmd).grid(
            row=row, column=2, pady=3
        )

    def browse_xls(self) -> None:
        p = filedialog.askopenfilename(
            title="Select SSMPropEditor export",
            filetypes=[
                ("Excel 97-2003", "*.xls"),
                ("All files", "*.*"),
            ],
        )
        if p:
            self.var_xls.set(p)

    def browse_dwg_src(self) -> None:
        p = filedialog.askdirectory(title="DWG Source folder")
        if p:
            self.var_dwg_src.set(p)

    def browse_dwg_dst(self) -> None:
        p = filedialog.askdirectory(title="DWG Destination folder (empty = in place)")
        if p:
            self.var_dwg_dst.set(p)

    def browse_pdf_src(self) -> None:
        p = filedialog.askdirectory(title="PDF Source folder")
        if p:
            self.var_pdf_src.set(p)

    def browse_pdf_dst(self) -> None:
        p = filedialog.askdirectory(title="PDF Destination folder (empty = in place)")
        if p:
            self.var_pdf_dst.set(p)

    def log_msg(self, line: str) -> None:
        self.log.configure(state=tk.NORMAL)
        tag = ""
        if line.startswith("[OK]"):
            tag = "ok"
        elif line.startswith(("[ERROR]", "[SKIP]")):
            tag = "bad"
        head, sep, rest = line.partition("]") if tag else ("", "", line)
        self.log.insert(tk.END, head + sep, tag)
        self.log.insert(tk.END, rest + "\n")
        self.log.see(tk.END)
        self.log.configure(state=tk.DISABLED)

    def clear_log(self) -> None:
        self.log.configure(state=tk.NORMAL)
        self.log.delete("1.0", tk.END)
        self.log.configure(state=tk.DISABLED)

    def _refresh_naming_lists(self) -> None:
        self._avail_keys = [k for k in FIELD_DEFS if k not in self.selected_keys]
        self.list_avail.delete(0, tk.END)
        for k in self._avail_keys:
            self.list_avail.insert(tk.END, FIELD_DEFS[k]["label"])
        self.list_sel.delete(0, tk.END)
        for k in self.selected_keys:
            self.list_sel.insert(tk.END, FIELD_DEFS[k]["label"])

    def _add_field(self) -> None:
        sel = self.list_avail.curselection()
        if not sel:
            return
        key = self._avail_keys[sel[0]]
        self.selected_keys.append(key)
        self._refresh_naming_lists()
        self._update_name_preview()

    def _remove_field(self) -> None:
        sel = self.list_sel.curselection()
        if not sel:
            return
        del self.selected_keys[sel[0]]
        self._refresh_naming_lists()
        self._update_name_preview()

    def _move_up(self) -> None:
        sel = self.list_sel.curselection()
        if not sel or sel[0] == 0:
            return
        i = sel[0]
        self.selected_keys[i], self.selected_keys[i - 1] = (
            self.selected_keys[i - 1],
            self.selected_keys[i],
        )
        self._refresh_naming_lists()
        self.list_sel.selection_set(i - 1)
        self._update_name_preview()

    def _move_down(self) -> None:
        sel = self.list_sel.curselection()
        if not sel or sel[0] >= len(self.selected_keys) - 1:
            return
        i = sel[0]
        self.selected_keys[i], self.selected_keys[i + 1] = (
            self.selected_keys[i + 1],
            self.selected_keys[i],
        )
        self._refresh_naming_lists()
        self.list_sel.selection_set(i + 1)
        self._update_name_preview()

    def _update_name_preview(self) -> None:
        sep = self.var_sep.get()
        stem = build_stem_from_row(PREVIEW_EXAMPLE_ROW, self.selected_keys, sep)
        if not stem:
            text = "(empty: add at least one field)"
        else:
            text = f"{stem}.dwg"
        self.lbl_name_preview.config(text=text)

    def _show_about(self) -> None:
        messagebox.showinfo(
            "About",
            "Designed and developed by Merowingus\n"
            "Icon designed by juicy_fish",
        )

    def _parse_folder(self, s: str) -> Path | None:
        s = (s or "").strip()
        if not s:
            return None
        return Path(s)

    def run_task(self) -> None:
        xls_s = self.var_xls.get().strip()
        dwg_src_s = self.var_dwg_src.get().strip()
        pdf_src_s = self.var_pdf_src.get().strip()

        if not xls_s or not dwg_src_s or not pdf_src_s:
            messagebox.showerror(
                "Missing folders",
                "Please select the .xls export, DWG Source, and PDF Source.",
            )
            return

        xls_path = Path(xls_s)
        if not xls_path.is_file():
            messagebox.showerror("Invalid file", f"Not found: {xls_path}")
            return

        dwg_src = Path(dwg_src_s)
        pdf_src = Path(pdf_src_s)
        if not dwg_src.is_dir():
            messagebox.showerror("Invalid folder", f"DWG Source not found: {dwg_src}")
            return
        if not pdf_src.is_dir():
            messagebox.showerror("Invalid folder", f"PDF Source not found: {pdf_src}")
            return

        dwg_dst = self._parse_folder(self.var_dwg_dst.get())
        pdf_dst = self._parse_folder(self.var_pdf_dst.get())

        if dwg_dst is not None and not dwg_dst.is_dir():
            messagebox.showerror(
                "Invalid folder",
                f"DWG Destination must exist (create it first): {dwg_dst}",
            )
            return
        if pdf_dst is not None and not pdf_dst.is_dir():
            messagebox.showerror(
                "Invalid folder",
                f"PDF Destination must exist (create it first): {pdf_dst}",
            )
            return

        if not self.selected_keys:
            messagebox.showerror(
                "Naming format",
                "Add at least one field to the file name list.",
            )
            return

        preview = self.var_preview.get()
        sep = self.var_sep.get()

        try:
            headers, rows = read_xls_rows(xls_path)
        except Exception as exc:
            messagebox.showerror("Excel read error", str(exc))
            self.log_msg(f"[ERROR] {exc}")
            return

        if not rows:
            messagebox.showerror("No data", "No data rows found in the .xls file.")
            return

        self.log_msg(f"Columns: {headers}")
        if preview:
            self.log_msg("--- PREVIEW (no files will be modified) ---")

        total = len(rows)
        dwg_ok = dwg_skip = 0
        pdf_ok = pdf_skip = 0

        for row in rows:
            sn = row["sheet_number"].strip()
            st = row["sheet_title"].strip()
            fn = row["file_name"].strip()
            new_stem = build_stem_from_row(row, self.selected_keys, sep)
            if not new_stem:
                self.log_msg("[SKIP] empty sheet row")
                continue

            dwg_src_file = find_file(dwg_src, fn, sn, st, ".dwg")
            if dwg_src_file:
                new_dwg_name = new_stem + dwg_src_file.suffix
                line = (
                    f"[OK]      {dwg_src_file.name} → "
                    f"{_short_display(new_dwg_name)}"
                )
                self.log_msg(line)
                dwg_ok += 1
                if not preview:
                    if dwg_dst is not None:
                        shutil.copy2(dwg_src_file, dwg_dst / new_dwg_name)
                    else:
                        dwg_src_file.rename(dwg_src_file.parent / new_dwg_name)
            else:
                self.log_msg(
                    f"[ERROR]   {_short_display(fn or '(no file name)')}.dwg — "
                    f"DWG not found in the source folder"
                )
                dwg_skip += 1

            pdf_src_file = find_file(pdf_src, fn, sn, st, ".pdf")
            if pdf_src_file:
                new_pdf_name = new_stem + pdf_src_file.suffix
                line = (
                    f"[OK]      {pdf_src_file.name} → "
                    f"{_short_display(new_pdf_name)}"
                )
                self.log_msg(line)
                pdf_ok += 1
                if not preview:
                    if pdf_dst is not None:
                        shutil.copy2(pdf_src_file, pdf_dst / new_pdf_name)
                    else:
                        pdf_src_file.rename(pdf_src_file.parent / new_pdf_name)
            else:
                self.log_msg(
                    f"[SKIP]    {_short_display(fn or '(no file name)')}.pdf — "
                    f"PDF not found, skipped"
                )
                pdf_skip += 1

        done = "to rename" if preview else "renamed"
        summary = (
            f"Sheets processed: {total}\n"
            f"DWG: {dwg_ok} {done}, {dwg_skip} skipped\n"
            f"PDF: {pdf_ok} {done}, {pdf_skip} skipped"
        )
        if preview:
            summary = "PREVIEW: no files were changed\n\n" + summary

        messagebox.showinfo("Done", summary)

    def run(self) -> None:
        self.root.mainloop()


def main() -> None:
    app = DrawingRenamerApp()
    app.run()


if __name__ == "__main__":
    main()
