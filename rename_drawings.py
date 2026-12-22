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
    from tkinter import filedialog, messagebox, scrolledtext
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

HEADER_BG = "#1e3a5f"
HEADER_FG = "white"
LOG_FONT = ("Consolas", 9)
WIN_MIN = (640, 560)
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
        self.root.minsize(*WIN_MIN)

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

    def _build_ui(self) -> None:
        header = tk.Frame(self.root, bg=HEADER_BG, padx=12, pady=10)
        header.pack(fill=tk.X)
        header_row = tk.Frame(header, bg=HEADER_BG)
        header_row.pack(fill=tk.X)
        # Pack info control first (RIGHT) so it is never clipped; then title expands on the left.
        tk.Button(
            header_row,
            text=INFO_BTN_CHAR,
            font=("Segoe UI", 12),
            bg="#2d5080",
            fg=HEADER_FG,
            activebackground="#3d6a9a",
            activeforeground=HEADER_FG,
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
            command=self._show_about,
        ).pack(side=tk.RIGHT, anchor=tk.E)
        tk.Label(
            header_row,
            text="DWG + PDF Renamer",
            bg=HEADER_BG,
            fg=HEADER_FG,
            font=("Segoe UI", 12, "bold"),
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, anchor=tk.W)

        folders = tk.LabelFrame(self.root, text="Folders", padx=8, pady=8)
        folders.pack(fill=tk.X, padx=8, pady=6)

        self._row_browse(
            folders, "Sheet Set Export (.xls):", self.var_xls, self.browse_xls, 0
        )
        ttk_sep = tk.Frame(folders, height=1, bg="#cccccc")
        ttk_sep.grid(row=1, column=0, columnspan=3, sticky="ew", pady=6)

        self._row_browse(
            folders, "DWG Source:", self.var_dwg_src, self.browse_dwg_src, 2
        )
        self._row_browse(
            folders, "DWG Destination:", self.var_dwg_dst, self.browse_dwg_dst, 3
        )
        ttk_sep2 = tk.Frame(folders, height=1, bg="#cccccc")
        ttk_sep2.grid(row=4, column=0, columnspan=3, sticky="ew", pady=6)

        self._row_browse(
            folders, "PDF Source:", self.var_pdf_src, self.browse_pdf_src, 5
        )
        self._row_browse(
            folders, "PDF Destination:", self.var_pdf_dst, self.browse_pdf_dst, 6
        )
        folders.columnconfigure(1, weight=1)

        naming = tk.LabelFrame(self.root, text="Rename pattern", padx=8, pady=8)
        naming.pack(fill=tk.X, padx=8, pady=4)

        hint = tk.Label(
            naming,
            text="Left: available. Right: order in filename (top first). "
            "Separator uses exactly what you type — empty = no separator; "
            "default is one space.",
            font=("Segoe UI", 8),
            fg="#555555",
        )
        hint.pack(anchor=tk.W, pady=(0, 4))

        inner = tk.Frame(naming)
        inner.pack(fill=tk.X)

        lf_avail = tk.LabelFrame(inner, text="Available fields", padx=4, pady=4)
        lf_avail.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.list_avail = tk.Listbox(lf_avail, height=6, font=LOG_FONT, exportselection=False)
        self.list_avail.pack(fill=tk.BOTH, expand=True)
        self.list_avail.bind("<Double-Button-1>", lambda e: self._add_field())

        btn_col = tk.Frame(inner, padx=4)
        btn_col.pack(side=tk.LEFT, fill=tk.Y)
        tk.Button(btn_col, text="Add →", width=10, command=self._add_field).pack(
            pady=2
        )
        tk.Button(btn_col, text="← Remove", width=10, command=self._remove_field).pack(
            pady=2
        )
        tk.Button(btn_col, text="↑ Up", width=10, command=self._move_up).pack(pady=2)
        tk.Button(btn_col, text="↓ Down", width=10, command=self._move_down).pack(
            pady=2
        )

        lf_sel = tk.LabelFrame(
            inner,
            text="Selected fields (top → bottom = order in filename)",
            padx=4,
            pady=4,
        )
        lf_sel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.list_sel = tk.Listbox(lf_sel, height=6, font=LOG_FONT, exportselection=False)
        self.list_sel.pack(fill=tk.BOTH, expand=True)
        self.list_sel.bind("<Double-Button-1>", lambda e: self._remove_field())

        self.lbl_name_preview = tk.Label(
            naming,
            text="",
            font=LOG_FONT,
            fg="#333333",
            wraplength=600,
            justify=tk.LEFT,
        )

        sep_row = tk.Frame(naming)
        sep_row.pack(fill=tk.X, pady=(8, 4))
        tk.Label(sep_row, text="Separator:").pack(side=tk.LEFT)
        ent_sep = tk.Entry(sep_row, textvariable=self.var_sep, width=16)
        ent_sep.pack(side=tk.LEFT, padx=6)
        ent_sep.bind("<KeyRelease>", lambda e: self._update_name_preview())
        self.var_sep.trace_add("write", lambda *a: self._update_name_preview())
        self.var_sep.set(" ")
        ent_sep.icursor(1)

        self.lbl_name_preview.pack(anchor=tk.W, pady=(4, 0))

        opts = tk.LabelFrame(self.root, text="Options", padx=8, pady=6)
        opts.pack(fill=tk.X, padx=8, pady=4)
        tk.Checkbutton(
            opts,
            text="Preview only (no file changes)",
            variable=self.var_preview,
        ).pack(anchor=tk.W)

        btns = tk.Frame(self.root, padx=8, pady=6)
        btns.pack(fill=tk.X)
        tk.Button(btns, text="Run", width=12, command=self.run_task).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        tk.Button(btns, text="Clear Log", width=12, command=self.clear_log).pack(
            side=tk.LEFT
        )

        log_frame = tk.LabelFrame(self.root, text="Log", padx=4, pady=4)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=(4, 8))
        self.log = scrolledtext.ScrolledText(
            log_frame,
            height=18,
            font=LOG_FONT,
            state=tk.DISABLED,
            wrap=tk.WORD,
        )
        self.log.pack(fill=tk.BOTH, expand=True)

    def _row_browse(
        self,
        parent: tk.Widget,
        label: str,
        var: tk.StringVar,
        cmd,
        row: int,
    ) -> None:
        tk.Label(parent, text=label, width=22, anchor=tk.W).grid(
            row=row, column=0, sticky=tk.W, pady=2
        )
        e = tk.Entry(parent, textvariable=var)
        e.grid(row=row, column=1, sticky="ew", padx=4, pady=2)
        tk.Button(parent, text="Browse…", width=10, command=cmd).grid(
            row=row, column=2, pady=2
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
        self.log.insert(tk.END, line + "\n")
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
            text = "Preview: (empty — add at least one field to Selected)"
        else:
            text = f"Preview: {stem}.dwg"
        self.lbl_name_preview.config(text=text)

    def _show_about(self) -> None:
        messagebox.showinfo(
            "О программе",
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
                "Выберите хотя бы одно поле в списке Selected.",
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
                    f"DWG не найден в Source папке"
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
                    f"PDF не найден, пропускаем"
                )
                pdf_skip += 1

        summary = (
            f"Обработано: {total} листов\n"
            f"DWG: {dwg_ok} переименовано, {dwg_skip} пропущено\n"
            f"PDF: {pdf_ok} переименовано, {pdf_skip} пропущено"
        )
        if preview:
            summary = "ПРЕДПРОСМОТР — файлы не изменялись\n\n" + summary

        messagebox.showinfo("Готово", summary)

    def run(self) -> None:
        self.root.mainloop()


def main() -> None:
    app = DrawingRenamerApp()
    app.run()


if __name__ == "__main__":
    main()
