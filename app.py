"""CellChar desktop GUI - Excel cell character detector.

Double-clickable desktop tool: pick workbooks, scan, review located results
in a three-pane layout (workbook tree / issues by class / cell context).
"""

from __future__ import annotations

import ctypes
import json
import os
import re
import sys
import threading
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook

try:  # optional: real file drag & drop needs tkinterdnd2 + its tkdnd runtime
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:  # noqa: BLE001 - fall back to the button-only UI
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False

from scanner_engine import (
    ALL_TYPES,
    DEFAULT_TYPES,
    TYPE_LABELS,
    ScanResult,
    ScanRow,
    classify_char,
    export_csv,
    export_excel,
    scan_files,
)

APP_TITLE = "单元格字符检测工具  CellChar"
VERSION = "1.2"
PAGE_SIZE = 400  # rows inserted per page, keeps the Treeview responsive
SETTINGS_FILE = Path(os.environ.get("APPDATA") or Path.home()) / "CellChar" / "settings.json"
ICON_FILE = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "app.ico"

# Columns of the issue list, in the fixed order required by the spec.
LIST_COLUMNS = ("sheet", "cell", "char", "type", "context")
LIST_HEADS = {
    "sheet": "工作表",
    "cell": "单元格",
    "char": "字符",
    "type": "类别",
    "context": "上下文",
}
LIST_WIDTHS = {"sheet": 110, "cell": 70, "char": 90, "type": 120, "context": 300}
ALL_COLUMNS = "全部列"

# Severity drives colour + the 确定异常/疑似/仅统计 rollup shown on top.
SEVERITY = {
    "invisible": "error",
    "punctuation": "warn",
    "whitespace": "warn",
    "symbol": "warn",
    "chinese": "info",
    "english": "info",
    "digit": "info",
    "emoji": "info",
    "other": "info",
}
SEVERITY_LABEL = {"error": "确定异常", "warn": "疑似", "info": "仅统计"}
SEVERITY_MARK = {"error": "●", "warn": "●", "info": "○"}
SEVERITY_COLOR = {"error": "#c0392b", "warn": "#b9770e", "info": "#6b7280"}
SEVERITY_HINT = "● 确定异常（不可见/格式符）　● 疑似（标点/空格/符号）　○ 仅统计（其余）"

# One plain-language line per character class, shown as a hover hint.
TYPE_HINTS = {
    "chinese": "汉字（中日韩表意文字）。例：中、文、報",
    "english": "英文字母 a–z / A–Z。例：abc、OK",
    "punctuation": "各种标点。例：，。、；：！？(),.; 以及括号「」",
    "whitespace": "空格、全角空格、制表符、换行。例：普通空格、　(U+3000)、Tab",
    "invisible": "肉眼看不见的格式字符，常由复制粘贴带进来。例：零宽空格 U+200B、BOM U+FEFF",
    "symbol": "非文字、非标点的图形符号。例：→、★、✓、℃、±",
    "emoji": "表情图形。例：😀、👍、🇨🇳",
    "digit": "阿拉伯数字和其他数字字符。例：0–9、１２",
    "other": "以上都不属于的字符（多为控制字符）。例：U+0001",
}


class Tooltip:
    """Minimal hover hint, since ttk has no built-in tooltip."""

    def __init__(self, widget: tk.Misc, text: str, delay: int = 450) -> None:
        self.widget = widget
        self.text = text
        self.delay = delay
        self._after_id: str | None = None
        self._tip: tk.Toplevel | None = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _event=None) -> None:
        self._cancel()
        self._after_id = self.widget.after(self.delay, self._show)

    def _cancel(self) -> None:
        if self._after_id:
            try:
                self.widget.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None

    def _show(self) -> None:
        if self._tip is not None or not self.text:
            return
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        tip = tk.Toplevel(self.widget)
        tip.wm_overrideredirect(True)
        tip.wm_geometry(f"+{x}+{y}")
        tk.Label(tip, text=self.text, justify="left", background="#ffffe0",
                 relief="solid", borderwidth=1, padx=6, pady=3, wraplength=340).pack()
        self._tip = tip

    def _hide(self, _event=None) -> None:
        self._cancel()
        if self._tip is not None:
            self._tip.destroy()
            self._tip = None


def load_settings() -> dict:
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:  # noqa: BLE001 - a missing/broken config is never fatal
        return {}


def save_settings(data: dict) -> None:
    try:
        SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


def enable_dpi_awareness() -> None:
    """Make the window crisp on high-DPI screens (Windows only)."""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:  # noqa: BLE001
            pass


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        root.title(APP_TITLE)
        if ICON_FILE.exists():
            try:
                root.iconbitmap(str(ICON_FILE))
            except tk.TclError:
                pass
        self.settings = load_settings()
        try:
            self.dpi_scale = max(1.0, root.winfo_fpixels("1i") / 96.0)
        except tk.TclError:
            self.dpi_scale = 1.0
        default_geom = f"{int(1260 * self.dpi_scale)}x{int(820 * self.dpi_scale)}"
        saved_geom = self.settings.get("geometry")
        if isinstance(saved_geom, str) and re.fullmatch(r"\d+x\d+([+-]\d+[+-]\d+)?", saved_geom):
            default_geom = saved_geom
        root.geometry(default_geom)
        root.minsize(int(1080 * self.dpi_scale), int(700 * self.dpi_scale))
        root.protocol("WM_DELETE_WINDOW", self.on_close)

        self.files: list[str] = []
        self.result: ScanResult | None = None
        self.scanning = False
        self.cancel_event: threading.Event | None = None
        self.last_dir = str(self.settings.get("last_dir") or "")
        self.type_vars: dict[str, tk.BooleanVar] = {}
        # sheet picker state: names/errors cached per file, selection per sheet
        self.sheet_names: dict[str, list[str]] = {}
        self.sheet_errors: dict[str, str] = {}
        self.sheet_vars: dict[str, dict[str, tk.BooleanVar]] = {}
        self.sheet_group_vars: dict[str, tk.BooleanVar] = {}

        # results view state
        self.rows_by_iid: dict[str, ScanRow] = {}
        self.tree_targets: dict[str, tuple[str | None, str | None]] = {}
        self.file_filter: tuple[str | None, str | None] = (None, None)
        self.active_type: str | None = None
        self.active_col: str | None = None
        self.page = 0
        self.sort_col: str | None = None
        self.sort_reverse = False
        self.page_rows: list[ScanRow] = []
        self._adv_open = False
        self._result_shown = False
        self._syncing_height = False
        self.dnd_targets: list[tk.Misc] = []
        self.type_checks: dict[str, ttk.Checkbutton] = {}
        self.tooltips: list[Tooltip] = []
        self._welcome_top: tk.Toplevel | None = None
        self._welcome_var = tk.BooleanVar(value=True)

        self._build_ui()

    # ---------------------------------------------------------------- UI
    @staticmethod
    def _apply_theme() -> None:
        """Prefer the native Windows theme.

        The clam theme draws its checkbutton indicator from scaled element
        images, which reads as an "x" rather than a tick on some HiDPI setups.
        The vista theme uses the OS indicator: a clear ✓ when checked and an
        empty box when not.
        """
        style = ttk.Style()
        for name in ("vista", "winnative", "xpnative", "clam", "default"):
            if name not in style.theme_names():
                continue
            try:
                style.theme_use(name)
                return
            except tk.TclError:
                continue

    def _build_ui(self) -> None:
        self._apply_theme()

        # The whole content area scrolls: with 高级规则 expanded, 1366x768 class
        # screens cannot fit every option, so the outer canvas provides scrolling.
        outer = ttk.Frame(self.root)
        outer.pack(fill="both", expand=True)
        self.main_canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0)
        main_scroll = ttk.Scrollbar(outer, orient="vertical", command=self.main_canvas.yview)
        self.main_canvas.configure(yscrollcommand=main_scroll.set)
        self.main_canvas.pack(side="left", fill="both", expand=True)
        main_scroll.pack(side="right", fill="y")

        main = ttk.Frame(self.main_canvas, padding=10)
        self.main = main
        self._main_window = self.main_canvas.create_window((0, 0), window=main, anchor="nw")
        main.bind("<Configure>", self._on_main_configure)
        self.main_canvas.bind("<Configure>", self._on_main_canvas_resize)
        # one global wheel handler: routes to the sheet list or the main area
        self.root.bind_all("<MouseWheel>", self._on_wheel, add="+")

        self._build_guide(main)
        self._build_file_panel(main)
        self._build_advanced_panel(main)

        # Results stay hidden until the first scan, so the first screen only
        # offers "choose files -> start".
        self.result_area = ttk.Frame(main)
        self._build_result_area(self.result_area)

        self._bind_shortcuts()
        self.root.after(250, self._maybe_show_welcome)

    # ---- scrolling of the whole content area
    def _on_main_configure(self, _event=None) -> None:
        self._sync_main_height()

    def _on_main_canvas_resize(self, event) -> None:
        self.main_canvas.itemconfigure(self._main_window, width=event.width)
        self._sync_main_height()

    def _sync_main_height(self) -> None:
        """Content fills the viewport, but grows (and scrolls) when it does not fit."""
        if self._syncing_height:
            return
        self._syncing_height = True
        try:
            # let pack/grid settle so reqheight reflects the just-packed panels
            self.main.update_idletasks()
            height = max(self.main_canvas.winfo_height(), self.main.winfo_reqheight())
            self.main_canvas.itemconfigure(self._main_window, height=height)
            self.main_canvas.configure(scrollregion=self.main_canvas.bbox("all"))
        finally:
            self._syncing_height = False

    def _on_wheel(self, event) -> None:
        widget = event.widget
        steps = -1 * int(event.delta / 120) if event.delta else 0
        if not steps:
            return
        if isinstance(widget, (ttk.Treeview, tk.Listbox, tk.Text)):
            return  # these scroll themselves
        if self._is_inside(widget, self.sheet_canvas):
            self.sheet_canvas.yview_scroll(steps, "units")
            return
        if self._can_scroll_main():
            self.main_canvas.yview_scroll(steps, "units")

    def _can_scroll_main(self) -> bool:
        region = self.main_canvas.bbox("all")
        return bool(region) and region[3] > self.main_canvas.winfo_height()

    @staticmethod
    def _is_inside(widget, parent) -> bool:
        node = widget
        while node is not None:
            if node is parent:
                return True
            node = getattr(node, "master", None)
        return False

    # ---- three-step guide shown on the first screen only
    def _build_guide(self, parent: ttk.Frame) -> None:
        self.guide = tk.Frame(parent, bg="#eef3fb",
                              highlightbackground="#d6e2f5", highlightthickness=1)
        self.guide.pack(fill="x", pady=(0, 8))
        steps = ("① 拖入或选择 Excel 文件", "② 点「开始检查」", "③ 看结果、点行定位")
        for i, text in enumerate(steps):
            if i:
                tk.Label(self.guide, text="→", bg="#eef3fb", fg="#7a8ca6").pack(side="left", padx=4)
            tk.Label(self.guide, text=text, bg="#eef3fb", fg="#1f2d3d").pack(
                side="left", pady=6, padx=(10 if i == 0 else 0, 0)
            )
        tk.Label(self.guide, text="快捷键：Ctrl+O 添加 · Ctrl+Enter 开始 · Esc 取消",
                 bg="#eef3fb", fg="#6b7a8f").pack(side="right", padx=10)

    def _bind_shortcuts(self) -> None:
        self.root.bind_all("<Control-o>", lambda _e: self.add_files())
        self.root.bind_all("<Control-O>", lambda _e: self.add_files())
        for seq in ("<Control-Return>", "<Control-KP_Enter>"):
            self.root.bind_all(seq, lambda _e: self.start_scan())
        self.root.bind_all("<Escape>", lambda _e: self.cancel_scan())

    # ---- step 1: files + start
    def _build_file_panel(self, parent: ttk.Frame) -> None:
        file_frame = ttk.LabelFrame(parent, text=" 1  选择 Excel 文件 ", padding=8)
        file_frame.pack(fill="x")

        row = ttk.Frame(file_frame)
        row.pack(fill="x")
        ttk.Button(row, text="选择文件…", command=self.add_files, width=14).pack(side="left")
        self.scan_btn = ttk.Button(row, text="开始检查", command=self.start_scan, width=14)
        self.scan_btn.pack(side="left", padx=(8, 0))
        self.cancel_btn = ttk.Button(row, text="取消", command=self.cancel_scan, width=8,
                                     state="disabled")
        self.cancel_btn.pack(side="left", padx=(8, 0))
        ttk.Button(row, text="清空", command=self.clear_files, width=8).pack(side="left", padx=(8, 0))
        ttk.Button(row, text="移除选中", command=self.remove_selected_files, width=10).pack(
            side="left", padx=(8, 0)
        )
        self.file_count_var = tk.StringVar(value=self._idle_hint())
        ttk.Label(row, textvariable=self.file_count_var, foreground="#555").pack(side="left", padx=12)

        list_frame = ttk.Frame(file_frame)
        list_frame.pack(fill="x", pady=(6, 0))
        self.file_listbox = tk.Listbox(list_frame, height=3, activestyle="none",
                                       selectmode="extended", exportselection=False)
        self.file_listbox.pack(side="left", fill="both", expand=True)
        scroll_f = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_listbox.yview)
        scroll_f.pack(side="right", fill="y")
        self.file_listbox.config(yscrollcommand=scroll_f.set)

        status_row = ttk.Frame(file_frame)
        status_row.pack(fill="x", pady=(6, 0))
        self.progress = ttk.Progressbar(status_row, mode="determinate", length=240)
        self.progress.pack(side="left")
        self.status_var = tk.StringVar(value="就绪 — 选择文件后点击「开始检查」")
        ttk.Label(status_row, textvariable=self.status_var, foreground="#555").pack(side="left", padx=8)
        ttk.Label(status_row, text="双击结果行 = 复制单元格地址", foreground="#888").pack(side="right")

        self._setup_dnd()

    # ---- advanced rules, collapsed by default
    def _build_advanced_panel(self, parent: ttk.Frame) -> None:
        self.adv_toggle = ttk.Button(
            parent, text="▸ 高级规则（字符类型 / 工作表 / 跳过行数 / 公式）", command=self.toggle_advanced
        )
        self.adv_toggle.pack(anchor="w", pady=(8, 0))

        self.adv_frame = ttk.LabelFrame(parent, text=" 高级规则 ", padding=8)
        ttk.Label(self.adv_frame, text="检测字符类型（默认勾选 中文 / 标点 / 空格）：").grid(
            row=0, column=0, columnspan=4, sticky="w"
        )
        for i, t in enumerate(ALL_TYPES):
            var = tk.BooleanVar(value=(t in DEFAULT_TYPES))
            self.type_vars[t] = var
            chk = ttk.Checkbutton(self.adv_frame, text=TYPE_LABELS[t], variable=var)
            chk.grid(row=1 + i // 4, column=i % 4, sticky="w", padx=(0, 14), pady=2)
            self.type_checks[t] = chk
            self.tooltips.append(Tooltip(chk, TYPE_HINTS.get(t, "")))

        opt_row = ttk.Frame(self.adv_frame)
        opt_row.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        self.formula_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt_row, text="扫描公式文本", variable=self.formula_var).pack(side="left")

        # sheet scope: grouped checkboxes, all ticked by default
        sheet_box = ttk.LabelFrame(self.adv_frame, text=" 工作表范围（只检查勾选的工作表） ", padding=4)
        sheet_box.grid(row=5, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        bar = ttk.Frame(sheet_box)
        bar.pack(fill="x")
        ttk.Button(bar, text="全选", width=6,
                   command=lambda: self._set_all_sheets(True)).pack(side="left")
        ttk.Button(bar, text="全不选", width=8,
                   command=lambda: self._set_all_sheets(False)).pack(side="left", padx=4)
        self.sheet_hint_var = tk.StringVar(value="添加文件后会自动列出工作表；默认全选。")
        ttk.Label(bar, textvariable=self.sheet_hint_var, foreground="#777").pack(side="left", padx=8)

        holder = ttk.Frame(sheet_box)
        holder.pack(fill="x", pady=(4, 0))
        self.sheet_canvas = tk.Canvas(holder, height=104, highlightthickness=1,
                                      background="#fbfcfe", borderwidth=0)
        sb = ttk.Scrollbar(holder, orient="vertical", command=self.sheet_canvas.yview)
        self.sheet_canvas.configure(yscrollcommand=sb.set)
        self.sheet_canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.sheet_inner = ttk.Frame(self.sheet_canvas)
        self._sheet_window = self.sheet_canvas.create_window((0, 0), window=self.sheet_inner,
                                                             anchor="nw")
        self.sheet_inner.bind(
            "<Configure>",
            lambda e: self.sheet_canvas.configure(scrollregion=self.sheet_canvas.bbox("all")),
        )
        self.sheet_canvas.bind(
            "<Configure>",
            lambda e: self.sheet_canvas.itemconfigure(self._sheet_window, width=e.width),
        )

        skip_row = ttk.Frame(self.adv_frame)
        skip_row.grid(row=6, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        skip_label = ttk.Label(skip_row, text="跳过每个工作表开头的行数（表头/模板用）：")
        skip_label.pack(side="left")
        saved_skip = str(self.settings.get("skip_rows", 0))
        self.skip_rows_var = tk.StringVar(value=saved_skip if saved_skip.isdigit() else "0")
        self.skip_spin = ttk.Spinbox(skip_row, from_=0, to=9999, width=6,
                                     textvariable=self.skip_rows_var)
        self.skip_spin.pack(side="left", padx=(4, 8))
        ttk.Label(skip_row, text="只检查第 N+1 行及以下（单元格地址仍是表格真实位置）",
                  foreground="#777").pack(side="left")
        self.tooltips.append(
            Tooltip(self.skip_spin, "例如表头占前 4 行就填 4，扫描从第 5 行开始，前 4 行不再进结果。")
        )

    def toggle_advanced(self) -> None:
        self._adv_open = not self._adv_open
        if self._adv_open:
            self.adv_frame.pack(fill="x", pady=(6, 0), after=self.adv_toggle)
            self.adv_toggle.config(text="▾ 高级规则（字符类型 / 工作表 / 跳过行数 / 公式）")
        else:
            self.adv_frame.pack_forget()
            self.adv_toggle.config(text="▸ 高级规则（字符类型 / 工作表 / 跳过行数 / 公式）")
        self.root.after_idle(self._sync_main_height)

    # ---- sheet picker
    def _read_sheet_names(self, path: str) -> None:
        if path in self.sheet_names:
            return
        try:
            wb = load_workbook(path, read_only=True)
            try:
                self.sheet_names[path] = list(wb.sheetnames)
            finally:
                wb.close()
            self.sheet_errors.pop(path, None)
        except Exception as exc:  # noqa: BLE001 - one bad file must not stop the rest
            self.sheet_names[path] = []
            self.sheet_errors[path] = str(exc) or exc.__class__.__name__

    def _sync_sheet_choices(self, new_files=()) -> None:
        """Rebuild the sheet checklist from self.files, keeping existing ticks."""
        kept = {p: {s: v.get() for s, v in m.items()} for p, m in self.sheet_vars.items()}
        self.sheet_vars.clear()
        self.sheet_group_vars.clear()
        for cache in (self.sheet_names, self.sheet_errors):
            for stale in [k for k in cache if k not in self.files]:
                del cache[stale]
        for p in self.files:
            self._read_sheet_names(p)
        for w in self.sheet_inner.winfo_children():
            w.destroy()

        total = 0
        for p in self.files:
            names = self.sheet_names.get(p, [])
            prev = kept.get(p, {})
            self.sheet_vars[p] = {}
            group = tk.BooleanVar(value=bool(names))
            self.sheet_group_vars[p] = group
            ttk.Checkbutton(self.sheet_inner, text=f"{Path(p).name}  ({len(names)} 张)",
                            variable=group,
                            command=lambda path=p: self._toggle_group(path)).pack(anchor="w")
            err = self.sheet_errors.get(p)
            if err:
                ttk.Label(self.sheet_inner, text=f"      无法读取工作表：{err}",
                          foreground="#c0392b").pack(anchor="w")
                group.set(False)
                continue
            if not names:
                ttk.Label(self.sheet_inner, text="      （没有工作表）",
                          foreground="#777").pack(anchor="w")
                group.set(False)
                continue
            for sheet in names:
                var = tk.BooleanVar(value=prev.get(sheet, True))
                self.sheet_vars[p][sheet] = var
                ttk.Checkbutton(self.sheet_inner, text=f"      {sheet}", variable=var,
                                command=lambda path=p: self._on_sheet_toggle(path)).pack(anchor="w")
                total += 1
            self._sync_group_state(p)

        self._update_sheet_hint()
        failed = [f"{Path(p).name}：{self.sheet_errors[p]}" for p in new_files if p in self.sheet_errors]
        if failed:
            messagebox.showwarning(
                "部分文件的工作表读不出来",
                "这些文件会被跳过，其他文件照常扫描：\n" + "\n".join(failed),
            )

    def _toggle_group(self, path: str) -> None:
        value = self.sheet_group_vars[path].get()
        for var in self.sheet_vars.get(path, {}).values():
            var.set(value)
        self._update_sheet_hint()

    def _on_sheet_toggle(self, path: str) -> None:
        self._sync_group_state(path)
        self._update_sheet_hint()

    def _sync_group_state(self, path: str) -> None:
        vars_for_file = self.sheet_vars.get(path, {})
        group = self.sheet_group_vars.get(path)
        if group is not None and vars_for_file:
            # ticked as soon as anything inside is ticked; clicking then clears all
            group.set(any(v.get() for v in vars_for_file.values()))

    def _set_all_sheets(self, value: bool) -> None:
        for p, vars_for_file in self.sheet_vars.items():
            for var in vars_for_file.values():
                var.set(value)
            if p in self.sheet_group_vars:
                self.sheet_group_vars[p].set(value)
        self._update_sheet_hint()

    def _update_sheet_hint(self) -> None:
        total = sum(len(m) for m in self.sheet_vars.values())
        ticked = sum(1 for m in self.sheet_vars.values() for v in m.values() if v.get())
        if total:
            self.sheet_hint_var.set(f"共 {total} 张工作表，已勾选 {ticked} 张")
        else:
            self.sheet_hint_var.set("添加文件后会自动列出工作表；默认全选。")

    # ---- results: three panes
    def _build_result_area(self, parent: ttk.Frame) -> None:
        self.summary_var = tk.StringVar(value="")
        ttk.Label(parent, textvariable=self.summary_var, foreground="#305496",
                  font=("Segoe UI", 11, "bold")).pack(anchor="w")
        self.detail_var = tk.StringVar(value="")
        ttk.Label(parent, textvariable=self.detail_var, foreground="#555").pack(anchor="w", pady=(2, 6))

        paned = ttk.PanedWindow(parent, orient="horizontal")
        paned.pack(fill="both", expand=True)

        # left: workbook / worksheet tree
        left = ttk.LabelFrame(paned, text=" 2  文件 / 工作表 ", padding=4)
        self.sheet_tree = ttk.Treeview(left, show="tree", selectmode="browse")
        vs = ttk.Scrollbar(left, orient="vertical", command=self.sheet_tree.yview)
        self.sheet_tree.configure(yscrollcommand=vs.set)
        self.sheet_tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        self.sheet_tree.column("#0", width=210, stretch=True)
        self.sheet_tree.bind("<<TreeviewSelect>>", self._on_sheet_select)
        paned.add(left, weight=1)

        # middle: chips + list + pager
        mid = ttk.LabelFrame(paned, text=" 3  问题清单 ", padding=4)
        self.chips_frame = tk.Frame(mid)
        self.chips_frame.pack(fill="x", pady=(0, 4))

        toolbar = ttk.Frame(mid)
        toolbar.pack(fill="x", pady=(0, 4))
        ttk.Label(toolbar, text="搜索：").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(toolbar, textvariable=self.search_var, width=20)
        self.search_entry.pack(side="left", padx=4)
        self.search_entry.bind("<KeyRelease>", self._on_search)
        ttk.Label(toolbar, text="列：").pack(side="left", padx=(10, 0))
        self.col_var = tk.StringVar(value=ALL_COLUMNS)
        self.col_combo = ttk.Combobox(toolbar, textvariable=self.col_var, state="readonly",
                                      width=9, values=(ALL_COLUMNS,))
        self.col_combo.pack(side="left", padx=4)
        self.col_combo.bind("<<ComboboxSelected>>", self._on_col_filter)
        ttk.Button(toolbar, text="导出 CSV", command=self.export_csv, width=11).pack(side="right", padx=3)
        ttk.Button(toolbar, text="导出 Excel", command=self.export_excel, width=12).pack(side="right", padx=3)

        list_frame = ttk.Frame(mid)
        list_frame.pack(fill="both", expand=True)
        self.list_tree = ttk.Treeview(list_frame, columns=LIST_COLUMNS, show="headings",
                                      selectmode="browse", height=14)
        for col in LIST_COLUMNS:
            self.list_tree.heading(col, text=LIST_HEADS[col],
                                   command=lambda c=col: self._sort_by(c))
            self.list_tree.column(col, width=LIST_WIDTHS[col], anchor="w")
        saved_cols = self.settings.get("columns")
        if isinstance(saved_cols, dict):
            for c in LIST_COLUMNS:
                w = saved_cols.get(c)
                if isinstance(w, int) and w > 40:
                    self.list_tree.column(c, width=w)
        vs2 = ttk.Scrollbar(list_frame, orient="vertical", command=self.list_tree.yview)
        hs2 = ttk.Scrollbar(list_frame, orient="horizontal", command=self.list_tree.xview)
        self.list_tree.configure(yscrollcommand=vs2.set, xscrollcommand=hs2.set)
        self.list_tree.pack(side="left", fill="both", expand=True)
        vs2.pack(side="right", fill="y")
        hs2.pack(side="bottom", fill="x")
        self.list_tree.tag_configure("odd", background="#f5f7fa")
        for sev, color in SEVERITY_COLOR.items():
            self.list_tree.tag_configure(sev, foreground=color)
        self.list_tree.bind("<<TreeviewSelect>>", self._on_select)
        self.list_tree.bind("<Double-1>", self._on_row_double_click)

        pager = ttk.Frame(mid)
        pager.pack(fill="x", pady=(4, 0))
        self.prev_btn = ttk.Button(pager, text="← 上一页", width=10, command=self.prev_page)
        self.prev_btn.pack(side="left")
        self.next_btn = ttk.Button(pager, text="下一页 →", width=10, command=self.next_page)
        self.next_btn.pack(side="left", padx=4)
        self.page_var = tk.StringVar(value="")
        ttk.Label(pager, textvariable=self.page_var, foreground="#555").pack(side="left", padx=8)
        for sev in ("info", "warn", "error"):
            ttk.Label(pager, text=f"{SEVERITY_MARK[sev]} {SEVERITY_LABEL[sev]}",
                      foreground=SEVERITY_COLOR[sev]).pack(side="right", padx=(6, 0))
        ttk.Label(pager, text="颜色：", foreground="#555").pack(side="right")
        paned.add(mid, weight=3)

        # right: cell context
        right = ttk.LabelFrame(paned, text=" 4  单元格上下文 ", padding=6)
        self.addr_var = tk.StringVar(value="未选中")
        ttk.Label(right, textvariable=self.addr_var, font=("Consolas", 10, "bold")).pack(anchor="w")
        self.meta_var = tk.StringVar(value="点击列表中的任意一行（双击可复制地址），这里显示原值并高亮命中字符。")
        ttk.Label(right, textvariable=self.meta_var, foreground="#555", wraplength=300,
                  justify="left").pack(anchor="w", pady=(2, 4))

        btn_row = ttk.Frame(right)
        btn_row.pack(side="bottom", fill="x", pady=(6, 0))
        self.copy_addr_btn = ttk.Button(btn_row, text="复制地址", width=10,
                                        command=self.copy_address, state="disabled")
        self.copy_addr_btn.pack(side="left", padx=(0, 4))
        self.copy_char_btn = ttk.Button(btn_row, text="复制字符", width=10,
                                        command=self.copy_char, state="disabled")
        self.copy_char_btn.pack(side="left", padx=(0, 4))
        self.copy_value_btn = ttk.Button(btn_row, text="复制原文", width=10,
                                         command=self.copy_value, state="disabled")
        self.copy_value_btn.pack(side="left")

        text_frame = ttk.Frame(right)
        text_frame.pack(fill="both", expand=True)
        self.context_text = tk.Text(text_frame, height=6, wrap="char", relief="flat",
                                    borderwidth=1, background="#fbfcfe")
        vs3 = ttk.Scrollbar(text_frame, orient="vertical", command=self.context_text.yview)
        self.context_text.configure(yscrollcommand=vs3.set)
        self.context_text.pack(side="left", fill="both", expand=True)
        vs3.pack(side="right", fill="y")
        self.context_text.tag_configure("hit", background="#ffe08a")
        self.context_text.configure(state="disabled")
        paned.add(right, weight=2)

    # ---------------------------------------------------------------- files
    def add_files(self) -> None:
        picked = filedialog.askopenfilenames(
            title="选择 Excel 文件",
            initialdir=self.last_dir or None,
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if not picked:
            return
        self.last_dir = str(Path(picked[0]).parent)
        added: list[str] = []
        for p in picked:
            if p not in self.files:
                self.files.append(p)
                self.file_listbox.insert("end", p)
                added.append(p)
        self._update_file_count()
        if added:
            self._sync_sheet_choices(added)

    def remove_selected_files(self) -> None:
        picked = list(self.file_listbox.curselection())
        if not picked:
            messagebox.showinfo("未选中文件", "请先在文件列表里点选要移除的文件（Ctrl/Shift 可多选）。")
            return
        for index in reversed(picked):
            self.file_listbox.delete(index)
            del self.files[index]
        self._update_file_count()
        self._sync_sheet_choices()
        self.status_var.set(f"已移除 {len(picked)} 个文件")

    def clear_files(self) -> None:
        self.files.clear()
        self.file_listbox.delete(0, "end")
        self._update_file_count()
        self._sync_sheet_choices()

    def _update_file_count(self) -> None:
        if not self.files:
            self.file_count_var.set(self._idle_hint())
        else:
            self.file_count_var.set(f"已选择 {len(self.files)} 个文件")

    def _idle_hint(self) -> str:
        if HAS_DND:
            return "拖入或点「选择文件…」添加 · 支持 .xlsx / .xlsm，可多选"
        return "点「选择文件…」添加 · 支持 .xlsx / .xlsm，可多选"

    # ---------------------------------------------------------------- drag & drop
    def _setup_dnd(self) -> None:
        if not HAS_DND:
            return
        for widget in (self.root, self.file_listbox):
            try:
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
                self.dnd_targets.append(widget)
            except Exception:  # noqa: BLE001 - tkdnd runtime missing at startup
                pass

    def _on_drop(self, event) -> None:
        # tkdnd hands over a Tcl list; backslashes would be read as escapes, so
        # normalise them to forward slashes (Windows accepts both) first.
        data = str(event.data).replace("\\", "/")
        try:
            entries = self.root.tk.splitlist(data)
        except tk.TclError:
            entries = [data]
        added: list[str] = []
        ignored: list[str] = []
        duplicates: list[str] = []
        for entry in entries:
            path = Path(entry)
            if path.suffix.lower() not in (".xlsx", ".xlsm") or not path.is_file():
                ignored.append(path.name or str(entry))
                continue
            text = str(path)
            if text in self.files:
                duplicates.append(path.name)
                continue
            self.files.append(text)
            self.file_listbox.insert("end", text)
            added.append(path.name)

        if added:
            self._update_file_count()
            self._sync_sheet_choices(added)
            self.status_var.set(f"已拖入 {len(added)} 个文件，点击「开始检查」即可扫描")

        notes: list[str] = []
        if ignored:
            preview = "、".join(ignored[:5])
            if len(ignored) > 5:
                preview += f" 等 {len(ignored)} 个"
            notes.append(f"已忽略（不是 .xlsx/.xlsm 文件，或无法读取）：\n{preview}")
        if duplicates:
            preview = "、".join(duplicates[:5])
            if len(duplicates) > 5:
                preview += f" 等 {len(duplicates)} 个"
            notes.append(f"已在列表中，未重复添加：\n{preview}")
        if notes:
            messagebox.showwarning("部分文件未添加", "\n\n".join(notes))

    # ---------------------------------------------------------------- scan
    def start_scan(self) -> None:
        if self.scanning:
            return
        if not self.files:
            messagebox.showwarning("未选择文件", "请先添加至少一个 Excel 文件。")
            return
        enabled = tuple(t for t, v in self.type_vars.items() if v.get())
        if not enabled:
            messagebox.showwarning("未选择类型", "请至少勾选一种要检测的字符类型。")
            return
        missing = [p for p in self.files if not Path(p).exists()]
        if missing:
            messagebox.showerror("文件不存在", "以下文件已不存在，请从列表移除：\n" + "\n".join(missing))
            return

        sheets_by_file = {
            p: tuple(s for s, v in self.sheet_vars.get(p, {}).items() if v.get())
            for p in self.files
        }
        if not any(sheets_by_file.values()):
            messagebox.showwarning(
                "未选择工作表",
                "没有勾选任何工作表。请展开「高级规则 → 工作表范围」，至少勾选一张。",
            )
            return
        skip_text = self.skip_rows_var.get().strip() or "0"
        if not skip_text.isdigit():
            messagebox.showwarning("跳过行数无效", "「跳过开头行数」请填写 0 或正整数。")
            return
        # Read every Tk variable here, on the UI thread; touching them inside the
        # worker is not safe.
        scan_formulas = self.formula_var.get()
        skip_rows = int(skip_text)
        paths = list(self.files)
        self.scanning = True
        self.cancel_event = threading.Event()
        cancel = self.cancel_event
        if self.guide.winfo_manager():
            self.guide.pack_forget()   # the three-step guide is only for the first screen
        self.scan_btn.config(state="disabled")
        self.cancel_btn.config(state="normal")
        self.progress["value"] = 0
        self.status_var.set("扫描中…")
        self.root.update_idletasks()

        def worker() -> None:
            def prog(done: int, total: int, msg: str) -> None:
                self.root.after(0, lambda: self._on_progress(done, total, msg))

            try:
                result = scan_files(
                    paths,
                    enabled_types=enabled,
                    sheets_by_file=sheets_by_file,
                    scan_formulas=scan_formulas,
                    skip_rows=skip_rows,
                    progress=prog,
                    cancel=cancel,
                )
            except Exception as exc:  # noqa: BLE001
                # Bind the message now: `exc` is deleted when this block exits,
                # so a closure over it would raise NameError inside Tk's callback.
                message = str(exc) or exc.__class__.__name__
                self.root.after(0, lambda m=message: self._on_error(m))
                return
            self.root.after(0, lambda: self._on_done(result))

        threading.Thread(target=worker, daemon=True).start()

    def cancel_scan(self) -> None:
        if not self.scanning or self.cancel_event is None:
            return
        self.cancel_event.set()
        self.cancel_btn.config(state="disabled")
        self.status_var.set("正在取消…")

    def _finish_scan(self) -> None:
        self.scanning = False
        self.cancel_event = None
        self.scan_btn.config(state="normal")
        self.cancel_btn.config(state="disabled")

    def _on_progress(self, done: int, total: int, msg: str) -> None:
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = done
        self.status_var.set(msg)

    def _on_error(self, msg: str) -> None:
        self._finish_scan()
        self.progress["value"] = 0
        self.status_var.set("扫描失败")
        messagebox.showerror("扫描出错", msg)

    def _on_done(self, result: ScanResult) -> None:
        self._finish_scan()
        self.result = result
        self.active_type = None
        self.active_col = None
        self.col_var.set(ALL_COLUMNS)
        self._populate_col_options()
        self.page = 0
        self._update_summary()
        self._populate_sheet_tree()
        if not self._result_shown:
            self.result_area.pack(fill="both", expand=True, pady=(8, 0))
            self._result_shown = True
        self.root.after_idle(self._sync_main_height)

        err = f" | 有 {len(result.errors)} 个文件未能读取" if result.errors else ""
        if result.cancelled:
            self.status_var.set(f"已取消 — 已扫描 {result.cells} 个文本单元格" + err)
        else:
            self.status_var.set("扫描完成" + err)
        if result.errors:
            messagebox.showwarning("部分文件未能读取", "\n".join(result.errors))

    # ---------------------------------------------------------------- results
    def _update_summary(self) -> None:
        if not self.result:
            self.summary_var.set("")
            self.detail_var.set("")
            return
        rows = self.result.rows
        prefix = "已取消（以下为部分结果）· " if self.result.cancelled else ""
        if not rows:
            self.summary_var.set(
                f"{prefix}未发现异常（已检查 {self.result.cells} 个文本单元格 / "
                f"{self.result.sheets} 张工作表）"
            )
            self.detail_var.set("")
            return
        cells = {(r.workbook, r.sheet, r.cell) for r in rows}
        sheets = {(r.workbook, r.sheet) for r in rows}
        self.summary_var.set(
            f"{prefix}发现 {len(rows)} 处问题 · 涉及 {len(cells)} 个单元格 · {len(sheets)} 张工作表"
            f"（已检查 {self.result.cells} 个文本单元格）"
        )
        sev_counts = {"error": 0, "warn": 0, "info": 0}
        type_counts: dict[str, int] = {}
        for r in rows:
            sev_counts[SEVERITY.get(r.char_type, "info")] += 1
            type_counts[r.char_type] = type_counts.get(r.char_type, 0) + 1
        rollup = " ｜ ".join(
            f"{SEVERITY_LABEL[s]} {sev_counts[s]} 处" for s in ("error", "warn", "info")
        )
        detail = "、".join(
            f"{TYPE_LABELS.get(t, t)} {n}"
            for t, n in sorted(type_counts.items(), key=lambda kv: -kv[1])
        )
        self.detail_var.set(f"{rollup}　·　类别分布：{detail}")

    def _populate_sheet_tree(self) -> None:
        for item in self.sheet_tree.get_children():
            self.sheet_tree.delete(item)
        self.tree_targets.clear()
        rows = self.result.rows if self.result else []
        per_book: dict[str, int] = {}
        per_sheet: dict[tuple[str, str], int] = {}
        for r in rows:
            per_book[r.workbook] = per_book.get(r.workbook, 0) + 1
            per_sheet[(r.workbook, r.sheet)] = per_sheet.get((r.workbook, r.sheet), 0) + 1

        all_iid = "n0"
        self.sheet_tree.insert("", "end", iid=all_iid, text=f"全部文件  ({len(rows)})", open=True)
        self.tree_targets[all_iid] = (None, None)

        books: dict[str, list[str]] = {}
        if self.result:
            books = dict(self.result.sheets_by_workbook)
        # keep a file node even when every sheet was skipped or unreadable
        for p in self.files:
            books.setdefault(Path(p).name, [])

        first_file_iid = None
        for n, (book, sheets) in enumerate(books.items(), start=1):
            iid_f = f"n{n}"
            self.sheet_tree.insert(all_iid, "end", iid=iid_f,
                                   text=f"{book}  ({per_book.get(book, 0)})", open=True)
            self.tree_targets[iid_f] = (book, None)
            if first_file_iid is None:
                first_file_iid = iid_f
            for m, sheet in enumerate(sheets, start=1):
                iid_s = f"n{n}_{m}"
                self.sheet_tree.insert(
                    iid_f, "end", iid=iid_s,
                    text=f"{sheet}  ({per_sheet.get((book, sheet), 0)})",
                )
                self.tree_targets[iid_s] = (book, sheet)

        target = all_iid if len(books) <= 1 or first_file_iid is None else first_file_iid
        self.file_filter = self.tree_targets.get(target, (None, None))
        self.sheet_tree.selection_set(target)
        self.sheet_tree.see(target)
        self._refresh()

    def _on_sheet_select(self, _event=None) -> None:
        sel = self.sheet_tree.selection()
        if not sel:
            return
        self.file_filter = self.tree_targets.get(sel[0], (None, None))
        self.page = 0
        self._refresh()

    def _on_search(self, _event=None) -> None:
        self.page = 0
        self._refresh()

    # ---- column filter
    @staticmethod
    def _col_letter(cell: str) -> str:
        return cell.rstrip("0123456789")

    def _populate_col_options(self) -> None:
        """Options come from the columns that actually produced hits."""
        rows = self.result.rows if self.result else []
        letters = {self._col_letter(r.cell) for r in rows if self._col_letter(r.cell)}
        ordered = sorted(letters, key=lambda c: (len(c), c))
        self.col_combo.configure(values=(ALL_COLUMNS, *ordered))

    def _on_col_filter(self, _event=None) -> None:
        value = self.col_var.get()
        self.active_col = None if value == ALL_COLUMNS else value
        self.page = 0
        self._refresh()

    def _base_rows(self) -> list[ScanRow]:
        """Rows for the selected workbook/sheet, column and search box."""
        if not self.result:
            return []
        book, sheet = self.file_filter
        rows = self.result.rows
        if book is not None and sheet is None:
            rows = [r for r in rows if r.workbook == book]
        elif sheet is not None:
            rows = [r for r in rows if r.workbook == book and r.sheet == sheet]
        if self.active_col:
            rows = [r for r in rows if self._col_letter(r.cell) == self.active_col]
        q = self.search_var.get().strip().lower()
        if q:
            rows = [r for r in rows if q in f"{r.cell}{r.samples}{r.codepoints}{r.value}{r.sheet}".lower()]
        return rows

    def _filtered_rows(self) -> list[ScanRow]:
        rows = self._base_rows()
        if self.active_type:
            rows = [r for r in rows if r.char_type == self.active_type]
        if self.sort_col:
            rows = sorted(rows, key=self._sort_key, reverse=self.sort_reverse)
        return rows

    def _sort_key(self, r: ScanRow):
        col = self.sort_col
        if col == "cell":
            return (len(r.cell), r.cell)
        if col == "type":
            return TYPE_LABELS.get(r.char_type, r.char_type)
        if col == "char":
            return r.samples
        if col == "context":
            return r.value
        return r.sheet

    def _sort_by(self, col: str) -> None:
        if self.sort_col == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_col, self.sort_reverse = col, False
        for c in LIST_COLUMNS:
            arrow = ""
            if c == self.sort_col:
                arrow = " ▼" if self.sort_reverse else " ▲"
            self.list_tree.heading(c, text=LIST_HEADS[c] + arrow)
        self.page = 0
        self._render_list()

    @staticmethod
    def _snippet(r: ScanRow, span: int = 14) -> str:
        text = r.value
        if not text:
            return ""
        i = r.index if 0 <= r.index < len(text) else 0
        a = max(0, i - span)
        b = min(len(text), i + span + 1)
        out = text[a:b]
        return ("…" if a > 0 else "") + out + ("…" if b < len(text) else "")

    def _refresh(self, rebuild_chips: bool = True) -> None:
        if rebuild_chips:
            self._update_chips()
        self._render_list()

    def _update_chips(self) -> None:
        for w in self.chips_frame.winfo_children():
            w.destroy()
        base = self._base_rows()
        counts: dict[str, int] = {}
        for r in base:
            counts[r.char_type] = counts.get(r.char_type, 0) + 1

        def add(text: str, value: str | None) -> None:
            active = self.active_type == value
            tk.Button(
                self.chips_frame, text=text, relief="flat", bd=0, padx=8, pady=2,
                cursor="hand2", bg="#305496" if active else "#eef1f7",
                fg="white" if active else "#1f2d3d",
                activebackground="#3f6cb5" if active else "#dde3ee",
                activeforeground="white" if active else "#1f2d3d",
                command=lambda v=value: self._set_category(v),
            ).pack(side="left", padx=(0, 6))

        add(f"全部 {len(base)}", None)
        for t in ALL_TYPES:
            n = counts.get(t, 0)
            if n:
                sev = SEVERITY.get(t, "info")
                add(f"{SEVERITY_MARK[sev]} {TYPE_LABELS[t]} {n}", t)

    def _set_category(self, value: str | None) -> None:
        self.active_type = value
        self.page = 0
        self._update_chips()
        self._render_list()

    def _render_list(self) -> None:
        for item in self.list_tree.get_children():
            self.list_tree.delete(item)
        self.rows_by_iid.clear()
        self._clear_context()

        rows = self._filtered_rows()
        self.page_rows = rows
        total = len(rows)
        pages = max(1, (total + PAGE_SIZE - 1) // PAGE_SIZE)
        if self.page >= pages:
            self.page = pages - 1
        start = self.page * PAGE_SIZE
        for i, r in enumerate(rows[start:start + PAGE_SIZE]):
            char_disp = r.samples if len(r.samples) <= 4 else r.samples[:4] + "…"
            sev = SEVERITY.get(r.char_type, "info")
            tags = (("odd",) if i % 2 else ()) + (sev,)
            iid = self.list_tree.insert(
                "", "end",
                values=(r.sheet, r.cell, char_disp,
                        f"{SEVERITY_MARK[sev]} {TYPE_LABELS.get(r.char_type, r.char_type)}",
                        self._snippet(r)),
                tags=tags,
            )
            self.rows_by_iid[iid] = r

        self.page_var.set(f"第 {self.page + 1}/{pages} 页 · 共 {total} 条")
        self.prev_btn.config(state="normal" if self.page > 0 else "disabled")
        self.next_btn.config(state="normal" if self.page < pages - 1 else "disabled")

    def prev_page(self) -> None:
        if self.page > 0:
            self.page -= 1
            self._render_list()

    def next_page(self) -> None:
        self.page += 1
        self._render_list()

    # ---------------------------------------------------------------- context
    def _selected_row(self) -> ScanRow | None:
        sel = self.list_tree.selection()
        if not sel:
            return None
        return self.rows_by_iid.get(sel[0])

    def _on_select(self, _event=None) -> None:
        r = self._selected_row()
        if r is None:
            self._clear_context()
            return
        self.addr_var.set(f"{r.sheet}!{r.cell}")
        sev = SEVERITY.get(r.char_type, "info")
        self.meta_var.set(
            f"{SEVERITY_MARK[sev]} {TYPE_LABELS.get(r.char_type, r.char_type)}"
            f"（{SEVERITY_LABEL[sev]}）· 共 {r.count} 处 · 文件：{r.workbook}"
        )
        for btn in (self.copy_addr_btn, self.copy_char_btn, self.copy_value_btn):
            btn.config(state="normal")
        self._render_context(r)

    def _on_row_double_click(self, event) -> None:
        iid = self.list_tree.identify_row(event.y)
        if not iid:
            return
        self.list_tree.selection_set(iid)
        row = self.rows_by_iid.get(iid)
        if row:
            self._copy(f"{row.sheet}!{row.cell}", "单元格地址")

    def _render_context(self, r: ScanRow) -> None:
        """Show the original text, highlighting every char of the hit class."""
        t = self.context_text
        t.configure(state="normal")
        t.delete("1.0", "end")
        for ch in r.value:
            if classify_char(ch) == r.char_type:
                t.insert("end", ch, ("hit",))
            else:
                t.insert("end", ch)
        t.configure(state="disabled")

    def _clear_context(self) -> None:
        self.addr_var.set("未选中")
        self.meta_var.set("点击列表中的任意一行（双击可复制地址），这里显示原值并高亮命中字符。")
        self.context_text.configure(state="normal")
        self.context_text.delete("1.0", "end")
        self.context_text.configure(state="disabled")
        for btn in (self.copy_addr_btn, self.copy_char_btn, self.copy_value_btn):
            btn.config(state="disabled")

    def _copy(self, text: str, what: str) -> None:
        if not text:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set(f"已复制{what}：{text[:40]}")

    def copy_address(self) -> None:
        r = self._selected_row()
        if r:
            self._copy(f"{r.sheet}!{r.cell}", "单元格地址")

    def copy_char(self) -> None:
        r = self._selected_row()
        if not r:
            return
        ch = r.value[r.index] if 0 <= r.index < len(r.value) else r.samples[:1]
        self._copy(ch, "字符")

    def copy_value(self) -> None:
        r = self._selected_row()
        if r:
            self._copy(r.value, "原文")

    # ---------------------------------------------------------------- export
    def _check_result(self) -> bool:
        if not self.result:
            messagebox.showinfo("无结果", "请先扫描，再导出报告。")
            return False
        return True

    def export_csv(self) -> None:
        if not self._check_result():
            return
        target = filedialog.asksaveasfilename(
            title="导出 CSV", defaultextension=".csv", initialdir=self.last_dir or None,
            filetypes=[("CSV 文件", "*.csv")], initialfile="字符检测报告.csv",
        )
        if not target:
            return
        self.last_dir = str(Path(target).parent)
        try:
            export_csv(self.result, target)
            messagebox.showinfo("导出成功", f"已保存：\n{target}")
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("导出失败", str(exc))

    def export_excel(self) -> None:
        if not self._check_result():
            return
        target = filedialog.asksaveasfilename(
            title="导出 Excel 报告", defaultextension=".xlsx", initialdir=self.last_dir or None,
            filetypes=[("Excel 文件", "*.xlsx")], initialfile="字符检测报告.xlsx",
        )
        if not target:
            return
        self.last_dir = str(Path(target).parent)
        try:
            export_excel(self.result, target)
            messagebox.showinfo("导出成功", f"已保存：\n{target}")
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("导出失败", str(exc))

    # ---------------------------------------------------------------- first run
    def _maybe_show_welcome(self) -> None:
        if self.settings.get("seen_welcome"):
            return
        top = tk.Toplevel(self.root)
        self._welcome_top = top
        top.title("使用提示")
        top.transient(self.root)
        top.resizable(False, False)
        body = (
            "• 可以把 .xlsx / .xlsm 文件直接拖进窗口，也可以点「选择文件…」\n"
            "• 默认只检查 中文 / 标点 / 空格 三类，其余类型在「高级规则」里勾选\n"
            "• 选中结果行可复制地址，双击结果行也能复制"
        )
        ttk.Label(top, text="欢迎使用 单元格字符检测工具",
                  font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=16, pady=(14, 6))
        ttk.Label(top, text=body, justify="left").pack(anchor="w", padx=16)
        ttk.Checkbutton(top, text="不再显示", variable=self._welcome_var).pack(
            anchor="w", padx=16, pady=(10, 0)
        )
        ttk.Button(top, text="知道了", width=10, command=self._close_welcome).pack(
            anchor="e", padx=16, pady=10
        )
        top.protocol("WM_DELETE_WINDOW", self._close_welcome)
        top.grab_set()

    def _close_welcome(self) -> None:
        if self._welcome_var.get():
            self.settings["seen_welcome"] = True
            save_settings(self.settings)
        if self._welcome_top is not None:
            self._welcome_top.destroy()
            self._welcome_top = None

    # ---------------------------------------------------------------- settings
    def on_close(self) -> None:
        data = dict(self.settings)
        try:
            data["geometry"] = self.root.geometry()
        except tk.TclError:
            pass
        try:
            data["columns"] = {c: int(self.list_tree.column(c, "width")) for c in LIST_COLUMNS}
        except tk.TclError:
            pass
        if self.last_dir:
            data["last_dir"] = self.last_dir
        try:
            data["skip_rows"] = int(self.skip_rows_var.get().strip() or 0)
        except (tk.TclError, ValueError):
            data["skip_rows"] = 0
        save_settings(data)
        self.root.destroy()


def create_root() -> tk.Tk:
    """Prefer a Tk that understands native file drag & drop."""
    if TkinterDnD is not None:
        try:
            return TkinterDnD.Tk()
        except Exception:  # noqa: BLE001 - tkdnd binaries unavailable
            pass
    return tk.Tk()


def main() -> None:
    enable_dpi_awareness()
    root = create_root()
    try:
        root.tk.call("tk", "scaling", root.winfo_fpixels("1i") / 72.0)
    except tk.TclError:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
