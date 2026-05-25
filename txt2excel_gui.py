from __future__ import annotations

import json
import math
import re
import subprocess
import sys
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from tkinter import (
    BOTH,
    BOTTOM,
    END,
    LEFT,
    RIGHT,
    TOP,
    VERTICAL,
    Canvas,
    Checkbutton,
    Entry,
    Frame,
    IntVar,
    Label,
    Listbox,
    Menu,
    PhotoImage,
    Scrollbar,
    StringVar,
    TclError,
    Tk,
    Toplevel,
    filedialog,
    messagebox,
)
from tkinter import simpledialog
from tkinter import ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


PROJECT_DIR = Path(__file__).resolve().parent
VENDOR_DIR = PROJECT_DIR / "vendor"
if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

try:
    from tkinterdnd2 import DND_FILES
    from tkinterdnd2 import Tk as DnDTk
except Exception as exc:
    DND_FILES = None
    DnDTk = None
    DND_IMPORT_ERROR = exc
else:
    DND_IMPORT_ERROR = None


APP_TITLE = "txt2excel"
PREVIEW_ROWS = 12
EXPORT_PREVIEW_ROWS = 20
FORMULAS_PATH = PROJECT_DIR / "saved_formulas.json"
CONFIG_PATH = PROJECT_DIR / "txt2excel_config.json"
LOGO_ICON_PATH = PROJECT_DIR / "assets" / "txt2excel_icon.png"
LOGO_ICO_PATH = PROJECT_DIR / "assets" / "txt2excel.ico"
DEFAULT_FILE_DIR = Path("D:/")

BG = "#f5f5f7"
PANEL = "#ffffff"
SIDEBAR = "#e9edf3"
TEXT = "#1d1d1f"
MUTED = "#6e6e73"
BORDER = "#d2d2d7"
ACCENT = "#007aff"
ACCENT_DARK = "#0064d2"
ROW_ALT = "#fafafa"


@dataclass
class ColumnChoice:
    selected: bool = False
    output_name: str = ""


@dataclass
class TextFileData:
    path: Path
    rows: list[list[str]]
    max_cols: int
    choices: dict[int, ColumnChoice] = field(default_factory=dict)

    @property
    def display_name(self) -> str:
        return self.path.name


SelectedColumn = tuple[TextFileData, int, str]


@dataclass
class ExportColumn:
    data: TextFileData | None
    col_index: int | None
    output_name: str
    formula: str = ""
    source_column: "ExportColumn | None" = None

    def as_tuple(self) -> SelectedColumn:
        if self.data is None or self.col_index is None:
            raise ValueError("Formula columns cannot be converted to a raw selected column.")
        return (self.data, self.col_index, self.output_name)

    @property
    def is_formula(self) -> bool:
        return bool(self.formula)

    @property
    def source_label(self) -> str:
        if self.is_formula:
            return f"公式：{self.formula}"
        if self.data is None or self.col_index is None:
            return "未知来源"
        return f"{self.data.display_name} 第 {self.col_index + 1} 列"

    def raw_value(self, row_index: int):
        if self.data is None or self.col_index is None:
            return ""
        if row_index >= len(self.data.rows) or self.col_index >= len(self.data.rows[row_index]):
            return ""
        return safe_sheet_value(self.data.rows[row_index][self.col_index])

    def max_rows(self) -> int:
        if self.is_formula and self.source_column is not None:
            return self.source_column.max_rows()
        if self.data is None:
            return 0
        return len(self.data.rows)


def read_table(path: Path) -> list[list[str]]:
    rows: list[list[str]] = []
    with path.open("r", encoding="utf-8-sig", errors="replace") as file:
        for line in file:
            line = line.strip()
            if line:
                rows.append(re.split(r"\s+", line))
    return rows


def safe_sheet_value(value: str):
    if value == "":
        return ""
    try:
        number = float(value)
    except ValueError:
        return value
    if number.is_integer():
        return int(number)
    return number


def safe_excel_value(value):
    if value is None:
        return ""
    return value


def value_as_optional_float(value) -> float | None:
    if value in ("", None):
        return None
    if isinstance(value, datetime):
        return float(value.toordinal())
    if isinstance(value, date):
        return float(value.toordinal())
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def value_as_plot_float(value, fallback: float) -> float:
    number = value_as_optional_float(value)
    return fallback if number is None else number


def load_saved_formulas() -> dict[str, str]:
    if not FORMULAS_PATH.exists():
        return {}
    try:
        data = json.loads(FORMULAS_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    if not isinstance(data, dict):
        return {}
    return {str(name): str(formula) for name, formula in data.items()}


def save_saved_formulas(formulas: dict[str, str]) -> None:
    FORMULAS_PATH.write_text(json.dumps(formulas, ensure_ascii=False, indent=2), encoding="utf-8")


def load_config() -> dict[str, str]:
    if not CONFIG_PATH.exists():
        return {}
    try:
        data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    if not isinstance(data, dict):
        return {}
    return {str(key): str(value) for key, value in data.items()}


def save_config(config: dict[str, str]) -> None:
    CONFIG_PATH.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")


def default_initial_dir(config_key: str = "") -> str:
    config = load_config()
    if config_key:
        saved_dir = config.get(config_key, "")
        if saved_dir and Path(saved_dir).exists():
            return saved_dir
    if DEFAULT_FILE_DIR.exists():
        return str(DEFAULT_FILE_DIR)
    return str(PROJECT_DIR)


def is_d_drive_path(path: Path) -> bool:
    return path.drive.upper() == "D:"


def column_letter_to_index(letters: str) -> int:
    result = 0
    for char in letters.upper():
        result = result * 26 + (ord(char) - ord("A") + 1)
    return result - 1


def value_as_float(value) -> float:
    if value in ("", None):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


SAFE_FORMULA_NAMES = {
    "abs": abs,
    "min": min,
    "max": max,
    "round": round,
    "pow": pow,
    "sqrt": math.sqrt,
    "log": math.log,
    "log10": math.log10,
    "exp": math.exp,
    "sin": math.sin,
    "cos": math.cos,
    "tan": math.tan,
    "pi": math.pi,
    "e": math.e,
}


def evaluate_formula(formula: str, row_index: int, columns: list[ExportColumn], current_source: ExportColumn | None = None):
    expression = formula.strip()
    if expression.startswith("="):
        expression = expression[1:]
    expression = expression.replace("^", "**")

    def replace_cell(match: re.Match[str]) -> str:
        column_index = column_letter_to_index(match.group(1))
        if column_index < 0 or column_index >= len(columns):
            return "0"
        return str(value_as_float(column_value(columns[column_index], row_index, columns)))

    expression = re.sub(r"\b([A-Za-z]{1,3})(\d+)\b", replace_cell, expression)
    x_value = 0.0
    if current_source is not None:
        x_value = value_as_float(column_value(current_source, row_index, columns))
    local_names = dict(SAFE_FORMULA_NAMES)
    local_names.update({"x": x_value, "X": x_value})
    result = eval(expression, {"__builtins__": {}}, local_names)
    if isinstance(result, float) and result.is_integer():
        return int(result)
    return result


def column_value(column: ExportColumn, row_index: int, columns: list[ExportColumn]):
    if column.is_formula:
        source_column = column.source_column
        if source_column is None and column.data is not None and column.col_index is not None:
            source_column = ExportColumn(data=column.data, col_index=column.col_index, output_name=column.output_name)
        return evaluate_formula(column.formula, row_index, columns, source_column)
    return column.raw_value(row_index)


def draw_rounded_rect(canvas: Canvas, x1: int, y1: int, x2: int, y2: int, radius: int, **kwargs) -> None:
    radius = min(radius, int((x2 - x1) / 2), int((y2 - y1) / 2))
    points = [
        x1 + radius,
        y1,
        x2 - radius,
        y1,
        x2,
        y1,
        x2,
        y1 + radius,
        x2,
        y2 - radius,
        x2,
        y2,
        x2 - radius,
        y2,
        x1 + radius,
        y2,
        x1,
        y2,
        x1,
        y2 - radius,
        x1,
        y1 + radius,
        x1,
        y1,
    ]
    canvas.create_polygon(points, smooth=True, splinesteps=18, **kwargs)


class RoundedPanel(Canvas):
    def __init__(
        self,
        master,
        fill: str = PANEL,
        bg: str = BG,
        radius: int = 18,
        padding: int = 14,
        border: str = "#e5e5ea",
        **kwargs,
    ):
        super().__init__(master, bg=bg, highlightthickness=0, bd=0, **kwargs)
        self.fill = fill
        self.radius = radius
        self.padding = padding
        self.border = border
        self.body = Frame(self, bg=fill)
        self.window_id = self.create_window((padding, padding), window=self.body, anchor="nw")
        self.bind("<Configure>", self._redraw)

    def _redraw(self, event) -> None:
        self.delete("panel")
        width = max(event.width, 2)
        height = max(event.height, 2)
        draw_rounded_rect(
            self,
            1,
            1,
            width - 1,
            height - 1,
            self.radius,
            fill=self.fill,
            outline=self.border,
            tags="panel",
        )
        self.tag_lower("panel")
        inner_width = max(width - self.padding * 2, 1)
        inner_height = max(height - self.padding * 2, 1)
        self.coords(self.window_id, self.padding, self.padding)
        self.itemconfigure(self.window_id, width=inner_width, height=inner_height)


class TxtToExcelApp:
    def __init__(self, root: Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1180x740")
        self.root.minsize(980, 620)
        self.root.configure(bg=BG)

        self.files: list[TextFileData] = []
        self.current_index: int | None = None
        self.column_vars: dict[int, tuple[IntVar, StringVar]] = {}
        self.undo_stack: list[dict] = []
        self.redo_stack: list[dict] = []
        self.restoring_state = False
        self.logo_icon_image = None

        self._load_branding()
        self._configure_styles()
        self._build_layout()
        self._enable_drag_drop()
        self.root.bind("<Control-z>", self.undo_global_change)
        self.root.bind("<Control-Z>", self.undo_global_change)
        self.root.bind("<Control-y>", self.redo_global_change)
        self.root.bind("<Control-Y>", self.redo_global_change)

    def _load_branding(self) -> None:
        try:
            if LOGO_ICO_PATH.exists():
                self.root.iconbitmap(str(LOGO_ICO_PATH))
        except TclError:
            pass
        try:
            if LOGO_ICON_PATH.exists():
                self.logo_icon_image = PhotoImage(file=str(LOGO_ICON_PATH))
                self.root.iconphoto(True, self.logo_icon_image)
        except TclError:
            self.logo_icon_image = None

    def _configure_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        default_font = ("Microsoft YaHei UI", 10)
        title_font = ("Microsoft YaHei UI", 18, "bold")
        section_font = ("Microsoft YaHei UI", 10, "bold")

        self.root.option_add("*Font", default_font)
        self.root.option_add("*Background", BG)
        self.root.option_add("*Foreground", TEXT)
        self.root.option_add("*Listbox.Background", PANEL)
        self.root.option_add("*Listbox.Foreground", TEXT)
        self.root.option_add("*Listbox.SelectBackground", "#dbeafe")
        self.root.option_add("*Listbox.SelectForeground", TEXT)
        self.root.option_add("*Entry.Background", PANEL)

        style.configure(".", font=default_font, background=BG, foreground=TEXT)
        style.configure("Root.TFrame", background=BG)
        style.configure("Panel.TFrame", background=PANEL)
        style.configure("PreviewPanel.TFrame", background="#f8fafc")
        style.configure("Subpanel.TFrame", background="#f3f6fb")
        style.configure("Sidebar.TFrame", background=SIDEBAR)
        style.configure("Muted.TLabel", background=BG, foreground=MUTED)
        style.configure("PanelMuted.TLabel", background=PANEL, foreground=MUTED)
        style.configure("SubpanelMuted.TLabel", background="#f3f6fb", foreground=MUTED)
        style.configure("Subsection.TLabel", background="#f3f6fb", foreground=TEXT, font=section_font)
        style.configure("Title.TLabel", background=BG, foreground=TEXT, font=title_font)
        style.configure("Section.TLabel", background=PANEL, foreground=TEXT, font=section_font)
        style.configure("SidebarTitle.TLabel", background=SIDEBAR, foreground=MUTED, font=section_font)
        style.configure("Mac.TButton", padding=(14, 8), background="#f9f9fb", bordercolor=BORDER)
        style.map("Mac.TButton", background=[("active", "#ffffff")])
        style.configure("Accent.TButton", padding=(16, 8), background=ACCENT, foreground="#ffffff", bordercolor=ACCENT)
        style.map("Accent.TButton", background=[("active", ACCENT_DARK)], foreground=[("active", "#ffffff")])
        style.configure("Orange.TButton", padding=(16, 8), background="#f59e0b", foreground="#ffffff", bordercolor="#f59e0b")
        style.map("Orange.TButton", background=[("active", "#d97706")], foreground=[("active", "#ffffff")])
        style.configure("TSeparator", background=BORDER)
        style.configure("Treeview", background=PANEL, fieldbackground=PANEL, foreground=TEXT, bordercolor=BORDER, rowheight=24)
        style.configure("Treeview.Heading", background="#f2f2f4", foreground=TEXT, font=section_font, relief="flat")
        style.map("Treeview", background=[("selected", "#dbeafe")], foreground=[("selected", TEXT)])

    def _build_layout(self) -> None:
        shell = ttk.Frame(self.root, style="Root.TFrame", padding=18)
        shell.pack(fill=BOTH, expand=True)

        header = ttk.Frame(shell, style="Root.TFrame")
        header.pack(side=TOP, fill="x", pady=(0, 14))

        title_block = ttk.Frame(header, style="Root.TFrame")
        title_block.pack(side=LEFT, fill="x", expand=True)
        ttk.Label(title_block, text="txt2excel", style="Title.TLabel").pack(anchor="w")
        ttk.Label(title_block, text="拖入 TXT 文件，选择需要的列，排序后导出 Excel。", style="Muted.TLabel").pack(anchor="w", pady=(3, 0))

        content = ttk.Frame(shell, style="Root.TFrame")
        content.pack(fill=BOTH, expand=True)

        sidebar_panel = RoundedPanel(content, fill="#e9edf3", bg=BG, radius=20, padding=14, width=285)
        sidebar_panel.pack(side=LEFT, fill="y", padx=(0, 14))
        sidebar_panel.pack_propagate(False)
        sidebar = sidebar_panel.body

        sidebar_header = ttk.Frame(sidebar, style="Sidebar.TFrame")
        sidebar_header.pack(fill="x", pady=(0, 10))
        ttk.Label(sidebar_header, text="文件", style="SidebarTitle.TLabel").pack(side=LEFT)
        ttk.Button(sidebar_header, text="添加文件", style="Mac.TButton", command=self.add_files).pack(side=RIGHT)

        list_frame = Frame(sidebar, bg=SIDEBAR)
        list_frame.pack(fill=BOTH, expand=True)
        scrollbar = Scrollbar(list_frame, orient=VERTICAL)
        self.file_list = Listbox(
            list_frame,
            width=34,
            yscrollcommand=scrollbar.set,
            exportselection=False,
            relief="flat",
            highlightthickness=0,
            activestyle="none",
            selectborderwidth=0,
        )
        scrollbar.config(command=self.file_list.yview)
        self.file_list.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.pack(side=RIGHT, fill="y")
        self.file_list.bind("<<ListboxSelect>>", self.on_file_select)
        self.file_list.bind("<Button-3>", self.show_file_context_menu)
        self.file_menu = Menu(self.root, tearoff=0)
        self.file_menu.add_command(label="定位到文件位置", command=self.reveal_selected_file)
        self.drop_hint = Label(
            list_frame,
            text="把 txt 文件拖到这里\n也可以拖到预览区",
            bg=PANEL,
            fg=MUTED,
            bd=0,
            justify="center",
        )
        self.update_file_empty_hint()

        ttk.Button(sidebar, text="移除选中文件", style="Mac.TButton", command=self.remove_selected_file).pack(fill="x", pady=(12, 0))

        workspace = ttk.Frame(content, style="Root.TFrame")
        workspace.pack(side=RIGHT, fill=BOTH, expand=True)

        self.file_title = StringVar(value="未选择文件")
        self.status = StringVar(value="等待添加文件")

        action_bar = ttk.Frame(workspace, style="Root.TFrame")
        action_bar.pack(side=BOTTOM, fill="x", pady=(14, 0))
        ttk.Button(action_bar, text="预览并导出", style="Accent.TButton", command=self.export_excel).pack(side=RIGHT)
        ttk.Button(action_bar, text="Excel 绘图", style="Orange.TButton", command=self.open_excel_plot_file).pack(side=RIGHT, padx=(0, 8))

        split = ttk.Frame(workspace, style="Root.TFrame")
        split.pack(fill=BOTH, expand=True)

        column_panel = RoundedPanel(split, fill="#ffffff", bg=BG, radius=20, padding=14, width=330)
        column_panel.pack(side=LEFT, fill="y", padx=(0, 14))
        column_panel.pack_propagate(False)
        column_body = column_panel.body

        column_header = ttk.Frame(column_body, style="Panel.TFrame")
        column_header.pack(fill="x")
        ttk.Label(column_header, text="列选择", style="Section.TLabel").pack(side=LEFT)
        ttk.Button(column_header, text="全选", style="Mac.TButton", command=lambda: self.set_all_columns(True)).pack(side=RIGHT, padx=(6, 0))
        ttk.Button(column_header, text="清空", style="Mac.TButton", command=lambda: self.set_all_columns(False)).pack(side=RIGHT)

        ttk.Separator(column_body).pack(fill="x", pady=12)

        self.column_canvas = Canvas(column_body, bg=PANEL, highlightthickness=0)
        self.column_scroll = ttk.Scrollbar(column_body, orient="vertical", command=self.column_canvas.yview)
        self.column_frame = Frame(self.column_canvas, bg=PANEL)
        self.column_window = self.column_canvas.create_window((0, 0), window=self.column_frame, anchor="nw")
        self.column_canvas.configure(yscrollcommand=self.column_scroll.set)
        self.column_canvas.pack(side=LEFT, fill=BOTH, expand=True)
        self.column_scroll.pack(side=RIGHT, fill="y")
        self.column_frame.bind("<Configure>", self._update_column_scroll)
        self.column_canvas.bind("<Configure>", self._resize_column_window)

        preview_panel = RoundedPanel(split, fill="#f8fafc", bg=BG, radius=20, padding=14)
        preview_panel.pack(side=RIGHT, fill=BOTH, expand=True)
        preview_body = preview_panel.body
        ttk.Label(preview_body, text="数据预览", style="Section.TLabel").pack(anchor="w")
        ttk.Label(preview_body, text=f"预览前 {PREVIEW_ROWS} 行；导出时会写入全部数据。", style="PanelMuted.TLabel").pack(anchor="w", pady=(3, 10))

        table_frame = ttk.Frame(preview_body, style="Panel.TFrame")
        table_frame.pack(fill=BOTH, expand=True)
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)
        self.preview = ttk.Treeview(table_frame, show="headings", height=18)
        yscroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.preview.yview)
        xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.preview.xview)
        self.preview.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.preview.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        table_frame.bind("<Configure>", lambda _event: self.render_preview(self.files[self.current_index]) if self.current_index is not None and self.current_index < len(self.files) else None)


    def _enable_drag_drop(self) -> None:
        if not DND_FILES or not DnDTk:
            self.drop_hint.configure(text="拖拽组件未加载\n仍可点击“添加文件”")
            self.status.set(f"拖拽组件未加载：{DND_IMPORT_ERROR}")
            return
        try:
            for widget in (
                self.root,
                self.file_list,
                self.drop_hint,
                self.column_canvas,
                self.preview,
            ):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self.on_drop_files)
                widget.dnd_bind("<<DragEnter>>", self.on_drag_enter)
                widget.dnd_bind("<<DragLeave>>", self.on_drag_leave)
        except TclError as exc:
            self.drop_hint.configure(text="拖拽初始化失败\n仍可点击“添加文件”")
            self.status.set(f"拖拽初始化失败：{exc}")
            return

        self.drop_hint.configure(text="把 txt 文件拖到这里\n也可以拖到预览区")
        self.update_file_empty_hint()
        self.status.set("拖拽已启用：可以直接把多个 txt 文件拖入窗口。")

    def _update_column_scroll(self, _event=None) -> None:
        self.column_canvas.configure(scrollregion=self.column_canvas.bbox("all"))

    def _resize_column_window(self, event) -> None:
        self.column_canvas.itemconfigure(self.column_window, width=event.width)

    def make_global_snapshot(self) -> dict:
        self.save_current_choices()
        return {
            "choices": [
                {
                    "path": str(data.path),
                    "choices": {
                        str(col_index): {
                            "selected": choice.selected,
                            "output_name": choice.output_name,
                        }
                        for col_index, choice in data.choices.items()
                    },
                }
                for data in self.files
            ],
            "formulas": load_saved_formulas(),
            "config": load_config(),
        }

    def restore_global_snapshot(self, snapshot: dict) -> None:
        self.restoring_state = True
        by_path = {str(data.path): data for data in self.files}
        for file_state in snapshot.get("choices", []):
            data = by_path.get(file_state.get("path", ""))
            if data is None:
                continue
            for col_key, choice_state in file_state.get("choices", {}).items():
                try:
                    col_index = int(col_key)
                except ValueError:
                    continue
                if col_index in data.choices:
                    data.choices[col_index].selected = bool(choice_state.get("selected", False))
                    data.choices[col_index].output_name = str(choice_state.get("output_name", data.choices[col_index].output_name))

        save_saved_formulas(snapshot.get("formulas", {}))
        save_config(snapshot.get("config", {}))
        if self.current_index is not None and self.current_index < len(self.files):
            self.render_column_choices(self.files[self.current_index])
        self.restoring_state = False

    def remember_global_change(self, _event=None) -> None:
        if _event is not None and (_event.state & 0x0004) and str(_event.keysym).lower() in {"z", "y"}:
            return
        if self.restoring_state:
            return
        self.undo_stack.append(self.make_global_snapshot())
        if len(self.undo_stack) > 100:
            del self.undo_stack[0]
        self.redo_stack.clear()

    def undo_global_change(self, _event=None) -> str:
        if not self.undo_stack:
            return "break"
        self.redo_stack.append(self.make_global_snapshot())
        self.restore_global_snapshot(self.undo_stack.pop())
        return "break"

    def redo_global_change(self, _event=None) -> str:
        if not self.redo_stack:
            return "break"
        self.undo_stack.append(self.make_global_snapshot())
        self.restore_global_snapshot(self.redo_stack.pop())
        return "break"

    def update_file_empty_hint(self) -> None:
        if not hasattr(self, "drop_hint"):
            return
        if self.files:
            self.drop_hint.place_forget()
        else:
            self.drop_hint.place(relx=0.5, rely=0.46, anchor="center")

    def on_drag_enter(self, _event=None) -> str:
        self.drop_hint.configure(bg="#e8f2ff", fg=ACCENT)
        return "copy"

    def on_drag_leave(self, _event=None) -> None:
        self.drop_hint.configure(bg=PANEL, fg=MUTED)

    def on_drop_files(self, event) -> None:
        self.on_drag_leave()
        paths = [Path(item) for item in self.root.tk.splitlist(event.data)]
        txt_paths = [path for path in paths if path.is_file() and path.suffix.lower() == ".txt"]
        if not txt_paths:
            messagebox.showwarning("没有可导入文件", "请拖入 .txt 文件。")
            return
        self.add_paths(txt_paths)

    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择 txt 数据文件",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
            initialdir=default_initial_dir("last_input_dir"),
        )
        if paths:
            config = load_config()
            config["last_input_dir"] = str(Path(paths[0]).parent)
            save_config(config)
            self.add_paths([Path(path) for path in paths])

    def add_paths(self, paths: list[Path]) -> None:
        self.save_current_choices()
        existing = {item.path.resolve() for item in self.files}
        added = 0
        skipped = 0
        first_new_index: int | None = None

        for path in paths:
            try:
                resolved = path.resolve()
            except OSError:
                skipped += 1
                continue
            if resolved in existing:
                skipped += 1
                continue
            try:
                rows = read_table(path)
            except OSError as exc:
                messagebox.showerror("读取失败", f"{path}\n\n{exc}")
                continue
            if not rows:
                skipped += 1
                continue

            max_cols = max(len(row) for row in rows)
            data = TextFileData(path=path, rows=rows, max_cols=max_cols)
            for col_index in range(max_cols):
                data.choices[col_index] = ColumnChoice(output_name=f"{path.stem}_C{col_index + 1}")

            self.files.append(data)
            self.file_list.insert(END, data.display_name)
            existing.add(resolved)
            if first_new_index is None:
                first_new_index = len(self.files) - 1
            added += 1

        if first_new_index is not None:
            self.file_list.selection_clear(0, END)
            self.file_list.selection_set(first_new_index)
            self.file_list.see(first_new_index)
            self.show_file(first_new_index)

        self.update_file_empty_hint()
        self.status.set(f"已添加 {added} 个文件，跳过 {skipped} 个重复、空文件或非 txt 文件。")

    def remove_selected_file(self) -> None:
        selection = self.file_list.curselection()
        if not selection:
            return
        index = selection[0]
        del self.files[index]
        self.file_list.delete(index)
        self.current_index = None
        self.clear_right_panel()
        if self.files:
            new_index = min(index, len(self.files) - 1)
            self.file_list.selection_set(new_index)
            self.show_file(new_index)
        self.update_file_empty_hint()
        self.status.set("已移除选中文件。")

    def on_file_select(self, _event=None) -> None:
        selection = self.file_list.curselection()
        if selection:
            self.show_file(selection[0])

    def show_file_context_menu(self, event) -> None:
        index = self.file_list.nearest(event.y)
        if index < 0 or index >= len(self.files):
            return
        self.file_list.selection_clear(0, END)
        self.file_list.selection_set(index)
        self.show_file(index)
        self.file_menu.tk_popup(event.x_root, event.y_root)

    def reveal_selected_file(self) -> None:
        selection = self.file_list.curselection()
        if not selection:
            return
        path = self.files[selection[0]].path
        if path.exists():
            subprocess.Popen(["explorer.exe", f"/select,{path}"])
        else:
            messagebox.showwarning("文件不存在", f"找不到文件：\n{path}")

    def show_file(self, index: int) -> None:
        self.save_current_choices()
        self.current_index = index
        data = self.files[index]
        self.file_title.set(data.display_name)
        self.status.set(f"{data.path}    行数：{len(data.rows)}    列数：{data.max_cols}")
        self.render_column_choices(data)
        self.render_preview(data)

    def clear_right_panel(self) -> None:
        self.file_title.set("未选择文件")
        self.status.set("等待添加文件")
        for child in self.column_frame.winfo_children():
            child.destroy()
        self.preview.delete(*self.preview.get_children())
        self.preview["columns"] = []

    def render_column_choices(self, data: TextFileData) -> None:
        for child in self.column_frame.winfo_children():
            child.destroy()
        self.column_vars.clear()

        for col_index in range(data.max_cols):
            choice = data.choices[col_index]
            row = Frame(self.column_frame, bg=PANEL, padx=2, pady=7)
            row.pack(fill="x")

            selected_var = IntVar(value=1 if choice.selected else 0)
            name_var = StringVar(value=choice.output_name)
            self.column_vars[col_index] = (selected_var, name_var)

            check = Checkbutton(
                row,
                text=f"第 {col_index + 1} 列",
                variable=selected_var,
                bg=PANEL,
                fg=TEXT,
                activebackground=PANEL,
                selectcolor=PANEL,
            )
            check.pack(side=LEFT)
            entry = Entry(
                row,
                textvariable=name_var,
                width=24,
                relief="solid",
                bd=1,
                highlightthickness=1,
                highlightbackground=BORDER,
                highlightcolor=ACCENT,
            )
            entry.pack(side=RIGHT, fill="x", expand=True, padx=(10, 0), ipady=4)
            entry.bind("<KeyPress>", self.remember_global_change)
            entry.bind("<Control-z>", self.undo_global_change)
            entry.bind("<Control-Z>", self.undo_global_change)
            entry.bind("<Control-y>", self.redo_global_change)
            entry.bind("<Control-Y>", self.redo_global_change)

        self._update_column_scroll()

    def set_all_columns(self, selected: bool) -> None:
        self.remember_global_change()
        for selected_var, _name_var in self.column_vars.values():
            selected_var.set(1 if selected else 0)
        self.save_current_choices()

    def render_preview(self, data: TextFileData) -> None:
        self.preview.delete(*self.preview.get_children())
        columns = [f"C{i + 1}" for i in range(data.max_cols)]
        self.preview["columns"] = columns
        preview_width = max(self.preview.winfo_width() - 24, 300)
        natural_width = 118
        total_width = natural_width * len(columns)
        stretch_columns = bool(columns and total_width <= preview_width)
        extra_width = 0
        if stretch_columns:
            extra_width = max(0, int((preview_width - total_width) / len(columns)))
        for col in columns:
            self.preview.heading(col, text=col)
            self.preview.column(col, width=natural_width + extra_width, minwidth=72, stretch=stretch_columns)

        for row_index, row in enumerate(data.rows[:PREVIEW_ROWS]):
            values = row + [""] * (data.max_cols - len(row))
            tag = "alt" if row_index % 2 else "normal"
            self.preview.insert("", END, values=values, tags=(tag,))
        self.preview.tag_configure("alt", background=ROW_ALT)

    def save_current_choices(self) -> None:
        if self.current_index is None or self.current_index >= len(self.files):
            return
        data = self.files[self.current_index]
        for col_index, (selected_var, name_var) in self.column_vars.items():
            data.choices[col_index].selected = bool(selected_var.get())
            data.choices[col_index].output_name = name_var.get().strip() or f"{data.path.stem}_C{col_index + 1}"

    def collect_selected_columns(self) -> list[SelectedColumn]:
        selected_columns: list[SelectedColumn] = []
        for data in self.files:
            for col_index, choice in data.choices.items():
                if choice.selected:
                    selected_columns.append((data, col_index, choice.output_name))
        return selected_columns

    def export_excel(self) -> None:
        self.save_current_choices()
        selected_columns = self.collect_selected_columns()
        if not selected_columns:
            messagebox.showwarning("没有选择列", "请至少勾选一个要导出的列。")
            return
        self.show_export_preview(selected_columns)

    def show_export_preview(self, selected_columns: list[SelectedColumn]) -> None:
        ordered_columns = [
            ExportColumn(data=data, col_index=col_index, output_name=output_name)
            for data, col_index, output_name in selected_columns
        ]
        saved_formulas = load_saved_formulas()
        config = load_config()
        default_excel_name = config.get("last_excel_name", "merged_columns.xlsx")
        preview_window = Toplevel(self.root)
        preview_window.title("导出预览与列排序")
        try:
            if LOGO_ICO_PATH.exists():
                preview_window.iconbitmap(str(LOGO_ICO_PATH))
            if self.logo_icon_image is not None:
                preview_window.iconphoto(False, self.logo_icon_image)
        except TclError:
            pass
        preview_window.geometry("1320x860")
        preview_window.minsize(1120, 780)
        preview_window.configure(bg=BG)
        preview_window.transient(self.root)

        shell = ttk.Frame(preview_window, style="Root.TFrame", padding=18)
        shell.pack(fill=BOTH, expand=True)

        header = ttk.Frame(shell, style="Root.TFrame")
        header.pack(side=TOP, fill="x", pady=(0, 14))
        title_block = ttk.Frame(header, style="Root.TFrame")
        title_block.pack(side=LEFT, fill="x", expand=True)
        ttk.Label(title_block, text="导出预览", style="Title.TLabel").pack(anchor="w")

        content = ttk.Frame(shell, style="Root.TFrame")
        content.pack(fill=BOTH, expand=True)

        order_panel = RoundedPanel(content, fill=PANEL, bg=BG, radius=20, padding=12, width=430)
        order_panel.pack(side=LEFT, fill="y", padx=(0, 14))
        order_panel.pack_propagate(False)
        order_body = order_panel.body

        ttk.Label(order_body, text="Excel 文件名", style="Section.TLabel").pack(anchor="w")
        excel_name = StringVar(value=default_excel_name)
        excel_name_entry = Entry(
            order_body,
            textvariable=excel_name,
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=ACCENT,
        )
        excel_name_entry.pack(fill="x", pady=(4, 10), ipady=3)

        ttk.Label(order_body, text="列顺序", style="Section.TLabel").pack(anchor="w")
        ttk.Label(order_body, text="按住列名上下拖动即可排序。", style="PanelMuted.TLabel").pack(anchor="w", pady=(2, 6))

        list_frame = Frame(order_body, bg=PANEL, height=150)
        list_frame.pack(fill="x")
        list_frame.pack_propagate(False)
        list_frame.grid_rowconfigure(0, weight=1)
        list_frame.grid_columnconfigure(0, weight=1)
        order_list = ttk.Treeview(
            list_frame,
            columns=("name", "source"),
            show="headings",
            selectmode="extended",
            height=6,
        )
        order_scroll = ttk.Scrollbar(list_frame, orient="vertical", command=order_list.yview)
        order_list.configure(yscrollcommand=order_scroll.set)
        order_list.heading("name", text="表头")
        order_list.heading("source", text="来源")
        order_list.column("name", width=185, minwidth=120, anchor="w", stretch=True)
        order_list.column("source", width=205, minwidth=150, anchor="e", stretch=True)
        order_list.grid(row=0, column=0, sticky="nsew")
        order_scroll.grid(row=0, column=1, sticky="ns")

        button_row = ttk.Frame(order_body, style="Panel.TFrame")
        button_row.pack(fill="x", pady=(8, 0))
        ttk.Button(button_row, text="上移", style="Mac.TButton", command=lambda: move_selected(-1)).pack(side=LEFT, fill="x", expand=True, padx=(0, 4))
        ttk.Button(button_row, text="下移", style="Mac.TButton", command=lambda: move_selected(1)).pack(side=LEFT, fill="x", expand=True, padx=(4, 4))
        ttk.Button(button_row, text="删除选中列", style="Mac.TButton", command=lambda: delete_selected_columns()).pack(side=LEFT, fill="x", expand=True, padx=(4, 0))

        formula_frame = ttk.Frame(order_body, style="Subpanel.TFrame", padding=8)
        formula_frame.pack(fill="x", pady=(10, 0))
        ttk.Label(formula_frame, text="公式变换", style="Subsection.TLabel").pack(anchor="w")
        ttk.Label(
            formula_frame,
            text="x 代表选中的源列；也可引用 A2、B2 等预览列。",
            style="SubpanelMuted.TLabel",
        ).pack(anchor="w", pady=(2, 4))
        formula_name = StringVar()
        formula_expr = StringVar(value="=8.65E-7*10^(x/20)")
        ttk.Label(formula_frame, text="已保存 / 新公式名称", style="SubpanelMuted.TLabel").pack(anchor="w")
        formula_combo = ttk.Combobox(formula_frame, textvariable=formula_name, values=list(saved_formulas.keys()))
        formula_combo.pack(fill="x", pady=(2, 4))
        ttk.Label(formula_frame, text="公式内容", style="SubpanelMuted.TLabel").pack(anchor="w")
        formula_entry = Entry(
            formula_frame,
            textvariable=formula_expr,
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=ACCENT,
        )
        formula_entry.pack(fill="x", ipady=3)
        formula_buttons = ttk.Frame(formula_frame, style="Subpanel.TFrame")
        formula_buttons.pack(fill="x", pady=(6, 0))
        ttk.Button(formula_buttons, text="应用到选中列", style="Mac.TButton", command=lambda: apply_formula_to_selected()).pack(fill="x")
        formula_save_row = ttk.Frame(formula_frame, style="Subpanel.TFrame")
        formula_save_row.pack(fill="x", pady=(6, 0))
        ttk.Button(formula_save_row, text="新建", style="Mac.TButton", command=lambda: new_formula_template()).pack(side=LEFT, fill="x", expand=True, padx=(0, 4))
        ttk.Button(formula_save_row, text="保存", style="Mac.TButton", command=lambda: save_formula_template()).pack(side=LEFT, fill="x", expand=True, padx=(4, 4))
        ttk.Button(formula_save_row, text="删除", style="Mac.TButton", command=lambda: delete_formula_template()).pack(side=LEFT, fill="x", expand=True, padx=(4, 0))

        right_area = ttk.Frame(content, style="Root.TFrame")
        right_area.pack(side=RIGHT, fill=BOTH, expand=True)

        action_bar = ttk.Frame(right_area, style="Root.TFrame")
        action_bar.pack(side=BOTTOM, fill="x", pady=(14, 0))
        ttk.Button(action_bar, text="取消", style="Mac.TButton", command=lambda: close_preview()).pack(side=RIGHT, padx=(8, 0))
        ttk.Button(action_bar, text="保存 Excel", style="Accent.TButton", command=lambda: save_ordered_export()).pack(side=RIGHT)
        ttk.Button(action_bar, text="绘图", style="Orange.TButton", command=lambda: open_plot_window()).pack(side=RIGHT, padx=(0, 8))

        preview_panel = RoundedPanel(right_area, fill=PANEL, bg=BG, radius=20, padding=14)
        preview_panel.pack(side=TOP, fill=BOTH, expand=True)
        preview_body = preview_panel.body
        ttk.Label(preview_body, text="Excel 预览", style="Section.TLabel").pack(anchor="w")
        ttk.Label(
            preview_body,
            text=f"这里只显示前 {EXPORT_PREVIEW_ROWS} 行，保存时导出全部行。双击表头可修改名称。",
            style="PanelMuted.TLabel",
        ).pack(anchor="w", pady=(3, 10))

        table_frame = ttk.Frame(preview_body, style="Panel.TFrame")
        table_frame.pack(fill=BOTH, expand=True)
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)
        export_preview = ttk.Treeview(table_frame, show="headings", height=18)
        yscroll = ttk.Scrollbar(table_frame, orient="vertical", command=export_preview.yview)
        xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=export_preview.xview)
        export_preview.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        export_preview.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

        drag_index: dict[str, int | None] = {"value": None}
        selected_formula_name = {"value": ""}
        undo_stack: list[dict] = []
        redo_stack: list[dict] = []
        restoring_preview = {"value": False}

        def make_snapshot() -> dict:
            columns_snapshot: list[dict] = []
            for item in ordered_columns:
                source_index = None
                if item.source_column in ordered_columns:
                    source_index = ordered_columns.index(item.source_column)
                columns_snapshot.append(
                    {
                        "data": item.data,
                        "col_index": item.col_index,
                        "output_name": item.output_name,
                        "formula": item.formula,
                        "source_index": source_index,
                    }
                )
            return {
                "columns": columns_snapshot,
                "excel_name": excel_name.get(),
                "formula_name": formula_name.get(),
                "formula_expr": formula_expr.get(),
                "selected_formula_name": selected_formula_name["value"],
                "formulas": dict(saved_formulas),
                "config": dict(config),
            }

        def restore_snapshot(snapshot: dict) -> None:
            restoring_preview["value"] = True
            restored: list[ExportColumn] = []
            for entry in snapshot.get("columns", []):
                restored.append(
                    ExportColumn(
                        data=entry["data"],
                        col_index=entry["col_index"],
                        output_name=entry["output_name"],
                        formula=entry["formula"],
                    )
                )
            for restored_item, entry in zip(restored, snapshot.get("columns", [])):
                source_index = entry["source_index"]
                if isinstance(source_index, int) and 0 <= source_index < len(restored):
                    restored_item.source_column = restored[source_index]
            ordered_columns[:] = restored
            excel_name.set(snapshot.get("excel_name", "merged_columns.xlsx"))
            formula_name.set(snapshot.get("formula_name", ""))
            formula_expr.set(snapshot.get("formula_expr", ""))
            selected_formula_name["value"] = snapshot.get("selected_formula_name", "")
            saved_formulas.clear()
            saved_formulas.update(snapshot.get("formulas", {}))
            config.clear()
            config.update(snapshot.get("config", {}))
            save_saved_formulas(saved_formulas)
            save_config(config)
            refresh_formula_combo()
            formula_name.set(snapshot.get("formula_name", ""))
            formula_combo.set(snapshot.get("formula_name", ""))
            formula_expr.set(snapshot.get("formula_expr", ""))
            restoring_preview["value"] = False

        def remember_change() -> None:
            if restoring_preview["value"]:
                return
            undo_stack.append(make_snapshot())
            if len(undo_stack) > 100:
                del undo_stack[0]
            redo_stack.clear()

        def remember_key_change(event) -> None:
            if (event.state & 0x0004) and str(event.keysym).lower() in {"z", "y"}:
                return
            remember_change()

        def bind_preview_history(widget) -> None:
            for sequence in ("<Control-z>", "<Control-Z>"):
                widget.bind(sequence, undo_change)
            for sequence in ("<Control-y>", "<Control-Y>"):
                widget.bind(sequence, redo_change)

        def undo_change(_event=None) -> str:
            if not undo_stack:
                return "break"
            redo_stack.append(make_snapshot())
            restore_snapshot(undo_stack.pop())
            refresh_all(0)
            formula_combo.focus_set()
            return "break"

        def redo_change(_event=None) -> str:
            if not redo_stack:
                return "break"
            undo_stack.append(make_snapshot())
            restore_snapshot(redo_stack.pop())
            refresh_all(0)
            formula_combo.focus_set()
            return "break"

        def close_preview() -> None:
            persist_preview_column_names()
            undo_stack.clear()
            redo_stack.clear()
            preview_window.destroy()

        def persist_preview_column_names() -> None:
            changed = False
            for item in ordered_columns:
                if not item.is_formula and item.data is not None and item.col_index is not None and item.col_index in item.data.choices:
                    if item.data.choices[item.col_index].output_name != item.output_name:
                        if not changed:
                            self.remember_global_change()
                        item.data.choices[item.col_index].output_name = item.output_name
                        changed = True
            if self.current_index is not None and self.current_index < len(self.files):
                self.render_column_choices(self.files[self.current_index])

        def refresh_order_list(selection_index: int | None = None) -> None:
            order_list.delete(*order_list.get_children())
            for index, item in enumerate(ordered_columns):
                order_list.insert("", END, iid=str(index), values=(item.output_name, f"({item.source_label})"))
            if ordered_columns:
                if selection_index is None:
                    selection_index = 0
                selection_index = max(0, min(selection_index, len(ordered_columns) - 1))
                order_list.selection_set(str(selection_index))
                order_list.see(str(selection_index))

        def refresh_export_preview() -> None:
            export_preview.delete(*export_preview.get_children())
            columns = [f"col_{index}" for index, _item in enumerate(ordered_columns)]
            export_preview["columns"] = columns
            preview_width = max(export_preview.winfo_width() - 24, 360)
            natural_widths = [
                max(140, min(max(len(item.output_name) * 12, 140), 260))
                for item in ordered_columns
            ]
            total_natural_width = sum(natural_widths)
            stretch_columns = bool(columns and total_natural_width <= preview_width)
            extra_width = 0
            if stretch_columns:
                extra_width = max(0, int((preview_width - total_natural_width) / len(columns)))

            for column_id, item, natural_width in zip(columns, ordered_columns, natural_widths):
                export_preview.heading(column_id, text=item.output_name)
                export_preview.column(
                    column_id,
                    width=natural_width + extra_width,
                    minwidth=100,
                    stretch=stretch_columns,
                )

            if not ordered_columns:
                return
            max_rows = min(EXPORT_PREVIEW_ROWS, max(item.max_rows() for item in ordered_columns))
            for row_index in range(max_rows):
                values = []
                for item in ordered_columns:
                    try:
                        value = column_value(item, row_index, ordered_columns)
                    except Exception:
                        value = "#公式错误"
                    values.append(value)
                tag = "alt" if row_index % 2 else "normal"
                export_preview.insert("", END, values=values, tags=(tag,))
            export_preview.tag_configure("alt", background=ROW_ALT)

        def edit_preview_header(event) -> None:
            if export_preview.identify_region(event.x, event.y) != "heading":
                return
            column_token = export_preview.identify_column(event.x)
            if not column_token.startswith("#"):
                return
            try:
                index = int(column_token[1:]) - 1
            except ValueError:
                return
            if index < 0 or index >= len(ordered_columns):
                return
            current_name = ordered_columns[index].output_name
            new_name = simpledialog.askstring(
                "修改表头名称",
                "请输入新的表头名称：",
                initialvalue=current_name,
                parent=preview_window,
            )
            if new_name is None:
                return
            new_name = new_name.strip()
            if not new_name:
                return
            remember_change()
            ordered_columns[index].output_name = new_name
            if not ordered_columns[index].is_formula and ordered_columns[index].data is not None and ordered_columns[index].col_index is not None:
                data = ordered_columns[index].data
                col_index = ordered_columns[index].col_index
                if col_index in data.choices:
                    self.remember_global_change()
                    data.choices[col_index].output_name = new_name
                    if self.current_index is not None and self.current_index < len(self.files):
                        self.render_column_choices(self.files[self.current_index])
            refresh_all(index)

        def refresh_all(selection_index: int | None = None) -> None:
            refresh_order_list(selection_index)
            refresh_export_preview()

        table_frame.bind("<Configure>", lambda _event: refresh_export_preview())

        def selected_order_index() -> int | None:
            selection = order_list.selection()
            if not selection:
                return None
            try:
                return int(selection[0])
            except ValueError:
                return None

        def selected_order_indices() -> list[int]:
            indices: list[int] = []
            for item_id in order_list.selection():
                try:
                    indices.append(int(item_id))
                except ValueError:
                    continue
            return indices

        def move_selected(direction: int) -> None:
            index = selected_order_index()
            if index is None:
                return
            new_index = index + direction
            if new_index < 0 or new_index >= len(ordered_columns):
                return
            remember_change()
            ordered_columns[index], ordered_columns[new_index] = ordered_columns[new_index], ordered_columns[index]
            refresh_all(new_index)

        def delete_selected_columns() -> None:
            selected_indices = selected_order_indices()
            if not selected_indices:
                messagebox.showwarning("没有选择列", "请先选择要删除的列。", parent=preview_window)
                return
            remember_change()
            for index in sorted(selected_indices, reverse=True):
                if 0 <= index < len(ordered_columns):
                    del ordered_columns[index]
            next_index = min(selected_indices[0], len(ordered_columns) - 1) if ordered_columns else None
            refresh_all(next_index)

        def on_order_select(_event=None) -> None:
            index = selected_order_index()
            if index is None:
                return

        def on_formula_combo_selected(_event=None) -> None:
            name = formula_name.get()
            if name in saved_formulas:
                remember_change()
                selected_formula_name["value"] = name
                formula_expr.set(saved_formulas[name])
                config["last_formula_name"] = name
                save_config(config)

        def refresh_formula_combo() -> None:
            formula_combo["values"] = list(saved_formulas.keys())

        def new_formula_template() -> None:
            remember_change()
            selected_formula_name["value"] = ""
            formula_name.set("")
            formula_expr.set("")
            formula_entry.focus_set()

        def save_formula_template() -> None:
            name = formula_name.get().strip()
            formula = formula_expr.get().strip()
            if not name or not formula:
                messagebox.showwarning("无法保存公式", "请填写公式名称和公式内容。", parent=preview_window)
                return
            remember_change()
            old_name = selected_formula_name["value"]
            if old_name and old_name != name and old_name in saved_formulas:
                del saved_formulas[old_name]
            saved_formulas[name] = formula
            save_saved_formulas(saved_formulas)
            selected_formula_name["value"] = name
            config["last_formula_name"] = name
            save_config(config)
            refresh_formula_combo()
            formula_combo.set(name)
            messagebox.showinfo("公式已保存", f"已保存公式：{name}", parent=preview_window)

        def delete_formula_template() -> None:
            name = selected_formula_name["value"] or formula_name.get().strip()
            if name not in saved_formulas:
                messagebox.showwarning("无法删除公式", "请先从下拉框选择一个已保存公式。", parent=preview_window)
                return
            remember_change()
            del saved_formulas[name]
            save_saved_formulas(saved_formulas)
            if config.get("last_formula_name") == name:
                config["last_formula_name"] = ""
                save_config(config)
            selected_formula_name["value"] = ""
            formula_name.set("")
            formula_expr.set("")
            refresh_formula_combo()

        def apply_formula_to_selected() -> None:
            formula = formula_expr.get().strip()
            if not formula:
                messagebox.showwarning("没有公式", "请输入公式内容。", parent=preview_window)
                return
            active_formula_name = formula_name.get().strip()
            if active_formula_name:
                config["last_formula_name"] = active_formula_name
                save_config(config)
            selected_indices = selected_order_indices()
            if not selected_indices:
                messagebox.showwarning("没有选择列", "请先在左侧选择要变换的列。", parent=preview_window)
                return
            selected_indices = sorted(selected_indices)
            insert_offset = 0
            last_inserted = selected_indices[-1]
            remember_change()
            for index in selected_indices:
                source = ordered_columns[index + insert_offset]
                base_name = formula_name.get().strip() or "公式"
                derived = ExportColumn(
                    data=source.data,
                    col_index=source.col_index,
                    output_name=f"{source.output_name}_{base_name}",
                    formula=formula,
                    source_column=source,
                )
                ordered_columns.insert(index + insert_offset + 1, derived)
                last_inserted = index + insert_offset + 1
                insert_offset += 1
            refresh_all(last_inserted)

        def open_plot_window() -> None:
            if len(ordered_columns) < 2:
                messagebox.showwarning("无法绘图", "请至少保留一列 X 数据和一列 Y 数据。", parent=preview_window)
                return

            plot_window = Toplevel(preview_window)
            plot_window.title("绘图")
            plot_window.geometry("980x680")
            plot_window.minsize(820, 560)
            plot_window.configure(bg=BG)
            plot_window.transient(preview_window)
            try:
                if LOGO_ICO_PATH.exists():
                    plot_window.iconbitmap(str(LOGO_ICO_PATH))
                if self.logo_icon_image is not None:
                    plot_window.iconphoto(False, self.logo_icon_image)
            except TclError:
                pass

            shell_plot = ttk.Frame(plot_window, style="Root.TFrame", padding=14)
            shell_plot.pack(fill=BOTH, expand=True)

            controls = RoundedPanel(shell_plot, fill="#f3f6fb", bg=BG, radius=18, padding=12, width=260)
            controls.pack(side=LEFT, fill="y", padx=(0, 14))
            controls.pack_propagate(False)
            controls_body = controls.body

            ttk.Label(controls_body, text="X 数据列", style="Subsection.TLabel").pack(anchor="w")
            column_names = [item.output_name for item in ordered_columns]
            x_name = StringVar(value=column_names[0])
            x_combo = ttk.Combobox(controls_body, textvariable=x_name, values=column_names, state="readonly")
            x_combo.pack(fill="x", pady=(6, 12))

            ttk.Label(controls_body, text="Y 数据列", style="Subsection.TLabel").pack(anchor="w")
            y_list = Listbox(
                controls_body,
                selectmode="extended",
                exportselection=False,
                relief="flat",
                highlightthickness=1,
                highlightbackground=BORDER,
                height=14,
            )
            y_list.pack(fill=BOTH, expand=True, pady=(6, 10))
            for name in column_names:
                y_list.insert(END, name)
            if len(column_names) > 1:
                y_list.selection_set(1, END)

            ttk.Button(controls_body, text="绘制", style="Orange.TButton", command=lambda: draw_plot()).pack(fill="x")

            plot_panel = RoundedPanel(shell_plot, fill=PANEL, bg=BG, radius=18, padding=12)
            plot_panel.pack(side=RIGHT, fill=BOTH, expand=True)
            plot_canvas = Canvas(plot_panel.body, bg=PANEL, highlightthickness=0)
            plot_canvas.pack(fill=BOTH, expand=True)

            colors = ["#2563eb", "#dc2626", "#16a34a", "#9333ea", "#f97316", "#0891b2", "#be123c", "#4f46e5"]

            def selected_plot_index() -> int:
                name = x_name.get()
                return column_names.index(name) if name in column_names else 0

            def series_values(column: ExportColumn, max_rows: int) -> list[float]:
                values: list[float] = []
                for row_index in range(max_rows):
                    values.append(value_as_float(column_value(column, row_index, ordered_columns)))
                return values

            def draw_plot() -> None:
                plot_canvas.delete("all")
                width = max(plot_canvas.winfo_width(), 400)
                height = max(plot_canvas.winfo_height(), 300)
                x_index = selected_plot_index()
                y_indices = [index for index in y_list.curselection() if index != x_index]
                if not y_indices:
                    messagebox.showwarning("没有 Y 数据", "请选择至少一列 Y 数据。", parent=plot_window)
                    return

                max_rows = min([ordered_columns[x_index].max_rows()] + [ordered_columns[index].max_rows() for index in y_indices])
                if max_rows <= 1:
                    messagebox.showwarning("数据不足", "选中的列没有足够的数据点。", parent=plot_window)
                    return

                x_values = series_values(ordered_columns[x_index], max_rows)
                y_series = [(ordered_columns[index].output_name, series_values(ordered_columns[index], max_rows)) for index in y_indices]

                all_y = [value for _name, values in y_series for value in values]
                min_x, max_x = min(x_values), max(x_values)
                min_y, max_y = min(all_y), max(all_y)
                if min_x == max_x:
                    max_x = min_x + 1
                if min_y == max_y:
                    max_y = min_y + 1

                left, right, top, bottom = 64, 24, 24, 58
                plot_w = width - left - right
                plot_h = height - top - bottom

                def px(x_value: float) -> float:
                    return left + (x_value - min_x) / (max_x - min_x) * plot_w

                def py(y_value: float) -> float:
                    return top + plot_h - (y_value - min_y) / (max_y - min_y) * plot_h

                plot_canvas.create_line(left, top, left, top + plot_h, fill="#9ca3af")
                plot_canvas.create_line(left, top + plot_h, left + plot_w, top + plot_h, fill="#9ca3af")
                for tick in range(6):
                    ratio = tick / 5
                    x = left + ratio * plot_w
                    y = top + ratio * plot_h
                    x_value = min_x + ratio * (max_x - min_x)
                    y_value = max_y - ratio * (max_y - min_y)
                    plot_canvas.create_line(x, top + plot_h, x, top + plot_h + 4, fill="#9ca3af")
                    plot_canvas.create_text(x, top + plot_h + 18, text=f"{x_value:.3g}", fill=MUTED, font=("Microsoft YaHei UI", 8))
                    plot_canvas.create_line(left - 4, y, left, y, fill="#9ca3af")
                    plot_canvas.create_text(left - 8, y, text=f"{y_value:.3g}", fill=MUTED, font=("Microsoft YaHei UI", 8), anchor="e")

                for series_index, (name, values) in enumerate(y_series):
                    color = colors[series_index % len(colors)]
                    points: list[float] = []
                    for x_value, y_value in zip(x_values, values):
                        points.extend([px(x_value), py(y_value)])
                    if len(points) >= 4:
                        plot_canvas.create_line(*points, fill=color, width=2)
                    legend_y = top + 18 * series_index
                    legend_x = left + 10
                    plot_canvas.create_line(legend_x, legend_y, legend_x + 24, legend_y, fill=color, width=3)
                    plot_canvas.create_text(legend_x + 30, legend_y, text=name, fill=TEXT, anchor="w", font=("Microsoft YaHei UI", 9))

                plot_canvas.create_text(left + plot_w / 2, height - 18, text=ordered_columns[x_index].output_name, fill=TEXT, font=("Microsoft YaHei UI", 9))

            plot_canvas.bind("<Configure>", lambda _event: draw_plot())
            draw_plot()

        def on_order_press(event) -> None:
            if event.state & 0x0005:
                drag_index["value"] = None
                return
            item_id = order_list.identify_row(event.y)
            if not item_id:
                return
            try:
                index = int(item_id)
            except ValueError:
                return
            if 0 <= index < len(ordered_columns):
                drag_index["value"] = index
                order_list.selection_set(item_id)

        def on_order_drag(event) -> None:
            start = drag_index["value"]
            if start is None:
                return
            target_id = order_list.identify_row(event.y)
            if not target_id:
                return
            try:
                target = int(target_id)
            except ValueError:
                return
            if target < 0 or target >= len(ordered_columns) or target == start:
                return
            remember_change()
            item = ordered_columns.pop(start)
            ordered_columns.insert(target, item)
            drag_index["value"] = target
            refresh_all(target)

        def on_order_release(_event=None) -> None:
            drag_index["value"] = None

        def save_ordered_export() -> None:
            if not ordered_columns:
                messagebox.showwarning("没有可导出的列", "请至少保留一列再导出。", parent=preview_window)
                return
            if max(item.max_rows() for item in ordered_columns) <= 0:
                messagebox.showwarning("没有可导出的数据", "当前列没有可导出的数据行，请检查是否只保留了失去源列的公式列。", parent=preview_window)
                return
            persist_preview_column_names()
            initial_name = excel_name.get().strip() or "merged_columns.xlsx"
            if not initial_name.lower().endswith(".xlsx"):
                initial_name = f"{initial_name}.xlsx"
            output_path = filedialog.asksaveasfilename(
                parent=preview_window,
                title="保存 Excel 文件",
                defaultextension=".xlsx",
                filetypes=[("Excel workbook", "*.xlsx")],
                initialfile=initial_name,
                initialdir=default_initial_dir("last_excel_dir"),
            )
            if not output_path:
                return
            output_file = Path(output_path)
            if not is_d_drive_path(output_file):
                messagebox.showwarning("请选择 D 盘", "导出的 Excel 文件需要保存到 D 盘。", parent=preview_window)
                return
            try:
                self.write_workbook(output_file, ordered_columns)
            except OSError as exc:
                hint = ""
                if isinstance(exc, PermissionError):
                    hint = "\n\n这个文件可能正被 Excel 打开，请先关闭后再导出，或换一个文件名。"
                messagebox.showerror("导出失败", f"{type(exc).__name__}: {exc}{hint}", parent=preview_window)
                return
            except Exception as exc:
                messagebox.showerror("导出失败", f"{type(exc).__name__}: {exc}", parent=preview_window)
                return
            config["last_excel_name"] = Path(output_path).name
            config["last_excel_dir"] = str(output_file.parent)
            save_config(config)
            self.status.set(f"已导出：{output_path}")
            messagebox.showinfo("导出完成", f"已生成 Excel 文件：\n{output_path}", parent=preview_window)
            excel_name.set(output_file.name)

        order_list.bind("<<ListboxSelect>>", on_order_select)
        order_list.bind("<Button-1>", on_order_press)
        order_list.bind("<B1-Motion>", on_order_drag)
        order_list.bind("<ButtonRelease-1>", on_order_release)
        export_preview.bind("<Double-1>", edit_preview_header)
        formula_combo.bind("<<ComboboxSelected>>", on_formula_combo_selected)
        excel_name_entry.bind("<KeyPress>", remember_key_change)
        formula_entry.bind("<KeyPress>", remember_key_change)
        formula_combo.bind("<KeyPress>", remember_key_change)
        for history_widget in (
            preview_window,
            order_list,
            export_preview,
            formula_entry,
            excel_name_entry,
            formula_combo,
        ):
            bind_preview_history(history_widget)
        preview_window.protocol("WM_DELETE_WINDOW", close_preview)

        initial_formula_name = config.get("last_formula_name", "")
        if initial_formula_name not in saved_formulas and saved_formulas:
            initial_formula_name = next(iter(saved_formulas))
        if initial_formula_name in saved_formulas:
            selected_formula_name["value"] = initial_formula_name
            formula_name.set(initial_formula_name)
            formula_combo.set(initial_formula_name)
            formula_expr.set(saved_formulas[initial_formula_name])

        refresh_all(0)
        preview_window.grab_set()
        preview_window.focus_set()

    def open_excel_plot_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel workbook", "*.xlsx *.xlsm"), ("All files", "*.*")],
            initialdir=default_initial_dir("last_excel_plot_dir"),
        )
        if path:
            config = load_config()
            config["last_excel_plot_dir"] = str(Path(path).parent)
            save_config(config)
            self.open_excel_plot_window(Path(path))

    def _read_excel_sheet(self, path: Path, sheet_name: str) -> tuple[list[str], list[list[object]]]:
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook[sheet_name]
            raw_rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        finally:
            workbook.close()

        raw_rows = [row for row in raw_rows if any(value not in ("", None) for value in row)]
        if not raw_rows:
            return [], []

        max_cols = max(len(row) for row in raw_rows)
        first_row = raw_rows[0] + [""] * (max_cols - len(raw_rows[0]))
        headers: list[str] = []
        seen: dict[str, int] = {}
        for index, value in enumerate(first_row):
            column_letter = get_column_letter(index + 1)
            base_name = str(value).strip() if value not in ("", None) else column_letter
            count = seen.get(base_name, 0) + 1
            seen[base_name] = count
            display_name = base_name if count == 1 else f"{base_name} ({column_letter})"
            headers.append(display_name)

        rows: list[list[object]] = []
        for raw_row in raw_rows[1:]:
            row = list(raw_row) + [""] * (max_cols - len(raw_row))
            rows.append([safe_excel_value(value) for value in row[:max_cols]])
        return headers, rows

    def open_excel_plot_window(self, path: Path) -> None:
        try:
            workbook = load_workbook(path, read_only=True, data_only=True)
            sheet_names = workbook.sheetnames
            workbook.close()
        except Exception as exc:
            messagebox.showerror("读取失败", f"{path}\n\n{exc}")
            return
        if not sheet_names:
            messagebox.showwarning("没有工作表", "这个 Excel 文件里没有可读取的工作表。")
            return

        plot_window = Toplevel(self.root)
        plot_window.title("Excel 绘图")
        plot_window.geometry("1120x720")
        plot_window.minsize(900, 600)
        plot_window.configure(bg=BG)
        try:
            if LOGO_ICO_PATH.exists():
                plot_window.iconbitmap(str(LOGO_ICO_PATH))
            if self.logo_icon_image is not None:
                plot_window.iconphoto(False, self.logo_icon_image)
        except TclError:
            pass

        headers: list[str] = []
        rows: list[list[object]] = []
        column_names: list[str] = []
        sheet_name = StringVar(value=sheet_names[0])
        x_name = StringVar()

        shell = ttk.Frame(plot_window, style="Root.TFrame", padding=14)
        shell.pack(fill=BOTH, expand=True)

        controls = RoundedPanel(shell, fill="#f3f6fb", bg=BG, radius=18, padding=12, width=280)
        controls.pack(side=LEFT, fill="y", padx=(0, 14))
        controls.pack_propagate(False)
        controls_body = controls.body

        ttk.Label(controls_body, text=path.name, style="Subsection.TLabel").pack(anchor="w")
        ttk.Label(controls_body, text="工作表", style="SubpanelMuted.TLabel").pack(anchor="w", pady=(12, 2))
        sheet_combo = ttk.Combobox(controls_body, textvariable=sheet_name, values=sheet_names, state="readonly")
        sheet_combo.pack(fill="x")

        ttk.Label(controls_body, text="X 轴列", style="SubpanelMuted.TLabel").pack(anchor="w", pady=(12, 2))
        x_combo = ttk.Combobox(controls_body, textvariable=x_name, values=[], state="readonly")
        x_combo.pack(fill="x")

        ttk.Label(controls_body, text="Y 轴列", style="SubpanelMuted.TLabel").pack(anchor="w", pady=(12, 2))
        y_list = Listbox(
            controls_body,
            selectmode="extended",
            exportselection=False,
            relief="flat",
            highlightthickness=1,
            highlightbackground=BORDER,
            height=14,
        )
        y_list.pack(fill=BOTH, expand=True)
        ttk.Button(controls_body, text="绘制", style="Orange.TButton", command=lambda: draw_plot()).pack(fill="x", pady=(12, 0))

        right_area = ttk.Frame(shell, style="Root.TFrame")
        right_area.pack(side=RIGHT, fill=BOTH, expand=True)

        plot_panel = RoundedPanel(right_area, fill=PANEL, bg=BG, radius=18, padding=12)
        plot_panel.pack(fill=BOTH, expand=True, pady=(0, 14))
        plot_canvas = Canvas(plot_panel.body, bg=PANEL, highlightthickness=0)
        plot_canvas.pack(fill=BOTH, expand=True)

        preview_panel = RoundedPanel(right_area, fill="#f8fafc", bg=BG, radius=18, padding=12, height=145)
        preview_panel.pack(fill="x")
        preview_panel.pack_propagate(False)
        ttk.Label(preview_panel.body, text="数据预览", style="Section.TLabel").pack(anchor="w")
        preview = ttk.Treeview(preview_panel.body, show="headings", height=4)
        preview.pack(fill=BOTH, expand=True, pady=(8, 0))

        colors = ["#2563eb", "#dc2626", "#16a34a", "#9333ea", "#f97316", "#0891b2", "#be123c", "#4f46e5"]

        def load_current_sheet() -> None:
            nonlocal headers, rows, column_names
            try:
                headers, rows = self._read_excel_sheet(path, sheet_name.get())
            except Exception as exc:
                messagebox.showerror("读取失败", f"{path}\n\n{exc}", parent=plot_window)
                return
            column_names = headers
            x_combo.configure(values=column_names)
            y_list.delete(0, END)
            for name in column_names:
                y_list.insert(END, name)
            if column_names:
                x_name.set(column_names[0])
                if len(column_names) > 1:
                    y_list.selection_set(1, END)
            refresh_preview()
            draw_plot()

        def refresh_preview() -> None:
            preview.delete(*preview.get_children())
            preview["columns"] = [str(index) for index in range(len(headers))]
            for index, name in enumerate(headers):
                preview.heading(str(index), text=name)
                preview.column(str(index), width=110, minwidth=70, stretch=True)
            for row in rows[:4]:
                values = ["" if value is None else str(value) for value in row[: len(headers)]]
                preview.insert("", END, values=values)

        def selected_x_index() -> int:
            name = x_name.get()
            return column_names.index(name) if name in column_names else 0

        def draw_plot() -> None:
            plot_canvas.delete("all")
            width = max(plot_canvas.winfo_width(), 460)
            height = max(plot_canvas.winfo_height(), 340)
            if len(column_names) < 2 or not rows:
                plot_canvas.create_text(width / 2, height / 2, text="请选择包含表头和数据的工作表", fill=MUTED)
                return

            x_index = selected_x_index()
            y_indices = [index for index in y_list.curselection() if index != x_index]
            if not y_indices:
                plot_canvas.create_text(width / 2, height / 2, text="请选择至少一列 Y 轴数据", fill=MUTED)
                return

            x_values = [value_as_plot_float(row[x_index] if x_index < len(row) else "", row_index + 1) for row_index, row in enumerate(rows)]
            y_series: list[tuple[str, list[tuple[float, float]]]] = []
            for index in y_indices:
                points: list[tuple[float, float]] = []
                for row_index, row in enumerate(rows):
                    y_value = value_as_optional_float(row[index] if index < len(row) else "")
                    if y_value is not None:
                        points.append((x_values[row_index], y_value))
                if points:
                    y_series.append((column_names[index], points))

            if not y_series:
                plot_canvas.create_text(width / 2, height / 2, text="选中的 Y 轴列没有可绘制的数值", fill=MUTED)
                return

            all_x = [x for _name, points in y_series for x, _y in points]
            all_y = [y for _name, points in y_series for _x, y in points]
            min_x, max_x = min(all_x), max(all_x)
            min_y, max_y = min(all_y), max(all_y)
            if min_x == max_x:
                max_x = min_x + 1
            if min_y == max_y:
                max_y = min_y + 1

            left, right, top, bottom = 70, 28, 28, 58
            plot_w = width - left - right
            plot_h = height - top - bottom

            def px(x_value: float) -> float:
                return left + (x_value - min_x) / (max_x - min_x) * plot_w

            def py(y_value: float) -> float:
                return top + plot_h - (y_value - min_y) / (max_y - min_y) * plot_h

            plot_canvas.create_line(left, top, left, top + plot_h, fill="#9ca3af")
            plot_canvas.create_line(left, top + plot_h, left + plot_w, top + plot_h, fill="#9ca3af")
            for tick in range(6):
                ratio = tick / 5
                x = left + ratio * plot_w
                y = top + ratio * plot_h
                x_value = min_x + ratio * (max_x - min_x)
                y_value = max_y - ratio * (max_y - min_y)
                plot_canvas.create_line(x, top + plot_h, x, top + plot_h + 4, fill="#9ca3af")
                plot_canvas.create_text(x, top + plot_h + 18, text=f"{x_value:.3g}", fill=MUTED, font=("Microsoft YaHei UI", 8))
                plot_canvas.create_line(left - 4, y, left, y, fill="#9ca3af")
                plot_canvas.create_text(left - 8, y, text=f"{y_value:.3g}", fill=MUTED, font=("Microsoft YaHei UI", 8), anchor="e")

            for series_index, (name, points) in enumerate(y_series):
                color = colors[series_index % len(colors)]
                flat_points: list[float] = []
                for x_value, y_value in points:
                    flat_points.extend([px(x_value), py(y_value)])
                if len(flat_points) >= 4:
                    plot_canvas.create_line(*flat_points, fill=color, width=2)
                legend_y = top + 18 * series_index
                legend_x = left + 10
                plot_canvas.create_line(legend_x, legend_y, legend_x + 24, legend_y, fill=color, width=3)
                plot_canvas.create_text(legend_x + 30, legend_y, text=name, fill=TEXT, anchor="w", font=("Microsoft YaHei UI", 9))

            plot_canvas.create_text(left + plot_w / 2, height - 18, text=column_names[x_index], fill=TEXT, font=("Microsoft YaHei UI", 9))

        sheet_combo.bind("<<ComboboxSelected>>", lambda _event: load_current_sheet())
        plot_canvas.bind("<Configure>", lambda _event: draw_plot())
        load_current_sheet()
        plot_window.focus_set()

    def write_workbook(self, output_path: Path, selected_columns: list[SelectedColumn] | list[ExportColumn]) -> None:
        export_columns: list[ExportColumn] = []
        for item in selected_columns:
            if isinstance(item, ExportColumn):
                export_columns.append(item)
            else:
                data, col_index, output_name = item
                export_columns.append(ExportColumn(data=data, col_index=col_index, output_name=output_name))

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "merged"
        header_fill = PatternFill("solid", fgColor="D9EAF7")

        max_rows = max(item.max_rows() for item in export_columns)
        for out_col, item in enumerate(export_columns, start=1):
            header_cell = sheet.cell(row=1, column=out_col, value=item.output_name)
            header_cell.font = Font(bold=True)
            header_cell.fill = header_fill

            for row_index in range(max_rows):
                value = ""
                if row_index < item.max_rows():
                    value = column_value(item, row_index, export_columns)
                sheet.cell(row=row_index + 2, column=out_col, value=value)

            sheet.column_dimensions[get_column_letter(out_col)].width = max(14, min(len(item.output_name) + 2, 38))

        source_sheet = workbook.create_sheet("sources")
        source_sheet.append(["输出列名", "源文件", "源列序号", "源文件行数", "公式"])
        for cell in source_sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
        for item in export_columns:
            if item.is_formula:
                source_sheet.append([item.output_name, item.source_label, "", item.max_rows(), item.formula])
            elif item.data is not None and item.col_index is not None:
                source_sheet.append([item.output_name, str(item.data.path), item.col_index + 1, len(item.data.rows), ""])
        source_sheet.column_dimensions["A"].width = 28
        source_sheet.column_dimensions["B"].width = 70
        source_sheet.column_dimensions["C"].width = 12
        source_sheet.column_dimensions["D"].width = 12
        source_sheet.column_dimensions["E"].width = 32

        workbook.save(output_path)


def main() -> None:
    root_cls = DnDTk if DnDTk else Tk
    root = root_cls()
    try:
        root.call("tk", "scaling", 1.2)
    except Exception:
        pass
    TxtToExcelApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
