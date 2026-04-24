import re
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Tuple

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
except ImportError:
    Workbook = None


TOOL_URL = "https://nnd4yyds.ccwu.cc/tool"
APP_TITLE = "tuny ID 生成器"


def normalize_file_name(name: str) -> str:
    """保持与网页 normalizeFileName 一致：空文件名使用 id-list.xlsx，缺少后缀时自动补 .xlsx。"""
    trimmed = (name or "").strip() or "id-list.xlsx"
    return trimmed if trimmed.lower().endswith(".xlsx") else f"{trimmed}.xlsx"


def format_serial(value: int, width: int, mode: str) -> str:
    """格式化流水号：dec 为 10 进制，hex 为大写 16 进制，左侧补 0。"""
    if mode == "hex":
        serial = format(value, "X")
    else:
        serial = str(value)
    return serial.zfill(width)


def build_string_value(template: str, id_value: str) -> str:
    """String 列模板，使用 {id} 作为占位符；没有占位符时保持原字符串。"""
    template = (template or "").strip()
    if not template:
        raise ValueError("请输入 String 列模板")
    return template.replace("{id}", id_value) if "{id}" in template else template


def build_ids(prefix: str, serial_width: int, start_number: int, count: int, mode: str) -> List[str]:
    """按网页同款规则批量生成 ID。"""
    prefix = (prefix or "").strip()

    if not prefix:
        raise ValueError("请输入 ID 前缀")
    if not re.fullmatch(r"\d+", prefix):
        raise ValueError("ID 前缀仅支持数字")
    if not isinstance(serial_width, int) or serial_width <= 0:
        raise ValueError("流水号位数必须是大于 0 的整数")
    if not isinstance(start_number, int) or start_number < 0:
        raise ValueError("流水号起始值必须是大于等于 0 的整数")
    if not isinstance(count, int) or count <= 0:
        raise ValueError("生成数量必须是大于 0 的整数")

    max_serial = start_number + count - 1
    max_serial_text = format_serial(max_serial, serial_width, mode)
    if len(max_serial_text) > serial_width:
        raise ValueError(f"数量超出流水号位数范围，最大值 {max_serial_text} 无法放入 {serial_width} 位")

    return [
        prefix + format_serial(start_number + index, serial_width, mode)
        for index in range(count)
    ]


class IDGeneratorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("980x680")
        self.root.minsize(880, 620)

        self.current_mode = tk.StringVar(value="dec")
        self.generated_rows: List[Tuple[str, str]] = []

        self.prefix_var = tk.StringVar(value="0000000208")
        self.serial_width_var = tk.StringVar(value="6")
        self.start_number_var = tk.StringVar(value="1")
        self.count_var = tk.StringVar(value="100")
        self.string_template_var = tk.StringVar(value='{"i":"{id}"}')
        self.file_name_var = tk.StringVar(value="id-list.xlsx")

        self.first_id_var = tk.StringVar(value="-")
        self.last_id_var = tk.StringVar(value="-")
        self.status_var = tk.StringVar(value="就绪")

        self._configure_style()
        self._create_widgets()
        self.preview_ids()

    def _configure_style(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 18, "bold"))
        style.configure("Section.TLabelframe.Label", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Primary.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("ModeActive.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Mono.TLabel", font=("Consolas", 10))
        style.configure("Treeview", rowheight=26)

    def _create_widgets(self) -> None:
        root = self.root

        header = ttk.Frame(root, padding=(18, 16, 18, 8))
        header.pack(fill="x")

        ttk.Label(header, text="ID 生成器", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="按“数字前缀 + 固定位数流水号”批量生成 10 进制或 16 进制 ID，并导出为 Excel 文件。",
        ).pack(anchor="w", pady=(6, 0))

        tool_link = ttk.Label(
            header,
            text=f"更多工具：{TOOL_URL}",
            foreground="#2563eb",
            cursor="hand2",
        )
        tool_link.pack(anchor="w", pady=(6, 0))
        tool_link.bind("<Button-1>", lambda _event: webbrowser.open_new_tab(TOOL_URL))

        form = ttk.LabelFrame(root, text="批量生成参数", style="Section.TLabelframe", padding=14)
        form.pack(fill="x", padx=18, pady=10)

        form.columnconfigure(1, weight=1)
        form.columnconfigure(3, weight=1)

        self._add_labeled_entry(form, 0, 0, "ID 前缀", self.prefix_var, "例如：0000000208")
        self._add_labeled_entry(form, 0, 2, "流水号位数", self.serial_width_var, "例如：6")
        self._add_labeled_entry(form, 1, 0, "流水号起始值", self.start_number_var, "例如：1")
        self._add_labeled_entry(form, 1, 2, "生成数量", self.count_var, "例如：100")
        self._add_labeled_entry(form, 2, 0, "String 列模板", self.string_template_var, '例如：{"i":"{id}"}', columnspan=3)
        self._add_labeled_entry(form, 3, 0, "导出文件名", self.file_name_var, "例如：id-list.xlsx", columnspan=3)

        hint = ttk.Label(
            form,
            text="String 列模板使用 {id} 作为 ID 占位符；导出 Excel 时生成 ID 和 String 两列。",
            foreground="#666666",
        )
        hint.grid(row=4, column=1, columnspan=3, sticky="w", padx=(10, 0), pady=(0, 6))

        button_bar = ttk.Frame(form)
        button_bar.grid(row=5, column=0, columnspan=4, sticky="w", pady=(8, 0))

        self.dec_button = ttk.Button(
            button_bar,
            text="生成10进制ID",
            command=lambda: self.set_mode("dec"),
            style="Primary.TButton",
        )
        self.dec_button.pack(side="left", padx=(0, 8))

        self.hex_button = ttk.Button(
            button_bar,
            text="生成16进制ID",
            command=lambda: self.set_mode("hex"),
            style="Primary.TButton",
        )
        self.hex_button.pack(side="left", padx=(0, 8))

        ttk.Button(button_bar, text="预览", command=self.preview_ids).pack(side="left", padx=(0, 8))
        ttk.Button(button_bar, text="导出 Excel", command=self.export_excel).pack(side="left", padx=(0, 8))
        ttk.Button(button_bar, text="清空预览", command=self.clear_preview).pack(side="left")

        info = ttk.LabelFrame(root, text="预览结果", style="Section.TLabelframe", padding=14)
        info.pack(fill="x", padx=18, pady=(0, 10))
        info.columnconfigure(1, weight=1)
        info.columnconfigure(3, weight=1)

        ttk.Label(info, text="首个 ID：").grid(row=0, column=0, sticky="e", padx=(0, 8), pady=4)
        ttk.Label(info, textvariable=self.first_id_var, style="Mono.TLabel").grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(info, text="最后一个 ID：").grid(row=0, column=2, sticky="e", padx=(16, 8), pady=4)
        ttk.Label(info, textvariable=self.last_id_var, style="Mono.TLabel").grid(row=0, column=3, sticky="w", pady=4)

        table_frame = ttk.LabelFrame(root, text="预览列表（仅展示前 20 条）", style="Section.TLabelframe", padding=10)
        table_frame.pack(fill="both", expand=True, padx=18, pady=(0, 10))

        columns = ("ID", "String")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        self.tree.heading("ID", text="ID")
        self.tree.heading("String", text="String")
        self.tree.column("ID", width=260, anchor="w")
        self.tree.column("String", width=560, anchor="w")

        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        status_bar = ttk.Frame(root, padding=(18, 4, 18, 12))
        status_bar.pack(fill="x")
        ttk.Label(status_bar, textvariable=self.status_var).pack(side="left")

        self.update_mode_buttons()

    def _add_labeled_entry(
        self,
        parent: ttk.Frame,
        row: int,
        label_col: int,
        label: str,
        variable: tk.StringVar,
        placeholder: str,
        columnspan: int = 1,
    ) -> None:
        ttk.Label(parent, text=f"{label}：").grid(row=row, column=label_col, sticky="e", padx=(0, 8), pady=8)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(
            row=row,
            column=label_col + 1,
            columnspan=columnspan,
            sticky="ew",
            padx=(0, 12),
            pady=8,
        )
        entry.bind("<Return>", lambda _event: self.preview_ids())

    def update_mode_buttons(self) -> None:
        mode = self.current_mode.get()
        self.dec_button.configure(text="● 生成10进制ID" if mode == "dec" else "生成10进制ID")
        self.hex_button.configure(text="● 生成16进制ID" if mode == "hex" else "生成16进制ID")

    def set_mode(self, mode: str) -> None:
        self.current_mode.set(mode)
        self.update_mode_buttons()
        self.preview_ids()

    def read_int(self, value: str, field_name: str) -> int:
        text = (value or "").strip()
        if not re.fullmatch(r"-?\d+", text):
            raise ValueError(f"{field_name}必须是整数")
        return int(text)

    def collect_inputs(self) -> Tuple[str, int, int, int, str, str]:
        prefix = self.prefix_var.get()
        serial_width = self.read_int(self.serial_width_var.get(), "流水号位数")
        start_number = self.read_int(self.start_number_var.get(), "流水号起始值")
        count = self.read_int(self.count_var.get(), "生成数量")
        template = self.string_template_var.get()
        file_name = normalize_file_name(self.file_name_var.get())
        return prefix, serial_width, start_number, count, template, file_name

    def make_rows(self) -> List[Tuple[str, str]]:
        prefix, serial_width, start_number, count, template, _file_name = self.collect_inputs()
        ids = build_ids(prefix, serial_width, start_number, count, self.current_mode.get())
        rows = [(id_value, build_string_value(template, id_value)) for id_value in ids]
        return rows

    def preview_ids(self) -> None:
        try:
            rows = self.make_rows()
            self.generated_rows = rows

            self.tree.delete(*self.tree.get_children())
            for id_value, string_value in rows[:20]:
                self.tree.insert("", "end", values=(id_value, string_value))

            self.first_id_var.set(rows[0][0] if rows else "-")
            self.last_id_var.set(rows[-1][0] if rows else "-")

            mode_text = "16进制" if self.current_mode.get() == "hex" else "10进制"
            self.status_var.set(f"已生成 {len(rows)} 个{mode_text} ID，可直接导出 Excel。")

        except Exception as error:
            self.generated_rows = []
            self.tree.delete(*self.tree.get_children())
            self.first_id_var.set("-")
            self.last_id_var.set("-")
            self.status_var.set(str(error))
            messagebox.showerror("生成失败", str(error))

    def clear_preview(self) -> None:
        self.generated_rows = []
        self.tree.delete(*self.tree.get_children())
        self.first_id_var.set("-")
        self.last_id_var.set("-")
        self.status_var.set("已清空预览")

    def export_excel(self) -> None:
        try:
            rows = self.make_rows()
            self.generated_rows = rows
            _prefix, _serial_width, _start_number, _count, _template, default_name = self.collect_inputs()
        except Exception as error:
            self.status_var.set(str(error))
            messagebox.showerror("导出失败", str(error))
            return

        if Workbook is None:
            messagebox.showerror(
                "缺少依赖",
                "当前 Python 环境未安装 openpyxl，无法导出 .xlsx 文件。\n\n请先执行：\npip install openpyxl",
            )
            return

        file_path = filedialog.asksaveasfilename(
            title="导出 Excel",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if not file_path:
            self.status_var.set("已取消导出")
            return

        file_path = normalize_file_name(file_path)

        try:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "ID列表"

            sheet.append(["ID", "String"])
            for id_value, string_value in rows:
                sheet.append([id_value, string_value])

            for cell in sheet[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center")

            id_width = max(20, len(rows[0][0]) + 2) if rows else 20
            string_width = max(24, max((len(string_value) for _id, string_value in rows), default=12) + 2)
            sheet.column_dimensions["A"].width = min(id_width, 80)
            sheet.column_dimensions["B"].width = min(string_width, 120)

            for row in sheet.iter_rows(min_row=2):
                row[0].alignment = Alignment(horizontal="left")
                row[1].alignment = Alignment(horizontal="left")

            workbook.save(file_path)

            self.preview_ids()
            mode_text = "16进制" if self.current_mode.get() == "hex" else "10进制"
            self.status_var.set(f"Excel 已导出：{file_path}，共 {len(rows)} 条，当前为{mode_text} ID。")
            messagebox.showinfo("导出成功", f"Excel 已导出：\n{file_path}\n\n共 {len(rows)} 条。")

        except Exception as error:
            self.status_var.set(f"导出失败：{error}")
            messagebox.showerror("导出失败", str(error))


def main() -> None:
    root = tk.Tk()
    IDGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
