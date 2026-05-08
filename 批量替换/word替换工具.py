"""
Word 占位符批量替换工具（GUI 版）
================================
功能：根据 Excel 映射表，批量替换 Word 文件中的占位符（以 * 结尾的字段），
      替换后的文字保留原占位符格式。

使用：
  - 将本程序、Word 文件和 Excel 文件放在同一文件夹
  - 双击运行，点击「开始处理」
  - 输出在 已改/ 子文件夹中

依赖：python-docx, openpyxl（打包后无需安装）
"""

import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import datetime

import openpyxl
# 显式导入 PyInstaller 打包时容易遗漏的 openpyxl 子模块
import openpyxl.cell._writer        # noqa: F401
import openpyxl.worksheet._writer   # noqa: F401
import openpyxl.worksheet._reader   # noqa: F401
import openpyxl.worksheet._read_only  # noqa: F401
import openpyxl.worksheet._write_only  # noqa: F401
import openpyxl.workbook._writer    # noqa: F401
import openpyxl.reader              # noqa: F401
import openpyxl.writer              # noqa: F401
import openpyxl.comments.shape_writer  # noqa: F401
from docx import Document
from docx.oxml.ns import qn

from copy import deepcopy


# ============================================================
# 核心处理逻辑
# ============================================================

OUTPUT_DIR_NAME = "...已改"
COMPANY_KEY = "公司简称*"


def load_mapping(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.active
    mapping = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        key = row[0] if len(row) > 0 else None
        value = row[1] if len(row) > 1 else None
        if key and str(key).strip():
            if isinstance(value, datetime):
                value = value.strftime('%Y-%m-%d')
            else:
                value = str(value).strip() if value is not None else ''
            if value:
                mapping[str(key).strip()] = value
    return mapping



def copy_run_font(src_run, dst_run):
    src_rPr = src_run._element.find(qn('w:rPr'))
    if src_rPr is None:
        return
    dst_rPr = dst_run._element.get_or_add_rPr()
    for child in list(src_rPr):
        existing = dst_rPr.find(child.tag)
        if existing is not None:
            dst_rPr.remove(existing)
        dst_rPr.append(deepcopy(child))


def build_segments(text, mapping):
    matches = []
    for key in mapping:
        start = 0
        while True:
            pos = text.find(key, start)
            if pos == -1:
                break
            matches.append((pos, pos + len(key), key))
            start = pos + 1

    if not matches:
        return [(text, False, 0, len(text))]

    matches.sort(key=lambda x: (x[0], -(x[1] - x[0])))

    filtered = []
    last_end = 0
    for start, end, key in matches:
        if start >= last_end:
            filtered.append((start, end, key))
            last_end = end

    segments = []
    cursor = 0
    for start, end, key in filtered:
        if cursor < start:
            segments.append((text[cursor:start], False, cursor, start))
        segments.append((mapping[key], True, start, end))
        cursor = end

    if cursor < len(text):
        segments.append((text[cursor:], False, cursor, len(text)))

    return segments


def process_paragraph(para, mapping):
    text = para.text
    if not text:
        return False

    segments = build_segments(text, mapping)
    if not any(is_repl for _, is_repl, _, _ in segments):
        return False

    original_runs = list(para.runs)
    run_map = []
    pos = 0
    for r in original_runs:
        if r.text:
            run_map.append((pos, pos + len(r.text), r))
            pos += len(r.text)

    p_element = para._element

    tags_to_remove = {'r', 'ins', 'del', 'moveFrom', 'moveTo'}
    for child in list(p_element):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in tags_to_remove:
            p_element.remove(child)

    for seg_text, is_replaced, orig_start, orig_end in segments:
        if not seg_text:
            continue

        if is_replaced:
            ref_run = None
            for rs, re, r in run_map:
                if rs < orig_end and re > orig_start:
                    ref_run = r
                    break
            if ref_run is None and original_runs:
                ref_run = original_runs[0]
            run = para.add_run(seg_text)
            if ref_run is not None:
                copy_run_font(ref_run, run)
        else:
            for rs, re, r in run_map:
                if rs >= orig_end:
                    break
                if re <= orig_start:
                    continue
                overlap_start = max(rs, orig_start)
                overlap_end = min(re, orig_end)
                sub_text = r.text[overlap_start - rs:overlap_end - rs]
                if sub_text:
                    new_run = para.add_run(sub_text)
                    copy_run_font(r, new_run)

    return True


def process_cell(cell, mapping):
    """处理单元格中所有段落和嵌套表格"""
    count = 0
    for para in cell.paragraphs:
        if process_paragraph(para, mapping):
            count += 1
    # 递归处理单元格内的嵌套表格
    for nested_table in cell.tables:
        count += process_table(nested_table, mapping)
    return count


def process_table(table, mapping):
    """处理表格中的所有单元格（含嵌套）"""
    count = 0
    for row in table.rows:
        for cell in row.cells:
            count += process_cell(cell, mapping)
    return count


def _process_part(part, mapping):
    count = 0
    for para in part.paragraphs:
        if process_paragraph(para, mapping):
            count += 1
    for table in part.tables:
        count += process_table(table, mapping)
    return count


def process_document(input_path, output_path, mapping):
    doc = Document(input_path)
    replaced = 0

    for para in doc.paragraphs:
        if process_paragraph(para, mapping):
            replaced += 1

    for table in doc.tables:
        replaced += process_table(table, mapping)

    for section in doc.sections:
        for header in (section.header, section.first_page_header, section.even_page_header):
            if header is not None:
                replaced += _process_part(header, mapping)
        for footer in (section.footer, section.first_page_footer, section.even_page_footer):
            if footer is not None:
                replaced += _process_part(footer, mapping)

    if replaced > 0:
        doc.save(output_path)

    return replaced


# ============================================================
# GUI 界面
# ============================================================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Word 占位符批量替换工具")
        self.root.geometry("620x520")
        self.root.resizable(True, True)

        # 程序所在目录即工作目录
        if getattr(sys, 'frozen', False):
            self.work_dir = Path(sys.executable).parent
        else:
            self.work_dir = Path(__file__).parent

        self.excel_path = None
        self.docx_files = []
        self.mapping = {}

        self._build_ui()
        self._scan_files()

    def _build_ui(self):
        # 顶部：工作目录
        top = ttk.Frame(self.root, padding=10)
        top.pack(fill=tk.X)

        ttk.Label(top, text="处理文件夹：").pack(side=tk.LEFT)
        self.lbl_dir = ttk.Label(top, text=str(self.work_dir), foreground="gray")
        self.lbl_dir.pack(side=tk.LEFT, padx=5)

        # 分隔线
        ttk.Separator(self.root, orient=tk.HORIZONTAL).pack(fill=tk.X, padx=10)

        # 中间：文件列表
        mid = ttk.Frame(self.root, padding=10)
        mid.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(mid, columns=("status", "type"), show="headings", height=10)
        self.tree.heading("status", text="状态")
        self.tree.heading("type", text="类型")
        self.tree.column("status", width=80, anchor=tk.CENTER)
        self.tree.column("type", width=500)
        self.tree.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)

        scrollbar = ttk.Scrollbar(mid, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.configure(yscrollcommand=scrollbar.set)

        # 底部：按钮
        btn_frame = ttk.Frame(self.root, padding=10)
        btn_frame.pack(fill=tk.X)

        self.btn_scan = ttk.Button(btn_frame, text="刷新文件列表", command=self._scan_files)
        self.btn_scan.pack(side=tk.LEFT, padx=5)

        self.btn_run = ttk.Button(btn_frame, text="▶  开始处理", command=self._start_processing)
        self.btn_run.pack(side=tk.LEFT, padx=10)
        self.btn_run.configure(state=tk.DISABLED)

        self.progress = ttk.Progressbar(btn_frame, mode='indeterminate')
        self.progress.pack(side=tk.LEFT, padx=10, fill=tk.X, expand=True)

        # 结果日志
        log_frame = ttk.Frame(self.root, padding=10)
        log_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(log_frame, text="处理日志：").pack(anchor=tk.W)
        self.log_text = tk.Text(log_frame, height=6, state=tk.DISABLED, wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # 底部信息
        bottom = ttk.Frame(self.root, padding=(10, 0, 10, 10))
        bottom.pack(fill=tk.X)
        self.lbl_status = ttk.Label(bottom, text="就绪", foreground="gray")
        self.lbl_status.pack(side=tk.LEFT)
        self.lbl_count = ttk.Label(bottom, text="", foreground="blue")
        self.lbl_count.pack(side=tk.RIGHT)

    def _log(self, msg):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _scan_files(self):
        """扫描工作目录中的文件"""
        self.tree.delete(*self.tree.get_children())
        self.docx_files = []
        self.excel_path = None
        self.mapping = {}

        output_dir = self.work_dir / OUTPUT_DIR_NAME

        # Excel：仅扫描根目录
        for f in sorted(self.work_dir.iterdir()):
            if f.is_dir():
                continue
            lower = f.name.lower()
            if lower.endswith('.xlsx') and not f.name.startswith('~'):
                if self.excel_path is None:
                    self.excel_path = f
                    self.tree.insert("", tk.END, values=("✓ 已识别", f"Excel: {f.name}"))
                else:
                    self.tree.insert("", tk.END, values=("⚠ 忽略", f"Excel: {f.name} (仅使用第一个)"))

        # Word：递归扫描所有 docx（排除已改目录）
        for f in sorted(self.work_dir.rglob('*.docx')):
            if f.name.startswith('~'):
                continue
            if output_dir in f.parents:
                continue
            self.docx_files.append(f)
            rel_path = f.relative_to(self.work_dir)
            self.tree.insert("", tk.END, values=("待处理", f"Word: {rel_path}"))

        # 检查状态
        if self.excel_path and self.docx_files:
            try:
                self.mapping = load_mapping(str(self.excel_path))
                self.lbl_count.configure(
                    text=f"Excel {len(self.mapping)} 条映射 · Word {len(self.docx_files)} 个文件"
                )
                self.btn_run.configure(state=tk.NORMAL)
                self.lbl_status.configure(text="就绪，点击「开始处理」", foreground="green")
            except Exception as e:
                self._log(f"读取 Excel 失败：{e}")
                self.btn_run.configure(state=tk.DISABLED)
                self.lbl_status.configure(text="Excel 读取失败", foreground="red")
        elif not self.excel_path:
            self.lbl_count.configure(text="未找到 Excel 文件")
            self.btn_run.configure(state=tk.DISABLED)
            self.lbl_status.configure(text="请在文件夹中放入一个 .xlsx 文件", foreground="red")
        elif not self.docx_files:
            self.lbl_count.configure(text="未找到 Word 文件")
            self.btn_run.configure(state=tk.DISABLED)
            self.lbl_status.configure(text="请在文件夹中放入 .docx 文件", foreground="red")

    def _start_processing(self):
        """在新线程中执行处理"""
        if not self.mapping or not self.docx_files:
            return

        self.btn_run.configure(state=tk.DISABLED)
        self.btn_scan.configure(state=tk.DISABLED)
        self.progress.start()
        self.lbl_status.configure(text="处理中...", foreground="orange")

        thread = threading.Thread(target=self._do_process, daemon=True)
        thread.start()

    def _do_process(self):
        """实际处理（在后台线程中运行）"""
        output_dir = self.work_dir / OUTPUT_DIR_NAME
        output_dir.mkdir(exist_ok=True)

        total = 0
        errors = 0

        for f in self.docx_files:
            rel_path = f.relative_to(self.work_dir)
            company = self.mapping.get(COMPANY_KEY, '')
            suffix = f"（{company}）" if company else ""
            output_path = output_dir / rel_path.parent / f"{f.stem}{suffix}{f.suffix}"
            output_path.parent.mkdir(parents=True, exist_ok=True)

            try:
                count = process_document(str(f), str(output_path), self.mapping)

                if count > 0:
                    self.root.after(0, self._log, f"[✓] {count:3d} 处  {rel_path}")
                else:
                    self.root.after(0, self._log, f"[—]  0 处  {rel_path}（无匹配占位符）")

                # 更新列表状态
                for item in self.tree.get_children():
                    vals = self.tree.item(item, "values")
                    if vals[1] == f"Word: {rel_path}":
                        status = "已完成" if count > 0 else "无匹配"
                        self.tree.item(item, values=(status, vals[1]))
                        break

                total += count
            except Exception as e:
                self.root.after(0, self._log, f"[✗] 错误  {rel_path}: {e}")
                errors += 1
                for item in self.tree.get_children():
                    vals = self.tree.item(item, "values")
                    if vals[1] == f"Word: {rel_path}":
                        self.tree.item(item, values=("失败", vals[1]))
                        break

        # 完成
        def on_done():
            self.progress.stop()
            self.btn_run.configure(state=tk.NORMAL)
            self.btn_scan.configure(state=tk.NORMAL)
            msg = f"完成：{total} 处替换，{errors} 个错误"
            self.lbl_status.configure(text=msg, foreground="blue")
            self._log(f"\n===== {msg} =====")
            self._log(f"输出文件夹：{output_dir}")
            if total > 0:
                self.root.after(500, lambda: messagebox.showinfo(
                    "处理完成",
                    f"共替换 {total} 处\n输出文件夹：\n{output_dir}"
                ))

        self.root.after(0, on_done)


def main():
    root = tk.Tk()

    # 全局异常捕获（windowed 模式下无控制台，需弹窗提示）
    def report_exception(exc_type, exc_value, exc_tb):
        import traceback
        err = ''.join(traceback.format_exception(exc_type, exc_value, exc_tb))
        try:
            messagebox.showerror("程序错误", err)
        except Exception:
            pass
        sys.__excepthook__(exc_type, exc_value, exc_tb)

    sys.excepthook = report_exception

    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
