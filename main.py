"""
文件关键字检索工具 - Windows GUI 应用
支持搜索所有磁盘中的 Word (.docx/.doc)、PDF、Excel (.xlsx/.xls) 文件
"""

import os
import re
import sys
import threading
import subprocess
import webbrowser
from pathlib import Path
from datetime import datetime

# ---------------------------------------------------------------------------
# 平台检测 - 仅在 Windows 上导入 win32 相关模块
# ---------------------------------------------------------------------------
IS_WINDOWS = sys.platform == 'win32'

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

from search_engine import SearchEngine, FileResult, SearchMatch, SearchStats


# ---------------------------------------------------------------------------
# 主题颜色
# ---------------------------------------------------------------------------
COLORS = {
    'bg':           '#f0f2f5',
    'card':         '#ffffff',
    'primary':      '#2563eb',
    'primary_hover':'#1d4ed8',
    'text':         '#1e293b',
    'text_secondary':'#64748b',
    'border':       '#e2e8f0',
    'success':      '#16a34a',
    'warning':      '#ea580c',
    'danger':       '#dc2626',
    'word_color':   '#2b579a',
    'pdf_color':    '#dc2626',
    'excel_color':  '#16a34a',
}


# ---------------------------------------------------------------------------
# 主应用窗口
# ---------------------------------------------------------------------------

class FileCheckerApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("文件关键字检索工具")
        self.root.geometry("1200x800")
        self.root.minsize(900, 600)
        self.root.configure(bg=COLORS['bg'])

        # 状态
        self.search_engine: SearchEngine = None
        self.search_thread: threading.Thread = None
        self.cancel_event = threading.Event()
        self.all_results: list = []

        # 设置图标
        self._set_icon()

        # 构建界面
        self._build_ui()

        # 窗口居中
        self._center_window()

    # ------------------------------------------------------------------
    # 界面构建
    # ------------------------------------------------------------------

    def _set_icon(self):
        """设置窗口图标 (Windows 上可用 .ico)"""
        try:
            # 运行时从资源路径加载
            if getattr(sys, 'frozen', False):
                base = sys._MEIPASS
            else:
                base = os.path.dirname(os.path.abspath(__file__))
            ico_path = os.path.join(base, 'icon.ico')
            if os.path.exists(ico_path):
                self.root.iconbitmap(ico_path)
        except Exception:
            pass

    def _center_window(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f'+{x}+{y}')

    def _build_ui(self):
        """构建完整界面"""
        # 主容器
        main_frame = tk.Frame(self.root, bg=COLORS['bg'])
        main_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=12)

        # 顶部标题
        self._build_header(main_frame)

        # 搜索配置区
        self._build_search_panel(main_frame)

        # 进度条
        self._build_progress_bar(main_frame)

        # 结果区
        self._build_result_panel(main_frame)

        # 状态栏
        self._build_statusbar(main_frame)

    def _build_header(self, parent):
        header = tk.Frame(parent, bg=COLORS['bg'])
        header.pack(fill=tk.X, pady=(0, 12))

        title = tk.Label(
            header, text="🔍 文件关键字检索工具",
            font=('Microsoft YaHei UI', 20, 'bold'),
            fg=COLORS['text'], bg=COLORS['bg'],
        )
        title.pack(side=tk.LEFT)

        subtitle = tk.Label(
            header,
            text="搜索本机所有磁盘中的 Word · PDF · Excel 文件",
            font=('Microsoft YaHei UI', 10),
            fg=COLORS['text_secondary'], bg=COLORS['bg'],
        )
        subtitle.pack(side=tk.LEFT, padx=(16, 0), pady=(6, 0))

    def _build_search_panel(self, parent):
        """搜索配置面板"""
        card = tk.Frame(parent, bg=COLORS['card'], highlightbackground=COLORS['border'],
                        highlightthickness=1, bd=0)
        card.pack(fill=tk.X, pady=(0, 8))

        inner = tk.Frame(card, bg=COLORS['card'])
        inner.pack(fill=tk.X, padx=20, pady=16)

        # ---- 第一行: 磁盘选择 + 关键字 ----
        row1 = tk.Frame(inner, bg=COLORS['card'])
        row1.pack(fill=tk.X, pady=(0, 10))

        # 磁盘选择
        tk.Label(row1, text="搜索磁盘:", font=('Microsoft YaHei UI', 10),
                 fg=COLORS['text'], bg=COLORS['card']).pack(side=tk.LEFT)

        self.drive_vars = {}
        self._build_drive_selector(row1)

        # 分隔线
        ttk.Separator(row1, orient=tk.VERTICAL).pack(side=tk.LEFT, padx=16, fill=tk.Y)

        # 关键字输入
        tk.Label(row1, text="关键字:", font=('Microsoft YaHei UI', 10),
                 fg=COLORS['text'], bg=COLORS['card']).pack(side=tk.LEFT, padx=(0, 8))

        self.keyword_var = tk.StringVar()
        keyword_entry = tk.Entry(
            row1, textvariable=self.keyword_var,
            font=('Microsoft YaHei UI', 12),
            width=30, bd=1, relief=tk.SOLID,
        )
        keyword_entry.pack(side=tk.LEFT, ipady=3)
        keyword_entry.bind('<Return>', lambda e: self._start_search())
        keyword_entry.focus_set()

        # ---- 第二行: 文件类型 + 选项 + 按钮 ----
        row2 = tk.Frame(inner, bg=COLORS['card'])
        row2.pack(fill=tk.X)

        # 文件类型复选框
        tk.Label(row2, text="文件类型:", font=('Microsoft YaHei UI', 10),
                 fg=COLORS['text'], bg=COLORS['card']).pack(side=tk.LEFT)

        self.type_vars = {}
        type_config = [
            ('word',  'Word  ', COLORS['word_color']),
            ('pdf',   'PDF   ', COLORS['pdf_color']),
            ('excel', 'Excel ', COLORS['excel_color']),
        ]
        for key, label, color in type_config:
            var = tk.BooleanVar(value=True)
            self.type_vars[key] = var
            cb = tk.Checkbutton(
                row2, text=label, variable=var,
                font=('Microsoft YaHei UI', 10),
                fg=color, bg=COLORS['card'],
                selectcolor=COLORS['card'],
                activebackground=COLORS['card'],
            )
            cb.pack(side=tk.LEFT, padx=(4, 0))

        # 分隔
        ttk.Separator(row2, orient=tk.VERTICAL).pack(side=tk.LEFT, padx=16, fill=tk.Y)

        # 大小写敏感
        self.case_var = tk.BooleanVar(value=False)
        case_cb = tk.Checkbutton(
            row2, text="区分大小写", variable=self.case_var,
            font=('Microsoft YaHei UI', 10),
            fg=COLORS['text'], bg=COLORS['card'],
            selectcolor=COLORS['card'],
            activebackground=COLORS['card'],
        )
        case_cb.pack(side=tk.LEFT)

        # 搜索按钮
        btn_frame = tk.Frame(row2, bg=COLORS['card'])
        btn_frame.pack(side=tk.RIGHT)

        self.cancel_btn = tk.Button(
            btn_frame, text="✕ 取消", command=self._cancel_search,
            font=('Microsoft YaHei UI', 10, 'bold'),
            bg=COLORS['warning'], fg='white',
            bd=0, padx=20, pady=6, cursor='hand2',
            activebackground='#c2410c', activeforeground='white',
            state=tk.DISABLED,
        )
        self.cancel_btn.pack(side=tk.RIGHT, padx=(8, 0))

        self.search_btn = tk.Button(
            btn_frame, text="🔍 开始搜索", command=self._start_search,
            font=('Microsoft YaHei UI', 10, 'bold'),
            bg=COLORS['primary'], fg='white',
            bd=0, padx=24, pady=6, cursor='hand2',
            activebackground=COLORS['primary_hover'], activeforeground='white',
        )
        self.search_btn.pack(side=tk.RIGHT)

    def _build_drive_selector(self, parent):
        """构建磁盘选择器"""
        drives = self._get_available_drives()

        self.drive_frame = tk.Frame(parent, bg=COLORS['card'])
        self.drive_frame.pack(side=tk.LEFT, padx=(8, 0))

        for drive, label in drives:
            var = tk.BooleanVar(value=True)
            self.drive_vars[drive] = var
            cb = tk.Checkbutton(
                self.drive_frame, text=label, variable=var,
                font=('Microsoft YaHei UI', 9),
                fg=COLORS['text'], bg=COLORS['card'],
                selectcolor=COLORS['card'],
                activebackground=COLORS['card'],
            )
            cb.pack(side=tk.LEFT, padx=2)

        # 全选/取消全选
        sep = tk.Frame(self.drive_frame, bg=COLORS['card'], width=1)
        sep.pack(side=tk.LEFT, padx=6)

        select_all_btn = tk.Label(
            self.drive_frame, text="全选", cursor='hand2',
            font=('Microsoft YaHei UI', 8),
            fg=COLORS['primary'], bg=COLORS['card'],
        )
        select_all_btn.pack(side=tk.LEFT)
        select_all_btn.bind('<Button-1>', lambda e: self._toggle_all_drives(True))

        deselect_all_btn = tk.Label(
            self.drive_frame, text="取消", cursor='hand2',
            font=('Microsoft YaHei UI', 8),
            fg=COLORS['text_secondary'], bg=COLORS['card'],
        )
        deselect_all_btn.pack(side=tk.LEFT, padx=(4, 0))
        deselect_all_btn.bind('<Button-1>', lambda e: self._toggle_all_drives(False))

    def _build_progress_bar(self, parent):
        """进度条"""
        self.progress_frame = tk.Frame(parent, bg=COLORS['bg'])
        self.progress_frame.pack(fill=tk.X, pady=(0, 4))

        self.progress_label = tk.Label(
            self.progress_frame, text="就绪",
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text_secondary'], bg=COLORS['bg'], anchor=tk.W,
        )
        self.progress_label.pack(fill=tk.X)

        self.progress_bar = ttk.Progressbar(
            self.progress_frame, mode='indeterminate',
        )
        # 默认隐藏进度条

    def _build_result_panel(self, parent):
        """结果展示面板"""
        # 结果标题栏
        result_header = tk.Frame(parent, bg=COLORS['bg'])
        result_header.pack(fill=tk.X, pady=(8, 4))

        self.result_title = tk.Label(
            result_header, text="搜索结果",
            font=('Microsoft YaHei UI', 12, 'bold'),
            fg=COLORS['text'], bg=COLORS['bg'],
        )
        self.result_title.pack(side=tk.LEFT)

        self.result_count_label = tk.Label(
            result_header, text="",
            font=('Microsoft YaHei UI', 10),
            fg=COLORS['text_secondary'], bg=COLORS['bg'],
        )
        self.result_count_label.pack(side=tk.LEFT, padx=(12, 0))

        # 操作按钮
        self.export_btn = tk.Button(
            result_header, text="📄 导出结果", command=self._export_results,
            font=('Microsoft YaHei UI', 9),
            bg=COLORS['card'], fg=COLORS['text'],
            bd=1, padx=12, pady=3, cursor='hand2',
            state=tk.DISABLED,
            activebackground=COLORS['border'],
        )
        self.export_btn.pack(side=tk.RIGHT, padx=(8, 0))

        self.open_folder_btn = tk.Button(
            result_header, text="📂 打开所在文件夹", command=self._open_selected_folder,
            font=('Microsoft YaHei UI', 9),
            bg=COLORS['card'], fg=COLORS['text'],
            bd=1, padx=12, pady=3, cursor='hand2',
            state=tk.DISABLED,
            activebackground=COLORS['border'],
        )
        self.open_folder_btn.pack(side=tk.RIGHT)

        # 结果树形视图 (使用 Treeview 实现)
        tree_frame = tk.Frame(parent, bg=COLORS['card'],
                              highlightbackground=COLORS['border'],
                              highlightthickness=1, bd=0)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        # Treeview
        columns = ('file_name', 'file_path', 'matches', 'type')
        self.tree = ttk.Treeview(
            tree_frame, columns=columns, show='tree headings',
            selectmode='browse',
        )
        self.tree.heading('#0', text='')
        self.tree.heading('file_name', text='文件名')
        self.tree.heading('file_path', text='路径')
        self.tree.heading('matches', text='匹配数')
        self.tree.heading('type', text='类型')

        self.tree.column('#0', width=30, stretch=False)
        self.tree.column('file_name', width=250)
        self.tree.column('file_path', width=550)
        self.tree.column('matches', width=70, anchor=tk.CENTER)
        self.tree.column('type', width=70, anchor=tk.CENTER)

        # 滚动条
        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky='nsew')
        y_scroll.grid(row=0, column=1, sticky='ns')
        x_scroll.grid(row=1, column=0, sticky='ew')

        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        # 样式 - 设置行高
        style = ttk.Style()
        style.configure('Treeview', rowheight=26, font=('Microsoft YaHei UI', 9))

        # 双击打开文件
        self.tree.bind('<Double-1>', self._on_tree_double_click)
        self.tree.bind('<<TreeviewSelect>>', self._on_tree_select)

        # 右键菜单
        self.tree_menu = tk.Menu(self.root, tearoff=0)
        self.tree_menu.add_command(label="📄 打开文件", command=self._open_selected_file)
        self.tree_menu.add_command(label="📂 打开所在文件夹", command=self._open_selected_folder)
        self.tree_menu.add_separator()
        self.tree_menu.add_command(label="📋 复制路径", command=self._copy_selected_path)
        self.tree.bind('<Button-3>', self._show_tree_menu)

        # 详情文本框 (底部)
        self.detail_frame = tk.Frame(parent, bg=COLORS['card'],
                                     highlightbackground=COLORS['border'],
                                     highlightthickness=1, bd=0)
        self.detail_frame.pack(fill=tk.BOTH, pady=(4, 0))

        detail_label = tk.Label(
            self.detail_frame, text="  匹配详情（点击上方结果查看）",
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text_secondary'], bg=COLORS['card'], anchor=tk.W,
        )
        detail_label.pack(fill=tk.X, padx=2, pady=(4, 0))

        self.detail_text = scrolledtext.ScrolledText(
            self.detail_frame,
            font=('Consolas', 10),
            wrap=tk.WORD,
            bd=0,
            height=10,
            bg='#fafbfc',
            fg=COLORS['text'],
        )
        self.detail_text.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        # 配置文本标签
        self.detail_text.tag_configure('highlight', background='#fde68a', foreground='#92400e')
        self.detail_text.tag_configure('header', font=('Consolas', 10, 'bold'), foreground=COLORS['primary'])
        self.detail_text.tag_configure('info', foreground=COLORS['text_secondary'])

    def _build_statusbar(self, parent):
        """底部状态栏"""
        status = tk.Frame(parent, bg=COLORS['border'], height=1)
        status.pack(fill=tk.X, pady=(6, 0))

        self.status_label = tk.Label(
            parent, text="就绪 | 请在关键字输入框中输入要搜索的内容",
            font=('Microsoft YaHei UI', 8),
            fg=COLORS['text_secondary'], bg=COLORS['bg'], anchor=tk.W,
        )
        self.status_label.pack(fill=tk.X)

    # ------------------------------------------------------------------
    # 磁盘工具
    # ------------------------------------------------------------------

    def _get_available_drives(self) -> list:
        """获取可用磁盘列表"""
        drives = []
        if IS_WINDOWS:
            import string
            from ctypes import windll
            for letter in string.ascii_uppercase:
                path = f"{letter}:\\"
                if os.path.exists(path):
                    # 获取磁盘类型
                    drive_type = windll.kernel32.GetDriveTypeW(path)
                    type_names = {
                        2: '可移动磁盘', 3: '本地磁盘', 4: '网络驱动器',
                        5: '光盘', 6: 'RAM磁盘'
                    }
                    type_name = type_names.get(drive_type, '')
                    label = f"{letter}: ({type_name})" if type_name else f"{letter}:"
                    drives.append((path, label))
        else:
            # macOS / Linux - 仅搜索用户目录及挂载点
            drives.append(('/', '根目录 /'))
            home = os.path.expanduser('~')
            if home != '/':
                drives.append((home, f'用户目录 ({home})'))
            # 检查 /Volumes (macOS)
            if os.path.exists('/Volumes'):
                for vol in os.listdir('/Volumes'):
                    vol_path = os.path.join('/Volumes', vol)
                    if os.path.isdir(vol_path) and not vol.startswith('.'):
                        drives.append((vol_path, f'宗卷: {vol}'))

        return drives

    def _get_selected_drives(self) -> list:
        """获取用户选中的磁盘"""
        return [d for d, var in self.drive_vars.items() if var.get()]

    def _toggle_all_drives(self, state: bool):
        for var in self.drive_vars.values():
            var.set(state)

    # ------------------------------------------------------------------
    # 搜索逻辑
    # ------------------------------------------------------------------

    def _get_selected_types(self) -> list:
        return [key for key, var in self.type_vars.items() if var.get()]

    def _start_search(self):
        """开始搜索"""
        keyword = self.keyword_var.get().strip()
        if not keyword:
            messagebox.showwarning("提示", "请输入搜索关键字")
            return

        drives = self._get_selected_drives()
        if not drives:
            messagebox.showwarning("提示", "请至少选择一个磁盘")
            return

        file_types = self._get_selected_types()
        if not file_types:
            messagebox.showwarning("提示", "请至少选择一种文件类型")
            return

        # 清空之前的结果
        self._clear_results()

        # 更新 UI 状态
        self.search_btn.config(state=tk.DISABLED)
        self.cancel_btn.config(state=tk.NORMAL)
        self.export_btn.config(state=tk.DISABLED)
        self.cancel_event.clear()

        # 显示进度条
        self.progress_bar.pack(fill=tk.X, pady=(2, 0))
        self.progress_bar.start()
        self.progress_label.config(text="正在扫描磁盘，收集文件列表...")
        self.status_label.config(text="搜索中...")

        # 创建搜索引擎
        self.search_engine = SearchEngine(
            keyword=keyword,
            drives=drives,
            file_types=file_types,
            case_sensitive=self.case_var.get(),
            max_workers=8,
            progress_callback=self._on_progress,
            result_callback=self._on_result,
            cancel_event=self.cancel_event,
        )

        # 在新线程中执行搜索
        self.search_thread = threading.Thread(
            target=self._run_search, daemon=True
        )
        self.search_thread.start()

    def _run_search(self):
        """在后台线程中跑搜索"""
        try:
            results = self.search_engine.search()
            self.root.after(0, lambda: self._on_search_complete(results))
        except Exception as e:
            self.root.after(0, lambda: self._on_search_error(str(e)))

    def _on_progress(self, message: str):
        """进度回调（主线程）"""
        self.root.after(0, lambda: self._update_progress(message))

    def _update_progress(self, message: str):
        self.progress_label.config(text=message)
        self.status_label.config(text=message)

    def _on_result(self, result: FileResult):
        """单个文件结果回调（主线程）"""
        self.root.after(0, lambda: self._add_result_to_tree(result))

    def _add_result_to_tree(self, result: FileResult):
        """将单个结果添加到树形视图"""
        type_labels = {'word': '📝 Word', 'pdf': '📕 PDF', 'excel': '📊 Excel'}
        type_label = type_labels.get(result.file_type, result.file_type)

        # 插入主行
        item_id = self.tree.insert(
            '', tk.END,
            values=(
                result.file_name,
                result.file_path,
                str(result.match_count),
                type_label,
            ),
            tags=(result.file_path,),  # 用 tags 存储路径以便检索
        )

        # 存储完整结果
        self.all_results.append((item_id, result))

        self.result_count_label.config(
            text=f"找到 {len(self.all_results)} 个匹配文件"
        )

    def _on_search_complete(self, results: list):
        """搜索完成"""
        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.search_btn.config(state=tk.NORMAL)
        self.cancel_btn.config(state=tk.DISABLED)
        self.export_btn.config(state=tk.NORMAL if results else tk.DISABLED)

        stats = self.search_engine.stats
        elapsed = stats.elapsed_seconds
        summary = (
            f"搜索完成 | 扫描了 {stats.files_scanned} 个文件，"
            f"找到 {stats.files_matched} 个匹配文件，"
            f"共 {stats.total_matches} 处匹配 | 耗时 {elapsed:.1f} 秒"
        )
        self.progress_label.config(text=summary)
        self.status_label.config(text=summary)
        self.result_title.config(
            text=f"搜索结果（关键字: \"{self.search_engine.keyword}\"）"
        )

        if not results:
            self.result_count_label.config(text="未找到匹配文件")
            self.detail_text.delete('1.0', tk.END)
            self.detail_text.insert('1.0', "未找到任何匹配的文件。\n\n建议：\n  · 检查关键字拼写是否正确\n  · 尝试更简短的关键字\n  · 确认已选择正确的文件类型和磁盘")

    def _on_search_error(self, error_msg: str):
        """搜索出错"""
        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.search_btn.config(state=tk.NORMAL)
        self.cancel_btn.config(state=tk.DISABLED)
        self.progress_label.config(text=f"搜索出错: {error_msg}")
        self.status_label.config(text="出错")
        messagebox.showerror("搜索错误", f"搜索过程中发生错误:\n{error_msg}")

    def _cancel_search(self):
        """取消搜索"""
        self.cancel_event.set()
        if self.search_engine:
            self.search_engine.cancel()
        self.progress_label.config(text="正在取消...")
        self.status_label.config(text="正在取消搜索...")
        self.cancel_btn.config(state=tk.DISABLED)

    def _clear_results(self):
        """清空结果"""
        self.tree.delete(*self.tree.get_children())
        self.all_results.clear()
        self.detail_text.delete('1.0', tk.END)
        self.result_count_label.config(text="")
        self.result_title.config(text="搜索结果")

    # ------------------------------------------------------------------
    # 结果操作
    # ------------------------------------------------------------------

    def _on_tree_select(self, event):
        """树形视图中选中项变化"""
        selection = self.tree.selection()
        if selection:
            self.open_folder_btn.config(state=tk.NORMAL)
            self._show_match_details(selection[0])
        else:
            self.open_folder_btn.config(state=tk.DISABLED)

    def _on_tree_double_click(self, event):
        """双击打开文件"""
        self._open_selected_file()

    def _get_selected_file_path(self) -> str:
        """获取当前选中文件的路径"""
        selection = self.tree.selection()
        if not selection:
            return None
        values = self.tree.item(selection[0], 'values')
        return values[1] if values and len(values) >= 2 else None

    def _get_selected_result(self):
        """获取当前选中的 FileResult"""
        selection = self.tree.selection()
        if not selection:
            return None
        for item_id, result in self.all_results:
            if item_id == selection[0]:
                return result
        return None

    def _show_match_details(self, item_id: str):
        """在详情区域显示匹配详情"""
        for iid, result in self.all_results:
            if iid == item_id:
                self.detail_text.delete('1.0', tk.END)
                self.detail_text.insert(tk.END, f"文件: {result.file_name}\n", 'header')
                self.detail_text.insert(tk.END, f"路径: {result.file_path}\n", 'info')
                self.detail_text.insert(tk.END, f"类型: {result.file_type} | 匹配数: {result.match_count}\n", 'info')
                self.detail_text.insert(tk.END, '─' * 80 + '\n\n', 'info')

                for i, match in enumerate(result.matches, start=1):
                    loc = match.page_or_sheet if match.page_or_sheet else f"行{match.line_or_row}"
                    self.detail_text.insert(tk.END, f"[{i}] 📍 {loc}\n", 'header')
                    # 高亮关键字
                    keyword = self.search_engine.keyword if self.search_engine else ""
                    ctx = match.context
                    # 插入带高亮的上下文
                    parts = ctx.split(keyword) if keyword and self.case_var.get() else \
                           self._split_highlight(ctx, keyword)
                    for j, part in enumerate(parts):
                        self.detail_text.insert(tk.END, part)
                        if j < len(parts) - 1:
                            self.detail_text.insert(tk.END, keyword, 'highlight')
                    self.detail_text.insert(tk.END, '\n\n')

                self.detail_text.see('1.0')
                return

    def _split_highlight(self, text: str, keyword: str) -> list:
        """忽略大小写分割文本，返回不含关键字的片段列表"""
        if not keyword:
            return [text]
        return re.split(re.escape(keyword), text, flags=re.IGNORECASE)

    def _open_selected_file(self):
        """打开选中的文件"""
        path = self._get_selected_file_path()
        if not path:
            return
        try:
            if IS_WINDOWS:
                os.startfile(path)
            else:
                subprocess.run(['open', path])
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件:\n{e}")

    def _open_selected_folder(self):
        """打开选中文件所在的文件夹"""
        path = self._get_selected_file_path()
        if not path:
            return
        folder = os.path.dirname(path)
        try:
            if IS_WINDOWS:
                subprocess.run(['explorer', '/select,', path])
            else:
                subprocess.run(['open', folder])
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件夹:\n{e}")

    def _copy_selected_path(self):
        """复制文件路径"""
        path = self._get_selected_file_path()
        if path:
            self.root.clipboard_clear()
            self.root.clipboard_append(path)
            self.status_label.config(text=f"已复制路径: {path}")

    def _show_tree_menu(self, event):
        """右键菜单"""
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.tree_menu.post(event.x_root, event.y_root)

    # ------------------------------------------------------------------
    # 导出
    # ------------------------------------------------------------------

    def _export_results(self):
        """导出搜索结果"""
        if not self.all_results:
            return

        file_path = filedialog.asksaveasfilename(
            title="导出搜索结果",
            defaultextension=".txt",
            filetypes=[
                ("文本文件", "*.txt"),
                ("CSV 文件", "*.csv"),
                ("HTML 文件", "*.html"),
            ],
            initialfile=f"搜索结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
        )
        if not file_path:
            return

        ext = Path(file_path).suffix.lower()
        try:
            if ext == '.csv':
                self._export_csv(file_path)
            elif ext == '.html':
                self._export_html(file_path)
            else:
                self._export_txt(file_path)

            self.status_label.config(text=f"结果已导出到: {file_path}")
            messagebox.showinfo("导出成功", f"搜索结果已导出到:\n{file_path}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def _export_txt(self, file_path: str):
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(f"文件关键字检索结果\n")
            f.write(f"搜索关键字: {self.search_engine.keyword}\n")
            f.write(f"搜索时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"匹配文件数: {len(self.all_results)}\n")
            f.write('=' * 80 + '\n\n')

            for _, result in self.all_results:
                f.write(f"【{result.file_name}】\n")
                f.write(f"路径: {result.file_path}\n")
                f.write(f"匹配数: {result.match_count}\n")
                f.write('-' * 40 + '\n')
                for i, m in enumerate(result.matches, 1):
                    loc = m.page_or_sheet if m.page_or_sheet else f"行{m.line_or_row}"
                    f.write(f"  [{i}] {loc}: {m.context}\n")
                f.write('\n')

    def _export_csv(self, file_path: str):
        import csv
        with open(file_path, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(['文件名', '路径', '类型', '位置', '行号', '上下文'])
            for _, result in self.all_results:
                for m in result.matches:
                    writer.writerow([
                        result.file_name, result.file_path, result.file_type,
                        m.page_or_sheet, m.line_or_row, m.context,
                    ])

    def _export_html(self, file_path: str):
        html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>文件关键字检索结果</title>
<style>
  body {{ font-family: 'Microsoft YaHei', sans-serif; margin: 20px; background: #f0f2f5; }}
  h1 {{ color: #1e293b; }}
  .meta {{ color: #64748b; margin-bottom: 20px; }}
  .file {{ background: white; border-radius: 8px; padding: 16px; margin-bottom: 12px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }}
  .file-name {{ font-size: 16px; font-weight: bold; color: #2563eb; }}
  .file-path {{ color: #64748b; font-size: 12px; margin: 4px 0; }}
  .match {{ padding: 6px 0; border-bottom: 1px solid #e2e8f0; }}
  .match-loc {{ color: #ea580c; font-weight: bold; font-size: 12px; }}
  .match-ctx {{ font-family: Consolas, monospace; font-size: 13px; }}
  .highlight {{ background: #fde68a; color: #92400e; padding: 1px 3px; border-radius: 2px; }}
</style>
</head>
<body>
<h1>🔍 文件关键字检索结果</h1>
<div class="meta">
  <p>关键字: <strong>{self.search_engine.keyword}</strong></p>
  <p>搜索时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | 匹配文件: {len(self.all_results)}</p>
</div>
"""
        for _, result in self.all_results:
            html += f"""<div class="file">
  <div class="file-name">📄 {result.file_name}</div>
  <div class="file-path">{result.file_path}</div>
  <div>匹配数: {result.match_count}</div>
"""
            for m in result.matches:
                loc = m.page_or_sheet if m.page_or_sheet else f"行{m.line_or_row}"
                ctx = m.context.replace(
                    self.search_engine.keyword,
                    f'<span class="highlight">{self.search_engine.keyword}</span>'
                )
                html += f'  <div class="match"><span class="match-loc">📍 {loc}</span><br><span class="match-ctx">{ctx}</span></div>\n'
            html += '</div>\n'

        html += '</body></html>'

        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(html)


# ---------------------------------------------------------------------------
# 启动入口
# ---------------------------------------------------------------------------

def main():
    root = tk.Tk()
    app = FileCheckerApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
