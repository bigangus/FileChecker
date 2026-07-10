"""
文件关键字检索工具 - Windows GUI 应用
支持搜索所有磁盘中的 Word (.docx/.doc)、PDF、Excel (.xlsx/.xls) 文件
支持多关键字搜索（空格分隔）和 AND/OR 匹配模式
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
# 平台检测
# ---------------------------------------------------------------------------
IS_WINDOWS = sys.platform == 'win32'

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

from search_engine import SearchEngine, FileResult, SearchMatch, SearchStats, parse_keywords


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
        self._result_buffer: list = []       # 批量更新缓冲区
        self._flush_timer_id: str = None     # 批量刷新定时器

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
        """设置窗口图标"""
        try:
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
        main_frame = tk.Frame(self.root, bg=COLORS['bg'])
        main_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=12)

        self._build_header(main_frame)
        self._build_search_panel(main_frame)
        self._build_progress_bar(main_frame)
        self._build_result_panel(main_frame)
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
        row1.pack(fill=tk.X, pady=(0, 8))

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
            width=35, bd=1, relief=tk.SOLID,
        )
        keyword_entry.pack(side=tk.LEFT, ipady=3)
        keyword_entry.bind('<Return>', lambda e: self._start_search())
        keyword_entry.focus_set()

        # 输入提示
        hint_label = tk.Label(
            row1,
            text="  多个关键字用空格分隔，如: 合同 发票  短语用\"引号\"",
            font=('Microsoft YaHei UI', 8),
            fg=COLORS['text_secondary'], bg=COLORS['card'],
        )
        hint_label.pack(side=tk.LEFT)

        # ---- 第二行: 文件类型 + 匹配模式 + 按钮 ----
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

        # 匹配模式：OR / AND
        tk.Label(row2, text="匹配:", font=('Microsoft YaHei UI', 10),
                 fg=COLORS['text'], bg=COLORS['card']).pack(side=tk.LEFT)

        self.match_mode_var = tk.StringVar(value='or')
        or_radio = tk.Radiobutton(
            row2, text="任一（或）", variable=self.match_mode_var, value='or',
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text'], bg=COLORS['card'],
            selectcolor=COLORS['card'],
            activebackground=COLORS['card'],
        )
        or_radio.pack(side=tk.LEFT, padx=(4, 0))

        and_radio = tk.Radiobutton(
            row2, text="全部（且）", variable=self.match_mode_var, value='and',
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text'], bg=COLORS['card'],
            selectcolor=COLORS['card'],
            activebackground=COLORS['card'],
        )
        and_radio.pack(side=tk.LEFT, padx=(4, 0))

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

    def _build_result_panel(self, parent):
        """结果展示面板"""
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

        # 选中计数
        self.selected_count_label = tk.Label(
            result_header, text="",
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['primary'], bg=COLORS['bg'],
        )
        self.selected_count_label.pack(side=tk.LEFT, padx=(8, 0))

        # 批量操作提示
        tk.Label(result_header,
            text="  (Ctrl+点击多选 · Shift+点击范围选择)",
            font=('Microsoft YaHei UI', 8),
            fg=COLORS['text_secondary'], bg=COLORS['bg'],
        ).pack(side=tk.LEFT)

        # 右侧按钮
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
            result_header, text="📂 打开文件夹", command=self._open_selected_folder,
            font=('Microsoft YaHei UI', 9),
            bg=COLORS['card'], fg=COLORS['text'],
            bd=1, padx=12, pady=3, cursor='hand2',
            state=tk.DISABLED,
            activebackground=COLORS['border'],
        )
        self.open_folder_btn.pack(side=tk.RIGHT)

        self.move_btn = tk.Button(
            result_header, text="📁 移动到...", command=self._move_selected_files,
            font=('Microsoft YaHei UI', 9),
            bg=COLORS['card'], fg=COLORS['text'],
            bd=1, padx=12, pady=3, cursor='hand2',
            state=tk.DISABLED,
            activebackground=COLORS['border'],
        )
        self.move_btn.pack(side=tk.RIGHT, padx=(8, 0))

        self.delete_btn = tk.Button(
            result_header, text="🗑️ 彻底删除", command=self._delete_selected_files,
            font=('Microsoft YaHei UI', 9),
            bg='#fee2e2', fg=COLORS['danger'],
            bd=1, padx=12, pady=3, cursor='hand2',
            state=tk.DISABLED,
            activebackground='#fecaca',
        )
        self.delete_btn.pack(side=tk.RIGHT, padx=(8, 0))

        # Treeview
        tree_frame = tk.Frame(parent, bg=COLORS['card'],
                              highlightbackground=COLORS['border'],
                              highlightthickness=1, bd=0)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        columns = ('file_name', 'file_path', 'matches', 'type')
        self.tree = ttk.Treeview(
            tree_frame, columns=columns, show='tree headings',
            selectmode='extended',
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

        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky='nsew')
        y_scroll.grid(row=0, column=1, sticky='ns')
        x_scroll.grid(row=1, column=0, sticky='ew')

        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        style = ttk.Style()
        style.configure('Treeview', rowheight=26, font=('Microsoft YaHei UI', 9))

        self.tree.bind('<Double-1>', self._on_tree_double_click)
        self.tree.bind('<<TreeviewSelect>>', self._on_tree_select)
        self.tree.bind('<Delete>', lambda e: self._delete_selected_files())
        self.tree.bind('<Control-a>', lambda e: self._select_all_results())
        self.tree.bind('<Control-A>', lambda e: self._select_all_results())

        # 右键菜单
        self.tree_menu = tk.Menu(self.root, tearoff=0)
        self.tree_menu.add_command(label="📄 打开文件", command=self._open_selected_file)
        self.tree_menu.add_command(label="📂 打开文件夹", command=self._open_selected_folder)
        self.tree_menu.add_separator()
        self.tree_menu.add_command(label="📋 复制路径", command=self._copy_selected_path)
        self.tree_menu.add_separator()
        self.tree_menu.add_command(label="📁 移动选中文件...", command=self._move_selected_files)
        self.tree_menu.add_command(label="🗑️ 彻底删除选中文件", command=self._delete_selected_files)
        self.tree.bind('<Button-3>', self._show_tree_menu)

        # 详情文本框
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

        self.detail_text.tag_configure('highlight', background='#fde68a', foreground='#92400e')
        self.detail_text.tag_configure('header', font=('Consolas', 10, 'bold'), foreground=COLORS['primary'])
        self.detail_text.tag_configure('info', foreground=COLORS['text_secondary'])

    def _build_statusbar(self, parent):
        """底部状态栏"""
        status = tk.Frame(parent, bg=COLORS['border'], height=1)
        status.pack(fill=tk.X, pady=(6, 0))

        self.status_label = tk.Label(
            parent, text="就绪 | 输入关键字搜索，多个关键字用空格分隔",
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
                    drive_type = windll.kernel32.GetDriveTypeW(path)
                    type_names = {
                        2: '可移动磁盘', 3: '本地磁盘', 4: '网络驱动器',
                        5: '光盘', 6: 'RAM磁盘'
                    }
                    type_name = type_names.get(drive_type, '')
                    label = f"{letter}: ({type_name})" if type_name else f"{letter}:"
                    drives.append((path, label))
        else:
            drives.append(('/', '根目录 /'))
            home = os.path.expanduser('~')
            if home != '/':
                drives.append((home, f'用户目录 ({home})'))
            if os.path.exists('/Volumes'):
                for vol in os.listdir('/Volumes'):
                    vol_path = os.path.join('/Volumes', vol)
                    if os.path.isdir(vol_path) and not vol.startswith('.'):
                        drives.append((vol_path, f'宗卷: {vol}'))

        return drives

    def _get_selected_drives(self) -> list:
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
        keyword_str = self.keyword_var.get().strip()
        if not keyword_str:
            messagebox.showwarning("提示", "请输入搜索关键字")
            return

        keywords = parse_keywords(keyword_str)
        if not keywords:
            messagebox.showwarning("提示", "请输入有效的搜索关键字")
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
        self.progress_label.config(text="正在启动搜索...")
        self.status_label.config(text="搜索中...")

        # 多关键字提示
        if len(keywords) > 1:
            mode_text = "任一匹配" if self.match_mode_var.get() == 'or' else "全部匹配"
            self.progress_label.config(
                text=f"正在启动搜索... | {len(keywords)} 个关键字 | {mode_text}"
            )

        # 创建搜索引擎
        self.search_engine = SearchEngine(
            keywords=keywords,
            drives=drives,
            file_types=file_types,
            case_sensitive=self.case_var.get(),
            match_mode=self.match_mode_var.get(),
            max_workers=8,
            progress_callback=self._on_progress,
            result_callback=self._on_result,
            cancel_event=self.cancel_event,
        )

        # 启动搜索线程
        self.search_thread = threading.Thread(
            target=self._run_search, daemon=True
        )
        self.search_thread.start()

    def _run_search(self):
        """在后台线程中跑搜索"""
        try:
            results = self.search_engine.search()
            # 清空缓冲区中剩余的结果
            self.root.after(0, self._flush_result_buffer)
            self.root.after(0, lambda: self._on_search_complete(results))
        except Exception as e:
            self.root.after(0, lambda: self._on_search_error(str(e)))

    def _on_progress(self, message: str):
        """进度回调（后台线程 -> 主线程）"""
        self.root.after(0, lambda m=message: self._update_progress(m))

    def _update_progress(self, message: str):
        self.progress_label.config(text=message)
        self.status_label.config(text=message)

    def _on_result(self, result: FileResult):
        """
        单个文件结果回调（后台线程 -> 主线程）。
        使用缓冲批量更新 Treeview，避免 UI 卡顿。
        """
        self._result_buffer.append(result)
        # 每攒够 15 个或首次结果时刷新
        if len(self._result_buffer) >= 15:
            self.root.after(0, self._flush_result_buffer)
        else:
            # 启动/重置定时器，200ms 后强制刷新
            if self._flush_timer_id is not None:
                self.root.after_cancel(self._flush_timer_id)
            self._flush_timer_id = self.root.after(200, self._flush_result_buffer)

    def _flush_result_buffer(self):
        """将缓冲区中的结果批量插入 Treeview"""
        self._flush_timer_id = None
        if not self._result_buffer:
            return

        batch = self._result_buffer[:]
        self._result_buffer.clear()

        type_labels = {'word': '📝 Word', 'pdf': '📕 PDF', 'excel': '📊 Excel'}

        # 批量插入（先构建所有数据再一次性操作）
        for result in batch:
            type_label = type_labels.get(result.file_type, result.file_type)
            item_id = self.tree.insert(
                '', tk.END,
                values=(
                    result.file_name,
                    result.file_path,
                    str(result.match_count),
                    type_label,
                ),
            )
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
        self.selected_count_label.config(text="")

        stats = self.search_engine.stats
        elapsed = stats.elapsed_seconds
        keywords = self.search_engine.keywords
        kw_text = ' + '.join(keywords) if len(keywords) > 1 else keywords[0]

        summary = (
            f"搜索完成 | 关键字: \"{kw_text}\" | "
            f"扫描 {stats.files_scanned} 个文件，"
            f"匹配 {stats.files_matched} 个，"
            f"共 {stats.total_matches} 处 | 耗时 {elapsed:.1f} 秒"
        )
        self.progress_label.config(text=summary)
        self.status_label.config(text=summary)
        self.result_title.config(
            text=f"搜索结果（关键字: \"{kw_text}\"）"
        )

        if not results:
            self.result_count_label.config(text="未找到匹配文件")
            self.detail_text.delete('1.0', tk.END)
            self.detail_text.insert('1.0',
                "未找到任何匹配的文件。\n\n"
                "建议：\n"
                "  · 检查关键字拼写是否正确\n"
                "  · 尝试更简短的关键字\n"
                "  · 尝试将匹配模式切换为\"任一（或）\"\n"
                "  · 确认已选择正确的文件类型和磁盘"
            )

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
        self.status_label.config(text="正在取消...")
        self.cancel_btn.config(state=tk.DISABLED)

    def _clear_results(self):
        """清空结果"""
        self.tree.delete(*self.tree.get_children())
        self.all_results.clear()
        self._result_buffer.clear()
        self.detail_text.delete('1.0', tk.END)
        self.result_count_label.config(text="")
        self.result_title.config(text="搜索结果")

    # ------------------------------------------------------------------
    # 结果操作
    # ------------------------------------------------------------------

    def _on_tree_select(self, event):
        """树形视图中选中项变化"""
        selection = self.tree.selection()
        sel_count = len(selection)
        if sel_count > 0:
            self.open_folder_btn.config(state=tk.NORMAL)
            self.delete_btn.config(state=tk.NORMAL)
            self.move_btn.config(state=tk.NORMAL)
            self.selected_count_label.config(
                text=f"已选 {sel_count} 项" if sel_count > 1 else ""
            )
            self._show_match_details(selection[0])
        else:
            self.open_folder_btn.config(state=tk.DISABLED)
            self.delete_btn.config(state=tk.DISABLED)
            self.move_btn.config(state=tk.DISABLED)
            self.selected_count_label.config(text="")

    def _on_tree_double_click(self, event):
        self._open_selected_file()

    def _get_selected_file_path(self) -> str:
        selection = self.tree.selection()
        if not selection:
            return None
        values = self.tree.item(selection[0], 'values')
        return values[1] if values and len(values) >= 2 else None

    def _get_selected_result(self):
        selection = self.tree.selection()
        if not selection:
            return None
        for item_id, result in self.all_results:
            if item_id == selection[0]:
                return result
        return None

    def _show_match_details(self, item_id: str):
        """在详情区域显示匹配详情，支持多关键字高亮"""
        for iid, result in self.all_results:
            if iid == item_id:
                self.detail_text.delete('1.0', tk.END)
                self.detail_text.insert(tk.END, f"文件: {result.file_name}\n", 'header')
                self.detail_text.insert(tk.END, f"路径: {result.file_path}\n", 'info')
                self.detail_text.insert(tk.END,
                    f"类型: {result.file_type} | 匹配数: {result.match_count}\n", 'info')
                self.detail_text.insert(tk.END, '─' * 80 + '\n\n', 'info')

                # 获取所有关键字用于高亮
                keywords = self.search_engine.keywords if self.search_engine else []
                case_sensitive = self.search_engine.case_sensitive if self.search_engine else False

                for i, match in enumerate(result.matches, start=1):
                    loc = match.page_or_sheet if match.page_or_sheet else f"行{match.line_or_row}"
                    kw_tag = f" [匹配: {match.matched_keyword}]" if match.matched_keyword else ""
                    self.detail_text.insert(tk.END, f"[{i}] 📍 {loc}{kw_tag}\n", 'header')

                    # 高亮所有匹配的关键字
                    ctx = match.context
                    if not keywords:
                        self.detail_text.insert(tk.END, ctx + '\n\n')
                        continue

                    # 构建高亮正则（匹配所有关键字）
                    flags = 0 if case_sensitive else re.IGNORECASE
                    escaped_kws = [re.escape(kw) for kw in keywords]
                    combined = '|'.join(escaped_kws)
                    highlight_pattern = re.compile(f'({combined})', flags)

                    parts = highlight_pattern.split(ctx)
                    for part in parts:
                        if highlight_pattern.match(part):
                            self.detail_text.insert(tk.END, part, 'highlight')
                        else:
                            self.detail_text.insert(tk.END, part)
                    self.detail_text.insert(tk.END, '\n\n')

                self.detail_text.see('1.0')
                return

    def _open_selected_file(self):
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

    def _get_selected_file_paths(self) -> list:
        """获取所有选中文件的路径列表"""
        paths = []
        selection = self.tree.selection()
        if not selection:
            return paths
        for item_id in selection:
            values = self.tree.item(item_id, 'values')
            if values and len(values) >= 2:
                paths.append(values[1])
        return paths

    def _select_all_results(self):
        """全选所有结果"""
        for item in self.tree.get_children():
            self.tree.selection_add(item)
        self._on_tree_select(None)

    def _delete_selected_files(self):
        """批量彻底删除选中的文件"""
        paths = self._get_selected_file_paths()
        if not paths:
            messagebox.showinfo("提示", "请先选择要删除的文件")
            return

        # 确认对话框
        count = len(paths)
        if count == 1:
            msg = f"确定要彻底删除以下文件吗？\n\n📄 {os.path.basename(paths[0])}\n📂 {paths[0]}"
        else:
            msg = f"确定要彻底删除以下 {count} 个文件吗？\n\n"
            for i, p in enumerate(paths[:10], 1):
                msg += f"  {i}. {os.path.basename(p)}\n"
            if count > 10:
                msg += f"  ... 还有 {count - 10} 个文件\n"
        msg += "\n⚠️ 此操作不可恢复！文件将被永久删除，不会进入回收站。"

        confirmed = messagebox.askyesno("确认批量删除", msg, icon='warning')
        if not confirmed:
            return

        # 执行删除
        deleted = 0
        failed = []
        for path in paths:
            try:
                os.remove(path)
                self._remove_result_by_path(path)
                deleted += 1
            except PermissionError:
                failed.append((os.path.basename(path), "文件被占用"))
            except FileNotFoundError:
                self._remove_result_by_path(path)
                deleted += 1
            except Exception as e:
                failed.append((os.path.basename(path), str(e)))

        # 结果提示
        if deleted > 0:
            if failed:
                msg = f"成功删除 {deleted} 个文件，{len(failed)} 个失败"
            else:
                msg = f"已彻底删除 {deleted} 个文件"
        else:
            msg = f"删除失败: {len(failed)} 个文件均无法删除"
        self.status_label.config(text=msg)

        if failed:
            detail = "\n".join([f"  · {n}: {r}" for n, r in failed[:5]])
            if len(failed) > 5:
                detail += f"\n  ... 还有 {len(failed) - 5} 个"
            messagebox.showwarning("部分删除失败", f"以下文件无法删除:\n{detail}")

    def _move_selected_files(self):
        """批量移动选中的文件到指定文件夹"""
        paths = self._get_selected_file_paths()
        if not paths:
            messagebox.showinfo("提示", "请先选择要移动的文件")
            return

        # 选择目标文件夹
        dest_dir = filedialog.askdirectory(title="选择目标文件夹")
        if not dest_dir:
            return

        # 确认
        count = len(paths)
        msg = f"将 {count} 个文件移动到:\n\n📂 {dest_dir}\n\n确定吗？"
        confirmed = messagebox.askyesno("确认移动", msg)
        if not confirmed:
            return

        # 执行移动
        moved = 0
        failed = []
        skipped = 0
        for path in paths:
            try:
                import shutil
                file_name = os.path.basename(path)
                dest_path = os.path.join(dest_dir, file_name)
                # 如果目标已存在，询问
                if os.path.exists(dest_path):
                    overwrite = messagebox.askyesno(
                        "文件已存在",
                        f"目标位置已存在同名文件:\n\n📄 {file_name}\n\n是否覆盖？",
                    )
                    if not overwrite:
                        skipped += 1
                        continue
                shutil.move(path, dest_path)
                moved += 1
            except Exception as e:
                failed.append((os.path.basename(path), str(e)))

        # 结果提示
        parts = []
        if moved > 0:
            parts.append(f"成功移动 {moved} 个文件")
            self.status_label.config(text=f"已移动 {moved} 个文件到: {dest_dir}")
        if skipped > 0:
            parts.append(f"跳过 {skipped} 个")
        if failed:
            parts.append(f"失败 {len(failed)} 个")
            detail = "\n".join([f"  · {n}: {r}" for n, r in failed[:5]])
            messagebox.showwarning("部分移动失败", f"以下文件移动失败:\n{detail}")

        if moved > 0:
            messagebox.showinfo("移动完成", "、".join(parts) + f"\n\n目标: {dest_dir}")

    def _remove_result_by_path(self, file_path: str):
        """从 Treeview 和 all_results 中移除指定路径的结果"""
        for item_id, result in self.all_results:
            if result.file_path == file_path:
                self.tree.delete(item_id)
                break

        self.all_results = [(iid, r) for iid, r in self.all_results if r.file_path != file_path]

        count = len(self.all_results)
        self.result_count_label.config(
            text=f"找到 {count} 个匹配文件" if count > 0 else "未找到匹配文件"
        )

        if count == 0:
            self.export_btn.config(state=tk.DISABLED)
            self.delete_btn.config(state=tk.DISABLED)
            self.move_btn.config(state=tk.DISABLED)
            self.detail_text.delete('1.0', tk.END)

    def _copy_selected_path(self):
        path = self._get_selected_file_path()
        if path:
            self.root.clipboard_clear()
            self.root.clipboard_append(path)
            self.status_label.config(text=f"已复制路径: {path}")

    def _show_tree_menu(self, event):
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
            writer.writerow(['文件名', '路径', '类型', '位置', '行号', '匹配关键字', '上下文'])
            for _, result in self.all_results:
                for m in result.matches:
                    writer.writerow([
                        result.file_name, result.file_path, result.file_type,
                        m.page_or_sheet, m.line_or_row, m.matched_keyword, m.context,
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
  .kw-tag {{ color: #2563eb; font-size: 11px; }}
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
                ctx = m.context
                # 高亮所有关键字
                if self.search_engine:
                    for kw in self.search_engine.keywords:
                        flags = 0 if self.search_engine.case_sensitive else re.IGNORECASE
                        ctx = re.sub(
                            re.escape(kw),
                            f'<span class="highlight">{kw}</span>',
                            ctx, flags=flags
                        )
                kw_tag = f' <span class="kw-tag">[{m.matched_keyword}]</span>' if m.matched_keyword else ''
                html += f'  <div class="match"><span class="match-loc">📍 {loc}</span>{kw_tag}<br><span class="match-ctx">{ctx}</span></div>\n'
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
