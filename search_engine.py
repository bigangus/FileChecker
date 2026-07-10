"""
文件搜索引擎 - 支持 Word (.docx/.doc)、PDF、Excel (.xlsx/.xls) 文件的多关键字检索
"""

import os
import re
import threading
import time
import queue
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from typing import List, Callable, Optional

# ---------------------------------------------------------------------------
# 数据模型
# ---------------------------------------------------------------------------

@dataclass
class SearchMatch:
    """单条匹配结果"""
    file_path: str
    file_name: str
    file_type: str          # "word" / "pdf" / "excel"
    page_or_sheet: str      # PDF: "第3页" / Excel: "Sheet1"
    line_or_row: int        # 行号
    context: str            # 匹配处的上下文文本
    matched_keyword: str = ""  # 匹配到的关键字


@dataclass
class FileResult:
    """一个文件的聚合结果"""
    file_path: str
    file_name: str
    file_type: str
    match_count: int = 0
    matches: List[SearchMatch] = field(default_factory=list)


@dataclass
class SearchStats:
    """搜索统计"""
    drives_scanned: int = 0
    files_scanned: int = 0
    files_matched: int = 0
    total_matches: int = 0
    elapsed_seconds: float = 0.0


# ---------------------------------------------------------------------------
# 文件读取器
# ---------------------------------------------------------------------------

class FileReader:
    """负责从不同格式的文件中提取文本"""

    @staticmethod
    def read_word_docx(file_path: str) -> Optional[str]:
        """读取 .docx 文件"""
        try:
            from docx import Document
            doc = Document(file_path)
            paragraphs = []
            for para in doc.paragraphs:
                if para.text.strip():
                    paragraphs.append(para.text)
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            paragraphs.append(cell.text)
            return '\n'.join(paragraphs)
        except Exception:
            return None

    @staticmethod
    def read_word_doc(file_path: str) -> Optional[str]:
        """读取旧版 .doc 文件 (尝试多种方式)"""
        try:
            import subprocess
            result = subprocess.run(
                ['antiword', file_path],
                capture_output=True, text=True, timeout=30
            )
            if result.returncode == 0 and result.stdout.strip():
                return result.stdout
        except Exception:
            pass

        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(file_path)
            text = doc.Content.Text
            doc.Close()
            word.Quit()
            pythoncom.CoUninitialize()
            return text
        except Exception:
            pass

        try:
            import textract
            text = textract.process(file_path).decode('utf-8', errors='ignore')
            return text
        except Exception:
            pass

        return None

    @staticmethod
    def read_pdf(file_path: str) -> Optional[str]:
        """读取 PDF 文件，按页返回文本"""
        try:
            import pdfplumber
            with pdfplumber.open(file_path) as pdf:
                pages_text = []
                for i, page in enumerate(pdf.pages):
                    text = page.extract_text()
                    if text:
                        pages_text.append(f"--- 第{i+1}页 ---\n{text}")
                if pages_text:
                    return '\n'.join(pages_text)
        except Exception:
            pass

        try:
            from pypdf import PdfReader
            reader = PdfReader(file_path)
            pages_text = []
            for i, page in enumerate(reader.pages):
                text = page.extract_text()
                if text and text.strip():
                    pages_text.append(f"--- 第{i+1}页 ---\n{text}")
            if pages_text:
                return '\n'.join(pages_text)
        except Exception:
            pass

        return None

    @staticmethod
    def read_excel_xlsx(file_path: str) -> Optional[str]:
        """读取 .xlsx 文件"""
        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            all_text = []
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                sheet_lines = [f"--- Sheet: {sheet_name} ---"]
                for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    line_parts = []
                    for cell in row:
                        if cell is not None:
                            line_parts.append(str(cell))
                    if line_parts:
                        sheet_lines.append(f"[行{row_idx}] " + '\t'.join(line_parts))
                all_text.append('\n'.join(sheet_lines))
            wb.close()
            return '\n'.join(all_text) if all_text else None
        except Exception:
            return None

    @staticmethod
    def read_excel_xls(file_path: str) -> Optional[str]:
        """读取旧版 .xls 文件"""
        try:
            import xlrd
            wb = xlrd.open_workbook(file_path)
            all_text = []
            for sheet in wb.sheets():
                sheet_lines = [f"--- Sheet: {sheet.name} ---"]
                for row_idx in range(sheet.nrows):
                    row_values = sheet.row_values(row_idx)
                    line_parts = [str(v) for v in row_values if v != '']
                    if line_parts:
                        sheet_lines.append(f"[行{row_idx+1}] " + '\t'.join(line_parts))
                all_text.append('\n'.join(sheet_lines))
            return '\n'.join(all_text) if all_text else None
        except Exception:
            return None

    @staticmethod
    def read_file(file_path: str, file_type: str) -> Optional[str]:
        """统一入口：根据文件类型读取文本"""
        ext = Path(file_path).suffix.lower()
        if file_type == 'word':
            if ext == '.docx':
                return FileReader.read_word_docx(file_path)
            elif ext == '.doc':
                return FileReader.read_word_doc(file_path)
        elif file_type == 'pdf':
            return FileReader.read_pdf(file_path)
        elif file_type == 'excel':
            if ext == '.xlsx':
                return FileReader.read_excel_xlsx(file_path)
            elif ext == '.xls':
                return FileReader.read_excel_xls(file_path)
        return None


# ---------------------------------------------------------------------------
# 关键字解析
# ---------------------------------------------------------------------------

def parse_keywords(keyword_str: str) -> List[str]:
    """
    解析用户输入的关键字字符串。
    支持双引号括起来的短语和空格分隔的多个关键字。
    例: '合同 "项目验收" 发票' -> ['合同', '项目验收', '发票']
    """
    keywords = []
    current = []
    in_quote = False

    for ch in keyword_str:
        if ch == '"':
            in_quote = not in_quote
        elif ch in (' ', '\t', '　') and not in_quote:
            if current:
                keywords.append(''.join(current))
                current = []
        else:
            current.append(ch)

    if current:
        keywords.append(''.join(current))

    # 去重并保持顺序
    seen = set()
    result = []
    for kw in keywords:
        if kw and kw not in seen:
            result.append(kw)
            seen.add(kw)

    return result


# ---------------------------------------------------------------------------
# 搜索引擎
# ---------------------------------------------------------------------------

class SearchEngine:
    """核心搜索引擎 - 支持多关键字、边收集边搜索"""

    EXTENSIONS_MAP = {
        'word':  ['.docx', '.doc'],
        'pdf':   ['.pdf'],
        'excel': ['.xlsx', '.xls'],
    }

    # 要跳过的系统/隐藏目录
    SKIP_DIRS = {
        '$RECYCLE.BIN', 'System Volume Information', 'Windows',
        'Program Files', 'Program Files (x86)', 'ProgramData',
        'Recovery', 'MSOCache', 'node_modules', '.git',
        '__pycache__', '.Trash', '.Trashes', 'lost+found',
        'AppData', 'Local Settings', 'Application Data',
    }

    def __init__(
        self,
        keywords: List[str],
        drives: List[str],
        file_types: List[str],
        case_sensitive: bool = False,
        match_mode: str = 'or',          # 'or' | 'and'
        max_workers: int = 8,
        progress_callback: Optional[Callable] = None,
        result_callback: Optional[Callable] = None,
        cancel_event: Optional[threading.Event] = None,
    ):
        self.keywords = keywords
        self.keyword = ' '.join(keywords)  # 保留原显示用
        self.drives = drives
        self.file_types = file_types
        self.case_sensitive = case_sensitive
        self.match_mode = match_mode
        self.max_workers = max_workers
        self.progress_callback = progress_callback
        self.result_callback = result_callback
        self.cancel_event = cancel_event or threading.Event()

        self.stats = SearchStats()
        self.results: List[FileResult] = []
        self._results_lock = threading.Lock()
        self._start_time = 0.0
        self._files_found = 0

        # 编译每个关键字的搜索模式
        flags = 0 if case_sensitive else re.IGNORECASE
        self.patterns = [(kw, re.compile(re.escape(kw), flags)) for kw in keywords]

    def _get_all_extensions(self) -> List[str]:
        """获取所有需要搜索的文件扩展名"""
        exts = []
        for ft in self.file_types:
            exts.extend(self.EXTENSIONS_MAP.get(ft, []))
        return exts

    def _get_file_type(self, file_path: str) -> str:
        ext = Path(file_path).suffix.lower()
        if ext in ('.docx', '.doc'):
            return 'word'
        elif ext == '.pdf':
            return 'pdf'
        elif ext in ('.xlsx', '.xls'):
            return 'excel'
        return 'unknown'

    def _should_skip_dir(self, dirname: str) -> bool:
        """判断目录是否应该跳过"""
        if dirname.startswith('.'):
            return True
        if dirname in self.SKIP_DIRS:
            return True
        return False

    # ------------------------------------------------------------------
    # 文件收集（生产者）
    # ------------------------------------------------------------------

    def _walk_drives(self, file_queue: queue.Queue, ext_set: set):
        """
        遍历所有磁盘，将找到的匹配文件路径放入队列。
        运行在独立线程中。
        """
        for drive in self.drives:
            if self.cancel_event.is_set():
                break
            if not os.path.exists(drive):
                continue

            if self.progress_callback:
                self.progress_callback(f"正在扫描: {drive} ...")

            try:
                for root, dirs, files in os.walk(drive):
                    if self.cancel_event.is_set():
                        break

                    # 跳过隐藏目录和系统目录
                    dirs[:] = [d for d in dirs if not self._should_skip_dir(d)]

                    for f in files:
                        if self.cancel_event.is_set():
                            break
                        ext = Path(f).suffix.lower()
                        if ext in ext_set:
                            file_path = os.path.join(root, f)
                            file_queue.put(file_path)
                            self._files_found += 1

                            # 每 500 个文件更新一次进度
                            if self._files_found % 500 == 0 and self.progress_callback:
                                self.progress_callback(
                                    f"正在扫描: {drive} | 已发现 {self._files_found} 个文件"
                                )
            except PermissionError:
                continue
            except Exception:
                continue

            self.stats.drives_scanned += 1

        # 发送结束信号
        file_queue.put(None)

    # ------------------------------------------------------------------
    # 多关键字搜索
    # ------------------------------------------------------------------

    def _matches_all_keywords(self, line: str) -> tuple:
        """
        检查一行文本是否匹配关键字。
        返回 (是否匹配, 匹配到的关键字列表, 所有 match 对象列表)
        """
        matched_kws = []
        all_matches = []

        for kw, pattern in self.patterns:
            found = list(pattern.finditer(line))
            if found:
                matched_kws.append(kw)
                all_matches.extend([(kw, m) for m in found])

        if self.match_mode == 'and':
            # AND 模式：所有关键字都必须匹配
            if len(matched_kws) == len(self.patterns):
                return True, matched_kws, all_matches
            return False, [], []
        else:
            # OR 模式：任意关键字匹配
            if matched_kws:
                return True, matched_kws, all_matches
            return False, [], []

    def _search_in_text(self, text: str, file_path: str, file_type: str) -> List[SearchMatch]:
        """在文本中搜索所有关键字，返回匹配列表（含上下文）"""
        matches = []
        lines = text.split('\n')

        current_page_or_sheet = ""
        for line_num, line in enumerate(lines, start=1):
            # 追踪页码/Sheet
            if line.startswith('--- 第') and '页 ---' in line:
                current_page_or_sheet = line.replace('--- ', '').replace(' ---', '')
            elif line.startswith('--- Sheet: ') and ' ---' in line:
                current_page_or_sheet = line.replace('--- ', '').replace(' ---', '')

            is_match, matched_kws, found_matches = self._matches_all_keywords(line)

            if is_match:
                for kw, m in found_matches:
                    start = max(0, m.start() - 40)
                    end = min(len(line), m.end() + 40)
                    ctx = line[start:end]
                    if start > 0:
                        ctx = '…' + ctx
                    if end < len(line):
                        ctx = ctx + '…'

                    matches.append(SearchMatch(
                        file_path=file_path,
                        file_name=os.path.basename(file_path),
                        file_type=file_type,
                        page_or_sheet=current_page_or_sheet,
                        line_or_row=line_num,
                        context=ctx.strip(),
                        matched_keyword=kw,
                    ))

        return matches

    def _process_file(self, file_path: str) -> Optional[FileResult]:
        """处理单个文件"""
        if self.cancel_event.is_set():
            return None

        file_type = self._get_file_type(file_path)
        text = FileReader.read_file(file_path, file_type)

        if text is None:
            return None

        matches = self._search_in_text(text, file_path, file_type)

        if matches:
            return FileResult(
                file_path=file_path,
                file_name=os.path.basename(file_path),
                file_type=file_type,
                match_count=len(matches),
                matches=matches,
            )

        return None

    # ------------------------------------------------------------------
    # 主搜索入口
    # ------------------------------------------------------------------

    def search(self) -> List[FileResult]:
        """执行搜索（阻塞调用）- 边收集文件边搜索"""
        self._start_time = time.time()

        extensions = self._get_all_extensions()
        ext_set = set(extensions)

        # 使用队列连接文件收集和文件处理
        file_queue = queue.Queue(maxsize=2000)

        # 启动文件收集线程（生产者）
        collector_thread = threading.Thread(
            target=self._walk_drives,
            args=(file_queue, ext_set),
            daemon=True,
        )
        collector_thread.start()

        # 使用线程池搜索文件（消费者）
        if self.progress_callback:
            self.progress_callback("开始收集文件并搜索...")

        completed = 0
        collector_finished = False

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            pending_futures = {}  # future -> file_path

            while True:
                if self.cancel_event.is_set():
                    executor.shutdown(wait=False, cancel_futures=True)
                    break

                # 从队列获取文件，提交给线程池
                try:
                    file_path = file_queue.get(timeout=0.1)
                except queue.Empty:
                    # 队列为空，检查是否应该退出
                    if collector_finished and not pending_futures:
                        break
                    # 处理已完成的任务
                    self._drain_futures(pending_futures, executor)
                    continue

                if file_path is None:
                    # 收集完成
                    collector_finished = True
                    self._drain_futures(pending_futures, executor)
                    # 等待所有剩余任务
                    for future in as_completed(list(pending_futures.keys())):
                        self._handle_future(future, pending_futures, completed)
                        completed += 1
                    pending_futures.clear()
                    continue

                # 提交搜索任务
                if len(pending_futures) < self.max_workers * 4:
                    future = executor.submit(self._process_file, file_path)
                    pending_futures[future] = file_path

                # 处理已完成的 future（非阻塞）
                self._drain_futures(pending_futures, executor)
                completed = self.stats.files_scanned

            # 收尾：确保所有任务完成
            for future in as_completed(list(pending_futures.keys())):
                if self.cancel_event.is_set():
                    break
                self._handle_future(future, pending_futures, completed)
                completed += 1

        collector_thread.join(timeout=2)

        # 最终进度
        total_found = self._files_found
        if self.progress_callback:
            self.progress_callback(
                f"搜索完成 | 发现 {total_found} 个文件，"
                f"扫描 {self.stats.files_scanned} 个，"
                f"匹配 {self.stats.files_matched} 个"
            )

        self.stats.elapsed_seconds = time.time() - self._start_time
        return self.results

    def _drain_futures(self, pending_futures: dict, executor):
        """非阻塞地处理已完成的 futures"""
        done = [f for f in pending_futures if f.done()]
        for future in done:
            self._handle_future(future, pending_futures, self.stats.files_scanned)

    def _handle_future(self, future, pending_futures: dict, completed_count: int):
        """处理单个完成的 future"""
        file_path = pending_futures.pop(future, None)
        if file_path is None:
            return

        self.stats.files_scanned += 1
        processed = self.stats.files_scanned

        try:
            result = future.result(timeout=60)
            if result:
                with self._results_lock:
                    self.results.append(result)
                    self.stats.files_matched = len(self.results)
                    self.stats.total_matches += result.match_count

                if self.result_callback:
                    self.result_callback(result)
        except Exception:
            pass

        # 每 20 个文件更新一次进度（减少回调频率）
        if self.progress_callback and processed % 20 == 0:
            total_found = self._files_found
            self.progress_callback(
                f"进度: {processed} 个文件 | "
                f"已发现: {total_found} | "
                f"已匹配: {self.stats.files_matched}"
            )

    def cancel(self):
        """取消搜索"""
        self.cancel_event.set()
