"""
文件搜索引引擎 - 支持 Word (.docx/.doc)、PDF、Excel (.xlsx/.xls) 文件的关键字检索
"""

import os
import re
import threading
import time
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
            # 也读取表格中的文字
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
        # 方式1: 尝试用 antiword (如果已安装)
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

        # 方式2: 尝试用 pythoncom / win32com (仅 Windows)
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

        # 方式3: 尝试用 textract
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
        # 方式1: pdfplumber (效果最好)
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

        # 方式2: PyPDF2 / pypdf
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
# 搜索引擎
# ---------------------------------------------------------------------------

class SearchEngine:
    """核心搜索引擎"""

    # 支持的文件扩展名
    EXTENSIONS_MAP = {
        'word':  ['.docx', '.doc'],
        'pdf':   ['.pdf'],
        'excel': ['.xlsx', '.xls'],
    }

    def __init__(
        self,
        keyword: str,
        drives: List[str],
        file_types: List[str],
        case_sensitive: bool = False,
        max_workers: int = 8,
        progress_callback: Optional[Callable] = None,
        result_callback: Optional[Callable] = None,
        cancel_event: Optional[threading.Event] = None,
    ):
        self.keyword = keyword
        self.drives = drives
        self.file_types = file_types
        self.case_sensitive = case_sensitive
        self.max_workers = max_workers
        self.progress_callback = progress_callback
        self.result_callback = result_callback
        self.cancel_event = cancel_event or threading.Event()

        self.stats = SearchStats()
        self.results: List[FileResult] = []
        self._results_lock = threading.Lock()
        self._start_time = 0.0

        # 编译搜索模式
        flags = 0 if case_sensitive else re.IGNORECASE
        self.pattern = re.compile(re.escape(keyword), flags)

    def _get_all_extensions(self) -> List[str]:
        """获取所有需要搜索的文件扩展名"""
        exts = []
        for ft in self.file_types:
            exts.extend(self.EXTENSIONS_MAP.get(ft, []))
        return exts

    def _collect_files(self) -> List[str]:
        """遍历所有指定磁盘，收集需要搜索的文件"""
        extensions = self._get_all_extensions()
        ext_set = set(extensions)
        all_files = []

        for drive in self.drives:
            if self.cancel_event.is_set():
                break
            if not os.path.exists(drive):
                continue
            for root, dirs, files in os.walk(drive):
                if self.cancel_event.is_set():
                    break
                # 跳过隐藏目录和系统目录
                dirs[:] = [d for d in dirs if not d.startswith('.')
                           and d not in ('$RECYCLE.BIN', 'System Volume Information',
                                         'Windows', 'Program Files', 'Program Files (x86)',
                                         'ProgramData', 'Recovery', 'MSOCache')]
                for f in files:
                    ext = Path(f).suffix.lower()
                    if ext in ext_set:
                        all_files.append(os.path.join(root, f))

            self.stats.drives_scanned += 1

        return all_files

    def _get_file_type(self, file_path: str) -> str:
        ext = Path(file_path).suffix.lower()
        if ext in ('.docx', '.doc'):
            return 'word'
        elif ext == '.pdf':
            return 'pdf'
        elif ext in ('.xlsx', '.xls'):
            return 'excel'
        return 'unknown'

    def _search_in_text(self, text: str, file_path: str, file_type: str) -> List[SearchMatch]:
        """在文本中搜索关键字，返回匹配列表（含上下文）"""
        matches = []
        lines = text.split('\n')

        current_page_or_sheet = ""
        for line_num, line in enumerate(lines, start=1):
            # 追踪页码/Sheet
            if line.startswith('--- 第') and '页 ---' in line:
                current_page_or_sheet = line.replace('--- ', '').replace(' ---', '')
                continue
            if line.startswith('--- Sheet: ') and ' ---' in line:
                current_page_or_sheet = line.replace('--- ', '').replace(' ---', '')
                continue

            found = list(self.pattern.finditer(line))
            if found:
                for m in found:
                    # 提取上下文 (前后各40字符)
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

    def search(self) -> List[FileResult]:
        """执行搜索（阻塞调用）"""
        self._start_time = time.time()

        # 第一步：收集文件
        if self.progress_callback:
            self.progress_callback("正在扫描磁盘，收集文件列表...")
        all_files = self._collect_files()

        if self.cancel_event.is_set():
            return []

        total = len(all_files)
        if self.progress_callback:
            self.progress_callback(f"发现 {total} 个待搜索文件，开始检索...")

        # 第二步：多线程搜索
        completed = 0
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(self._process_file, f): f for f in all_files}

            for future in as_completed(futures):
                if self.cancel_event.is_set():
                    executor.shutdown(wait=False, cancel_futures=True)
                    break

                completed += 1
                self.stats.files_scanned = completed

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

                if self.progress_callback and completed % 10 == 0:
                    self.progress_callback(
                        f"进度: {completed}/{total} 文件 | "
                        f"已匹配: {self.stats.files_matched} 个文件"
                    )

        self.stats.elapsed_seconds = time.time() - self._start_time
        return self.results

    def cancel(self):
        """取消搜索"""
        self.cancel_event.set()
