# 🔍 文件关键字检索工具

搜索本机所有磁盘中的 **Word (.docx/.doc)**、**PDF**、**Excel (.xlsx/.xls)** 文件里的关键字。

## 功能特性

- 🖥️ **图形界面** — 基于 tkinter 的简洁 GUI，操作直观
- 💾 **全盘扫描** — 自动识别所有磁盘分区，支持选择性搜索
- 📝 **多格式支持** — Word (.docx/.doc)、PDF、Excel (.xlsx/.xls)
- ⚡ **多线程搜索** — 并行处理文件，速度更快
- 🔍 **上下文展示** — 匹配结果带前后文字，关键字高亮
- 📄 **多种导出** — 支持 TXT / CSV / HTML 格式导出
- 🛑 **随时取消** — 搜索过程中可随时中断

## Windows 环境安装

### 1. 安装 Python

从 [python.org](https://www.python.org/downloads/) 下载 Python 3.10+，安装时勾选 **"Add Python to PATH"**。

### 2. 安装依赖

打开 **命令提示符 (cmd)** 或 **PowerShell**，进入项目目录：

```bash
cd 项目目录
pip install -r requirements.txt
```

### 3. 运行程序

```bash
python main.py
```

## 打包为独立 .exe 文件

如果想不安装 Python 直接运行：

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name "FileChecker" main.py
```

生成的 `FileChecker.exe` 在 `dist/` 目录下，可复制到任意 Windows 电脑运行。

## 使用说明

| 步骤 | 操作 |
|------|------|
| 1 | 选择要搜索的**磁盘**（默认全选） |
| 2 | 勾选要搜索的**文件类型**（Word / PDF / Excel） |
| 3 | 输入搜索**关键字** |
| 4 | 点击 **"开始搜索"** |
| 5 | 在结果列表中点击文件查看**匹配详情** |
| 6 | 双击文件可直接**打开**，右键可复制路径或打开文件夹 |
| 7 | 点击 **"导出结果"** 保存搜索结果 |

## 项目结构

```
FileChecker/
├── main.py              # GUI 主程序 (tkinter)
├── search_engine.py     # 搜索引擎核心
├── requirements.txt     # Python 依赖
└── README.md           # 说明文档
```

## 注意事项

- **旧版 .doc 文件** 需要安装 Microsoft Word 或 antiword 才能读取文字
- 搜索会跳过 `Windows`、`Program Files` 等系统目录避免干扰
- 若文件被其他程序占用可能读取失败，程序会自动跳过
- PDF 扫描件（图片型 PDF）无法搜索文字，需 OCR 处理

## 许可证

MIT License
