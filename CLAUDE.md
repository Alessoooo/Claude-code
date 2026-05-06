# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Word 占位符批量替换工具 — 根据 Excel 映射表批量替换 Word 文件中的占位符（以 `*` 结尾），替换后的文字保留原占位符格式。用于三体系认证审核文档的批量填写。

## Key Files

- `批量替换/word替换工具.py` — 主程序（GUI + 处理逻辑）
- `批量替换/Word替换工具-需求与方案文档.md` — 完整的业务需求、方案设计、迭代历史
- `批量替换/Word批量替换.exe` — 打包后的独立可执行文件
- `批量替换/Word批量替换-使用说明.pdf` — 用户使用说明书

## Dependencies

- python-docx — Word 文档读写
- openpyxl — Excel 读取
- tkinter — GUI（标准库）
- fpdf2 — PDF 生成（仅用于生成说明书）
- PyInstaller — 打包为独立 exe

## Build & Run

```bash
# 安装依赖
pip install python-docx openpyxl

# 运行
D:/APP/Python/ANACONDA/python.exe 批量替换/word替换工具.py

# 打包 exe（Windows）
pip install pyinstaller
pyinstaller --onefile --windowed --name "Word批量替换" 批量替换/word替换工具.py
```

## Architecture

- **单文件结构**：`word替换工具.py` 包含全部逻辑（GUI + 核心处理）
- **处理流程**：读取 Excel 构建映射字典 → 递归扫描 Word 文件（含子文件夹）→ 遍历段落/表格/页眉页脚 → 段落级文本匹配 → 重建 runs（保留原占位符格式）→ 文件名加公司简称 → 保存到 `已改/` 子目录
- **GUI**：tkinter TreeView 文件列表 + 进度条 + 日志输出
- **工作目录**：程序所在文件夹（打包后为 exe 所在文件夹），自动扫描其中的 .xlsx 和所有 .docx（含子文件夹，排除 `已改/`）

## Key Design Details

- **段落级处理**：因 Word 可能将占位符切分到多个 run，在段落文本层面匹配（`build_segments`），再按原始 runs 逐段重建
- **格式保留**：
  - 替换片段：从占位符所在原始 run 复制全部格式（字体、颜色、下划线、高亮等）
  - 非替换片段：遍历原始 runs，每个 run 的文本和格式独立保留，不做合并
- **重叠匹配**：同位置优先匹配较长的占位符
- **日期处理**：Excel 中的 `datetime` 值用 `strftime('%Y-%m-%d')` 格式化，避免 `00:00:00` 后缀
- **打包注意**：需显式 import openpyxl 的内部模块（`openpyxl.cell._writer` 等），否则 PyInstaller 会遗漏
- **输出**：替换后的文件保存到 `已改/` 子文件夹，文件名追加 `（公司简称*对应的值）`
- **异常处理**：全局异常捕获弹窗（windowed 模式下无控制台）
