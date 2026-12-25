# 文档转换辅助工具

把 Markdown 文本转换为可编辑的 Word / Excel / PDF，方便整理学习笔记、速查表。脚本只做排版转换，不含任何学科内容。

## 文件

| 文件 | 作用 |
|---|---|
| `md2office.py` | Markdown → Word（.docx）；含表格时同时出 Excel（.xlsx） |
| `md2pdf.py` | Markdown → A4 PDF，嵌入系统宋体 / 黑体，避免中文乱码 |

## 用法

```bash
# Markdown 转 Word；有表格自动附带 Excel
python md2office.py 笔记.md

# 只出 Word
python md2office.py 笔记.md --docx

# 读取剪贴板内容转换
python md2office.py --clipboard

# Markdown 转 PDF
python md2pdf.py 笔记.md 输出.pdf
```

## 依赖

```bash
pip install python-docx openpyxl reportlab
```

## 说明

- 输出文件默认生成在脚本目录下的 `输出/` 或当前目录，属于本地产物，已在 `.gitignore` 中屏蔽。
- 转换内容的准确性由输入 Markdown 决定；学习资料请确保来源正版、内容已核对。
