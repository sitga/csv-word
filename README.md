# 文档自动化工具

基于 Python + python-docx + PyPDF2 开发的文档自动化工具，支持从 CSV 数据自动生成 Word 报告、转换为 PDF，以及合并多个 PDF 文件。

## 功能特性

1. **CSV 转 Word 报告**
   - 从 CSV 文件读取数据
   - 自动生成包含标题、段落、表格的专业报告
   - 支持自定义报告模板（标题、副标题等）
   - 包含数据摘要统计

2. **Word 转 PDF**
   - 将生成的 Word 文档转换为 PDF 格式
   - 支持直接生成 PDF（跳过中间 Word 文件）

3. **PDF 合并**
   - 合并多个 PDF 文件为一个
   - 支持为每个文件添加书签
   - 批量处理，自动跳过无效文件

4. **异常处理**
   - 文件不存在时友好提示
   - 格式不兼容时详细说明
   - 编码自动检测（支持 UTF-8、GBK 等）

## 项目结构

```
csv-word/
├── main.py              # 主程序入口
├── csv_reader.py        # CSV 数据读取模块
├── word_generator.py    # Word 文档生成模块
├── pdf_handler.py       # PDF 处理模块
├── requirements.txt     # 依赖文件
├── sample_data.csv      # 示例数据文件
└── README.md            # 使用说明
```

## 安装依赖

```bash
pip install -r requirements.txt
```

### Windows 用户注意

如果需要 Word 转 PDF 功能，需要安装以下软件之一：
- **Microsoft Word**（推荐，已安装则无需额外操作）
- **LibreOffice**（免费开源，[下载地址](https://www.libreoffice.org/download/download/))

## 使用方法

### 1. 从 CSV 生成 Word 报告

```bash
# 基本用法
python main.py -i sample_data.csv -o report.docx

# 使用自定义标题
python main.py -i sample_data.csv -o report.docx --title "员工信息报告" --subtitle "2024年度"

# 不包含数据摘要
python main.py -i sample_data.csv -o report.docx --no-summary

# 显示详细输出
python main.py -i sample_data.csv -o report.docx -v
```

### 2. 生成 Word 并转换为 PDF

```bash
# 生成 Word 后自动转换为 PDF
python main.py -i sample_data.csv -o report.docx --to-pdf

# 直接生成 PDF（自动处理中间步骤）
python main.py -i sample_data.csv -o report.pdf
```

### 3. 合并多个 PDF 文件

```bash
# 合并两个 PDF 文件
python main.py --merge file1.pdf file2.pdf -o merged.pdf

# 合并多个 PDF 文件
python main.py --merge file1.pdf file2.pdf file3.pdf file4.pdf -o merged.pdf
```

### 4. 查看文件信息

```bash
# 查看 CSV 文件信息
python main.py -i sample_data.csv --info

# 查看 PDF 文件信息
python main.py -i document.pdf --info
```

### 5. 帮助信息

```bash
# 显示帮助
python main.py --help

# 显示版本
python main.py --version
```

## 命令行参数说明

| 参数 | 简写 | 说明 | 示例 |
|------|------|------|------|
| `--input` | `-i` | 输入 CSV 文件路径 | `-i data.csv` |
| `--output` | `-o` | 输出文件路径 | `-o report.docx` |
| `--title` | | 报告主标题 | `--title "销售报告"` |
| `--subtitle` | | 报告副标题 | `--subtitle "第一季度"` |
| `--no-summary` | | 不包含数据摘要 | `--no-summary` |
| `--to-pdf` | | 转换为 PDF | `--to-pdf` |
| `--merge` | | 合并 PDF 文件 | `--merge a.pdf b.pdf` |
| `--info` | | 显示文件信息 | `--info` |
| `--verbose` | `-v` | 显示详细输出 | `-v` |
| `--version` | | 显示版本 | `--version` |
| `--help` | `-h` | 显示帮助 | `--help` |

## 运行示例

### 示例 1：生成员工信息报告

```bash
python main.py -i sample_data.csv -o employee_report.docx --title "员工信息报告" --subtitle "2024年度第一季度"
```

输出：
```
ℹ️  正在读取CSV文件: sample_data.csv
ℹ️  成功读取 10 行数据
ℹ️  正在生成Word文档: employee_report.docx
✅ Word文档已生成: employee_report.docx
✅ 操作完成！
```

### 示例 2：生成并转换为 PDF

```bash
python main.py -i sample_data.csv -o employee_report.pdf --title "员工信息报告"
```

输出：
```
ℹ️  正在读取CSV文件: sample_data.csv
✅ Word文档已生成: employee_report.docx
ℹ️  正在转换为PDF...
✅ PDF文件已生成: employee_report.pdf
✅ 操作完成！
```

### 示例 3：合并 PDF 文件

```bash
python main.py --merge report1.pdf report2.pdf report3.pdf -o combined.pdf
```

输出：
```
ℹ️  准备合并 3 个PDF文件
ℹ️  正在合并到: combined.pdf
✅ PDF合并完成: combined.pdf
ℹ️  合并后文件页数: 15
✅ 操作完成！
```

## 模块说明

### csv_reader.py

CSV 数据读取模块，提供以下功能：
- `read_csv_file()` - 读取 CSV 文件
- `get_csv_headers()` - 获取表头
- `validate_csv_data()` - 验证数据
- `get_csv_summary()` - 获取文件摘要

### word_generator.py

Word 文档生成模块，提供以下功能：
- `generate_report()` - 生成完整报告
- `word_to_pdf()` - Word 转 PDF
- `ReportTemplate` - 报告模板类
- `add_title()` - 添加标题
- `add_paragraph()` - 添加段落
- `add_table()` - 添加表格

### pdf_handler.py

PDF 处理模块，提供以下功能：
- `merge_pdfs()` - 合并 PDF 文件
- `split_pdf()` - 拆分 PDF 文件
- `get_pdf_info()` - 获取 PDF 信息
- `validate_pdf_file()` - 验证 PDF 文件

## 错误处理

### 常见错误及解决方案

1. **文件不存在**
   ```
   ❌ 错误: 文件不存在: data.csv
   ```
   **解决**: 检查文件路径是否正确

2. **编码错误**
   ```
   ❌ 错误: 无法使用支持的编码读取文件
   ```
   **解决**: 工具会自动尝试多种编码，如果仍失败，请手动将 CSV 保存为 UTF-8 格式

3. **PDF 转换失败（Windows）**
   ```
   ❌ 错误: Word转PDF失败
   ```
   **解决**: 安装 Microsoft Word 或 LibreOffice

4. **PDF 格式错误**
   ```
   ❌ 错误: PDF文件格式错误或已损坏
   ```
   **解决**: 检查 PDF 文件是否完整

## 开发说明

### 类型提示

所有函数都包含完整的类型提示：

```python
def read_csv_file(file_path: str, encoding: str = 'utf-8-sig') -> List[Dict[str, Any]]:
    ...
```

### 异常类

各模块定义了专门的异常类：
- `CSVReaderError` - CSV 读取错误
- `WordGeneratorError` - Word 生成错误
- `PDFHandlerError` - PDF 处理错误

### 扩展示例

在代码中调用模块：

```python
from csv_reader import read_csv_file
from word_generator import generate_report, ReportTemplate

# 读取数据
data = read_csv_file('data.csv')

# 创建模板
template = ReportTemplate(
    title='自定义报告',
    subtitle='副标题',
    font_name='宋体'
)

# 生成报告
generate_report(data, 'output.docx', template)
```

## 许可证

MIT License

## 更新日志

### v1.0.0
- 初始版本发布
- 支持 CSV 转 Word
- 支持 Word 转 PDF
- 支持 PDF 合并
- 完整的异常处理
