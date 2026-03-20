"""
Word 文档生成模块
负责根据 CSV 数据生成 Word 报告文档
"""

import csv
from pathlib import Path
from typing import List, Dict, Any, Optional

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn


class WordGenerator:
    """
    Word 文档生成器类
    用于从 CSV 数据生成包含标题、段落、表格的 Word 报告
    """

    def __init__(self, template_path: Optional[str] = None) -> None:
        """
        初始化 Word 生成器

        Args:
            template_path: Word 模板文件路径，如果提供则基于模板创建文档
        """
        if template_path:
            template_file = Path(template_path)
            if not template_file.exists():
                raise FileNotFoundError(f"模板文件不存在: {template_path}")
            self.document = Document(template_path)
        else:
            self.document = Document()

    def add_title(self, text: str, level: int = 0) -> None:
        """
        添加标题

        Args:
            text: 标题文本
            level: 标题级别 (0 为文档标题, 1-9 为各级标题)
        """
        if level == 0:
            title = self.document.add_heading(text, level=0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in title.runs:
                run.font.size = Pt(24)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 51, 102)
        else:
            self.document.add_heading(text, level=level)

    def add_paragraph(self, text: str, style: Optional[str] = None) -> None:
        """
        添加段落

        Args:
            text: 段落文本
            style: 段落样式名称
        """
        paragraph = self.document.add_paragraph(text, style=style)
        paragraph.paragraph_format.first_line_indent = Inches(0.3)
        paragraph.paragraph_format.line_spacing = 1.5

    def add_table_from_data(
        self,
        data: List[Dict[str, Any]],
        headers: Optional[List[str]] = None,
        title: Optional[str] = None
    ) -> None:
        """
        从数据列表创建表格

        Args:
            data: 数据列表，每个元素为字典表示一行
            headers: 表头列表，如果不提供则使用第一个字典的键
            title: 表格标题（可选）
        """
        if not data:
            return

        if title:
            self.document.add_paragraph(title, style='Heading 2')

        if headers is None:
            headers = list(data[0].keys())

        table = self.document.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            header_cells[i].text = str(header)
            for paragraph in header_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(11)

        for row_data in data:
            row_cells = table.add_row().cells
            for i, header in enumerate(headers):
                value = row_data.get(header, '')
                row_cells[i].text = str(value) if value is not None else ''

    def add_table_from_csv(
        self,
        csv_path: str,
        encoding: str = 'utf-8',
        title: Optional[str] = None
    ) -> List[Dict[str, str]]:
        """
        从 CSV 文件读取数据并创建表格

        Args:
            csv_path: CSV 文件路径
            encoding: 文件编码
            title: 表格标题

        Returns:
            读取的数据列表

        Raises:
            FileNotFoundError: CSV 文件不存在
            UnicodeDecodeError: 文件编码错误
        """
        csv_file = Path(csv_path)
        if not csv_file.exists():
            raise FileNotFoundError(f"CSV 文件不存在: {csv_path}")

        data: List[Dict[str, str]] = []
        try:
            with open(csv_path, 'r', encoding=encoding, newline='') as f:
                reader = csv.DictReader(f)
                for row in reader:
                    data.append(dict(row))
        except UnicodeDecodeError as e:
            raise UnicodeDecodeError(
                e.encoding, e.object, e.start, e.end,
                f"文件编码错误，请尝试使用其他编码（如 'gbk' 或 'utf-8-sig'）: {e.reason}"
            )

        if data:
            headers = reader.fieldnames if reader.fieldnames else None
            self.add_table_from_data(data, headers, title)

        return data

    def add_page_break(self) -> None:
        """添加分页符"""
        self.document.add_page_break()

    def save(self, output_path: str) -> str:
        """
        保存 Word 文档

        Args:
            output_path: 输出文件路径

        Returns:
            保存的文件绝对路径
        """
        output_file = Path(output_path)
        output_file.parent.mkdir(parents=True, exist_ok=True)
        self.document.save(str(output_file))
        return str(output_file.absolute())


def generate_report_from_csv(
    csv_path: str,
    output_path: str,
    title: str = "数据报告",
    template_path: Optional[str] = None,
    encoding: str = 'utf-8'
) -> str:
    """
    从 CSV 文件生成 Word 报告的便捷函数

    Args:
        csv_path: CSV 数据文件路径
        output_path: 输出 Word 文件路径
        title: 报告标题
        template_path: Word 模板路径（可选）
        encoding: CSV 文件编码

    Returns:
        生成的 Word 文件路径
    """
    generator = WordGenerator(template_path)
    generator.add_title(title)
    generator.add_paragraph(f"本报告基于 {Path(csv_path).name} 数据生成。")
    generator.add_table_from_csv(csv_path, encoding=encoding, title="数据详情")
    return generator.save(output_path)
