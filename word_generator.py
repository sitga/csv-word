"""
Word文档生成模块

提供从CSV数据生成Word报告的功能，支持标题、段落、表格等元素。
"""

import os
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


class WordGeneratorError(Exception):
    """Word生成相关错误的基类"""
    pass


class TemplateError(WordGeneratorError):
    """模板相关错误"""
    pass


class DataError(WordGeneratorError):
    """数据相关错误"""
    pass


def set_cell_shading(cell, fill_color: str):
    """
    设置单元格背景色
    
    Args:
        cell: 单元格对象
        fill_color: 颜色代码（如 'D9E2F3'）
    """
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), fill_color)
    cell._tc.get_or_add_tcPr().append(shading_elm)


def set_cell_border(cell, **kwargs):
    """
    设置单元格边框
    
    Args:
        cell: 单元格对象
        kwargs: 边框设置参数
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    
    for edge in ['top', 'left', 'bottom', 'right']:
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = 'w:{}'.format(edge)
            element = OxmlElement(tag)
            element.set(qn('w:val'), edge_data.get('val', 'single'))
            element.set(qn('w:sz'), str(edge_data.get('sz', 4)))
            element.set(qn('w:color'), edge_data.get('color', '000000'))
            tcBorders.append(element)
    
    tcPr.append(tcBorders)


class ReportTemplate:
    """
    报告模板类
    
    定义报告的结构和样式配置
    """
    
    def __init__(
        self,
        title: str = "数据报告",
        subtitle: Optional[str] = None,
        header_text: Optional[str] = None,
        footer_text: Optional[str] = None,
        include_date: bool = True,
        table_style: str = 'Table Grid',
        font_name: str = '微软雅黑',
        title_font_size: int = 18,
        normal_font_size: int = 11
    ):
        """
        初始化报告模板
        
        Args:
            title: 报告主标题
            subtitle: 报告副标题
            header_text: 页眉文本
            footer_text: 页脚文本
            include_date: 是否包含日期
            table_style: 表格样式
            font_name: 字体名称
            title_font_size: 标题字体大小
            normal_font_size: 正文字体大小
        """
        self.title = title
        self.subtitle = subtitle
        self.header_text = header_text
        self.footer_text = footer_text
        self.include_date = include_date
        self.table_style = table_style
        self.font_name = font_name
        self.title_font_size = title_font_size
        self.normal_font_size = normal_font_size


def create_document(template: Optional[ReportTemplate] = None) -> Document:
    """
    创建一个新的Word文档
    
    Args:
        template: 报告模板配置，为None时使用默认配置
    
    Returns:
        Document: 新创建的Word文档对象
    """
    if template is None:
        template = ReportTemplate()
    
    doc = Document()
    
    # 设置默认字体
    style = doc.styles['Normal']
    font = style.font
    font.name = template.font_name
    font.size = Pt(template.normal_font_size)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), template.font_name)
    
    return doc


def add_title(
    doc: Document,
    text: str,
    level: int = 0,
    alignment: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.CENTER,
    font_size: Optional[int] = None,
    bold: bool = True,
    template: Optional[ReportTemplate] = None
) -> None:
    """
    添加标题到文档
    
    Args:
        doc: Word文档对象
        text: 标题文本
        level: 标题级别（0=主标题，1=一级标题，2=二级标题）
        alignment: 对齐方式
        font_size: 字体大小，为None时使用默认大小
        bold: 是否加粗
        template: 模板配置
    """
    if template is None:
        template = ReportTemplate()
    
    # 根据级别选择样式
    if level == 0:
        # 主标题
        paragraph = doc.add_paragraph()
        run = paragraph.add_run(text)
        run.font.name = template.font_name
        run.font.size = Pt(font_size or template.title_font_size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor(0, 0, 128)  # 深蓝色
        run.element.rPr.rFonts.set(qn('w:eastAsia'), template.font_name)
        paragraph.alignment = alignment
        paragraph.space_after = Pt(12)
    elif level == 1:
        # 一级标题
        paragraph = doc.add_heading(text, level=1)
        paragraph.alignment = alignment
        for run in paragraph.runs:
            run.font.name = template.font_name
            run.font.size = Pt(font_size or 14)
            run.element.rPr.rFonts.set(qn('w:eastAsia'), template.font_name)
    elif level == 2:
        # 二级标题
        paragraph = doc.add_heading(text, level=2)
        paragraph.alignment = alignment
        for run in paragraph.runs:
            run.font.name = template.font_name
            run.font.size = Pt(font_size or 12)
            run.element.rPr.rFonts.set(qn('w:eastAsia'), template.font_name)
    else:
        # 普通段落作为标题
        paragraph = doc.add_paragraph()
        run = paragraph.add_run(text)
        run.font.name = template.font_name
        run.font.size = Pt(font_size or template.normal_font_size)
        run.font.bold = bold
        run.element.rPr.rFonts.set(qn('w:eastAsia'), template.font_name)
        paragraph.alignment = alignment


def add_paragraph(
    doc: Document,
    text: str,
    alignment: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    bold: bool = False,
    italic: bool = False,
    font_size: Optional[int] = None,
    space_after: Optional[int] = None,
    template: Optional[ReportTemplate] = None
) -> None:
    """
    添加段落到文档
    
    Args:
        doc: Word文档对象
        text: 段落文本
        alignment: 对齐方式
        bold: 是否加粗
        italic: 是否斜体
        font_size: 字体大小
        space_after: 段后间距（磅）
        template: 模板配置
    """
    if template is None:
        template = ReportTemplate()
    
    paragraph = doc.add_paragraph()
    run = paragraph.add_run(text)
    run.font.name = template.font_name
    run.font.size = Pt(font_size or template.normal_font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.element.rPr.rFonts.set(qn('w:eastAsia'), template.font_name)
    paragraph.alignment = alignment
    
    if space_after is not None:
        paragraph.space_after = Pt(space_after)


def add_table(
    doc: Document,
    data: List[Dict[str, Any]],
    columns: Optional[List[str]] = None,
    column_headers: Optional[Dict[str, str]] = None,
    column_widths: Optional[List[float]] = None,
    header_color: str = 'D9E2F3',
    template: Optional[ReportTemplate] = None
) -> None:
    """
    添加表格到文档
    
    Args:
        doc: Word文档对象
        data: 表格数据，字典列表
        columns: 要显示的列，为None时显示所有列
        column_headers: 列标题映射，如 {'name': '姓名'}
        column_widths: 列宽度列表（英寸）
        header_color: 表头背景色
        template: 模板配置
    
    Raises:
        DataError: 数据为空或格式错误时抛出
    """
    if not data:
        raise DataError("表格数据不能为空")
    
    if not isinstance(data, list) or not all(isinstance(row, dict) for row in data):
        raise DataError("表格数据必须是字典列表")
    
    # 确定列
    if columns is None:
        columns = list(data[0].keys())
    
    if not columns:
        raise DataError("没有可显示的列")
    
    # 创建表格
    table = doc.add_table(rows=1, cols=len(columns))
    table.style = template.table_style if template else 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # 设置表头
    header_cells = table.rows[0].cells
    for i, col in enumerate(columns):
        # 获取列标题
        if column_headers and col in column_headers:
            header_text = column_headers[col]
        else:
            header_text = col
        
        header_cells[i].text = header_text
        
        # 设置表头样式
        for paragraph in header_cells[i].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.name = template.font_name if template else '微软雅黑'
                run.element.rPr.rFonts.set(qn('w:eastAsia'), 
                    template.font_name if template else '微软雅黑')
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # 设置背景色
        set_cell_shading(header_cells[i], header_color)
    
    # 添加数据行
    for row_data in data:
        row_cells = table.add_row().cells
        for i, col in enumerate(columns):
            value = row_data.get(col, '')
            # 转换值为字符串
            if value is None:
                value = ''
            elif isinstance(value, (int, float)):
                value = str(value)
            else:
                value = str(value)
            
            row_cells[i].text = value
            
            # 设置单元格样式
            for paragraph in row_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.name = template.font_name if template else '微软雅黑'
                    run.element.rPr.rFonts.set(qn('w:eastAsia'), 
                        template.font_name if template else '微软雅黑')
    
    # 设置列宽
    if column_widths:
        for i, width in enumerate(column_widths):
            if i < len(columns):
                for cell in table.columns[i].cells:
                    cell.width = Inches(width)
    
    # 添加表格后的空行
    doc.add_paragraph()


def add_summary_section(
    doc: Document,
    data: List[Dict[str, Any]],
    template: Optional[ReportTemplate] = None
) -> None:
    """
    添加数据摘要部分
    
    Args:
        doc: Word文档对象
        data: CSV数据
        template: 模板配置
    """
    if not data:
        return
    
    add_title(doc, "数据摘要", level=1, template=template)
    
    # 基本统计
    row_count = len(data)
    col_count = len(data[0]) if data else 0
    
    add_paragraph(doc, f"• 数据行数: {row_count}", template=template)
    add_paragraph(doc, f"• 数据列数: {col_count}", template=template)
    add_paragraph(doc, f"• 生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", template=template)
    
    doc.add_paragraph()  # 空行


def generate_report(
    data: List[Dict[str, Any]],
    output_path: str,
    template: Optional[ReportTemplate] = None,
    include_summary: bool = True
) -> str:
    """
    生成完整的Word报告
    
    Args:
        data: CSV数据
        output_path: 输出文件路径
        template: 报告模板配置
        include_summary: 是否包含摘要部分
    
    Returns:
        str: 生成的文件路径
    
    Raises:
        WordGeneratorError: 生成失败时抛出
        DataError: 数据错误时抛出
    """
    if not data:
        raise DataError("数据不能为空")
    
    if not output_path:
        raise WordGeneratorError("输出路径不能为空")
    
    # 确保输出目录存在
    output_dir = Path(output_path).parent
    if not output_dir.exists():
        output_dir.mkdir(parents=True, exist_ok=True)
    
    # 使用默认模板
    if template is None:
        template = ReportTemplate()
    
    try:
        # 创建文档
        doc = create_document(template)
        
        # 添加主标题
        add_title(doc, template.title, level=0, template=template)
        
        # 添加副标题
        if template.subtitle:
            add_paragraph(
                doc, 
                template.subtitle, 
                alignment=WD_ALIGN_PARAGRAPH.CENTER,
                italic=True,
                font_size=12,
                space_after=12,
                template=template
            )
        
        # 添加日期
        if template.include_date:
            date_text = f"生成日期: {datetime.now().strftime('%Y年%m月%d日')}"
            add_paragraph(
                doc,
                date_text,
                alignment=WD_ALIGN_PARAGRAPH.CENTER,
                font_size=10,
                space_after=12,
                template=template
            )
        
        # 添加分隔线效果（空行）
        doc.add_paragraph()
        
        # 添加数据摘要
        if include_summary:
            add_summary_section(doc, data, template)
        
        # 添加数据表格
        add_title(doc, "详细数据", level=1, template=template)
        add_table(doc, data, template=template)
        
        # 保存文档
        doc.save(output_path)
        
        return output_path
        
    except Exception as e:
        raise WordGeneratorError(f"生成Word文档失败: {str(e)}")


def word_to_pdf(word_path: str, pdf_path: Optional[str] = None) -> str:
    """
    将Word文档转换为PDF
    
    支持多种转换方式：
    1. docx2pdf（Windows + Microsoft Word）
    2. LibreOffice（跨平台）
    3. unoconv（LibreOffice命令行工具）
    
    Args:
        word_path: Word文件路径
        pdf_path: PDF输出路径，为None时自动命名
    
    Returns:
        str: 生成的PDF文件路径
    
    Raises:
        WordGeneratorError: 转换失败时抛出
    """
    import subprocess
    import shutil
    
    if not os.path.exists(word_path):
        raise WordGeneratorError(f"Word文件不存在: {word_path}")
    
    # 自动设置PDF路径
    if pdf_path is None:
        pdf_path = str(Path(word_path).with_suffix('.pdf'))
    
    # 确保输出目录存在
    output_dir = Path(pdf_path).parent
    if not output_dir.exists():
        output_dir.mkdir(parents=True, exist_ok=True)
    
    # 方法1: 尝试使用 docx2pdf（需要 Microsoft Word）
    try:
        from docx2pdf import convert
        convert(word_path, pdf_path)
        return pdf_path
    except ImportError:
        pass  # 未安装 docx2pdf，尝试其他方法
    except Exception:
        pass  # docx2pdf 失败，尝试其他方法
    
    # 方法2: 尝试使用 LibreOffice
    # 查找 LibreOffice 可执行文件
    libreoffice_cmds = []
    
    if os.name == 'nt':  # Windows
        # 常见的 LibreOffice 安装路径
        possible_paths = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            r"C:\Program Files\LibreOffice\program\soffice.bin",
        ]
        for path in possible_paths:
            if os.path.exists(path):
                libreoffice_cmds.append(path)
        # 也尝试从环境变量查找
        libreoffice_cmds.append('soffice')
        libreoffice_cmds.append('libreoffice')
    else:  # Linux/Mac
        libreoffice_cmds = ['libreoffice', 'soffice']
    
    # 尝试使用 LibreOffice 转换
    for cmd in libreoffice_cmds:
        try:
            # 构建命令
            # --headless: 无界面模式
            # --convert-to pdf: 转换为PDF
            # --outdir: 输出目录
            command = [
                cmd,
                '--headless',
                '--convert-to', 'pdf',
                '--outdir', str(output_dir),
                word_path
            ]
            
            # 执行转换
            result = subprocess.run(
                command,
                capture_output=True,
                text=True,
                timeout=60
            )
            
            if result.returncode == 0:
                # LibreOffice 生成的PDF文件名可能与预期不同
                # 它会在输出目录生成与输入文件同名的PDF
                expected_pdf = output_dir / Path(word_path).stem
                generated_pdf = expected_pdf.with_suffix('.pdf')
                
                if generated_pdf.exists():
                    # 如果生成的PDF路径与目标路径不同，则移动/重命名
                    if str(generated_pdf) != pdf_path:
                        if os.path.exists(pdf_path):
                            os.remove(pdf_path)
                        shutil.move(str(generated_pdf), pdf_path)
                    return pdf_path
            
        except FileNotFoundError:
            continue  # 命令不存在，尝试下一个
        except subprocess.TimeoutExpired:
            continue  # 超时，尝试下一个
        except Exception:
            continue  # 其他错误，尝试下一个
    
    # 方法3: 尝试使用 unoconv（如果安装了）
    try:
        command = ['unoconv', '-f', 'pdf', '-o', pdf_path, word_path]
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=60
        )
        if result.returncode == 0 and os.path.exists(pdf_path):
            return pdf_path
    except FileNotFoundError:
        pass
    except Exception:
        pass
    
    # 所有方法都失败了
    raise WordGeneratorError(
        "Word转PDF失败。请确保已安装以下软件之一：\n"
        "1. Microsoft Word（Windows）\n"
        "2. LibreOffice（已安装但需要添加到系统PATH）\n"
        "   安装后请重启终端，或手动添加 LibreOffice 到系统环境变量\n"
        "   LibreOffice 默认安装路径: C:\\Program Files\\LibreOffice\\program"
    )


if __name__ == '__main__':
    # 模块测试
    print("测试Word生成模块...")
    
    # 测试数据
    test_data = [
        {'姓名': '张三', '年龄': '28', '部门': '技术部', '薪资': '15000'},
        {'姓名': '李四', '年龄': '32', '部门': '销售部', '薪资': '12000'},
        {'姓名': '王五', '年龄': '25', '部门': '技术部', '薪资': '13000'},
    ]
    
    # 创建模板
    template = ReportTemplate(
        title="员工数据报告",
        subtitle="2024年度第一季度",
        include_date=True
    )
    
    # 生成报告
    output_file = "test_report.docx"
    try:
        result = generate_report(test_data, output_file, template)
        print(f"报告已生成: {result}")
        
        # 获取绝对路径
        abs_path = os.path.abspath(result)
        print(f"完整路径: {abs_path}")
        
        print("测试通过！")
    except Exception as e:
        print(f"测试失败: {e}")
    finally:
        # 清理测试文件
        if os.path.exists(output_file):
            os.remove(output_file)
            print(f"已清理测试文件: {output_file}")
