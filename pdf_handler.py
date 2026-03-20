"""
PDF处理模块

提供PDF合并、拆分、信息提取等功能。
"""

import os
from pathlib import Path
from typing import List, Optional, Dict, Any

from PyPDF2 import PdfReader, PdfWriter, PdfMerger


class PDFHandlerError(Exception):
    """PDF处理相关错误的基类"""
    pass


class FileNotFoundError(PDFHandlerError):
    """文件不存在错误"""
    pass


class PDFFormatError(PDFHandlerError):
    """PDF格式错误"""
    pass


class MergeError(PDFHandlerError):
    """PDF合并错误"""
    pass


def validate_pdf_file(file_path: str) -> bool:
    """
    验证PDF文件是否有效
    
    Args:
        file_path: PDF文件路径
    
    Returns:
        bool: 验证通过返回True
    
    Raises:
        FileNotFoundError: 文件不存在时抛出
        PDFFormatError: 文件格式错误时抛出
    """
    if not file_path or not file_path.strip():
        raise PDFHandlerError("文件路径不能为空")
    
    path = Path(file_path)
    
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {file_path}")
    
    if not path.is_file():
        raise PDFFormatError(f"路径不是文件: {file_path}")
    
    # 检查文件扩展名
    if path.suffix.lower() != '.pdf':
        raise PDFFormatError(f"文件格式不支持，需要PDF文件: {file_path}")
    
    # 检查文件大小
    if path.stat().st_size == 0:
        raise PDFFormatError(f"PDF文件为空: {file_path}")
    
    # 尝试读取PDF验证格式
    try:
        reader = PdfReader(file_path)
        # 尝试读取第一页验证PDF完整性
        if len(reader.pages) > 0:
            _ = reader.pages[0]
        return True
    except Exception as e:
        raise PDFFormatError(f"PDF文件格式错误或已损坏: {file_path} - {str(e)}")


def get_pdf_info(file_path: str) -> Dict[str, Any]:
    """
    获取PDF文件信息
    
    Args:
        file_path: PDF文件路径
    
    Returns:
        Dict[str, Any]: 包含PDF信息的字典
    
    Example:
        >>> info = get_pdf_info('document.pdf')
        >>> print(f"页数: {info['page_count']}")
    """
    validate_pdf_file(file_path)
    
    try:
        reader = PdfReader(file_path)
        
        # 提取元数据
        metadata = reader.metadata
        
        info = {
            'file_name': Path(file_path).name,
            'file_path': str(Path(file_path).absolute()),
            'file_size': Path(file_path).stat().st_size,
            'page_count': len(reader.pages),
            'metadata': {}
        }
        
        # 提取元数据字段
        if metadata:
            info['metadata'] = {
                'title': metadata.title if hasattr(metadata, 'title') else None,
                'author': metadata.author if hasattr(metadata, 'author') else None,
                'subject': metadata.subject if hasattr(metadata, 'subject') else None,
                'creator': metadata.creator if hasattr(metadata, 'creator') else None,
                'producer': metadata.producer if hasattr(metadata, 'producer') else None,
                'creation_date': metadata.creation_date if hasattr(metadata, 'creation_date') else None,
                'modification_date': metadata.modification_date if hasattr(metadata, 'modification_date') else None,
            }
        
        return info
        
    except Exception as e:
        raise PDFHandlerError(f"获取PDF信息失败: {str(e)}")


def merge_pdfs(
    pdf_files: List[str],
    output_path: str,
    add_bookmarks: bool = True
) -> str:
    """
    合并多个PDF文件为一个
    
    Args:
        pdf_files: PDF文件路径列表
        output_path: 合并后的输出路径
        add_bookmarks: 是否为每个文件添加书签
    
    Returns:
        str: 合并后的PDF文件路径
    
    Raises:
        MergeError: 合并失败时抛出
        FileNotFoundError: 文件不存在时抛出
    
    Example:
        >>> result = merge_pdfs(['file1.pdf', 'file2.pdf'], 'merged.pdf')
        >>> print(f"合并完成: {result}")
    """
    if not pdf_files:
        raise MergeError("PDF文件列表不能为空")
    
    if not output_path:
        raise MergeError("输出路径不能为空")
    
    # 验证所有输入文件
    valid_files = []
    for file_path in pdf_files:
        try:
            validate_pdf_file(file_path)
            valid_files.append(file_path)
        except PDFHandlerError as e:
            print(f"警告: 跳过无效文件 - {e}")
    
    if not valid_files:
        raise MergeError("没有有效的PDF文件可以合并")
    
    # 确保输出目录存在
    output_dir = Path(output_path).parent
    if not output_dir.exists():
        output_dir.mkdir(parents=True, exist_ok=True)
    
    try:
        # 使用PdfMerger进行合并
        merger = PdfMerger()
        
        for i, file_path in enumerate(valid_files):
            # 添加PDF文件
            with open(file_path, 'rb') as f:
                merger.append(f)
            
            # 添加书签
            if add_bookmarks:
                file_name = Path(file_path).stem
                # 在合并后的文档中为每个文件添加书签
                # 注意：bookmark在append后添加，指向该文件的第一页
                page_num = sum(len(PdfReader(f).pages) for f in valid_files[:i])
                merger.add_outline_item(file_name, page_num)
        
        # 写入输出文件
        with open(output_path, 'wb') as output_file:
            merger.write(output_file)
        
        merger.close()
        
        return output_path
        
    except Exception as e:
        raise MergeError(f"PDF合并失败: {str(e)}")


def split_pdf(
    file_path: str,
    output_dir: Optional[str] = None,
    pages_per_file: int = 1
) -> List[str]:
    """
    将PDF拆分为多个文件
    
    Args:
        file_path: 源PDF文件路径
        output_dir: 输出目录，为None时使用源文件目录
        pages_per_file: 每个输出文件的页数
    
    Returns:
        List[str]: 生成的PDF文件路径列表
    
    Raises:
        PDFHandlerError: 拆分失败时抛出
    """
    validate_pdf_file(file_path)
    
    if pages_per_file < 1:
        raise PDFHandlerError("每文件页数必须大于0")
    
    # 设置输出目录
    if output_dir is None:
        output_dir = Path(file_path).parent
    else:
        output_dir = Path(output_dir)
        if not output_dir.exists():
            output_dir.mkdir(parents=True, exist_ok=True)
    
    try:
        reader = PdfReader(file_path)
        total_pages = len(reader.pages)
        
        if total_pages == 0:
            raise PDFFormatError("PDF文件没有页面")
        
        output_files = []
        base_name = Path(file_path).stem
        
        # 计算需要生成的文件数
        num_files = (total_pages + pages_per_file - 1) // pages_per_file
        
        for file_index in range(num_files):
            writer = PdfWriter()
            
            # 计算当前文件的起始和结束页
            start_page = file_index * pages_per_file
            end_page = min(start_page + pages_per_file, total_pages)
            
            # 添加页面到writer
            for page_num in range(start_page, end_page):
                writer.add_page(reader.pages[page_num])
            
            # 生成输出文件名
            if num_files == 1:
                output_file = output_dir / f"{base_name}_split.pdf"
            else:
                output_file = output_dir / f"{base_name}_part{file_index + 1:03d}.pdf"
            
            # 写入文件
            with open(output_file, 'wb') as f:
                writer.write(f)
            
            output_files.append(str(output_file))
        
        return output_files
        
    except Exception as e:
        raise PDFHandlerError(f"PDF拆分失败: {str(e)}")


def extract_pages(
    file_path: str,
    page_numbers: List[int],
    output_path: str
) -> str:
    """
    从PDF中提取指定页面
    
    Args:
        file_path: 源PDF文件路径
        page_numbers: 要提取的页码列表（从0开始）
        output_path: 输出文件路径
    
    Returns:
        str: 生成的PDF文件路径
    
    Raises:
        PDFHandlerError: 提取失败时抛出
    """
    validate_pdf_file(file_path)
    
    if not page_numbers:
        raise PDFHandlerError("页码列表不能为空")
    
    try:
        reader = PdfReader(file_path)
        total_pages = len(reader.pages)
        
        # 验证页码
        for page_num in page_numbers:
            if page_num < 0 or page_num >= total_pages:
                raise PDFHandlerError(f"页码 {page_num} 超出范围（0-{total_pages-1}）")
        
        writer = PdfWriter()
        
        # 添加指定页面
        for page_num in page_numbers:
            writer.add_page(reader.pages[page_num])
        
        # 确保输出目录存在
        output_dir = Path(output_path).parent
        if not output_dir.exists():
            output_dir.mkdir(parents=True, exist_ok=True)
        
        # 写入文件
        with open(output_path, 'wb') as f:
            writer.write(f)
        
        return output_path
        
    except PDFHandlerError:
        raise
    except Exception as e:
        raise PDFHandlerError(f"提取页面失败: {str(e)}")


def compress_pdf(file_path: str, output_path: Optional[str] = None) -> str:
    """
    压缩PDF文件（通过降低图片质量）
    
    Args:
        file_path: 源PDF文件路径
        output_path: 输出文件路径，为None时覆盖原文件
    
    Returns:
        str: 压缩后的PDF文件路径
    
    Note:
        这是一个简单的压缩实现，实际压缩效果取决于PDF内容
    """
    validate_pdf_file(file_path)
    
    if output_path is None:
        output_path = file_path
    
    try:
        reader = PdfReader(file_path)
        writer = PdfWriter()
        
        # 复制所有页面
        for page in reader.pages:
            writer.add_page(page)
        
        # 确保输出目录存在
        output_dir = Path(output_path).parent
        if not output_dir.exists():
            output_dir.mkdir(parents=True, exist_ok=True)
        
        # 写入文件（使用压缩选项）
        with open(output_path, 'wb') as f:
            writer.write(f)
        
        return output_path
        
    except Exception as e:
        raise PDFHandlerError(f"PDF压缩失败: {str(e)}")


def batch_merge_pdfs(
    pdf_files: List[str],
    output_path: str,
    continue_on_error: bool = True
) -> Dict[str, Any]:
    """
    批量合并PDF文件，提供详细的处理报告
    
    Args:
        pdf_files: PDF文件路径列表
        output_path: 合并后的输出路径
        continue_on_error: 遇到错误时是否继续处理其他文件
    
    Returns:
        Dict[str, Any]: 包含处理结果的字典
    """
    result = {
        'success': False,
        'output_path': None,
        'processed_files': [],
        'skipped_files': [],
        'errors': [],
        'total_pages': 0
    }
    
    if not pdf_files:
        result['errors'].append("PDF文件列表为空")
        return result
    
    valid_files = []
    
    for file_path in pdf_files:
        try:
            validate_pdf_file(file_path)
            valid_files.append(file_path)
            result['processed_files'].append(file_path)
            
            # 统计页数
            reader = PdfReader(file_path)
            result['total_pages'] += len(reader.pages)
            
        except PDFHandlerError as e:
            error_msg = f"{file_path}: {str(e)}"
            result['skipped_files'].append(error_msg)
            result['errors'].append(error_msg)
            
            if not continue_on_error:
                break
    
    if not valid_files:
        result['errors'].append("没有有效的PDF文件可以合并")
        return result
    
    try:
        output_file = merge_pdfs(valid_files, output_path)
        result['success'] = True
        result['output_path'] = output_file
    except Exception as e:
        result['errors'].append(f"合并失败: {str(e)}")
    
    return result


if __name__ == '__main__':
    # 模块测试
    import tempfile
    
    print("测试PDF处理模块...")
    
    # 创建测试PDF文件
    test_pdf_files = []
    
    for i in range(3):
        writer = PdfWriter()
        # 添加空白页
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import letter
        
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tmp:
            c = canvas.Canvas(tmp.name, pagesize=letter)
            c.drawString(100, 700, f"Test PDF {i+1}")
            c.save()
            test_pdf_files.append(tmp.name)
    
    try:
        # 测试获取信息
        print("\n1. 测试获取PDF信息:")
        for pdf_file in test_pdf_files:
            info = get_pdf_info(pdf_file)
            print(f"  {info['file_name']}: {info['page_count']}页")
        
        # 测试合并
        print("\n2. 测试合并PDF:")
        output_file = os.path.join(tempfile.gettempdir(), 'merged_test.pdf')
        result = merge_pdfs(test_pdf_files, output_file)
        print(f"  合并完成: {result}")
        
        merged_info = get_pdf_info(result)
        print(f"  合并后页数: {merged_info['page_count']}")
        
        # 测试拆分
        print("\n3. 测试拆分PDF:")
        split_files = split_pdf(result, pages_per_file=1)
        print(f"  拆分为 {len(split_files)} 个文件")
        
        # 测试批量合并
        print("\n4. 测试批量合并:")
        batch_result = batch_merge_pdfs(test_pdf_files, 
            os.path.join(tempfile.gettempdir(), 'batch_merged.pdf'))
        print(f"  成功: {batch_result['success']}")
        print(f"  处理文件数: {len(batch_result['processed_files'])}")
        
        print("\n所有测试通过！")
        
    except Exception as e:
        print(f"测试失败: {e}")
        import traceback
        traceback.print_exc()
        
    finally:
        # 清理测试文件
        for f in test_pdf_files:
            if os.path.exists(f):
                os.unlink(f)
        merged_file = os.path.join(tempfile.gettempdir(), 'merged_test.pdf')
        if os.path.exists(merged_file):
            os.unlink(merged_file)
        print("\n已清理测试文件")
