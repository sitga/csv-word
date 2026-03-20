"""
PDF 处理模块
负责 Word 转 PDF 和 PDF 合并功能
"""

import os
import subprocess
import sys
from pathlib import Path
from typing import List, Optional

from PyPDF2 import PdfReader, PdfWriter


class PDFProcessor:
    """
    PDF 处理器类
    提供 Word 转 PDF 和 PDF 合并功能
    """

    @staticmethod
    def word_to_pdf(word_path: str, output_path: Optional[str] = None) -> str:
        """
        将 Word 文档转换为 PDF

        注意：此功能需要系统安装 Microsoft Word 或 LibreOffice

        Args:
            word_path: Word 文件路径
            output_path: 输出 PDF 路径，如果不指定则使用相同目录和文件名

        Returns:
            生成的 PDF 文件路径

        Raises:
            FileNotFoundError: Word 文件不存在
            RuntimeError: 转换失败
        """
        word_file = Path(word_path)
        if not word_file.exists():
            raise FileNotFoundError(f"Word 文件不存在: {word_path}")

        if output_path is None:
            output_path = str(word_file.with_suffix('.pdf'))

        output_file = Path(output_path)
        output_file.parent.mkdir(parents=True, exist_ok=True)

        if sys.platform == 'win32':
            try:
                return PDFProcessor._convert_with_word_win32(word_path, output_path)
            except RuntimeError:
                pass
        try:
            return PDFProcessor._convert_with_libreoffice(word_path, str(output_file.parent))
        except RuntimeError as e:
            raise RuntimeError(
                f"Word 转 PDF 失败。\n"
                f"请确保已安装以下软件之一：\n"
                f"  - Microsoft Word（Windows）\n"
                f"  - LibreOffice（所有平台）\n"
                f"LibreOffice 下载地址: https://www.libreoffice.org/download/\n"
                f"原始错误: {e}"
            )

    @staticmethod
    def _convert_with_word_win32(word_path: str, output_path: str) -> str:
        """
        使用 Windows COM 接口通过 Microsoft Word 转换

        Args:
            word_path: Word 文件路径
            output_path: 输出 PDF 路径

        Returns:
            生成的 PDF 文件路径
        """
        try:
            import win32com.client
        except ImportError:
            raise RuntimeError(
                "需要安装 pywin32 库来在 Windows 上转换 Word 到 PDF。\n"
                "请运行: pip install pywin32"
            )

        word_path_abs = str(Path(word_path).absolute())
        output_path_abs = str(Path(output_path).absolute())

        word_app = None
        doc = None
        try:
            word_app = win32com.client.Dispatch('Word.Application')
            word_app.Visible = False
            doc = word_app.Documents.Open(word_path_abs)
            doc.SaveAs(output_path_abs, FileFormat=17)
            return output_path_abs
        except Exception as e:
            raise RuntimeError(f"Word 转 PDF 失败: {str(e)}")
        finally:
            if doc:
                doc.Close(False)
            if word_app:
                word_app.Quit()

    @staticmethod
    def _convert_with_libreoffice(word_path: str, output_dir: str) -> str:
        """
        使用 LibreOffice 命令行转换

        Args:
            word_path: Word 文件路径
            output_dir: 输出目录

        Returns:
            生成的 PDF 文件路径
        """
        libreoffice_paths = [
            'libreoffice',
            'soffice',
            '/usr/bin/libreoffice',
            '/usr/bin/soffice',
            '/Applications/LibreOffice.app/Contents/MacOS/soffice'
        ]

        libreoffice_cmd = None
        for path in libreoffice_paths:
            try:
                subprocess.run([path, '--version'], capture_output=True, check=True)
                libreoffice_cmd = path
                break
            except (subprocess.CalledProcessError, FileNotFoundError):
                continue

        if libreoffice_cmd is None:
            raise RuntimeError(
                "未找到 LibreOffice，请安装 LibreOffice 并确保其在系统 PATH 中。\n"
                "下载地址: https://www.libreoffice.org/download/download/"
            )

        try:
            subprocess.run(
                [libreoffice_cmd, '--headless', '--convert-to', 'pdf',
                 '--outdir', output_dir, word_path],
                check=True,
                capture_output=True
            )

            word_file = Path(word_path)
            pdf_path = Path(output_dir) / word_file.with_suffix('.pdf').name
            return str(pdf_path.absolute())
        except subprocess.CalledProcessError as e:
            raise RuntimeError(f"LibreOffice 转换失败: {e.stderr.decode() if e.stderr else str(e)}")

    @staticmethod
    def merge_pdfs(pdf_paths: List[str], output_path: str) -> str:
        """
        合并多个 PDF 文件为一个

        Args:
            pdf_paths: 要合并的 PDF 文件路径列表
            output_path: 输出 PDF 文件路径

        Returns:
            合并后的 PDF 文件路径

        Raises:
            FileNotFoundError: 任一 PDF 文件不存在
            ValueError: PDF 文件列表为空
        """
        if not pdf_paths:
            raise ValueError("PDF 文件列表不能为空")

        for pdf_path in pdf_paths:
            if not Path(pdf_path).exists():
                raise FileNotFoundError(f"PDF 文件不存在: {pdf_path}")

        output_file = Path(output_path)
        output_file.parent.mkdir(parents=True, exist_ok=True)

        writer = PdfWriter()

        for pdf_path in pdf_paths:
            reader = PdfReader(pdf_path)
            for page in reader.pages:
                writer.add_page(page)

        with open(output_path, 'wb') as f:
            writer.write(f)

        return str(output_file.absolute())

    @staticmethod
    def get_pdf_page_count(pdf_path: str) -> int:
        """
        获取 PDF 文件页数

        Args:
            pdf_path: PDF 文件路径

        Returns:
            PDF 页数
        """
        if not Path(pdf_path).exists():
            raise FileNotFoundError(f"PDF 文件不存在: {pdf_path}")

        reader = PdfReader(pdf_path)
        return len(reader.pages)


def convert_word_to_pdf(word_path: str, output_path: Optional[str] = None) -> str:
    """
    Word 转 PDF 的便捷函数

    Args:
        word_path: Word 文件路径
        output_path: 输出 PDF 路径（可选）

    Returns:
        生成的 PDF 文件路径
    """
    return PDFProcessor.word_to_pdf(word_path, output_path)


def merge_pdf_files(pdf_paths: List[str], output_path: str) -> str:
    """
    合并 PDF 文件的便捷函数

    Args:
        pdf_paths: PDF 文件路径列表
        output_path: 输出文件路径

    Returns:
        合并后的 PDF 文件路径
    """
    return PDFProcessor.merge_pdfs(pdf_paths, output_path)
