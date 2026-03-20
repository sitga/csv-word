#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文档自动化工具 - 主程序入口

功能：
1. 从CSV读取数据，自动生成Word报告（包含标题、段落、表格）
2. 将生成的Word文档转换为PDF
3. 支持合并多个PDF文件为一个
4. 命令行参数控制：报告模板、输入数据、输出路径
5. 异常处理：文件不存在、格式不兼容时友好提示

使用方法：
    python main.py --input data.csv --output report.docx
    python main.py --input data.csv --to-pdf
    python main.py --merge file1.pdf file2.pdf --output merged.pdf
"""

import argparse
import sys
import os
from pathlib import Path
from typing import Optional, List

# 导入自定义模块
from csv_reader import (
    read_csv_file, 
    get_csv_summary, 
    validate_csv_data,
    CSVReaderError
)
from word_generator import (
    generate_report,
    word_to_pdf,
    ReportTemplate,
    WordGeneratorError
)
from pdf_handler import (
    merge_pdfs,
    get_pdf_info,
    validate_pdf_file,
    PDFHandlerError
)


def print_error(message: str) -> None:
    """打印错误信息到标准错误输出"""
    print(f"❌ 错误: {message}", file=sys.stderr)


def print_success(message: str) -> None:
    """打印成功信息"""
    print(f"✅ {message}")


def print_info(message: str) -> None:
    """打印信息"""
    print(f"ℹ️  {message}")


def print_warning(message: str) -> None:
    """打印警告信息"""
    print(f"⚠️  警告: {message}")


def create_argument_parser() -> argparse.ArgumentParser:
    """
    创建命令行参数解析器
    
    Returns:
        argparse.ArgumentParser: 配置好的参数解析器
    """
    parser = argparse.ArgumentParser(
        prog='doc-automation',
        description='文档自动化工具 - CSV转Word/PDF，PDF合并',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 从CSV生成Word报告
  python main.py -i data.csv -o report.docx
  
  # 生成Word并转换为PDF
  python main.py -i data.csv -o report.docx --to-pdf
  
  # 直接生成PDF（先生成Word再转换）
  python main.py -i data.csv -o report.pdf
  
  # 合并多个PDF文件
  python main.py --merge file1.pdf file2.pdf file3.pdf -o merged.pdf
  
  # 使用自定义标题
  python main.py -i data.csv --title "销售报告" --subtitle "2024年第一季度"
  
  # 查看CSV文件信息
  python main.py -i data.csv --info
        """
    )
    
    # 输入输出参数
    parser.add_argument(
        '-i', '--input',
        type=str,
        help='输入CSV文件路径'
    )
    
    parser.add_argument(
        '-o', '--output',
        type=str,
        help='输出文件路径（.docx或.pdf）'
    )
    
    # 报告模板参数
    parser.add_argument(
        '--title',
        type=str,
        default='数据报告',
        help='报告主标题（默认: 数据报告）'
    )
    
    parser.add_argument(
        '--subtitle',
        type=str,
        help='报告副标题'
    )
    
    parser.add_argument(
        '--no-summary',
        action='store_true',
        help='不包含数据摘要部分'
    )
    
    # PDF转换参数
    parser.add_argument(
        '--to-pdf',
        action='store_true',
        help='将生成的Word文档转换为PDF'
    )
    
    # PDF合并参数
    parser.add_argument(
        '--merge',
        nargs='+',
        metavar='PDF',
        help='合并多个PDF文件，后跟PDF文件列表'
    )
    
    # 信息查看参数
    parser.add_argument(
        '--info',
        action='store_true',
        help='显示输入文件的详细信息'
    )
    
    # 其他参数
    parser.add_argument(
        '-v', '--verbose',
        action='store_true',
        help='显示详细输出'
    )
    
    parser.add_argument(
        '--version',
        action='version',
        version='%(prog)s 1.0.0'
    )
    
    return parser


def handle_csv_to_word(
    input_path: str,
    output_path: str,
    template: ReportTemplate,
    include_summary: bool = True,
    verbose: bool = False
) -> str:
    """
    处理CSV到Word的转换
    
    Args:
        input_path: CSV文件路径
        output_path: 输出Word文件路径
        template: 报告模板
        include_summary: 是否包含摘要
        verbose: 是否显示详细信息
    
    Returns:
        str: 生成的文件路径
    """
    if verbose:
        print_info(f"正在读取CSV文件: {input_path}")
    
    # 读取CSV数据
    try:
        data = read_csv_file(input_path)
        if verbose:
            print_info(f"成功读取 {len(data)} 行数据")
    except CSVReaderError as e:
        print_error(str(e))
        sys.exit(1)
    
    # 验证数据
    try:
        validate_csv_data(data)
    except Exception as e:
        print_error(f"数据验证失败: {e}")
        sys.exit(1)
    
    if verbose:
        print_info(f"正在生成Word文档: {output_path}")
    
    # 生成Word报告
    try:
        result_path = generate_report(
            data=data,
            output_path=output_path,
            template=template,
            include_summary=include_summary
        )
        print_success(f"Word文档已生成: {result_path}")
        return result_path
    except WordGeneratorError as e:
        print_error(str(e))
        sys.exit(1)


def handle_word_to_pdf(word_path: str, verbose: bool = False) -> str:
    """
    处理Word到PDF的转换
    
    Args:
        word_path: Word文件路径
        verbose: 是否显示详细信息
    
    Returns:
        str: 生成的PDF文件路径
    """
    if verbose:
        print_info(f"正在转换为PDF...")
    
    try:
        pdf_path = word_to_pdf(word_path)
        print_success(f"PDF文件已生成: {pdf_path}")
        return pdf_path
    except WordGeneratorError as e:
        print_error(str(e))
        print_info("提示: 在Windows上需要安装Microsoft Word或LibreOffice才能转换PDF")
        sys.exit(1)


def handle_pdf_merge(
    pdf_files: List[str],
    output_path: str,
    verbose: bool = False
) -> str:
    """
    处理PDF合并
    
    Args:
        pdf_files: PDF文件列表
        output_path: 输出文件路径
        verbose: 是否显示详细信息
    
    Returns:
        str: 合并后的PDF文件路径
    """
    if verbose:
        print_info(f"准备合并 {len(pdf_files)} 个PDF文件")
        for pdf_file in pdf_files:
            print_info(f"  - {pdf_file}")
    
    # 验证所有PDF文件
    valid_files = []
    for pdf_file in pdf_files:
        try:
            validate_pdf_file(pdf_file)
            valid_files.append(pdf_file)
        except PDFHandlerError as e:
            print_warning(str(e))
    
    if not valid_files:
        print_error("没有有效的PDF文件可以合并")
        sys.exit(1)
    
    if len(valid_files) < len(pdf_files):
        print_warning(f"跳过 {len(pdf_files) - len(valid_files)} 个无效文件")
    
    if verbose:
        print_info(f"正在合并到: {output_path}")
    
    try:
        result_path = merge_pdfs(valid_files, output_path)
        print_success(f"PDF合并完成: {result_path}")
        
        # 显示合并后的信息
        info = get_pdf_info(result_path)
        print_info(f"合并后文件页数: {info['page_count']}")
        
        return result_path
    except PDFHandlerError as e:
        print_error(str(e))
        sys.exit(1)


def handle_file_info(file_path: str) -> None:
    """
    显示文件信息
    
    Args:
        file_path: 文件路径
    """
    path = Path(file_path)
    
    if not path.exists():
        print_error(f"文件不存在: {file_path}")
        sys.exit(1)
    
    print_info(f"文件信息: {path.name}")
    print(f"  完整路径: {path.absolute()}")
    print(f"  文件大小: {path.stat().st_size:,} 字节")
    
    # 根据文件类型显示详细信息
    if path.suffix.lower() == '.csv':
        try:
            summary = get_csv_summary(file_path)
            print(f"  数据行数: {summary['row_count']}")
            print(f"  数据列数: {summary['column_count']}")
            print(f"  列名: {', '.join(summary['columns'])}")
        except CSVReaderError as e:
            print_error(str(e))
    
    elif path.suffix.lower() == '.pdf':
        try:
            info = get_pdf_info(file_path)
            print(f"  PDF页数: {info['page_count']}")
            if info['metadata']:
                metadata = info['metadata']
                if metadata.get('title'):
                    print(f"  标题: {metadata['title']}")
                if metadata.get('author'):
                    print(f"  作者: {metadata['author']}")
        except PDFHandlerError as e:
            print_error(str(e))


def main() -> int:
    """
    主函数
    
    Returns:
        int: 程序退出码（0表示成功，1表示失败）
    """
    # 解析命令行参数
    parser = create_argument_parser()
    args = parser.parse_args()
    
    # 处理PDF合并
    if args.merge:
        if not args.output:
            # 默认输出文件名
            output_path = 'merged.pdf'
        else:
            output_path = args.output
        
        handle_pdf_merge(args.merge, output_path, args.verbose)
        return 0
    
    # 检查输入文件
    if not args.input:
        print_error("请指定输入文件（使用 -i 或 --input）")
        parser.print_help()
        return 1
    
    # 显示文件信息
    if args.info:
        handle_file_info(args.input)
        return 0
    
    # 处理CSV到Word/PDF
    input_path = args.input
    
    # 检查输入文件是否存在
    if not Path(input_path).exists():
        print_error(f"输入文件不存在: {input_path}")
        return 1
    
    # 确定输出路径
    if args.output:
        output_path = args.output
    else:
        # 自动生成输出文件名
        base_name = Path(input_path).stem
        output_path = f"{base_name}_report.docx"
    
    # 检查是否需要生成PDF
    output_ext = Path(output_path).suffix.lower()
    generate_pdf = args.to_pdf or output_ext == '.pdf'
    
    # 如果直接输出PDF，先生成临时Word文件
    if output_ext == '.pdf':
        word_path = str(Path(output_path).with_suffix('.docx'))
    else:
        word_path = output_path
    
    # 创建报告模板
    template = ReportTemplate(
        title=args.title,
        subtitle=args.subtitle,
        include_date=True
    )
    
    # 生成Word文档
    try:
        result_word = handle_csv_to_word(
            input_path=input_path,
            output_path=word_path,
            template=template,
            include_summary=not args.no_summary,
            verbose=args.verbose
        )
    except Exception as e:
        print_error(f"生成Word文档失败: {e}")
        return 1
    
    # 转换为PDF（如果需要）
    if generate_pdf:
        try:
            result_pdf = handle_word_to_pdf(result_word, args.verbose)
            
            # 如果用户直接指定PDF输出，删除中间Word文件
            if output_ext == '.pdf' and Path(result_word).exists():
                try:
                    Path(result_word).unlink()
                    if args.verbose:
                        print_info(f"已删除临时Word文件: {result_word}")
                except Exception:
                    pass
        except Exception as e:
            print_error(f"转换PDF失败: {e}")
            return 1
    
    print_success("操作完成！")
    return 0


if __name__ == '__main__':
    sys.exit(main())
