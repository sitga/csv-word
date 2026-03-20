"""
文档自动化工具主程序
支持从 CSV 生成 Word 报告、Word 转 PDF、PDF 合并等功能
"""

import argparse
import sys
from pathlib import Path
from typing import List, Optional

from word_generator import WordGenerator, generate_report_from_csv
from pdf_processor import PDFProcessor, convert_word_to_pdf, merge_pdf_files


def create_parser() -> argparse.ArgumentParser:
    """
    创建命令行参数解析器

    Returns:
        配置好的 ArgumentParser 实例
    """
    parser = argparse.ArgumentParser(
        prog='doc-auto',
        description='文档自动化工具 - 从 CSV 生成 Word 报告、转换 PDF、合并 PDF',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
使用示例:
  # 从 CSV 生成 Word 报告
  python main.py generate -i data.csv -o report.docx

  # 使用模板生成报告
  python main.py generate -i data.csv -o report.docx -t template.docx

  # Word 转 PDF
  python main.py convert -i report.docx -o report.pdf

  # 合并多个 PDF
  python main.py merge -i file1.pdf file2.pdf file3.pdf -o merged.pdf

  # 完整流程：生成报告并转 PDF
  python main.py generate -i data.csv -o report.docx --to-pdf
        '''
    )

    subparsers = parser.add_subparsers(dest='command', help='可用命令')

    generate_parser = subparsers.add_parser('generate', help='从 CSV 生成 Word 报告')
    generate_parser.add_argument(
        '-i', '--input',
        required=True,
        help='输入 CSV 文件路径'
    )
    generate_parser.add_argument(
        '-o', '--output',
        required=True,
        help='输出 Word 文件路径'
    )
    generate_parser.add_argument(
        '-t', '--template',
        help='Word 模板文件路径（可选）'
    )
    generate_parser.add_argument(
        '--title',
        default='数据报告',
        help='报告标题（默认：数据报告）'
    )
    generate_parser.add_argument(
        '--encoding',
        default='utf-8',
        help='CSV 文件编码（默认：utf-8）'
    )
    generate_parser.add_argument(
        '--to-pdf',
        action='store_true',
        help='生成后自动转换为 PDF'
    )

    convert_parser = subparsers.add_parser('convert', help='Word 文档转 PDF')
    convert_parser.add_argument(
        '-i', '--input',
        required=True,
        help='输入 Word 文件路径'
    )
    convert_parser.add_argument(
        '-o', '--output',
        help='输出 PDF 文件路径（默认：与输入文件同名）'
    )

    merge_parser = subparsers.add_parser('merge', help='合并多个 PDF 文件')
    merge_parser.add_argument(
        '-i', '--input',
        nargs='+',
        required=True,
        help='输入 PDF 文件路径（多个文件用空格分隔）'
    )
    merge_parser.add_argument(
        '-o', '--output',
        required=True,
        help='输出合并后的 PDF 文件路径'
    )

    return parser


def cmd_generate(args: argparse.Namespace) -> int:
    """
    执行生成报告命令

    Args:
        args: 命令行参数

    Returns:
        退出码（0 表示成功）
    """
    try:
        print(f"正在从 {args.input} 生成 Word 报告...")

        word_path = generate_report_from_csv(
            csv_path=args.input,
            output_path=args.output,
            title=args.title,
            template_path=args.template,
            encoding=args.encoding
        )
        print(f"Word 报告已生成: {word_path}")

        if args.to_pdf:
            print("正在转换为 PDF...")
            pdf_path = convert_word_to_pdf(word_path)
            print(f"PDF 文件已生成: {pdf_path}")

        return 0

    except FileNotFoundError as e:
        print(f"错误: {e}", file=sys.stderr)
        return 1
    except UnicodeDecodeError as e:
        print(f"编码错误: {e}", file=sys.stderr)
        print("提示: 尝试使用 --encoding gbk 或 --encoding utf-8-sig", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"生成报告失败: {e}", file=sys.stderr)
        return 1


def cmd_convert(args: argparse.Namespace) -> int:
    """
    执行 Word 转 PDF 命令

    Args:
        args: 命令行参数

    Returns:
        退出码（0 表示成功）
    """
    try:
        print(f"正在转换 {args.input} 为 PDF...")
        pdf_path = convert_word_to_pdf(args.input, args.output)
        print(f"PDF 文件已生成: {pdf_path}")
        return 0

    except FileNotFoundError as e:
        print(f"错误: {e}", file=sys.stderr)
        return 1
    except RuntimeError as e:
        print(f"转换失败: {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"转换失败: {e}", file=sys.stderr)
        return 1


def cmd_merge(args: argparse.Namespace) -> int:
    """
    执行 PDF 合并命令

    Args:
        args: 命令行参数

    Returns:
        退出码（0 表示成功）
    """
    try:
        print(f"正在合并 {len(args.input)} 个 PDF 文件...")
        pdf_path = merge_pdf_files(args.input, args.output)
        print(f"合并后的 PDF 已生成: {pdf_path}")
        return 0

    except FileNotFoundError as e:
        print(f"错误: {e}", file=sys.stderr)
        return 1
    except ValueError as e:
        print(f"错误: {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"合并失败: {e}", file=sys.stderr)
        return 1


def main() -> int:
    """
    主函数入口

    Returns:
        退出码
    """
    parser = create_parser()
    args = parser.parse_args()

    if args.command is None:
        parser.print_help()
        return 0

    commands = {
        'generate': cmd_generate,
        'convert': cmd_convert,
        'merge': cmd_merge
    }

    handler = commands.get(args.command)
    if handler:
        return handler(args)

    parser.print_help()
    return 0


if __name__ == '__main__':
    sys.exit(main())
