"""
CSV数据读取模块

提供从CSV文件读取数据的功能，支持错误处理和类型转换。
"""

import csv
import os
from typing import List, Dict, Any, Optional
from pathlib import Path


class CSVReaderError(Exception):
    """CSV读取相关错误的基类"""
    pass


class FileNotFoundError(CSVReaderError):
    """文件不存在错误"""
    pass


class CSVFormatError(CSVReaderError):
    """CSV格式错误"""
    pass


def read_csv_file(file_path: str, encoding: str = 'utf-8-sig') -> List[Dict[str, Any]]:
    """
    读取CSV文件并返回字典列表
    
    Args:
        file_path: CSV文件路径
        encoding: 文件编码，默认为 'utf-8-sig' (支持BOM)
    
    Returns:
        List[Dict[str, Any]]: 包含每行数据的字典列表
    
    Raises:
        FileNotFoundError: 文件不存在时抛出
        CSVFormatError: CSV格式错误时抛出
    
    Example:
        >>> data = read_csv_file('data.csv')
        >>> print(data[0]['姓名'])
        '张三'
    """
    # 检查文件路径是否为空
    if not file_path or not file_path.strip():
        raise CSVReaderError("文件路径不能为空")
    
    # 转换为Path对象以便处理
    path = Path(file_path)
    
    # 检查文件是否存在
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {file_path}")
    
    # 检查是否为文件
    if not path.is_file():
        raise CSVReaderError(f"路径不是文件: {file_path}")
    
    # 检查文件扩展名
    if path.suffix.lower() != '.csv':
        raise CSVFormatError(f"文件格式不支持，需要CSV文件: {file_path}")
    
    # 检查文件大小（避免读取过大的文件）
    max_size = 100 * 1024 * 1024  # 100MB限制
    if path.stat().st_size > max_size:
        raise CSVReaderError(f"文件过大（>{max_size/1024/1024}MB）: {file_path}")
    
    # 尝试不同的编码读取文件
    encodings_to_try = [encoding, 'utf-8', 'gbk', 'gb2312', 'gb18030', 'latin-1']
    
    for enc in encodings_to_try:
        try:
            with open(file_path, 'r', encoding=enc, newline='') as csvfile:
                # 使用DictReader读取CSV
                reader = csv.DictReader(csvfile)
                
                # 检查是否有表头
                if reader.fieldnames is None:
                    raise CSVFormatError(f"CSV文件没有表头: {file_path}")
                
                # 读取所有数据
                data = []
                for row_num, row in enumerate(reader, start=2):  # 从第2行开始计数（第1行是表头）
                    # 清理数据：去除空白字符
                    cleaned_row = {}
                    for key, value in row.items():
                        if key is not None:
                            # 去除键和值的空白字符
                            clean_key = key.strip()
                            clean_value = value.strip() if value else ''
                            cleaned_row[clean_key] = clean_value
                    
                    # 检查是否有空行（所有值都为空）
                    if any(cleaned_row.values()):
                        data.append(cleaned_row)
                
                return data
                
        except UnicodeDecodeError:
            # 编码错误，尝试下一个编码
            continue
        except csv.Error as e:
            raise CSVFormatError(f"CSV解析错误（第{row_num}行）: {str(e)}")
    
    # 所有编码都失败
    raise CSVReaderError(f"无法使用支持的编码读取文件: {file_path}")


def get_csv_headers(file_path: str, encoding: str = 'utf-8-sig') -> List[str]:
    """
    获取CSV文件的表头
    
    Args:
        file_path: CSV文件路径
        encoding: 文件编码
    
    Returns:
        List[str]: 表头列表
    
    Raises:
        FileNotFoundError: 文件不存在时抛出
        CSVFormatError: CSV格式错误时抛出
    """
    if not file_path or not file_path.strip():
        raise CSVReaderError("文件路径不能为空")
    
    path = Path(file_path)
    
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {file_path}")
    
    if not path.is_file():
        raise CSVReaderError(f"路径不是文件: {file_path}")
    
    encodings_to_try = [encoding, 'utf-8', 'gbk', 'gb2312', 'gb18030', 'latin-1']
    
    for enc in encodings_to_try:
        try:
            with open(file_path, 'r', encoding=enc, newline='') as csvfile:
                reader = csv.reader(csvfile)
                headers = next(reader, None)
                if headers is None:
                    raise CSVFormatError(f"CSV文件为空: {file_path}")
                return [h.strip() for h in headers]
        except UnicodeDecodeError:
            continue
    
    raise CSVReaderError(f"无法读取文件表头: {file_path}")


def validate_csv_data(data: List[Dict[str, Any]], required_columns: Optional[List[str]] = None) -> bool:
    """
    验证CSV数据的有效性
    
    Args:
        data: CSV数据列表
        required_columns: 必需的列名列表
    
    Returns:
        bool: 验证通过返回True
    
    Raises:
        CSVFormatError: 验证失败时抛出
    """
    if not data:
        raise CSVFormatError("CSV数据为空")
    
    if not isinstance(data, list):
        raise CSVFormatError("数据格式错误，应为列表")
    
    if not all(isinstance(row, dict) for row in data):
        raise CSVFormatError("数据行格式错误，应为字典")
    
    if required_columns:
        if not isinstance(required_columns, list):
            raise CSVFormatError("必需列参数应为列表")
        
        # 检查第一行是否包含所有必需列
        first_row_keys = set(data[0].keys())
        missing_columns = set(required_columns) - first_row_keys
        
        if missing_columns:
            raise CSVFormatError(f"缺少必需列: {', '.join(missing_columns)}")
    
    return True


def get_csv_summary(file_path: str) -> Dict[str, Any]:
    """
    获取CSV文件的摘要信息
    
    Args:
        file_path: CSV文件路径
    
    Returns:
        Dict[str, Any]: 包含文件信息的字典
    """
    path = Path(file_path)
    
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {file_path}")
    
    headers = get_csv_headers(file_path)
    data = read_csv_file(file_path)
    
    return {
        'file_name': path.name,
        'file_path': str(path.absolute()),
        'file_size': path.stat().st_size,
        'row_count': len(data),
        'column_count': len(headers),
        'columns': headers
    }


if __name__ == '__main__':
    # 模块测试代码
    import tempfile
    
    # 创建测试CSV文件
    test_csv_content = """姓名,年龄,部门,薪资
张三,28,技术部,15000
李四,32,销售部,12000
王五,25,技术部,13000"""
    
    with tempfile.NamedTemporaryFile(mode='w', suffix='.csv', delete=False, encoding='utf-8') as f:
        f.write(test_csv_content)
        test_file = f.name
    
    try:
        print("测试CSV读取模块...")
        print(f"测试文件: {test_file}")
        
        # 测试读取
        data = read_csv_file(test_file)
        print(f"\n读取到 {len(data)} 行数据:")
        for row in data:
            print(f"  {row}")
        
        # 测试获取表头
        headers = get_csv_headers(test_file)
        print(f"\n表头: {headers}")
        
        # 测试验证
        validate_csv_data(data, required_columns=['姓名', '部门'])
        print("\n数据验证通过！")
        
        # 测试摘要
        summary = get_csv_summary(test_file)
        print(f"\n文件摘要: {summary}")
        
        print("\n所有测试通过！")
        
    finally:
        # 清理测试文件
        os.unlink(test_file)
