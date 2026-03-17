import pandas as pd
import sys
import os
import io
import argparse

# 强制标准输出使用 UTF-8
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def clean_excel(file_path, output_dir=None):
    """
    清洗 Excel 文件：
    1. 去除全空行/列
    2. 去除字符串首尾空格
    3. 转换数字格式
    """
    if not os.path.exists(file_path):
        print(f"Error: File not found: {file_path}")
        return None

    try:
        # 读取 Excel (默认读取第一个 Sheet)
        df = pd.read_excel(file_path, engine='openpyxl')
        
        # 1. 去除全空行和全空列
        df.dropna(how='all', inplace=True)
        df.dropna(axis=1, how='all', inplace=True)

        # 2. 清洗字符串数据 (去除首尾空格)
        # 使用 applymap 来处理所有单元格
        df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)

        # 生成输出路径
        base_name = os.path.basename(file_path)
        name, ext = os.path.splitext(base_name)
        
        if output_dir:
            os.makedirs(output_dir, exist_ok=True)
            output_path = os.path.join(output_dir, f"{name}_cleaned{ext}")
        else:
            output_path = file_path.replace(ext, f"_cleaned{ext}")

        # 保存
        df.to_excel(output_path, index=False)
        print(f"Cleaned file saved to: {output_path}")
        return output_path

    except Exception as e:
        print(f"Error cleaning {file_path}: {str(e)}")
        return None

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Clean Excel Data Skill")
    parser.add_argument("--file_path", required=True, help="Path to input Excel file")
    parser.add_argument("--output_dir", help="Directory to save cleaned file")
    parser.add_argument("--action", help="Action to perform (ignored in this simple version)")
    
    args = parser.parse_args()
    
    clean_excel(args.file_path, args.output_dir)
