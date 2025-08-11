

import os
import sys
import argparse
from openpyxl import load_workbook, Workbook

def merge_excel_columns(input_path, output_path):
    """
    读取指定的Excel文件，将每行的前五列合并，并保存到新文件中。
    """
    try:
        # 加载源工作簿和活动工作表
        source_wb = load_workbook(input_path)
        source_ws = source_wb.active

        # 创建新的工作簿和工作表
        dest_wb = Workbook()
        dest_ws = dest_wb.active
        dest_ws.title = source_ws.title

        # 遍历源工作表的每一行
        for row in source_ws.iter_rows():
            # 提取前五列的单元格值，将None转换为空字符串
            cells_to_merge = [str(cell.value or '') for cell in row[:5]]
            
            # 过滤掉空字符串，避免出现多余的逗号
            non_empty_cells = [cell for cell in cells_to_merge if cell.strip()]
            
            # 使用逗号和空格连接非空单元格
            merged_string = ", ".join(non_empty_cells)

            # 获取该行剩余的单元格值
            remaining_cells = [cell.value for cell in row[5:]]

            # 构建新行
            new_row = [merged_string] + remaining_cells
            
            # 将新行写入目标工作表
            dest_ws.append(new_row)
        
        # 将第一行第一列改为“问题”，第一行第二列改为“答案”
        dest_ws.cell(row=1, column=1, value="问题")
        dest_ws.cell(row=1, column=2, value="答案")

        # 保存新的工作簿
        dest_wb.save(output_path)
        print(f"文件合并成功！已保存至: '{output_path}'")

    except FileNotFoundError:
        print(f"错误：文件未找到 '{input_path}'", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"处理文件时发生错误: {e}", file=sys.stderr)
        sys.exit(1)

def main():
    """主函数，用于解析命令行参数并调用合并函数。"""
    parser = argparse.ArgumentParser(
        description="将 Excel (.xlsx) 文件的前五列合并为一列，并保存到新文件中。",
        epilog="示例: python merge_xlsx.py \"C:\\Path\\To\\Your File.xlsx\""
    )
    parser.add_argument(
        "input_file",
        type=str,
        help="输入的 Excel 文件路径 (.xlsx)。"
    )
    args = parser.parse_args()
    
    input_path = args.input_file
    
    if not input_path.lower().endswith('.xlsx'):
        print("错误：仅支持 .xlsx 文件。", file=sys.stderr)
        sys.exit(1)

    if not os.path.exists(input_path):
        print(f"错误：文件未找到 '{input_path}'", file=sys.stderr)
        sys.exit(1)

    # 构建输出文件名
    base_name = os.path.basename(input_path)
    file_name_without_ext, ext = os.path.splitext(base_name)
    output_filename = f"{file_name_without_ext}_qa{ext}"
    output_path = os.path.join(os.path.dirname(input_path), output_filename)

    merge_excel_columns(input_path, output_path)

if __name__ == '__main__':
    main()

