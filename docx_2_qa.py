import os
import sys
import argparse
import subprocess
from datetime import datetime

def docx_to_qa(docx_path):
    """
    将docx文件转换为xlsx，然后将前五列合并为一列。
    通过调用现有的docx_2_xlsx.py和merge_xlsx.py脚本实现。
    """
    try:
        # 获取当前脚本所在目录
        current_dir = os.path.dirname(os.path.abspath(__file__))
        
        # 第一步：调用docx_2_xlsx.py将docx转换为xlsx
        print(f"开始转换Word文档: {docx_path}")
        docx_2_xlsx_script = os.path.join(current_dir, "docx_2_xlsx.py")
        
        # 使用subprocess调用docx_2_xlsx.py
        result = subprocess.run([
            sys.executable, docx_2_xlsx_script, docx_path
        ], capture_output=True, text=True, cwd=current_dir)
        
        if result.returncode != 0:
            print(f"docx_2_xlsx.py执行失败: {result.stderr}", file=sys.stderr)
            sys.exit(1)
        
        # 从输出中提取生成的xlsx文件路径
        # 输出格式通常是: "文件转换成功！已保存至: 'path/to/file.xlsx'"
        output_lines = result.stdout.strip().split('\n')
        xlsx_path = None
        for line in output_lines:
            if "文件转换成功！已保存至:" in line:
                xlsx_path = line.split("'")[1]  # 提取引号中的路径
                break
        
        if not xlsx_path or not os.path.exists(xlsx_path):
            print("错误：无法找到生成的xlsx文件", file=sys.stderr)
            sys.exit(1)
        
        print(f"Word文档转换成功！已保存至: '{xlsx_path}'")
        
        # 第二步：调用merge_xlsx.py将xlsx的前五列合并
        print(f"开始合并Excel列: {xlsx_path}")
        merge_xlsx_script = os.path.join(current_dir, "merge_xlsx.py")
        
        # 使用subprocess调用merge_xlsx.py
        result = subprocess.run([
            sys.executable, merge_xlsx_script, xlsx_path
        ], capture_output=True, text=True, cwd=current_dir)
        
        if result.returncode != 0:
            print(f"merge_xlsx.py执行失败: {result.stderr}", file=sys.stderr)
            sys.exit(1)
        
        # 从输出中提取生成的最终文件路径
        output_lines = result.stdout.strip().split('\n')
        final_path = None
        for line in output_lines:
            if "文件合并成功！已保存至:" in line:
                final_path = line.split("'")[1]  # 提取引号中的路径
                break
        
        if not final_path or not os.path.exists(final_path):
            print("错误：无法找到生成的最终文件", file=sys.stderr)
            sys.exit(1)
        
        print(f"列合并成功！已保存至: '{final_path}'")
        
        # 删除中间生成的xlsx文件
        try:
            os.remove(xlsx_path)
            print(f"已删除中间文件: {xlsx_path}")
        except Exception as e:
            print(f"警告：无法删除中间文件 {xlsx_path}: {e}")
        
        print(f"处理完成！最终文件: {final_path}")
        return final_path
        
    except Exception as e:
        print(f"处理过程中发生错误: {e}", file=sys.stderr)
        sys.exit(1)

def main():
    """主函数，用于解析命令行参数并调用转换函数。"""
    parser = argparse.ArgumentParser(
        description="将 Word (.docx) 文件转换为 Excel (.xlsx) 文件，并将前五列合并为一列。",
        epilog="示例: python docx_2_qa.py \"C:\\Path\\To\\Your Document.docx\""
    )
    parser.add_argument(
        "input_file",
        type=str,
        help="输入的 Word 文档路径 (.docx)。"
    )
    args = parser.parse_args()
    
    input_path = args.input_file
    
    if not input_path.lower().endswith('.docx'):
        print("错误：仅支持 .docx 文件。", file=sys.stderr)
        sys.exit(1)

    if not os.path.exists(input_path):
        print(f"错误：文件未找到 '{input_path}'", file=sys.stderr)
        sys.exit(1)

    docx_to_qa(input_path)

if __name__ == '__main__':
    main()
