
import os
import sys
from datetime import datetime
from docx import Document
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

def get_heading_level(paragraph):
    """根据段落样式名称返回标题级别（1-5），正文返回0，其他返回-1。"""
    style_name = paragraph.style.name
    if style_name.startswith('Heading '):
        try:
            level = int(style_name.split(' ')[1])
            return level if 1 <= level <= 5 else -1
        except (ValueError, IndexError):
            return -1
    elif style_name in ['Normal', 'Body Text']:
        return 0
    return -1

def clean_text(text):
    """移除非法XML字符，确保文本可以写入Excel。"""
    return ILLEGAL_CHARACTERS_RE.sub(r'', text)

def doc_to_excel(doc_path, output_path):
    """
    将指定的 .docx 文件转换为 .xlsx 文件。
    每个标题（及其下的所有正文）在Excel中合并为一行。
    """
    try:
        document = Document(doc_path)
        wb = Workbook()
        ws = wb.active
        ws.title = "内容提取"
        ws.append(["一级标题", "二级标题", "三级标题", "四级标题", "五级标题", "正文"])

        # 用于存储最终要写入Excel的行数据
        output_rows = []
        # 临时存储当前标题下的正文段落
        content_buffer = []
        # 存储当前各级标题的状态
        current_headings = [""] * 5

        def flush_buffer_to_rows():
            """将缓冲区中的内容作为一行写入最终列表"""
            if content_buffer:
                # 清理并合并正文
                full_content = "\n".join(clean_text(p) for p in content_buffer).strip()
                if full_content:
                    row_data = current_headings + [full_content]
                    output_rows.append(row_data)
                content_buffer.clear()

        for para in document.paragraphs:
            if not para.text.strip():
                continue

            level = get_heading_level(para);

            if level > 0: # 这是一个标题
                # 在遇到新标题时，先将之前累积的正文（如果有）写入
                flush_buffer_to_rows()
                
                # 更新标题状态
                current_headings[level - 1] = clean_text(para.text.strip())
                # 清空所有更低级别的标题
                for i in range(level, 5):
                    current_headings[i] = ""
                
                # 为这个新标题本身创建一行（正文为空）
                # 这确保了即使标题下没有正文，标题本身也会被记录
                output_rows.append(current_headings + [""])

            elif level == 0: # 这是一个正文段落
                content_buffer.append(para.text.strip())

        # 处理文档末尾最后一个标题下的正文
        flush_buffer_to_rows()

        # 由于我们为每个标题都创建了一行，现在需要合并内容
        # 如果一个标题行后面紧跟着一个内容行，将内容合并到标题行
        final_rows = []
        i = 0
        while i < len(output_rows):
            current_row = output_rows[i]
            # 检查下一行是否存在，并且是否是当前行的延续
            if (i + 1 < len(output_rows) and 
                current_row[:5] == output_rows[i+1][:5] and # 标题相同
                current_row[5] == ""):
                # 合并内容，跳过下一行
                current_row[5] = output_rows[i+1][5]
                i += 1
            final_rows.append(current_row)
            i += 1

        # 将最终处理好的行写入工作表
        for row in final_rows:
            ws.append(row)

        wb.save(output_path)
        print(f"文件转换成功！已保存至: '{output_path}'")

    except FileNotFoundError:
        print(f"错误：文件未找到 '{doc_path}'", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"处理文件时发生错误: {e}", file=sys.stderr)
        sys.exit(1)

import argparse

def main():
    """主函数，用于解析命令行参数并调用转换函数。"""
    parser = argparse.ArgumentParser(
        description="将 Word (.docx) 文件内容按标题层级转换为 Excel (.xlsx) 文件。",
        epilog="示例: python docx_2_xlsx.py \"C:\\Users\\YourUser\\Documents\\My Report.docx\""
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

    # 构建含时间戳的输出文件名
    base_name = os.path.basename(input_path)
    file_name_without_ext = os.path.splitext(base_name)[0]
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"{file_name_without_ext}_{timestamp}.xlsx"
    output_path = os.path.join(os.path.dirname(input_path), output_filename)

    doc_to_excel(input_path, output_path)

if __name__ == '__main__':
    main()
