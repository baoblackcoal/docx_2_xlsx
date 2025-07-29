import os
import sys
import argparse
from datetime import datetime
from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.table import Table
from docx.text.paragraph import Paragraph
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
    return ILLEGAL_CHARACTERS_RE.sub(r'', str(text))

def table_to_text(table):
    """将表格对象转换为格式化的纯文本字符串。"""
    table_text = ""
    for row in table.rows:
        row_texts = [clean_text(cell.text).replace('\n', ' ').strip() for cell in row.cells]
        table_text += "\t|\t".join(row_texts) + "\n"
    return f"\n--- 表格开始 ---\n{table_text}--- 表格结束 ---\n"

def iter_block_items(parent):
    """
    生成器，用于按顺序遍历文档中的段落和表格。
    """
    if isinstance(parent, DocumentObject):
        parent_elm = parent.element.body
    elif isinstance(parent, Table._Cell):
        parent_elm = parent._tc
    else:
        raise ValueError("Unsupported parent type")

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)

def doc_to_excel(doc_path, output_path):
    """
    将指定的 .docx 文件转换为 .xlsx 文件，按顺序处理段落和表格，
    并将每个标题（及其下的所有内容）在Excel中合并为一行。
    """
    try:
        document = Document(doc_path)
        wb = Workbook()
        ws = wb.active
        ws.title = "内容提取"
        ws.append(["一级标题", "二级标题", "三级标题", "四级标题", "五级标题", "正文"])

        output_rows = []
        content_buffer = []
        current_headings = [""] * 5

        def flush_buffer_to_rows():
            """将缓冲区中的正文内容附加到最后一个标题行。"""
            if content_buffer:
                full_content = "".join(content_buffer).strip()
                if full_content and output_rows:
                    output_rows[-1][5] = (output_rows[-1][5] + "\n" + full_content).strip()
                content_buffer.clear()

        for block in iter_block_items(document):
            if isinstance(block, Paragraph):
                # 忽略空段落
                if not block.text.strip():
                    continue
                
                level = get_heading_level(block)

                if level > 0: # 这是一个标题
                    flush_buffer_to_rows()
                    current_headings[level - 1] = clean_text(block.text.strip())
                    for i in range(level, 5):
                        current_headings[i] = ""
                    output_rows.append(current_headings + [""])
                elif level == 0: # 这是一个正文段落
                    content_buffer.append(clean_text(block.text) + "\n")

            elif isinstance(block, Table):
                content_buffer.append(table_to_text(block))

        flush_buffer_to_rows()

        # 移除没有正文的空标题行
        final_rows = [row for row in output_rows if row[5].strip()]
        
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

def main():
    """主函数，用于解析命令行参数并调用转换函数。"""
    parser = argparse.ArgumentParser(
        description="将 Word (.docx) 文件内容按标题层级转换为 Excel (.xlsx) 文件。",
        epilog="示例: python docx_2_xlsx.py \"C:\\Path\\To\\Your Document.docx\""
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

    base_name = os.path.basename(input_path)
    file_name_without_ext = os.path.splitext(base_name)[0]
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"{file_name_without_ext}_{timestamp}.xlsx"
    output_path = os.path.join(os.path.dirname(input_path), output_filename)

    doc_to_excel(input_path, output_path)

if __name__ == '__main__':
    main()