
import os
import sys
import argparse
from docx import Document
from openpyxl import Workbook

def get_heading_level(paragraph):
    """根据段落样式名称返回标题级别（1-4），正文返回0，其他返回-1。"""
    style_name = paragraph.style.name
    if style_name.startswith('Heading '):
        try:
            return int(style_name.split(' ')[1])
        except (ValueError, IndexError):
            return -1 # 无法解析的标题样式
    elif style_name == 'Normal' or style_name == 'Body Text':
        return 0 # 正文
    return -1 # 其他忽略的样式

def doc_to_excel(doc_path, output_path):
    """
    将指定的 .docx 文件转换为 .xlsx 文件，
    根据标题层级和正文进行组织。
    """
    try:
        document = Document(doc_path)
        wb = Workbook()
        ws = wb.active
        ws.title = "内容提取"

        # 写入表头
        headers = ["一级标题", "二级标题", "三级标题", "四级标题", "正文"]
        ws.append(headers)

        current_headings = [""] * 4 # 用于存储当前各级标题

        for para in document.paragraphs:
            # 跳过空段落
            if not para.text.strip():
                continue

            level = get_heading_level(para)

            if level > 0 and level <= 4:
                # 更新当前标题，并清空所有下级标题
                current_headings[level - 1] = para.text.strip()
                for i in range(level, 4):
                    current_headings[i] = ""
            elif level == 0:
                # 如果是正文，则写入一行数据
                row = current_headings + [para.text.strip()]
                ws.append(row)
        
        wb.save(output_path)
        print(f"文件转换成功！已保存至: '{output_path}'")

    except FileNotFoundError:
        print(f"错误：文件未找到 '{doc_path}'", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        # 处理其他潜在错误，如权限问题或文件损坏
        print(f"处理文件时发生错误: {e}", file=sys.stderr)
        sys.exit(1)


def main():
    """主函数，直接处理指定的文件。"""
    input_path = r'd:\source\owonai\pdf_2_excel\7007010100138 FDS4000&3000 系列快速指南_V1.0.6(2024.03.18).docx'
    
    # 基本的文件验证
    if not input_path.lower().endswith(('.docx')):
        print("错误：仅支持 .docx 文件。python-docx 库无法读取旧的 .doc 格式。", file=sys.stderr)
        sys.exit(1)

    if not os.path.exists(input_path):
        print(f"错误：文件未找到 '{input_path}'", file=sys.stderr)
        sys.exit(1)

    # 构建输出文件名
    base_name = os.path.basename(input_path)
    file_name_without_ext = os.path.splitext(base_name)[0]
    output_path = os.path.join(os.path.dirname(input_path), f"{file_name_without_ext}.xlsx")

    doc_to_excel(input_path, output_path)


if __name__ == '__main__':
    main()
