

import pdfplumber
from openpyxl import Workbook
import os
from collections import defaultdict

def get_font_styles(pdf_path):
    """从PDF中提取所有唯一的字体大小和名称组合。"""
    styles = defaultdict(int)
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(use_text_flow=True)
            for word in words:
                if 'size' in word and 'fontname' in word:
                    key = (round(word['size']), word['fontname'])
                    styles[key] += 1
    # 按字体大小降序排序
    sorted_styles = sorted(styles.keys(), key=lambda x: x[0], reverse=True)
    return sorted_styles

def classify_text(pdf_path, style_map):
    """根据字体样式对PDF文本进行分类。"""
    classified_data = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages):
            lines = []
            words = page.extract_words(use_text_flow=True, x_tolerance=2, y_tolerance=2)
            
            # 按行组织单词
            if not words:
                continue

            line_words = []
            current_top = words[0]['top']
            for word in words:
                if abs(word['top'] - current_top) > 2: # 新行阈值
                    lines.append(line_words)
                    line_words = []
                    current_top = word['top']
                line_words.append(word)
            lines.append(line_words)

            for line in lines:
                if not line:
                    continue
                
                line_text = " ".join(w['text'] for w in line)
                # 使用行中第一个单词的样式作为代表
                if 'size' in line[0] and 'fontname' in line[0]:
                    font_size = round(line[0]['size'])
                    font_name = line[0]['fontname']
                    style_key = (font_size, font_name)

                    level = style_map.get(style_key, len(style_map)) # 默认为最低级别（正文）
                    classified_data.append({'level': level, 'text': line_text, 'page': page_num + 1})
                else:
                    # 如果没有样式信息，作为正文处理
                    classified_data.append({'level': len(style_map), 'text': line_text, 'page': page_num + 1})
                
    return classified_data

def write_to_excel(data, output_path):
    """将分类后的数据写入Excel文件。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "PDF Content"

    # 写入表头
    headers = ["一级标题", "二级标题", "三级标题", "四级标题", "正文"]
    ws.append(headers)

    # 初始化当前各级标题
    current_headings = [""] * 4

    for item in data:
        level = item['level']
        text = item['text']

        row = [""] * 5

        if 1 <= level <= 4:
            # 更新当前标题，并清空所有下级标题
            current_headings[level - 1] = text
            for i in range(level, 4):
                current_headings[i] = ""
            
            # 将当前标题路径写入行
            for i in range(level):
                row[i] = current_headings[i]
        else:
            # 如果是正文，则填充当前所有级别的标题和正文内容
            for i in range(4):
                row[i] = current_headings[i]
            row[4] = text
        
        ws.append(row)

    wb.save(output_path)

def pdf_to_excel(pdf_path, output_path):
    """主函数，执行PDF到Excel的转换。"""
    if not os.path.exists(pdf_path):
        print(f"错误：文件 '{pdf_path}' 未找到。")
        return

    print("正在分析PDF字体样式...")
    # 获取并映射字体样式到标题级别
    # 我们假设前4个最独特的、最大的字体样式是标题
    font_styles = get_font_styles(pdf_path)
    style_map = {style: i + 1 for i, style in enumerate(font_styles[:4])}
    
    print("样式映射完成：")
    for style, level in style_map.items():
        print(f"  级别 {level}: 字号={style[0]}, 字体='{style[1]}'")


    print("\n正在提取和分类文本...")
    classified_data = classify_text(pdf_path, style_map)

    print("正在将数据写入Excel...")
    write_to_excel(classified_data, output_path)

    print(f"\n转换完成！文件已保存至 '{output_path}'")

if __name__ == '__main__':
    pdf_input = 'ADS800A_series_quick_guide.pdf'
    excel_output = 'ADS800A_series_quick_guide.xlsx'
    pdf_to_excel(pdf_input, excel_output)

