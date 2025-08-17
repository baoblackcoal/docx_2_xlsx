
import os
import sys
from typing import List, Tuple

from openpyxl import Workbook, load_workbook


EXPECTED_HEADER_QUESTION = "问题"
EXPECTED_HEADER_ANSWER = "答案"


def is_file(path: str) -> bool:
    return os.path.isfile(path)


def get_folder_path_and_name(file_path: str) -> Tuple[str, str]:
    folder_path = os.path.dirname(os.path.abspath(file_path))
    # 去掉可能存在的末尾分隔符后获取文件夹名
    normalized = folder_path.rstrip("/\\")
    folder_name = os.path.basename(normalized)
    return folder_path, folder_name


def find_qa_files(folder_path: str) -> List[str]:
    qa_files: List[str] = []
    try:
        for entry in os.listdir(folder_path):
            if entry.lower().endswith("_qa.xlsx"):
                qa_files.append(os.path.join(folder_path, entry))
    except Exception as exc:
        print(f"读取文件夹失败: {exc}")
        sys.exit(1)

    qa_files.sort(key=lambda p: os.path.basename(p).lower())
    return qa_files


def validate_header(xlsx_path: str) -> bool:
    try:
        wb = load_workbook(filename=xlsx_path, data_only=True, read_only=True)
        ws = wb.worksheets[0]
        header_q = ws.cell(row=1, column=1).value
        header_a = ws.cell(row=1, column=2).value
        wb.close()
    except Exception as exc:
        print(f"无法读取文件 '{xlsx_path}': {exc}")
        return False

    header_q_str = str(header_q).strip() if header_q is not None else ""
    header_a_str = str(header_a).strip() if header_a is not None else ""

    if header_q_str != EXPECTED_HEADER_QUESTION or header_a_str != EXPECTED_HEADER_ANSWER:
        print(
            f"表头不符合要求: {xlsx_path} (A1='{header_q_str}', B1='{header_a_str}')，应为(A1='{EXPECTED_HEADER_QUESTION}', B1='{EXPECTED_HEADER_ANSWER}')"
        )
        return False
    return True


def is_empty_qa_row(values: Tuple[object, object]) -> bool:
    q, a = values
    q_empty = (q is None) or (isinstance(q, str) and q.strip() == "")
    a_empty = (a is None) or (isinstance(a, str) and a.strip() == "")
    return q_empty and a_empty


def merge_qa_files(qa_files: List[str], output_path: str) -> int:
    wb_out = Workbook()
    ws_out = wb_out.active
    # 写表头
    ws_out.cell(row=1, column=1, value=EXPECTED_HEADER_QUESTION)
    ws_out.cell(row=1, column=2, value=EXPECTED_HEADER_ANSWER)

    total_rows_written = 0
    next_row = 2

    for xlsx_path in qa_files:
        try:
            wb_in = load_workbook(filename=xlsx_path, data_only=True, read_only=True)
            ws_in = wb_in.worksheets[0]

            for row_values in ws_in.iter_rows(
                min_row=2, max_row=ws_in.max_row, min_col=1, max_col=2, values_only=True
            ):
                values = (row_values[0], row_values[1])
                if is_empty_qa_row(values):
                    continue
                ws_out.cell(row=next_row, column=1, value=values[0])
                ws_out.cell(row=next_row, column=2, value=values[1])
                next_row += 1
                total_rows_written += 1
        except Exception as exc:
            print(f"合并文件 '{xlsx_path}' 失败: {exc}")
            wb_in.close() if 'wb_in' in locals() else None
            wb_out.close()
            sys.exit(1)
        finally:
            try:
                wb_in.close()
            except Exception:
                pass

    try:
        wb_out.save(output_path)
        wb_out.close()
    except Exception as exc:
        print(f"保存输出文件失败: {exc}")
        sys.exit(1)

    return total_rows_written


def main() -> None:
    if len(sys.argv) != 2:
        print("用法: python qa_merger.py <输入文件路径>")
        sys.exit(1)

    input_path = sys.argv[1]

    if not os.path.isdir(input_path):
        print("错误: 输入参数不是文件夹，请提供一个文件夹路径。")
        sys.exit(1)

    folder_path = input_path
    folder_name = os.path.basename(os.path.normpath(folder_path))

    qa_files = find_qa_files(folder_path)
    if not qa_files:
        print("错误: 未在该文件夹下找到任何以 '_qa.xlsx' 结尾的文件。")
        sys.exit(1)

    print("发现以下 _qa.xlsx 文件：")
    for idx, f in enumerate(qa_files, start=1):
        print(f"  {idx}. {f}")

    # 校验所有文件表头
    for xlsx_path in qa_files:
        if not validate_header(xlsx_path):
            print("错误: 存在表头不符合要求的文件，合并中止。")
            sys.exit(1)

    output_path = os.path.join(folder_path, f"{folder_name}.xlsx")

    total_rows = merge_qa_files(qa_files, output_path)

    print(
        f"合并成功: 已将 {len(qa_files)} 个文件的内容合并到 '{output_path}'，共写入 {total_rows} 行数据（不含表头）。"
    )


if __name__ == "__main__":
    main()