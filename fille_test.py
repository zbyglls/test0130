import os
import json
import httpx
import logging
import openpyxl
from itertools import zip_longest
from openpyxl.styles import PatternFill

logger = logging.getLogger(__name__)
logger.setLevel(logging.INFO)
console_handler = logging.StreamHandler()
console_handler.setLevel(logging.INFO)
formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
console_handler.setFormatter(formatter)
logger.addHandler(console_handler)


def get_result(url, scene_id, filepath, filename):
    data = {'scene_id': scene_id, 'file': filepath}
    response = None
    try:
        with httpx.Client(timeout=60) as client:
            response = client.post(url, json=data)
            logger.info(f"Requesting with file {filepath} Response status code: {response.status_code}")
            response.raise_for_status()
            result_data = response.json()
            res_data = result_data.get('data', {}).get('result', {})
            res_data = {k: v for k, v in res_data.items()}
            logger.info(f"{filepath} completed")
            return {filename: [res_data]}
    except httpx.HTTPStatusError:
        status_code = response.status_code if response else "Unknown"
        logger.error(f"{filepath} failed with status code {status_code}")
        return {filename: [{}]}


def get_file(filepath):
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"Filepath not found: {filepath}")
    if not os.path.isdir(filepath):
        raise NotADirectoryError(f"Not a directory: {filepath}")
    file_paths = []
    for root, _, files in os.walk(filepath):
        for file in files:
            file_paths.append(os.path.join(root, file))
    logger.info(f"Total files found: {len(file_paths)}")
    return file_paths


def get_answer(answer_filename, result_filename):
    with open(answer_filename, 'r', encoding='utf-8') as f:
        data = json.loads(f.read())
        for _ in data:
            if result_filename in _.keys():
                return _
        logger.error(f"{result_filename} not found in {answer_filename}")
        return {result_filename: [{}]}


def compare_result(answers, results):
    row_list = []
    rows = []
    answer_key = []
    if not isinstance(answers, dict) or len(answers) == 0:
        return row_list, rows, answer_key
    filename = list(answers.keys())[0]
    # answers: {filename: [{"序号"：{字段字典}}]}
    # results: {filename: [{"序号"：{字段字典}}]}/{filename: [{}]}
    # 第一层：取文件名对应的值 → [{"0":{...}}, {"1":{...}}]
    for answer, result in zip_longest(answers.values(), results.values(), fillvalue=[]):
        # 第二层：遍历列表中的每个序号项 → {"0":{...}} / {"1":{...}}
        for ans, res in zip_longest(answer, result, fillvalue={}): 
            # 第三层：取序号对应的字段字典 → {...}
            an = next(iter(ans.values()), {}) if isinstance(ans, dict) else {}
            re = next(iter(res.values()), {}) if isinstance(res, dict) else {}
            if not answer_key:
                if an:
                    answer_key = [k for k in an.keys()]
                else:
                    continue
            column_list = []
            column = 0
            row = []
            row.append(filename)
            for _ in answer_key:
                column += 2
                row.append(an.get(_, None))
                row.append(re.get(_, None))
                if an.get(_, None) != re.get(_, None):
                    if re.get(_, None) is None:
                        column_list.append((column, 0))
                    elif re.get(_, None) == "":
                        column_list.append((column, 1))
                    elif an.get(_, None) is None:
                        column_list.append((column, 2))
                    else:
                        column_list.append((column, 3))
            row_list.append((filename, column_list))
            rows.append(row)
    return row_list, rows, answer_key


def write_excel(filename, rows, start_row):
    wb = openpyxl.load_workbook(filename)
    ws = wb.active
    for idx, row_data in enumerate(rows, start=start_row):
        for col_num, value in enumerate(row_data, start=1):
            ws.cell(row=idx, column=col_num, value=value)
    wb.save(filename)
    wb.close()


def set_color(filename, row_list, start_row):
    wb = openpyxl.load_workbook(filename)
    ws = wb.active
    red_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
    orange_fill = PatternFill(start_color='FFA500', end_color='FFA500', fill_type='solid')
    blue_fill = PatternFill(start_color='0000FF', end_color='0000FF', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    
    for idx, (_, column_list) in enumerate(row_list, start=start_row):
        for col_item in column_list:
            col_num, diff_type = col_item
            if diff_type == 0:
                ws.cell(row=idx, column=col_num).fill = red_fill
            elif diff_type == 1:
                ws.cell(row=idx, column=col_num).fill = orange_fill
            elif diff_type == 2:
                ws.cell(row=idx, column=col_num).fill = blue_fill
            elif diff_type == 3:
                ws.cell(row=idx, column=col_num).fill = yellow_fill
    wb.save(filename)
    wb.close()


def write_title(filename, answer_key):
    if os.path.exists(filename):
        wb = openpyxl.load_workbook(filename)
    else:
        wb = openpyxl.Workbook()
    ws = wb.active
    start_col = 2
    sub_titles=["标注答案", "识别结果"]
    ws.cell(row=1, column=1, value="文件名")
    for title in answer_key:
        end_col = start_col + 1
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        ws.cell(row=1, column=start_col, value=title)
        start_col = end_col + 1
    start_col = 2
    ws.cell(row=2, column=1, value="")
    for _ in answer_key:
        ws.cell(row=2, column=start_col, value=sub_titles[0])
        ws.cell(row=2, column=start_col + 1, value=sub_titles[1])
        start_col += 2
    wb.save(filename)
    wb.close()


def cal_element(file_num, element_num, error_list, filename):
    # error_list [(filename, [(column, diff_type)])]
    total_element = file_num * element_num
    error_element = 0
    for row_list in error_list:
        for col_list in row_list[1]:
            error_element += len(col_list)
    row_dict = {}
    for row_list in error_list:
        if not row_list[1]:
            row_dict[row_list[0]] = row_list[1]
    correct_file = file_num - len(row_dict)
    wb = openpyxl.load_workbook(filename)
    ws = wb.active
    ws.cell(row=1, column=1, value=f"字段准确率: {(total_element - error_element) / total_element * 100}%")
    ws.cell(row=2, column=1, value=f"文件准确率: {correct_file / file_num * 100}%")
    wb.save(filename)
    wb.close()



def main(url, scene_id, filepath, report_filename, answer_filename):
    file_paths = get_file(filepath)
    file_num = len(file_paths)
    start_row = 3
    element_num = 0
    error_list = []
    for file in file_paths:
        row_list, rows, answer_key = [], [], []
        basename = os.path.basename(file)
        result = get_result(url, scene_id, file, basename)
        answer = get_answer(answer_filename, basename)
        row_list, rows, answer_key = compare_result(answer, result)
        error_list.append(row_list)
        row_list = [item[1] for sublist in row_list for item in sublist]
        if start_row == 3:
            write_title(report_filename, answer_key)
            start_row += 2
            element_num = len(answer_key)
        write_excel(report_filename, rows, start_row)
        set_color(report_filename, row_list, start_row)
        start_row += len(rows)
        logger.info(f"{basename} completed")
    cal_element(file_num, element_num, error_list, report_filename)
        

if __name__ == '__main__':
    scene_id = ''
    filepath = r''
    report_dir = ".\\report"
    if not os.path.exists(report_dir):
        os.makedirs(report_dir)
    report_filename = os.path.join(report_dir, f"{filepath.split('\\')[-1]}.xlsx")
    answer_filename = r''
    url = "http://127.0.0.1:3001/api/model/predict"
    main(url, scene_id, filepath, report_filename, answer_filename)
    logger.info(f"{report_filename} completed")
