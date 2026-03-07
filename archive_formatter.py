#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
期末归档材料自动整改工具 - 核心处理引擎
将旧格式过程性考核 + 支撑材料 合并整改为新模板格式
"""

import xlrd
import xlwt
import openpyxl
import os
import re
import argparse
import copy


# ============================================================
# 模板列宽定义（从模板文件中提取）
# ============================================================

# 过程性考核 sheet 列宽（xlrd 单位，256 = 1 字符宽）
ASSESSMENT_COL_WIDTHS = {
    0: 1056, 1: 3072, 2: 1888, 3: 1184, 4: 5856,
    5: 960, 6: 960, 7: 1152, 8: 1152, 9: 1152,
    10: 1152, 11: 1344, 12: 1344, 13: 1344, 14: 1152,
    15: 2048, 16: 2208, 17: 2080, 18: 2112, 19: 2464, 20: 2176,
}

# 支撑材料基础列宽（前5列通用：序号/学号/姓名/性别/班级）
SUPPORT_BASE_COL_WIDTHS = {
    0: 1600, 1: 3200, 2: 2560, 3: 1504, 4: 6336,
}
# 支撑材料分项列默认宽度
SUPPORT_ITEM_COL_WIDTH = 2304
# 支撑材料总分列宽度
SUPPORT_TOTAL_COL_WIDTH = 2688

# 支撑材料标题映射：旧名 → 新标题
SUPPORT_TITLE_MAP = {
    '线上学习成绩': '在线学习成绩统计',
    '课堂表现成绩': '课堂表现成绩统计',
    '作业成绩': '平时作业成绩统计',
    '上机实训成绩': '上机实训成绩统计',
    '随堂测验成绩': '随堂测验成绩统计',
}

# 每页固定学生行数
STUDENTS_PER_PAGE = 21


# ============================================================
# 样式定义（按模板要求）
# ============================================================

def create_styles():
    """创建所有需要的 xlwt 样式"""
    styles = {}

    # --- 过程性考核 sheet 样式 ---

    # 标题：SimSun 21pt
    title_font = xlwt.Font()
    title_font.name = 'SimSun'
    title_font.height = 21 * 20  # twips
    title_style = xlwt.XFStyle()
    title_style.font = title_font
    title_style.alignment = xlwt.Alignment()
    title_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    title_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    styles['title'] = title_style

    # 副标题 / 普通信息行：SimSun 9pt
    info_font = xlwt.Font()
    info_font.name = 'SimSun'
    info_font.height = 9 * 20
    info_style = xlwt.XFStyle()
    info_style.font = info_font
    info_style.alignment = xlwt.Alignment()
    info_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    styles['info'] = info_style

    # 副标题居中（学期行）：SimSun 9pt + 居中
    info_center_style = xlwt.XFStyle()
    info_center_style.font = info_font
    info_center_style.alignment = xlwt.Alignment()
    info_center_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    info_center_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    styles['info_center'] = info_center_style

    # 表头：SimSun 9pt + 边框 + 居中
    header_font = xlwt.Font()
    header_font.name = 'SimSun'
    header_font.height = 9 * 20
    header_style = xlwt.XFStyle()
    header_style.font = header_font
    header_style.alignment = xlwt.Alignment()
    header_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    header_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    header_style.alignment.wrap = xlwt.Alignment.WRAP_AT_RIGHT
    borders = xlwt.Borders()
    borders.left = xlwt.Borders.THIN
    borders.right = xlwt.Borders.THIN
    borders.top = xlwt.Borders.THIN
    borders.bottom = xlwt.Borders.THIN
    header_style.borders = borders
    styles['header'] = header_style

    # 数据单元格：SimSun 8pt + 边框 + 居中
    data_font = xlwt.Font()
    data_font.name = 'SimSun'
    data_font.height = 8 * 20
    data_style = xlwt.XFStyle()
    data_style.font = data_font
    data_style.alignment = xlwt.Alignment()
    data_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    data_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    data_style.borders = borders
    styles['data'] = data_style

    # 数据单元格（数字，2位小数）
    data_num_style = xlwt.XFStyle()
    data_num_style.font = data_font
    data_num_style.alignment = data_style.alignment
    data_num_style.borders = borders
    data_num_style.num_format_str = '0.00'
    styles['data_num'] = data_num_style

    # 备注：SimSun 8pt，无边框，左对齐
    note_font = xlwt.Font()
    note_font.name = 'SimSun'
    note_font.height = 8 * 20
    note_style = xlwt.XFStyle()
    note_style.font = note_font
    note_style.alignment = xlwt.Alignment()
    note_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    note_style.alignment.wrap = xlwt.Alignment.WRAP_AT_RIGHT
    styles['note'] = note_style

    # --- 支撑材料 sheet 样式 ---

    # 支撑材料标题：黑体 14pt 加粗
    sup_title_font = xlwt.Font()
    sup_title_font.name = '黑体'
    sup_title_font.height = 14 * 20
    sup_title_font.bold = True
    sup_title_style = xlwt.XFStyle()
    sup_title_style.font = sup_title_font
    sup_title_style.alignment = xlwt.Alignment()
    sup_title_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    sup_title_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    styles['sup_title'] = sup_title_style

    # 支撑材料副标题（课程信息）：黑体 9pt
    sup_info_font = xlwt.Font()
    sup_info_font.name = '黑体'
    sup_info_font.height = 9 * 20
    sup_info_style = xlwt.XFStyle()
    sup_info_style.font = sup_info_font
    sup_info_style.alignment = xlwt.Alignment()
    sup_info_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    styles['sup_info'] = sup_info_style

    # 支撑材料表头：黑体 9pt 加粗 + 边框
    sup_header_font = xlwt.Font()
    sup_header_font.name = '黑体'
    sup_header_font.height = 9 * 20
    sup_header_font.bold = True
    sup_header_style = xlwt.XFStyle()
    sup_header_style.font = sup_header_font
    sup_header_style.alignment = xlwt.Alignment()
    sup_header_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    sup_header_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    sup_header_style.borders = borders
    styles['sup_header'] = sup_header_style

    # 支撑材料数据：黑体 9pt + 边框
    sup_data_font = xlwt.Font()
    sup_data_font.name = '黑体'
    sup_data_font.height = 9 * 20
    sup_data_style = xlwt.XFStyle()
    sup_data_style.font = sup_data_font
    sup_data_style.alignment = xlwt.Alignment()
    sup_data_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    sup_data_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    sup_data_style.borders = borders
    styles['sup_data'] = sup_data_style

    # 支撑材料备注：黑体 9pt，无边框
    sup_note_font = xlwt.Font()
    sup_note_font.name = '黑体'
    sup_note_font.height = 9 * 20
    sup_note_style = xlwt.XFStyle()
    sup_note_style.font = sup_note_font
    sup_note_style.alignment = xlwt.Alignment()
    sup_note_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    sup_note_style.alignment.wrap = xlwt.Alignment.WRAP_AT_RIGHT
    styles['sup_note'] = sup_note_style

    return styles


# ============================================================
# 出勤符号标准化
# ============================================================

ATTENDANCE_MAP_DEFAULT = {
    '病假': '○',   # 空心圆
    '事假': '△',
    '公假': '√',   # 公假按出勤处理
}


def standardize_attendance(val, att_map=None):
    """将中文出勤描述标准化为符号"""
    if att_map is None:
        att_map = ATTENDANCE_MAP_DEFAULT
    if isinstance(val, str):
        val = val.strip()
        if val in att_map:
            return att_map[val]
    return val


def _format_date(val, fmt='MM.dd'):
    """将日期字符串转为指定格式"""
    # 先统一分隔符为 .
    normalized = val.replace('/', '.').replace('-', '.')
    parts = normalized.split('.')
    if len(parts) == 2:
        mm, dd = parts
        if fmt == 'M.d':
            return f'{int(mm)}.{int(dd)}'
        sep = '.' if 'MM.dd' in fmt else ('/' if '/' in fmt else '-')
        return f'{mm.zfill(2)}{sep}{dd.zfill(2)}'
    return val


# ============================================================
# 过程性考核解析
# ============================================================

def parse_assessment(filepath, att_map=None, date_fmt='MM.dd'):
    """
    解析旧过程性考核 .xls 文件
    返回：包含所有页面数据的列表
    date_fmt: 日期格式 'MM.dd' / 'MM/dd' / 'MM-dd' / 'M.d'
    """
    if att_map is None:
        att_map = ATTENDANCE_MAP_DEFAULT
    wb = xlrd.open_workbook(filepath, formatting_info=True)
    sheet = wb.sheet_by_index(0)

    pages = []
    current_page = None
    r = 0

    while r < sheet.nrows:
        cell_val = sheet.cell(r, 0).value

        # 检测新页面标题
        if isinstance(cell_val, str) and '过程性考核成绩登记册' in cell_val:
            if current_page is not None:
                pages.append(current_page)
            current_page = {
                'title': cell_val,
                'semester': '',
                'department_info': '',
                'teacher_info': '',
                'schedule_info': '',
                'header_labels': [],  # 分项名称列表
                'date_labels': [],    # 日期列表
                'students': [],
                'notes': [],
                'course_name': '',
                'course_code': '',
                'teacher_name': '',
                'class_name': '',
                'credits': '',
                'hours': '',
            }
            r += 1
            continue

        if current_page is None:
            r += 1
            continue

        # 学期行
        if isinstance(cell_val, str) and '学期' in cell_val and '学年' in cell_val:
            current_page['semester'] = cell_val
            r += 1
            continue

        # 开课部门行
        if isinstance(cell_val, str) and '开课部门' in cell_val:
            # 拼接此行所有非空内容
            row_parts = []
            for c in range(sheet.ncols):
                v = sheet.cell(r, c).value
                if v != '':
                    row_parts.append((c, str(v)))
            current_page['department_info'] = row_parts

            # 提取课程名和班级
            for c, v in row_parts:
                if '课程：' in v or '课程:' in v:
                    current_page['course_name'] = v
                    # 提取课程编号
                    m = re.search(r'\[(\d+)\](.+)', v.split('：')[-1].split(':')[-1])
                    if m:
                        current_page['course_code'] = m.group(1)
                        current_page['course_name_clean'] = m.group(2).strip()
                if '学分' in v:
                    m = re.search(r'(\d+)', v)
                    if m:
                        current_page['credits'] = m.group(1)
                if '班级' in v:
                    current_page['class_name'] = v
            r += 1
            continue

        # 任课教师行
        if isinstance(cell_val, str) and '任课教师' in cell_val:
            row_parts = []
            for c in range(sheet.ncols):
                v = sheet.cell(r, c).value
                if v != '':
                    row_parts.append((c, str(v)))
            current_page['teacher_info'] = row_parts
            for c, v in row_parts:
                if '任课教师' in v:
                    current_page['teacher_name'] = v
                if '学时' in v:
                    m = re.search(r'(\d+)', v)
                    if m:
                        current_page['hours'] = m.group(1)
            r += 1
            continue

        # 上课时间行
        if isinstance(cell_val, str) and '上课时间' in cell_val:
            row_parts = []
            for c in range(sheet.ncols):
                v = sheet.cell(r, c).value
                if v != '':
                    row_parts.append((c, str(v)))
            current_page['schedule_info'] = row_parts
            r += 1
            continue

        # 表头行（序号、学号、姓名...）
        if isinstance(cell_val, str) and cell_val == '序号':
            headers = []
            for c in range(sheet.ncols):
                v = sheet.cell(r, c).value
                if v != '':
                    headers.append((c, str(v)))
            current_page['header_labels'] = headers

            # 动态检测分项成绩的起始列
            # 找到 '日期' 列之后的第一个分项列
            score_start = None
            for c, v in headers:
                if c >= 5 and v not in ('序号', '学号', '姓名', '性别', '班级', '日期'):
                    score_start = c
                    break
            if score_start is None:
                score_start = 15  # fallback
            current_page['score_start_col'] = score_start
            current_page['num_attendance_cols'] = score_start - 5  # C5 到 score_start-1

            # 下一行是日期行
            r += 1
            if r < sheet.nrows:
                dates = []
                for c in range(5, score_start):
                    v = sheet.cell(r, c).value
                    if v != '':
                        # 统一日期格式
                        v = _format_date(str(v), date_fmt)
                        dates.append((c, v))
                current_page['date_labels'] = dates

            r += 1
            continue

        # 备注行
        if r < sheet.nrows:
            is_note = False
            for c in range(min(2, sheet.ncols)):
                v = sheet.cell(r, c).value
                if isinstance(v, str) and '备注' in v:
                    is_note = True
                    break
            if is_note:
                # 收集备注行，但不要越过下一页的标题
                while r < sheet.nrows:
                    # Check if this row is a new page title
                    first_val = sheet.cell(r, 0).value
                    if isinstance(first_val, str) and '过程性考核成绩登记册' in first_val:
                        break  # Stop, let the outer loop handle this
                    note_val = ''
                    for c2 in range(sheet.ncols):
                        v2 = sheet.cell(r, c2).value
                        if v2 != '':
                            note_val = str(v2)
                            break
                    if note_val:
                        current_page['notes'].append(note_val)
                        r += 1
                    else:
                        r += 1  # Skip empty rows within notes section
                continue  # Don't increment r again

        # 学生数据行（序号是数字）
        try:
            seq = int(float(cell_val)) if cell_val != '' else None
        except (ValueError, TypeError):
            seq = None

        if seq is not None:
            student = {'seq': seq}
            student['id'] = str(sheet.cell(r, 1).value)
            if '.' in student['id']:
                student['id'] = student['id'].split('.')[0]
            student['name'] = sheet.cell(r, 2).value
            student['gender'] = sheet.cell(r, 3).value
            student['class'] = sheet.cell(r, 4).value

            # 动态出勤列：C5 到 score_start_col-1
            score_start = current_page.get('score_start_col', 15)
            attendance = []
            for c in range(5, score_start):
                v = sheet.cell(r, c).value
                attendance.append(standardize_attendance(v, att_map))
            student['attendance'] = attendance

            # 分项成绩列：score_start_col 到最后
            scores = []
            for c in range(score_start, sheet.ncols):
                v = sheet.cell(r, c).value
                if v != '':
                    scores.append(v)
            student['scores'] = scores

            current_page['students'].append(student)

        r += 1

    if current_page is not None:
        pages.append(current_page)

    return pages


# ============================================================
# 过程性考核写入
# ============================================================

def write_assessment_sheet(ws, pages, styles, decimal_places=2, decimal_map=None):
    """将解析后的过程性考核数据写入 xlwt sheet
    decimal_map: dict mapping score item index (0-based) to decimal places
                 e.g. {0: 2, 1: 0, 2: 2, ...}
    """

    row = 0
    num_format = f'0.{"0" * decimal_places}'
    page_breaks = []  # 收集分页符位置

    # 创建带小数格式的样式
    data_num_style = xlwt.XFStyle()
    data_num_style.font = styles['data'].font
    data_num_style.alignment = styles['data'].alignment
    data_num_style.borders = styles['data'].borders
    data_num_style.num_format_str = num_format

    for page_idx, page in enumerate(pages):
        page_start_row = row
        num_students = len(page['students'])

        # 计算动态列数
        num_att_cols = page.get('num_attendance_cols', 10)
        score_start = page.get('score_start_col', 15)
        # 从表头确定总列数（更可靠，不依赖学生数据）
        header_max_col = max(c for c, v in page['header_labels']) + 1 if page['header_labels'] else score_start + 1
        num_score_cols_from_data = len(page['students'][0]['scores']) if page['students'] and page['students'][0]['scores'] else 0
        num_score_cols_from_header = header_max_col - score_start
        num_score_cols = max(num_score_cols_from_data, num_score_cols_from_header)
        total_cols = score_start + num_score_cols

        # 设置列宽（按模板，动态调整）
        for col in range(total_cols):
            if col in ASSESSMENT_COL_WIDTHS:
                ws.col(col).width = ASSESSMENT_COL_WIDTHS[col]
            elif col < 5:
                ws.col(col).width = ASSESSMENT_COL_WIDTHS.get(col, 2560)
            elif col < score_start:  # 出勤列
                ws.col(col).width = 960
            else:  # 分项列
                ws.col(col).width = 2176

        # R0: 标题
        ws.write_merge(row, row, 0, total_cols - 1, page['title'], styles['title'])
        ws.row(row).height_mismatch = True
        ws.row(row).height = 649
        row += 1

        # R1: 学期（居中）
        ws.write_merge(row, row, 0, total_cols - 1, page['semester'], styles['info_center'])
        row += 1

        # R2: 开课信息（无空行）
        if page['department_info']:
            ws.write_merge(row, row, 0, 3, page['department_info'][0][1] if page['department_info'] else '', styles['info'])
            if len(page['department_info']) > 1:
                ws.write_merge(row, row, 4, 12, page['department_info'][1][1], styles['info'])
            if len(page['department_info']) > 2:
                ws.write_merge(row, row, 13, total_cols - 1, '  '.join([v for c, v in page['department_info'][2:]]), styles['info'])
        row += 1

        # R4: 教师信息
        if page['teacher_info']:
            ws.write_merge(row, row, 0, 7, page['teacher_info'][0][1] if page['teacher_info'] else '', styles['info'])
            if len(page['teacher_info']) > 1:
                ws.write_merge(row, row, 8, 14, page['teacher_info'][1][1], styles['info'])
            if len(page['teacher_info']) > 2:
                ws.write_merge(row, row, 15, total_cols - 1, '  '.join([v for c, v in page['teacher_info'][2:]]), styles['info'])
        row += 1

        # R5: 上课时间
        if page['schedule_info']:
            ws.write_merge(row, row, 0, 13, page['schedule_info'][0][1] if page['schedule_info'] else '', styles['info'])
            if len(page['schedule_info']) > 1:
                ws.write_merge(row, row, 14, total_cols - 1, page['schedule_info'][1][1], styles['info'])
        row += 1

        # 表头（两行合并，无空行）
        header_row = row
        fixed_headers = ['序号', '学号', '姓名', '性别', '班级']
        for i, h in enumerate(fixed_headers):
            ws.write_merge(header_row, header_row + 1, i, i, h, styles['header'])

        att_end_col = score_start - 1
        ws.write_merge(header_row, header_row, 5, att_end_col, '日期', styles['header'])

        score_headers = [(c, v) for c, v in page['header_labels'] if c >= score_start]
        # 写入时重新映射列号（保持相对位置）
        for i, (c, v) in enumerate(score_headers):
            out_col = score_start + i
            if out_col < total_cols:
                ws.write_merge(header_row, header_row + 1, out_col, out_col, v, styles['header'])

        row += 1

        # R8: 日期值
        for c, v in page['date_labels']:
            if 5 <= c <= att_end_col:
                ws.write(row, c, v, styles['header'])
        row += 1

        # 学生数据
        for student in page['students']:
            ws.write(row, 0, student['seq'], styles['data'])
            ws.write(row, 1, student['id'], styles['data'])
            ws.write(row, 2, student['name'], styles['data'])
            ws.write(row, 3, student['gender'], styles['data'])
            ws.write(row, 4, student['class'], styles['data'])

            for i, att in enumerate(student['attendance']):
                ws.write(row, 5 + i, att, styles['data'])

            for i, score in enumerate(student['scores']):
                if isinstance(score, (int, float)):
                    dp = decimal_map.get(i, decimal_places) if decimal_map else decimal_places
                    fmt = f'0.{"0" * dp}' if dp > 0 else '0'
                    item_style = xlwt.XFStyle()
                    item_style.font = styles['data'].font
                    item_style.alignment = styles['data'].alignment
                    item_style.borders = styles['data'].borders
                    item_style.num_format_str = fmt
                    ws.write(row, score_start + i, round(score, dp) if dp > 0 else int(round(score)), item_style)
                else:
                    ws.write(row, score_start + i, score, styles['data'])

            row += 1

        # 填充空行到 STUDENTS_PER_PAGE 行（确保每页可打印）
        rows_to_pad = STUDENTS_PER_PAGE - num_students
        for _ in range(rows_to_pad):
            for c in range(total_cols):
                ws.write(row, c, '', styles['data'])
            row += 1

        # 备注（6条，按模板格式）
        score_items = [v for c, v in page['header_labels'] if c >= score_start and v != '合计']
        formula_parts = []
        for item in score_items:
            pct_match = re.search(r'(\d+)%', item)
            if pct_match:
                pct = pct_match.group(1)
                name_only = re.sub(r'[（(]?\d+%[）)]?', '', item).strip()
                formula_parts.append(f'{name_only}*{pct}%')
            else:
                formula_parts.append(item)
        formula_str = '+'.join(formula_parts) if formula_parts else '各分项*比例'

        notes = [
            '备注：1、平时成绩构成及加减分依据《青岛幼儿师范高等专科学校课堂教学管理规范》给出；',
            '      2、"其他成绩"为阶段性测试、调研报告等形式的过程性考核成绩；',
            '      3、任课教师可根据课程实际情况分配各环节比例，并在本栏下方进行补充说明。',
            f'      4、过程性考核成绩 = {formula_str}',
            '      5、课堂出勤"√"表示正常出勤、"×"表示旷课，"△"表示事假，"○"表示病假，公假按正常出勤处理',
            '      6、过程性考核各项作证材料详见附件',
        ]

        for note in notes:
            ws.write_merge(row, row, 1, total_cols - 3, note, styles['note'])
            row += 1

        # 记录分页符位置（除最后一页外）
        if page_idx < len(pages) - 1:
            page_breaks.append(row)

    # 设置所有分页符
    if page_breaks:
        ws.set_horz_page_breaks([(b, 0, 255) for b in page_breaks])


# ============================================================
# 支撑材料解析与写入
# ============================================================

def parse_support_material(filepath):
    """解析旧支撑材料 .xlsx 文件"""
    wb = openpyxl.load_workbook(filepath)
    sheets_data = []

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        sheet_info = {
            'name': sheet_name,
            'title': '',
            'headers': [],
            'data': [],
            'max_col': sheet.max_column,
        }

        for r in range(1, sheet.max_row + 1):
            row_data = []
            is_empty = True
            for c in range(1, sheet.max_column + 1):
                val = sheet.cell(r, c).value
                if val is not None:
                    is_empty = False
                row_data.append(val)

            if is_empty:
                continue

            # 第一行是标题
            if not sheet_info['title']:
                sheet_info['title'] = row_data[0] if row_data[0] else sheet_name
                continue

            # 第二行是表头
            if not sheet_info['headers']:
                sheet_info['headers'] = row_data
                continue

            # 其余是数据
            sheet_info['data'].append(row_data)

        sheets_data.append(sheet_info)

    return sheets_data


def write_support_sheet(ws, sheet_info, course_info, styles, decimal_places=2):
    """将支撑材料写入 xlwt sheet"""
    row = 0
    max_col = len(sheet_info['headers']) - 1  # 0-based

    # 设置列宽
    for c in range(max_col + 1):
        if c < 5:
            width = SUPPORT_BASE_COL_WIDTHS.get(c, 2560)
        elif c == max_col:  # 最后一列（总分）
            width = SUPPORT_TOTAL_COL_WIDTH
        else:
            width = SUPPORT_ITEM_COL_WIDTH
        ws.col(c).width = width

    # R0: 标题（黑体14号加粗）
    # 使用映射后的标题名
    title = SUPPORT_TITLE_MAP.get(sheet_info['name'], sheet_info['name'] + '统计')
    ws.write_merge(row, row, 0, max_col, title, styles['sup_title'])
    row += 1

    # R1: 课程信息行（黑体9号）
    course_line = f"课程：{course_info.get('course', '')}    班级：{course_info.get('class', '')}    任课教师：{course_info.get('teacher', '')}"
    ws.write_merge(row, row, 0, max_col, course_line, styles['sup_info'])
    row += 1

    # R2: 表头（黑体9号，不加粗）→ 使用 sup_data 样式
    for c, header in enumerate(sheet_info['headers']):
        if header is not None:
            ws.write(row, c, header, styles['sup_data'])
        else:
            ws.write(row, c, '', styles['sup_data'])
    row += 1

    # 数据行
    num_format = f'0.{"0" * decimal_places}'
    sup_data_num = xlwt.XFStyle()
    sup_data_num.font = styles['sup_data'].font
    sup_data_num.alignment = styles['sup_data'].alignment
    sup_data_num.borders = styles['sup_data'].borders
    sup_data_num.num_format_str = num_format

    for row_data in sheet_info['data']:
        for c, val in enumerate(row_data):
            if val is None:
                ws.write(row, c, '', styles['sup_data'])
            elif isinstance(val, (int, float)):
                ws.write(row, c, val, sup_data_num)
            else:
                ws.write(row, c, val, styles['sup_data'])
        row += 1

    # 备注行
    skip_cols = {'序号', '学号', '姓名', '性别', '班级', '总分', None, ''}
    item_names = [h for h in sheet_info['headers'] if h not in skip_cols]

    if item_names:
        items_str = '+'.join(item_names)
        n = len(item_names)
        # 使用映射后的标题名生成备注
        display_name = SUPPORT_TITLE_MAP.get(sheet_info['name'], sheet_info['name']).replace('统计', '')
        note_text = f'备注：{display_name}=（{items_str}）/{n}（保留{decimal_places}位小数，四舍五入）'
        ws.write_merge(row, row, 0, max_col, note_text, styles['sup_note'])
    row += 1

    return row


# ============================================================
# 主处理流程
# ============================================================

def process(assessment_path, support_path, output_dir, decimal_places=2, att_map=None, decimal_map=None, date_fmt='MM.dd'):
    """
    主处理函数
    decimal_map: dict mapping score item index to decimal places
    """
    os.makedirs(output_dir, exist_ok=True)

    styles = create_styles()

    # 1. 解析过程性考核
    print('[1/4] 解析过程性考核文件...')
    pages = parse_assessment(assessment_path, att_map, date_fmt)
    print(f'  → 共 {len(pages)} 页, {sum(len(p["students"]) for p in pages)} 名学生')

    # 2. 解析支撑材料
    print('[2/4] 解析支撑材料文件...')
    support_sheets = parse_support_material(support_path)
    print(f'  → 共 {len(support_sheets)} 个 sheet: {[s["name"] for s in support_sheets]}')

    # 3. 提取课程信息（从第一页表头提取）
    course_info = {}
    if pages:
        p = pages[0]
        course_info['course'] = p.get('course_name', '').replace('课程：', '')
        class_parts = [v for c, v in (p['department_info'] or []) if '班级' in str(v)]
        course_info['class'] = class_parts[0].replace('开课班级名称：', '').strip() if class_parts else ''
        if not course_info['class'] and p['students']:
            course_info['class'] = p['students'][0].get('class', '')
        teacher_raw = p.get('teacher_name', '')
        # 提取教师姓名（去掉工号）
        teacher_names = re.findall(r'\]\s*(\S+)', teacher_raw)
        course_info['teacher'] = ','.join(teacher_names) if teacher_names else teacher_raw.replace('任课教师：', '')

    # 4. 创建输出文件
    print('[3/4] 生成整改后的文件...')
    out_wb = xlwt.Workbook(encoding='utf-8')

    # 过程性考核 sheet
    ws_assess = out_wb.add_sheet('过程性考核成绩', cell_overwrite_ok=True)
    write_assessment_sheet(ws_assess, pages, styles, decimal_places, decimal_map)

    # 支撑材料 sheets
    for sheet_info in support_sheets:
        ws_sup = out_wb.add_sheet(sheet_info['name'], cell_overwrite_ok=True)
        write_support_sheet(ws_sup, sheet_info, course_info, styles, decimal_places)

    # 5. 保存
    # 从支撑材料文件名提取命名
    base_name = os.path.splitext(os.path.basename(support_path))[0]
    # 去掉旧后缀
    base_name = base_name.replace('-支撑材料', '')
    output_filename = f'{base_name}-过程性考核成绩登记册及作证材料.xls'
    output_path = os.path.join(output_dir, output_filename)

    out_wb.save(output_path)
    print(f'[4/4] ✅ 输出文件已保存: {output_path}')

    return output_path


# ============================================================
# CLI
# ============================================================

def main():
    parser = argparse.ArgumentParser(description='期末归档材料自动整改工具')
    parser.add_argument('--assessment', '-a', required=True, help='过程性考核 .xls 文件路径')
    parser.add_argument('--support', '-s', required=True, help='支撑材料 .xlsx 文件路径')
    parser.add_argument('--output', '-o', default='output', help='输出目录（默认: output）')
    parser.add_argument('--decimal', '-d', type=int, default=2, help='小数位数（默认: 2）')
    args = parser.parse_args()

    process(args.assessment, args.support, args.output, args.decimal)


if __name__ == '__main__':
    main()
