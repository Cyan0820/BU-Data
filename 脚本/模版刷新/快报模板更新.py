import sys
from datetime import datetime, timedelta, date

import xlwings as xw

TEMPLATE_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/月度快报.xlsx'

MAX_ITER = 12  # 单次最多推进 12 个月，防止死循环


def get_yesterday():
    return datetime.today().date() - timedelta(days=1)


def get_previous_month_last_day():
    return datetime.today().date().replace(day=1) - timedelta(days=1)


def get_month_first(d):
    return d.replace(day=1)


def next_month_first(d):
    """返回 d 之后的下一个月 1 号"""
    return (d.replace(day=28) + timedelta(days=4)).replace(day=1)


def prev_month_first(d):
    """返回 d 之前的上一个月 1 号"""
    return (d.replace(day=1) - timedelta(days=1)).replace(day=1)


def parse_date_value(value):
    """把单元格的值解析为 date。支持 datetime/date/Excel序列号/字符串。"""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        try:
            return (datetime(1899, 12, 30) + timedelta(days=int(value))).date()
        except Exception:
            return None
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d",
                    "%Y年%m月%d日", "%Y年%m月"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
    return None


def process_互娱快报(ws, month_first):
    """
    互娱快报 sheet：
    月份行在第 27 行。
    1. 收集所有有日期值的月份列，按日期排序
    2. 逐月找倒数第二列（second_last_col），在其左边插入新列，复制 second_last_col 内容
    3. 每轮插入后最后3列的第27行依次更新为：上上月、上月、本月第一天
    """
    MONTH_ROW = 27
    last_col = ws.used_range.last_cell.column
    last_row = ws.used_range.last_cell.row

    # 收集第 27 行所有有日期值的列，按列号排序
    month_cols = []
    for col in range(1, last_col + 1):
        v = ws.cells(MONTH_ROW, col).value
        d = parse_date_value(v)
        if d is not None:
            month_cols.append((col, d))

    if len(month_cols) < 2:
        print('  [互娱快报] 第27行月份列不足2列，跳过。')
        return

    # 按列号排序（从左到右）
    month_cols.sort(key=lambda x: x[0])

    last_month_col = month_cols[-1][0]       # 最末尾月份列
    second_last_col = month_cols[-2][0]      # 倒数第二月份列

    current_last_month = month_cols[-1][1].replace(day=1)   # 最末尾月份列的日期

    print(f'  [互娱快报] 倒数第二月份列：{xw.utils.col_name(second_last_col)}（{month_cols[-2][1]}），'
          f'最末尾月份列：{xw.utils.col_name(last_month_col)}（{current_last_month}）')

    if current_last_month >= month_first:
        print(f'  [互娱快报] 已是 {current_last_month}（≥ 目标 {month_first}），无需调整列结构。')
        return

    for iteration in range(MAX_ITER):
        if current_last_month >= month_first:
            break

        next_month = next_month_first(current_last_month)

        # 在 second_last_col 左边插入新列，复制 second_last_col 内容
        ws.range(ws.cells(1, second_last_col), ws.cells(last_row, second_last_col)).insert(shift='right')

        # 插入后列号变化：
        #   second_last_col     → 新插入空列
        #   second_last_col + 1 → 原倒数第二列（右移）
        #   second_last_col + 2 → 原最末尾列（右移）
        src = ws.range(ws.cells(1, second_last_col + 1), ws.cells(last_row, second_last_col + 1))
        dst = ws.range(ws.cells(1, second_last_col), ws.cells(last_row, second_last_col))
        src.copy(dst)

        # 计算最后3列应填的月份：上上月、上月、本月
        m3 = next_month
        m2 = prev_month_first(m3)
        m1 = prev_month_first(m2)

        col_new = second_last_col        # 新插入列
        col_prev = second_last_col + 1   # 原倒数第二列（右移）
        col_last = second_last_col + 2   # 原最末尾列（右移）

        ws.cells(MONTH_ROW, col_new).value = m1
        ws.cells(MONTH_ROW, col_prev).value = m2
        ws.cells(MONTH_ROW, col_last).value = m3

        print(f'  [互娱快报] 第 {iteration + 1} 轮：最后3列第27行已更新：'
              f'{xw.utils.col_name(col_new)}={m1}，'
              f'{xw.utils.col_name(col_prev)}={m2}，'
              f'{xw.utils.col_name(col_last)}={m3}')

        second_last_col = col_prev
        last_month_col = col_last
        current_last_month = m3

    if current_last_month < month_first:
        print(f'  [互娱快报] 已推进 {MAX_ITER} 轮，仍未到目标 {month_first}，请检查模板月份。')


def process_其他自研(ws, month_first):
    """
    其他自研业务指标收集 sheet：
    第 1 行和第 2 行都有月份日期。
    直接在最右边复制新增一列，更新第 1、2 行的月份为本月第一天。
    """
    last_col = ws.used_range.last_cell.column
    last_row = ws.used_range.last_cell.row

    # 找第 1 行最末尾有日期值的列
    last_date_col_r1 = None
    for col in range(1, last_col + 1):
        v = ws.cells(1, col).value
        if parse_date_value(v) is not None:
            last_date_col_r1 = col

    if last_date_col_r1 is None:
        print('  [其他自研] 第1行未找到日期值，跳过。')
        return

    current_raw_r1 = ws.cells(1, last_date_col_r1).value
    current_month_r1 = parse_date_value(current_raw_r1)
    if current_month_r1 is not None:
        current_month_r1 = current_month_r1.replace(day=1)

    print(f'  [其他自研] 第1行最末尾日期列：{xw.utils.col_name(last_date_col_r1)}，'
          f'值：{repr(current_raw_r1)}，解析为：{current_month_r1}')

    if current_month_r1 is None:
        print('  [其他自研] 当前月份无法解析，跳过。')
        return

    if current_month_r1 >= month_first:
        print(f'  [其他自研] 已是 {current_month_r1}（≥ 目标 {month_first}），无需新增列。')
        return

    for iteration in range(MAX_ITER):
        if current_month_r1 >= month_first:
            break

        next_month = next_month_first(current_month_r1)

        # 在最右边复制新增一列（复制最末尾日期列）
        new_col = last_date_col_r1 + 1

        src = ws.range(ws.cells(1, last_date_col_r1), ws.cells(last_row, last_date_col_r1))
        dst = ws.range(ws.cells(1, new_col), ws.cells(last_row, new_col))
        src.copy(dst)

        # 更新新列第 1 行为下一个月第一天
        ws.cells(1, new_col).value = next_month
        print(f'  [其他自研] 第 {iteration + 1} 轮：新列（{xw.utils.col_name(new_col)}）第1行 = {next_month}')

        # 如果第 2 行对应列也有日期值，同样更新
        v_r2 = ws.cells(2, last_date_col_r1).value
        if parse_date_value(v_r2) is not None:
            ws.cells(2, new_col).value = next_month
            print(f'  [其他自研] 第 {iteration + 1} 轮：新列（{xw.utils.col_name(new_col)}）第2行 = {next_month}')

        last_date_col_r1 = new_col
        current_month_r1 = next_month

    if current_month_r1 < month_first:
        print(f'  [其他自研] 已推进 {MAX_ITER} 轮，仍未到目标 {month_first}，请检查模板月份。')


def main():
    target_date = get_previous_month_last_day()
    month_first = get_month_first(target_date)

    print(f'目标日期（上月最后一天）：{target_date}，目标月份第一天：{month_first}')

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(TEMPLATE_PATH)
        print(f'共 {len(wb.sheets)} 个工作表：{[s.name for s in wb.sheets]}\n')

        for ws in wb.sheets:
            if ws.name == '互娱快报':
                print(f'── 处理工作表：{ws.name} ──')
                process_互娱快报(ws, month_first)
                print()
            elif ws.name == '其他自研业务指标收集':
                print(f'── 处理工作表：{ws.name} ──')
                process_其他自研(ws, month_first)
                print()

        wb.save()
        wb.close()
        print('处理完成，文件已保存。')
    except Exception as e:
        print(f'错误：{e}')
        raise
    finally:
        try:
            app.quit()
        except Exception:
            pass


if __name__ == '__main__':
    main()
