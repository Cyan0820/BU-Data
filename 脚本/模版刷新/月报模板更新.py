import sys
from datetime import datetime, timedelta, date

import xlwings as xw

TEMPLATE_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核月报.xlsx'

MAX_ITER = 12  # 单次最多推进 12 个月，防止死循环


def get_last_day_of_prev_month():
    """返回上个月最后一天"""
    today = date.today()
    return today.replace(day=1) - timedelta(days=1)


def get_month_first(d):
    return d.replace(day=1)


def next_month_first(d):
    """返回 d 之后的下一个月 1 号"""
    return (d.replace(day=28) + timedelta(days=4)).replace(day=1)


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


def process_sheet(ws, target_date, month_first):
    """处理单个 sheet：更新日期列为上月最后一天、插入月份列（不隐藏任何列）。"""

    last_col = ws.used_range.last_cell.column
    last_row = ws.used_range.last_cell.row

    # ── 步骤 1：找最末尾"日期"列，第二行改为上月最后一天 ─────────────
    date_col = None
    for col in range(1, last_col + 1):
        v = ws.cells(1, col).value
        if isinstance(v, str) and v.strip() == '日期':
            date_col = col

    if date_col is not None:
        ws.cells(2, date_col).value = target_date
        print(f'  [日期列] {xw.utils.col_name(date_col)}2 已更新为 {target_date}')
    else:
        print('  [日期列] 未找到"日期"表头，跳过。')

    # ── 步骤 2：找第一行最末尾的"月份"列 ────────────────────────────
    month_col = None
    for col in range(1, last_col + 1):
        v = ws.cells(1, col).value
        if isinstance(v, str) and v.strip() == '月份':
            month_col = col

    if month_col is None:
        print('  [月份列] 未找到"月份"表头，跳过。')
        return

    current_raw = ws.cells(2, month_col).value
    current_month_start = parse_date_value(current_raw)

    print(f'  [月份列] 最末尾"月份"列：{xw.utils.col_name(month_col)}，'
          f'第二行值：{repr(current_raw)}，解析为：{current_month_start}')

    if current_month_start is None:
        print('  [月份列] 当前月份无法解析，跳过。')
        return

    if current_month_start >= month_first:
        print(f'  [月份列] 已是 {current_month_start}（≥ 目标 {month_first}），无需调整列结构。')
        return

    # ── 步骤 3：逐月推进，每轮在最末尾"月份"列左边插入一列 ────────────
    #
    # 等价手工操作（每一轮）：
    #   1. 选中最末尾月份列 → 右键在左侧插入列
    #   2. 把左边那列整列复制粘贴到新列
    #   3. 新列第二行 = 旧月份值（归档为历史月份列）
    #   4. 原月份列（右移后）第二行 = 下一个月第一天（继续作为最新待填月）

    if month_col - 1 < 1:
        print('  [月份列] 警告："月份"列已在最左侧，无法插入，跳过。')
        return

    cur = current_month_start
    cur_raw = current_raw
    for iteration in range(MAX_ITER):
        if cur >= month_first:
            break
        nxt = next_month_first(cur)
        source_col = month_col - 1

        # 在 month_col 位置插入空列，原月份列右移到 month_col+1
        ws.range(ws.cells(1, month_col), ws.cells(last_row, month_col)).insert(shift='right')

        # 把 source_col 整列复制到新插入列（month_col）
        src = ws.range(ws.cells(1, source_col), ws.cells(last_row, source_col))
        dst = ws.range(ws.cells(1, month_col), ws.cells(last_row, month_col))
        src.copy(dst)

        # 新插入列第二行 = 当前月份值（归档历史）
        ws.cells(2, month_col).value = cur_raw if iteration == 0 else cur

        # 原月份列右移后第二行 = 下一个月
        new_month_col = month_col + 1
        ws.cells(2, new_month_col).value = nxt
        print(f'  [月份列] 第 {iteration + 1} 轮：新列 {xw.utils.col_name(month_col)}={cur}，'
              f'原列右移至 {xw.utils.col_name(new_month_col)}={nxt}')

        # 下一轮：最末月份列前移一列（即新的 new_month_col 位置），cur 推进
        month_col = new_month_col
        cur = nxt
        cur_raw = nxt


def main():
    target_date = get_last_day_of_prev_month()
    month_first = get_month_first(target_date)

    print(f'上月最后一天：{target_date}，上月第一天：{month_first}')

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(TEMPLATE_PATH)
        print(f'共 {len(wb.sheets)} 个工作表：{[s.name for s in wb.sheets]}\n')

        for ws in wb.sheets:
            print(f'── 处理工作表：{ws.name} ──')
            process_sheet(ws, target_date, month_first)
            print()

        wb.save()
        wb.close()
        print('✅所有工作表处理完成，文件已保存。')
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
