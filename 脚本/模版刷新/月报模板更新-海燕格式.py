from datetime import datetime, timedelta, date

import xlwings as xw

TEMPLATE_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核月报-海燕格式.xlsx'

# 跳过这些 sheet（无日期轴或不需要更新）
SKIP_SHEETS = {'Sheet1', 'X41海外'}

# Excel 序列号起点
EXCEL_EPOCH = datetime(1899, 12, 30)

# 合理的月份序列号范围（2020-01-01 ~ 2040-01-01）
SERIAL_MIN = 43831
SERIAL_MAX = 51545


def serial_to_date(serial):
    return (EXCEL_EPOCH + timedelta(days=int(serial))).date()


def date_to_serial(d):
    return (datetime(d.year, d.month, d.day) - EXCEL_EPOCH).days


def get_prev_month_first():
    today = date.today()
    return today.replace(day=1) - timedelta(days=1)


def _to_date_value(v):
    """把单元格值标准化成 date：支持 datetime / Excel 序列号。"""
    if isinstance(v, datetime):
        return v.date()
    if hasattr(v, 'year') and hasattr(v, 'month') and hasattr(v, 'day'):
        return date(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and SERIAL_MIN <= v <= SERIAL_MAX:
        return serial_to_date(int(v))
    return None


def next_month_first(d):
    """返回 d 之后的下一个月 1 号"""
    return (d.replace(day=28) + timedelta(days=4)).replace(day=1)


MAX_ITER = 12  # 单次最多推进 12 个月


def process_sheet(ws, target_month_first):
    last_col = ws.used_range.last_cell.column

    # ── 在 row1 找最后一个日期列（所有产品日期主轴均在第一行） ──────────
    date_col = None
    current_date = None
    for col in range(1, last_col + 1):
        d = _to_date_value(ws.cells(1, col).value)
        if d is not None:
            date_col = col
            current_date = d

    if date_col is None:
        print('  未找到日期列（row1），跳过。')
        return

    current_first = current_date.replace(day=1)
    print(f'  最末日期列：{xw.utils.col_name(date_col)}（row1）→ {current_first}')

    if current_first >= target_month_first:
        print(f'  已是 {current_first}（≥ 目标 {target_month_first}），无需更新。')
        return

    last_row = ws.used_range.last_cell.row

    # ── 逐月推进：每轮在最末日期列右侧插入下一个月 ───────────────────
    cur = current_first
    cur_col = date_col
    for iteration in range(MAX_ITER):
        if cur >= target_month_first:
            break
        nxt = next_month_first(cur)
        new_col = cur_col + 1
        col_letter = xw.utils.col_name(new_col)
        old_letter = xw.utils.col_name(cur_col)

        # 用整列方式插入，避免 new_col 超出 used_range 时报 -1728 错误
        ws.range(f'{col_letter}:{col_letter}').insert(shift='right')

        src = ws.range(ws.cells(1, cur_col), ws.cells(last_row, cur_col))
        dst = ws.range(ws.cells(1, new_col), ws.cells(last_row, new_col))
        src.copy(dst)

        # 同步列宽（src.copy 只搬单元格内容/格式，不带列宽）
        try:
            ws.range(f'{col_letter}:{col_letter}').column_width = (
                ws.range(f'{old_letter}:{old_letter}').column_width
            )
        except Exception as e:
            print(f'  ⚠️ 列宽同步失败（不影响数据）：{e}')

        # row1 → 新月份月初
        ws.cells(1, new_col).value = datetime(nxt.year, nxt.month, 1)
        print(f'  第 {iteration + 1} 轮：row1 {col_letter}1 = {nxt}')

        # 顺带更新 row2、row3 里有日期的衍生轴
        for r in (2, 3):
            old_val = ws.cells(r, cur_col).value
            if _to_date_value(old_val) is not None:
                if isinstance(old_val, (int, float)):
                    ws.cells(r, new_col).value = date_to_serial(nxt)
                else:
                    ws.cells(r, new_col).value = datetime(nxt.year, nxt.month, 1)
                print(f'      row{r} {col_letter}{r} = {nxt}')

        cur = nxt
        cur_col = new_col


def main():
    target_month_first = get_prev_month_first().replace(day=1)
    print(f'目标月份：{target_month_first}\n')

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(TEMPLATE_PATH)
        print(f'共 {len(wb.sheets)} 个工作表\n')

        for ws in wb.sheets:
            if ws.name in SKIP_SHEETS:
                print(f'── {ws.name}：跳过 ──\n')
                continue
            print(f'── 处理工作表：{ws.name} ──')
            process_sheet(ws, target_month_first)
            print()

        wb.save()
        wb.close()
        print('所有工作表处理完成，文件已保存。')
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
