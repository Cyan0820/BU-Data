import sys
from datetime import datetime, timedelta, date

import xlwings as xw

TEMPLATE_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核日报.xlsx'

# 默认列宽（隐藏后恢复用）
DEFAULT_COL_WIDTH = 10.83
HIDDEN_COL_WIDTH = 0
SEPARATOR_COL_WIDTH = 2.0  # 月份列与日期列之间的窄分隔列宽度

MAX_ITER = 12  # 单次最多推进 12 个月，防止死循环
# macOS Excel + xlwings 对逐格访问部分格子会报 -1728（合并单元格/显示区域等），限制扫描宽度并批量读行更安全
MAX_HEADER_COL = 500


def get_yesterday():
    return datetime.today().date() - timedelta(days=1)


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


def capped_last_col(ws):
    """used_range 在 Mac 上偶发极大；限制扫描列数，避免无效区域访问触发 -1728。"""
    try:
        c = ws.used_range.last_cell.column
    except Exception:
        return MAX_HEADER_COL
    return max(1, min(int(c), MAX_HEADER_COL))


def read_rows_1_2(ws, last_col):
    """一次性读 A1:XX2，避免对 R1 等格子单独 .value（Mac 上易触发 -1728）。"""
    last_col = max(1, min(int(last_col), MAX_HEADER_COL))
    end = xw.utils.col_name(last_col)
    try:
        raw = ws.range(f'A1:{end}2').value
    except Exception:
        return None, None
    if raw is None:
        z = [None] * last_col
        return z, z
    # 单列 A1:A2：xlwings 常返回竖向 [v1, v2]
    if last_col == 1:
        if isinstance(raw, (list, tuple)) and len(raw) == 2 and not isinstance(raw[0], (list, tuple)):
            return [raw[0]], [raw[1]]
        return [raw], [None]
    # 多列：[[第1行…], [第2行…]]
    if isinstance(raw, (list, tuple)) and len(raw) >= 2:
        top, bot = raw[0], raw[1]
        if isinstance(top, (list, tuple)) and isinstance(bot, (list, tuple)):
            r1 = (list(top) + [None] * last_col)[:last_col]
            r2 = (list(bot) + [None] * last_col)[:last_col]
            return r1, r2
    return None, None


def find_date_anchor_col(ws, last_col):
    """找最末尾"日期"列里第 2 行是硬编码（非公式）的那一列——日期公式链的锚点。"""
    last_col = max(1, min(int(last_col), MAX_HEADER_COL))
    row1, _ = read_rows_1_2(ws, last_col)
    if row1 is None:
        return None
    anchor = None
    for col in range(1, last_col + 1):
        v = row1[col - 1]
        if not (isinstance(v, str) and v.strip() == '日期'):
            continue
        try:
            f = ws.cells(2, col).formula
        except Exception:
            f = None
        # 公式形如 "=NextCol2-1"；硬编码则 formula 为空字符串或 None
        if not (isinstance(f, str) and f.startswith('=')):
            anchor = col  # 持续覆盖，最后一个非公式日期列即锚点
    return anchor


def process_sheet(ws, yesterday, month_first):
    """处理单个 sheet：逐月插入月份列、写入日期锚点、调整可见性。"""

    # ── 步骤 1：找第一行最末尾的"月份"列 ────────────────────────────
    last_col = capped_last_col(ws)
    try:
        last_row = ws.used_range.last_cell.row
    except Exception:
        last_row = 200
    last_row = max(2, min(int(last_row), 1048576))

    row1, row2 = read_rows_1_2(ws, last_col)
    if row1 is None or row2 is None:
        print('  [月份列] 无法读取表头行（可能合并单元格导致），跳过。')
        return

    month_col = None
    for col in range(1, last_col + 1):
        v = row1[col - 1]
        if isinstance(v, str) and v.strip() == '月份':
            month_col = col

    if month_col is None:
        print('  [月份列] 未找到"月份"表头，跳过。')
        return

    current_raw = row2[month_col - 1]
    current_month_start = parse_date_value(current_raw)

    print(f'  [月份列] 最末尾"月份"列：{xw.utils.col_name(month_col)}，'
          f'第二行值：{repr(current_raw)}，解析为：{current_month_start}')

    if current_month_start is None:
        print('  [月份列] 当前月份无法解析，跳过列结构调整。')
    elif current_month_start >= month_first:
        print(f'  [月份列] 已是 {current_month_start}（≥ 目标 {month_first}），无需调整列结构。')
    elif month_col - 1 < 1:
        print('  [月份列] 警告："月份"列已在最左侧，无法插入，跳过。')
    else:
        # ── 步骤 2：逐月推进，每轮在最末尾"月份"列左边插入一列 ────────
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

            # 确保新插入列宽度与其他月份列一致
            ws.range(ws.cells(1, month_col), ws.cells(last_row, month_col)).column_width = DEFAULT_COL_WIDTH

            # 新插入列第二行 = 当前月份值（归档历史）
            ws.cells(2, month_col).value = cur_raw if iteration == 0 else cur

            # 原月份列右移后第二行 = 下一个月
            new_month_col = month_col + 1
            ws.cells(2, new_month_col).value = nxt
            print(f'  [月份列] 第 {iteration + 1} 轮：新列 {xw.utils.col_name(month_col)}={cur}，'
                  f'原列右移至 {xw.utils.col_name(new_month_col)}={nxt}')

            # 下一轮：最末月份列变为右移后的位置，cur 推进
            month_col = new_month_col
            cur = nxt
            cur_raw = nxt

    # ── 步骤 3：写入"日期"公式链锚点（最末尾硬编码日期列）= 昨天 ────
    # 重新扫描列号：跨月插入会使列号右移，必须 insert 之后再找
    last_col_after = capped_last_col(ws)
    anchor_col = find_date_anchor_col(ws, last_col_after)
    if anchor_col is None:
        print('  [日期锚点] 未找到非公式的"日期"列，跳过日期写入。')
    else:
        ws.cells(2, anchor_col).value = yesterday
        print(f'  [日期锚点] {xw.utils.col_name(anchor_col)}2 已更新为 {yesterday}')

    # ── 步骤 4：更新月份列、日期列可见性 ────────────────────────────
    update_visibility(ws)


def update_visibility(ws):
    """
    月份列：保留最新 3 个可见，其余隐藏。
            最末尾月份列后面的空白分隔列也保持可见。
    日期列：保留最新 7 个可见，其余隐藏。
            分隔列不纳入日期列统计，仅按分隔列宽度展示。
    """
    last_col = capped_last_col(ws)
    try:
        last_row = ws.used_range.last_cell.row
    except Exception:
        last_row = 200
    last_row = max(2, min(int(last_row), 1048576))

    row1, row2 = read_rows_1_2(ws, last_col)
    if row1 is None or row2 is None:
        print('  [可见性] 无法读取表头，跳过列宽调整。')
        return

    # ── 第一遍：收集月份列，确定分隔列位置 ─────────────────────────
    month_cols = []
    for col in range(1, last_col + 1):
        v = row1[col - 1]
        if isinstance(v, str) and v.strip() == '月份':
            d = parse_date_value(row2[col - 1])
            month_cols.append((col, d))

    separator_cols = set()
    if month_cols:
        rightmost_month_col = max(col for col, _ in month_cols)
        if rightmost_month_col + 1 <= last_col:
            separator_cols.add(rightmost_month_col + 1)

    # ── 第二遍：收集日期列，跳过分隔列 ──────────────────────────────
    date_cols = []
    for col in range(1, last_col + 1):
        if col in separator_cols:
            continue
        v = row1[col - 1]
        if isinstance(v, str) and v.strip() == '日期':
            d = parse_date_value(row2[col - 1])
            date_cols.append((col, d))

    # ── 月份列可见性 ──────────────────────────────────────────────────
    if month_cols:
        month_cols.sort(
            key=lambda x: x[1] if x[1] is not None else date.min,
            reverse=True
        )
        visible_month = {col for col, _ in month_cols[:3]}

        for col, d in month_cols:
            col_range = ws.range(ws.cells(1, col), ws.cells(last_row, col))
            if col in visible_month:
                col_range.column_width = DEFAULT_COL_WIDTH
                print(f'  [可见] 月份列 {xw.utils.col_name(col)}（{d}）')
            else:
                col_range.column_width = HIDDEN_COL_WIDTH
                print(f'  [隐藏] 月份列 {xw.utils.col_name(col)}（{d}）')

        # 分隔列：仅按分隔列宽度展示，不参与日期列统计
        for sep_col in separator_cols:
            sep_range = ws.range(ws.cells(1, sep_col), ws.cells(last_row, sep_col))
            sep_range.column_width = SEPARATOR_COL_WIDTH
            print(f'  [可见] 分隔列 {xw.utils.col_name(sep_col)}（宽度={SEPARATOR_COL_WIDTH}）')

    # ── 日期列可见性 ──────────────────────────────────────────────────
    if date_cols:
        date_cols.sort(
            key=lambda x: x[1] if x[1] is not None else date.min,
            reverse=True
        )
        visible_date = {col for col, _ in date_cols[:7]}

        for col, d in date_cols:
            col_range = ws.range(ws.cells(1, col), ws.cells(last_row, col))
            if col in visible_date:
                col_range.column_width = DEFAULT_COL_WIDTH
                print(f'  [可见] 日期列 {xw.utils.col_name(col)}（{d}）')
            else:
                col_range.column_width = HIDDEN_COL_WIDTH
                print(f'  [隐藏] 日期列 {xw.utils.col_name(col)}（{d}）')


def main():
    yesterday = get_yesterday()
    month_first = get_month_first(yesterday)

    print(f'昨天：{yesterday}，本月第一天：{month_first}')

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(TEMPLATE_PATH)
        print(f'共 {len(wb.sheets)} 个工作表：{[s.name for s in wb.sheets]}\n')

        for ws in wb.sheets:
            print(f'── 处理工作表：{ws.name} ──')
            process_sheet(ws, yesterday, month_first)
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
            # macOS 上 Excel 退出时可能弹出保存对话框导致报错，忽略即可
            pass


if __name__ == '__main__':
    main()
