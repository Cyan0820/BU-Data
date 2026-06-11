import re
import sys
from datetime import datetime, timedelta, date

import xlwings as xw

TEMPLATE_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/经营月会大表.xlsx'

# 提示词行号
ROW_HEADER   = 60   # 二级/三级游戏名称
ROW_PRODUCT  = 61   # 产品名
ROW_TYPE     = 62   # 月份 / 数据源标识
ROW_VALUE    = 63   # 日期值 / 固定标识
ROW_LABEL    = 3    # X月 标签行

# 扫描时只需要读这几行，一次批量读取
SCAN_ROWS = [ROW_LABEL, 2, ROW_HEADER, ROW_PRODUCT, ROW_TYPE, ROW_VALUE]

# PPT sheet：最终使用的表格从第47行开始
PPT_TABLE_ROW = 47
PPT_TABLE_LAST_ROW = 84
PPT_MAX_VISIBLE_MONTHS = 6
PPT_DEFAULT_MONTH_COL_WIDTH = 13
PPT_MIN_MONTH_COL_WIDTH = 8
PPT_MAX_MONTH_COL_WIDTH = 15
PPT_SEPARATOR_COL_WIDTH = 1

# 大表 sheet：每个产品块最多放出最近 N 个月，更早的隐藏 + 组合
BIG_MAX_VISIBLE_MONTHS = 6
MONTH_COL_WIDTH = 9.17  # 月份列标准宽度
SEP_COL_WIDTH   = 1.5   # 分隔列标准宽度

MONTH_LABEL_RE = re.compile(r'^\d{1,2}月$')
ROW3_BIG_REF_RE = re.compile(r"^='?([^'!]+)'?!([A-Z]+)3$")


def get_yesterday():
    return datetime.today().date() - timedelta(days=1)


def get_previous_month_last_day():
    return datetime.today().date().replace(day=1) - timedelta(days=1)


def get_month_first(d):
    return d.replace(day=1)


def parse_date_value(value):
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


def month_label(d):
    return f'{d.month}月'


def prev_month_first(d):
    return (d.replace(day=1) - timedelta(days=1)).replace(day=1)


def next_month_first(d):
    return (d.replace(day=28) + timedelta(days=4)).replace(day=1)


def quote_sheet_name(sheet_name):
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


def formula_ref_to_big_row3(sheet_name, col):
    return f'={quote_sheet_name(sheet_name)}!{xw.utils.col_name(col)}3'


def formula_ref_to_same_row3(col):
    return f'={xw.utils.col_name(col)}3'


def col_name_to_int(col_name):
    result = 0
    for ch in col_name.upper():
        result = result * 26 + (ord(ch) - ord('A') + 1)
    return result


def parse_big_row3_ref(formula):
    if not isinstance(formula, str):
        return None
    match = ROW3_BIG_REF_RE.match(formula.strip())
    if not match:
        return None
    sheet_name, col_name = match.groups()
    return sheet_name, col_name_to_int(col_name)


def copy_ppt_table_column(ws, source_col, target_col):
    """复制 PPT 表格区（47-84行）一整列，包含格式和相对公式。"""
    ws.range(
        ws.cells(PPT_TABLE_ROW, source_col),
        ws.cells(PPT_TABLE_LAST_ROW, source_col)
    ).copy(
        ws.range(
            ws.cells(PPT_TABLE_ROW, target_col),
            ws.cells(PPT_TABLE_LAST_ROW, target_col)
        )
    )


def set_ppt_month_formulas(ws, ppt_col, big_sheet_name, big_col):
    ws.cells(3, ppt_col).formula = formula_ref_to_big_row3(big_sheet_name, big_col)
    ws.cells(PPT_TABLE_ROW, ppt_col).formula = formula_ref_to_same_row3(ppt_col)


def read_rows_bulk(ws, rows, last_col):
    """
    批量读取指定行的所有列值，返回 dict: { row_num: [v1, v2, ...] }
    列表下标 0 对应第1列。
    一次读取一个连续矩形区域（min_row ~ max_row × 1 ~ last_col），
    比逐行逐列调用快很多。
    """
    min_row = min(rows)
    max_row = max(rows)
    # 一次性读取整块区域（返回二维列表，行×列）
    data = ws.range(
        ws.cells(min_row, 1),
        ws.cells(max_row, last_col)
    ).value  # list of lists

    # 如果只有一行，xlwings 返回一维列表，统一转成二维
    if not isinstance(data[0], list):
        data = [data]

    result = {}
    for row in rows:
        idx = row - min_row
        result[row] = data[idx] if idx < len(data) else [None] * last_col
    return result


def get_big_month_cols(ws):
    """
    返回 [(col_1based, date), ...]。
    主路径：row62=='月份' + row63 合法日期。
    Fallback：FY25/FY26 等历史月份没有提示词（如大表 Star），从主路径锚点
    出发，按 row3 的 'X月' 标签序列向左/右逐列反推年月。遇到非月份标签
    （如 'FY27'、None）或月数对不上就停。
    """
    last_col = ws.used_range.last_cell.column
    row_data = read_rows_bulk(ws, [ROW_LABEL, ROW_TYPE, ROW_VALUE], last_col)
    row3  = row_data[ROW_LABEL]
    row62 = row_data[ROW_TYPE]
    row63 = row_data[ROW_VALUE]

    anchors = {}  # {col_1based: date}
    for col_idx in range(last_col):
        if row62[col_idx] != '月份':
            continue
        d = parse_date_value(row63[col_idx])
        if d is None:
            continue
        anchors[col_idx + 1] = d

    if not anchors:
        return []

    month_cols = dict(anchors)

    def _row3_month(col_1based):
        val = row3[col_1based - 1]
        if not isinstance(val, str):
            return None
        m = re.match(r'^(\d{1,2})月$', val.strip())
        return int(m.group(1)) if m else None

    leftmost_col = min(anchors)
    cur_date = anchors[leftmost_col]
    for col in range(leftmost_col - 1, 0, -1):
        month_num = _row3_month(col)
        if month_num is None:
            break
        cur_date = prev_month_first(cur_date)
        if cur_date.month != month_num:
            break
        month_cols[col] = cur_date

    rightmost_col = max(anchors)
    cur_date = anchors[rightmost_col]
    for col in range(rightmost_col + 1, last_col + 1):
        month_num = _row3_month(col)
        if month_num is None:
            break
        cur_date = next_month_first(cur_date)
        if cur_date.month != month_num:
            break
        month_cols[col] = cur_date

    return sorted(month_cols.items())


def process_big_sheet(ws, month_first):
    last_col = ws.used_range.last_cell.column
    last_row = ws.used_range.last_cell.row

    # ── 批量读取所有需要扫描的行 ─────────────────────────────────────
    print(f'  批量读取扫描行（共 {last_col} 列）...')
    row_data = read_rows_bulk(ws, SCAN_ROWS, last_col)

    row2  = row_data[2]            # 行2显示用产品名（用于修复，不用于检测）
    row60 = row_data[ROW_HEADER]   # 二级/三级游戏名称（行60）
    row61 = row_data[ROW_PRODUCT]  # 提示词：产品名（行61，以此为检测基准）
    row62 = row_data[ROW_TYPE]     # 提示词：月份/数据源标识（行62）
    row63 = row_data[ROW_VALUE]    # 提示词：日期值（行63）

    # ── 以行61+行62=='月份' 识别月份列分组 ───────────────────────────
    # 行61 由脚本每次写入，不依赖行2（行2可能因历史 bug 而残缺）
    SKIP = {'国内  人民币千元', '海外  美元千元'}
    month_groups = {}  # {product_name: [(col_1based, date), ...]}

    for col_idx in range(last_col):
        if row62[col_idx] != '月份':
            continue
        d = parse_date_value(row63[col_idx])
        if d is None:
            continue
        pname = row61[col_idx]
        if not isinstance(pname, str) or not pname.strip() or pname.strip() in SKIP:
            continue
        pname = pname.strip()
        if pname not in month_groups:
            month_groups[pname] = []
        month_groups[pname].append((col_idx + 1, d))  # 转回 1-based

    print(f'  识别到产品分组：{list(month_groups.keys())}')

    # ── 初始化各产品区块的状态，顺便修复行2 ─────────────────────────
    product_states = {}

    for product_name, month_cols in month_groups.items():
        month_cols.sort(key=lambda x: x[0])
        n = len(month_cols)

        if n < 1:
            print(f'  [{product_name}] 未识别到月份列，跳过。')
            continue

        header_val = row60[month_cols[-1][0] - 1]

        print(f'  [{product_name}] 月份列({n}列)：' +
              ' / '.join(f'{xw.utils.col_name(c)}({d})' for c, d in month_cols))

        # 修复行2：补写产品名到所有月份列（历史 bug 可能留有空格）
        for col, _ in month_cols:
            if row2[col - 1] != product_name:
                ws.cells(2, col).value = product_name

        if month_cols[-1][1] >= month_first:
            print(f'  [{product_name}] 已是 {month_cols[-1][1]}，无需调整。')
            continue

        product_states[product_name] = (n, month_cols, header_val)

    if not product_states:
        print('  所有产品区块均无需调整。')
        return

    MAX_ITER = 12            # 最多滚动12个月（防止死循环）

    # ── 逐月追加，每轮只补一个月 ────────────────────────────────────
    for iteration in range(MAX_ITER):
        # 找出还需要滚动的产品区块
        to_process = [
            (pn, n, mc, hv)
            for pn, (n, mc, hv) in product_states.items()
            if mc[-1][1] < month_first
        ]
        if not to_process:
            break

        # 从右往左处理，右侧操作不影响左侧列号
        to_process.sort(key=lambda x: x[2][0][0], reverse=True)
        print(f'  第{iteration + 1}轮追加（{len(to_process)}个产品区块）...')

        for product_name, n, month_cols, header_val in to_process:
            c_last     = month_cols[-1][0]  # 最新月份列
            insert_col = c_last + 1         # 插在最新月份列与分隔列之间
            next_month = next_month_first(month_cols[-1][1])

            # 在分隔列前插入新月份列，保留历史月份；复制最新月格式/公式，
            # 再清掉明细内容，避免把上月数带到新月。
            ws.range(ws.cells(1, insert_col), ws.cells(last_row, insert_col)).insert('right')
            ws.range(ws.cells(1, c_last), ws.cells(last_row, c_last)).copy(
                ws.range(ws.cells(1, insert_col), ws.cells(last_row, insert_col))
            )
            ws.range(ws.cells(5, insert_col), ws.cells(ROW_HEADER - 1, insert_col)).clear_contents()

            ws.cells(2,           insert_col).value = product_name
            ws.cells(ROW_LABEL,   insert_col).value = month_label(next_month)
            ws.cells(ROW_HEADER,  insert_col).value = header_val
            ws.cells(ROW_PRODUCT, insert_col).value = product_name
            ws.cells(ROW_TYPE,    insert_col).value = '月份'
            ws.cells(ROW_VALUE,   insert_col).value = next_month

            ws.range(ws.cells(1, insert_col), ws.cells(last_row, insert_col)).column_width = MONTH_COL_WIDTH
            ws.range(ws.cells(1, insert_col + 1), ws.cells(last_row, insert_col + 1)).column_width = SEP_COL_WIDTH

            print(
                f'    [{product_name}] 新增 {xw.utils.col_name(insert_col)}'
                f'({next_month})，保留原有 {n} 个月，sep={xw.utils.col_name(insert_col + 1)}'
            )

            # 更新内存状态：当前产品追加新列；更右侧产品被本次插列整体右移1列。
            product_states[product_name] = (
                n + 1,
                month_cols + [(insert_col, next_month)],
                header_val,
            )
            for other_name, (other_n, other_cols, other_header) in list(product_states.items()):
                if other_name == product_name:
                    continue
                if other_cols and other_cols[0][0] > insert_col:
                    product_states[other_name] = (
                        other_n,
                        [(col + 1, dt) for col, dt in other_cols],
                        other_header,
                    )


def current_fy_number(month_first):
    """财年 4 月起，FY27 起始年 2026 → FY 编号 = 起始年 - 1999。"""
    year_start = month_first.year if month_first.month >= 4 else month_first.year - 1
    return year_start - 1999


def _hide_col(col_rng):
    try:
        col_rng.api.EntireColumn.OutlineLevel = 2
    except Exception:
        pass
    hidden_ok = False
    try:
        col_rng.api.EntireColumn.Hidden = True
        hidden_ok = True
    except Exception:
        pass
    if not hidden_ok:
        try:
            col_rng.column_width = 0
        except Exception:
            pass


def _show_col(col_rng, target_width):
    """mac 上 Hidden 不可用：若当前宽 < 1，用 target_width 恢复。"""
    hidden_ok = False
    try:
        col_rng.api.EntireColumn.Hidden = False
        hidden_ok = True
    except Exception:
        pass
    try:
        col_rng.api.EntireColumn.OutlineLevel = 1
    except Exception:
        pass
    if not hidden_ok:
        try:
            cur = col_rng.column_width
            if cur is None or float(cur) < 1:
                col_rng.column_width = target_width
                return True
        except Exception:
            pass
    return False


def apply_big_month_visibility(ws, month_first):
    """
    大表 sheet 隐藏控制（按主路径识别的产品块）：
    1. 月份列：每个产品块只保留最近 BIG_MAX_VISIBLE_MONTHS 个月可见，更早的隐藏。
    2. 年度列：row3 形如 'FYxx*' 且 xx < 当前财年的列全部隐藏（'预测' 等无 FY
       编号的保留——通常是 FY27 的预测/累计）。
    隐藏同时设 OutlineLevel=2（Windows Excel 打开后才会出现 +/- 折叠按钮；
    mac API 不支持，退化为单纯隐藏）。
    """
    last_col = ws.used_range.last_cell.column
    row_data = read_rows_bulk(ws, [ROW_LABEL, ROW_PRODUCT, ROW_TYPE, ROW_VALUE], last_col)
    row3  = row_data[ROW_LABEL]
    row61 = row_data[ROW_PRODUCT]
    row62 = row_data[ROW_TYPE]
    row63 = row_data[ROW_VALUE]

    SKIP = {'国内  人民币千元', '海外  美元千元'}
    groups = {}
    month_cols_set = set()
    for col_idx in range(last_col):
        if row62[col_idx] != '月份':
            continue
        d = parse_date_value(row63[col_idx])
        if d is None:
            continue
        month_cols_set.add(col_idx + 1)
        pname = row61[col_idx]
        if not isinstance(pname, str) or not pname.strip() or pname.strip() in SKIP:
            continue
        groups.setdefault(pname.strip(), []).append((col_idx + 1, d))

    notes = []

    # ── 1) 月份列：每个产品块只留最近 N 个月可见 ──────────────────────
    for product_name, cols in groups.items():
        cols.sort(key=lambda x: x[1])
        if len(cols) <= BIG_MAX_VISIBLE_MONTHS:
            notes.append(f'[{product_name}] 月份仅{len(cols)}列，全部可见')
            continue

        visible_cols = {c for c, _ in cols[-BIG_MAX_VISIBLE_MONTHS:]}
        # 目标列宽：产品块内任一可见列当前非 0 宽度做标杆
        target_width = MONTH_COL_WIDTH
        for c in visible_cols:
            try:
                w = ws.range(ws.cells(1, c), ws.cells(1, c)).column_width
                if w and float(w) >= 1:
                    target_width = float(w)
                    break
            except Exception:
                pass

        hidden_letters, restored_letters = [], []
        for col, dt in cols:
            col_rng = ws.range(ws.cells(1, col), ws.cells(1, col))
            if col in visible_cols:
                if _show_col(col_rng, target_width):
                    restored_letters.append(f'{xw.utils.col_name(col)}({dt})')
            else:
                _hide_col(col_rng)
                hidden_letters.append(f'{xw.utils.col_name(col)}({dt})')

        note = f'[{product_name}] 月份隐藏 {len(hidden_letters)} 列：{", ".join(hidden_letters)}'
        if restored_letters:
            note += f'；恢复可见 {len(restored_letters)} 列宽({target_width:.2f})：{", ".join(restored_letters)}'
        notes.append(note)

    # ── 2) 年度列：row3='FYxx*' 且 xx < 当前财年 → 隐藏 ────────────
    current_fy = current_fy_number(month_first)
    fy_pat = re.compile(r'^FY(\d{2,})')
    year_hidden = []
    for col_idx in range(last_col):
        col = col_idx + 1
        if col in month_cols_set:
            continue
        val = row3[col_idx]
        if not isinstance(val, str):
            continue
        m = fy_pat.match(val.strip())
        if not m:
            continue
        fy = int(m.group(1))
        if fy >= current_fy:
            continue
        col_rng = ws.range(ws.cells(1, col), ws.cells(1, col))
        _hide_col(col_rng)
        year_hidden.append(f'{xw.utils.col_name(col)}({val.strip()})')

    notes.append(f'年度列隐藏 {len(year_hidden)} 个 (FY<{current_fy})：{", ".join(year_hidden)}' if year_hidden
                 else f'年度列：无 FY<{current_fy} 可隐藏')

    for n in notes:
        print(f'  {n}')


def _normalize_row(data, expected_len):
    """
    把 xlwings 按行读回来的数据（value 或 formula）统一成长度为 expected_len 的 1D 列表。
    xlwings 在不同场景下可能返回：
      - 单元素（非列表）
      - 一维列表/元组
      - 嵌套列表/元组（形如 ((v1, v2, ...),) 或 [[v1, v2, ...]]）
    """
    if not isinstance(data, (list, tuple)):
        data = [data]
    elif len(data) > 0 and isinstance(data[0], (list, tuple)):
        data = list(data[0])
    else:
        data = list(data)
    if len(data) < expected_len:
        data = data + [None] * (expected_len - len(data))
    return data


def process_ppt_sheet(ws, big_month_map=None, month_first=None):
    """
    将 PPT sheet 第47行的硬编码月份标签（形如 '4月'、'12月'）统一替换为 =<同列字母>3 公式，
    使 PPT 的月份表头随大表自动滚动（Pattern A）。
    此操作幂等：已是公式的单元格不再处理。
    """
    last_col = ws.used_range.last_cell.column

    row47_values   = ws.range(ws.cells(PPT_TABLE_ROW, 1),
                              ws.cells(PPT_TABLE_ROW, last_col)).value
    row47_formulas = ws.range(ws.cells(PPT_TABLE_ROW, 1),
                              ws.cells(PPT_TABLE_ROW, last_col)).formula
    row3_formulas  = ws.range(ws.cells(3, 1),
                              ws.cells(3, last_col)).formula

    row47_values   = _normalize_row(row47_values,   last_col)
    row47_formulas = _normalize_row(row47_formulas, last_col)
    row3_formulas  = _normalize_row(row3_formulas,  last_col)

    converted = []
    skipped_no_row3 = []

    for idx in range(last_col):
        val = row47_values[idx]
        fml = row47_formulas[idx]
        # 跳过已经是公式的单元格（Pattern A）
        if isinstance(fml, str) and fml.startswith('='):
            continue
        if not isinstance(val, str) or not MONTH_LABEL_RE.match(val.strip()):
            continue

        col = idx + 1
        col_letter = xw.utils.col_name(col)
        row3_fml = row3_formulas[idx]

        # 第3行必须有公式（理应指向大表），否则跳过以避免显示空值
        if not (isinstance(row3_fml, str) and row3_fml.startswith('=')):
            skipped_no_row3.append((col_letter, val, row3_fml))
            continue

        ws.cells(PPT_TABLE_ROW, col).formula = f'={col_letter}3'
        converted.append((col_letter, val))

    if converted:
        desc = ', '.join(f'{cl}47({v}→={cl}3)' for cl, v in converted)
        print(f'  第47行转换为公式 {len(converted)} 格：{desc}')
    else:
        print('  第47行已全部为公式（Pattern A），无需转换。')

    if skipped_no_row3:
        print(f'  ⚠️ 以下列第3行无公式，跳过转换：{skipped_no_row3}')

    if big_month_map and month_first:
        sync_ppt_month_columns(ws, big_month_map, month_first)


def sync_ppt_month_columns(ws, big_month_map, month_first):
    """
    PPT sheet 的第3行引用大表第3行。大表追加月份列后，PPT 不会自动新增列；
    这里根据已存在的相邻引用补齐缺失月份列。
    """
    last_col = ws.used_range.last_cell.column
    last_row = ws.used_range.last_cell.row
    row3_formulas = ws.range(ws.cells(3, 1), ws.cells(3, last_col)).formula
    row3_formulas = _normalize_row(row3_formulas, last_col)

    refs_by_sheet = {}
    for idx, formula in enumerate(row3_formulas):
        parsed = parse_big_row3_ref(formula)
        if not parsed:
            continue
        sheet_name, big_col = parsed
        refs_by_sheet.setdefault(sheet_name, {})[big_col] = idx + 1

    inserted = []
    corrected = []

    for big_sheet_name, big_month_cols in big_month_map.items():
        if big_sheet_name not in refs_by_sheet:
            continue
        refs = refs_by_sheet[big_sheet_name]
        month_cols = [col for col, dt in big_month_cols if dt <= month_first]

        for big_col in month_cols:
            if big_col in refs:
                continue

            # 情况1：已有一列被 Excel 公式追踪到了分隔列/下一列，直接改回缺失月份列。
            next_big_col = big_col + 1
            if next_big_col in refs:
                ppt_col = refs.pop(next_big_col)
                set_ppt_month_formulas(ws, ppt_col, big_sheet_name, big_col)
                refs[big_col] = ppt_col
                corrected.append(
                    f'{ws.name}:{xw.utils.col_name(ppt_col)} -> '
                    f'{big_sheet_name}!{xw.utils.col_name(big_col)}3'
                )
                continue

            # 情况2：PPT 有上月列，缺本月列，插入一列。
            prev_big_col = big_col - 1
            if prev_big_col in refs:
                source_ppt_col = refs[prev_big_col]
                insert_col = source_ppt_col + 1
                ws.range(ws.cells(1, insert_col), ws.cells(last_row, insert_col)).insert('right')
                ws.range(ws.cells(1, source_ppt_col), ws.cells(last_row, source_ppt_col)).copy(
                    ws.range(ws.cells(1, insert_col), ws.cells(last_row, insert_col))
                )
                set_ppt_month_formulas(ws, insert_col, big_sheet_name, big_col)
                try:
                    source_width = ws.range(ws.cells(1, source_ppt_col), ws.cells(1, source_ppt_col)).column_width
                    if source_width and source_width >= 2:
                        ws.range(ws.cells(1, insert_col), ws.cells(last_row, insert_col)).column_width = source_width
                except Exception:
                    pass

                normal_source_col = source_ppt_col - 1
                if normal_source_col >= 1:
                    copy_ppt_table_column(ws, normal_source_col, source_ppt_col)
                    set_ppt_month_formulas(ws, source_ppt_col, big_sheet_name, prev_big_col)

                # 插列后，当前 sheet 内右侧 PPT 列号整体右移。
                for sheet_refs in refs_by_sheet.values():
                    for ref_big_col, ppt_col in list(sheet_refs.items()):
                        if ppt_col >= insert_col:
                            sheet_refs[ref_big_col] = ppt_col + 1
                refs[big_col] = insert_col
                inserted.append(
                    f'{ws.name}:{xw.utils.col_name(insert_col)} -> '
                    f'{big_sheet_name}!{xw.utils.col_name(big_col)}3'
                )
                continue

    if inserted:
        print(f'  PPT新增月份列 {len(inserted)} 个：' + '；'.join(inserted))
    if corrected:
        print(f'  PPT修正月份引用 {len(corrected)} 个：' + '；'.join(corrected))
    if not inserted and not corrected:
        print('  PPT月份列已与大表同步。')

    normalize_ppt_month_columns(ws, refs_by_sheet, big_month_map, month_first)


def normalize_ppt_month_columns(ws, refs_by_sheet, big_month_map, month_first):
    """
    1. 表格区只让最后一个月份列保留特殊格式；旧最后月变回普通月格式。
    2. 每个 PPT 表最多放出最近 6 个月，早于这 6 个月的月份列隐藏。
    """
    adjusted_format = []
    visibility_notes = []

    for big_sheet_name, refs in refs_by_sheet.items():
        big_month_cols = [
            (col, dt) for col, dt in big_month_map.get(big_sheet_name, [])
            if dt <= month_first and col in refs
        ]
        if not big_month_cols:
            continue

        big_month_cols.sort(key=lambda x: x[1])
        ppt_month_cols = [(big_col, refs[big_col], dt) for big_col, dt in big_month_cols]

        # 最后一个月列是特殊格式；倒数第二列如果之前也被复制成了特殊格式，
        # 用更早的普通月份列覆盖 47-84 行格式/公式，再恢复表头引用。
        if len(ppt_month_cols) >= 3:
            normal_source_ppt_col = ppt_month_cols[-3][1]
            old_last_big_col, old_last_ppt_col, _ = ppt_month_cols[-2]
            copy_ppt_table_column(ws, normal_source_ppt_col, old_last_ppt_col)
            set_ppt_month_formulas(ws, old_last_ppt_col, big_sheet_name, old_last_big_col)
            adjusted_format.append(xw.utils.col_name(old_last_ppt_col))

        visible_cols = {ppt_col for _, ppt_col, _ in ppt_month_cols[-PPT_MAX_VISIBLE_MONTHS:]}
        visible_widths = []
        for _, ppt_col, _ in ppt_month_cols:
            if ppt_col not in visible_cols:
                continue
            try:
                width = ws.range(ws.cells(1, ppt_col), ws.cells(1, ppt_col)).column_width
            except Exception:
                width = None
            if (
                width is not None
                and PPT_MIN_MONTH_COL_WIDTH <= float(width) <= PPT_MAX_MONTH_COL_WIDTH
            ):
                visible_widths.append(float(width))

        target_width = (
            sorted(visible_widths)[len(visible_widths) // 2]
            if visible_widths else PPT_DEFAULT_MONTH_COL_WIDTH
        )

        for _, ppt_col, dt in ppt_month_cols:
            col_range = ws.range(ws.cells(1, ppt_col), ws.cells(PPT_TABLE_LAST_ROW, ppt_col))
            if ppt_col in visible_cols:
                try:
                    col_range.api.EntireColumn.Hidden = False
                except Exception:
                    pass
                try:
                    width = float(col_range.column_width)
                except Exception:
                    width = None
                if width is None or width < PPT_MIN_MONTH_COL_WIDTH or width > PPT_MAX_MONTH_COL_WIDTH:
                    col_range.column_width = target_width
                    visibility_notes.append(f'修正{xw.utils.col_name(ppt_col)}列宽({dt})={target_width}')
                visibility_notes.append(f'可见{xw.utils.col_name(ppt_col)}({dt})')
            else:
                try:
                    col_range.api.EntireColumn.Hidden = True
                except Exception:
                    col_range.column_width = 0
                visibility_notes.append(f'隐藏{xw.utils.col_name(ppt_col)}({dt})')

        # 最新月份右侧是表格分隔列，不是月份列。PPT 截图会多截一列保留右边框，
        # 因此这里显式恢复窄列宽，避免被月份列格式/列宽复制成宽列。
        last_visible_ppt_col = ppt_month_cols[-1][1]
        sep_col = last_visible_ppt_col + 1
        sep_col_letter = xw.utils.col_name(sep_col)
        try:
            ws.range(ws.cells(1, sep_col), ws.cells(1, sep_col)).api.EntireColumn.Hidden = False
        except Exception:
            pass
        try:
            ws.range(f'{sep_col_letter}:{sep_col_letter}').column_width = PPT_SEPARATOR_COL_WIDTH
        except Exception:
            try:
                ws.range(ws.cells(1, sep_col), ws.cells(1, sep_col)).column_width = PPT_SEPARATOR_COL_WIDTH
            except Exception:
                pass
        visibility_notes.append(f'分隔{sep_col_letter}列宽={PPT_SEPARATOR_COL_WIDTH}')

    if adjusted_format:
        print(f'  PPT旧最后月格式已恢复为普通月份列：{adjusted_format}')
    if visibility_notes:
        print(f'  PPT月份显示控制（最多{PPT_MAX_VISIBLE_MONTHS}个月）：' + '；'.join(visibility_notes))


def main():
    target_date = get_previous_month_last_day()
    month_first = get_month_first(target_date)

    m3 = month_first
    m2 = prev_month_first(m3)
    m1 = prev_month_first(m2)
    print(f'目标日期（上月最后一天）：{target_date}，目标月份：{m3}，前一月：{m2}，前两月：{m1}')

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(TEMPLATE_PATH)
        big_sheets = [s for s in wb.sheets if '大表' in s.name]
        ppt_sheets = [s for s in wb.sheets if 'PPT' in s.name]
        print(f'找到含"大表"的工作表：{[s.name for s in big_sheets]}')
        print(f'找到含"PPT"的工作表：{[s.name for s in ppt_sheets]}\n')

        for ws in big_sheets:
            print(f'── 处理大表工作表：{ws.name} ──')
            process_big_sheet(ws, month_first)
            print()

        for ws in big_sheets:
            print(f'── 大表月份隐藏/组合：{ws.name} ──')
            apply_big_month_visibility(ws, month_first)
            print()

        big_month_map = {ws.name: get_big_month_cols(ws) for ws in big_sheets}

        for ws in ppt_sheets:
            print(f'── 处理PPT工作表：{ws.name} ──')
            process_ppt_sheet(ws, big_month_map, month_first)
            print()

        wb.save()
        wb.close()
        print('✅所有大表与PPT工作表处理完成，文件已保存。')
    except Exception as e:
        print(f'❌错误：{e}')
        raise
    finally:
        try:
            app.quit()
        except Exception:
            pass


if __name__ == '__main__':
    main()
