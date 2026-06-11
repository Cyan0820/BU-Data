"""
月度预测版本对比 — 自动生成"月初版本 vs 当前最新版"差异报告

输入:
  /Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/月度预测历史.duckdb
  表: 递延第六步当年数据
  关键字段: 生成日期, 二级游戏名称, 四级游戏名称, 入账科目, 入账科目二级分类,
            月份, 金额(=不递延), 递延后金额(=递延), 财年

输出:
  /Users/yuqingchen/Desktop/LX系统化/输出/月度预测版本对比_<yyyymmdd>.xlsx
  Sheets:
    - 本月_<YYYY年MM月>: 当月对比 (新版本 / 旧版本 / 差异 三段, 每段并排 递延 | 不递延)
    - FY26汇总 / FY27汇总: 所在财年累计对比

口径说明:
  - 左半=递延后金额, 右半=原始金额(不递延)
  - 自动排除 四级游戏名称 含"还原"的行(M2G台湾-还原 / StarG台湾-还原 双计修正)

版本选择:
  - 新版本 = 月度预测历史 中最新的 生成日期
  - 旧版本 = 根据新版本所在日期段, 自动选取对比基准:
      * 新版本在月末(day>=15) → 旧版本=同月月初(day<15)的最后一版
      * 新版本在月初(day<15)  → 旧版本=上一个月的最后一版
  - 若期望区间内没有版本, 退化为整个数据中比新版本早的最近一版
"""
from __future__ import annotations

import duckdb
import pandas as pd
from datetime import datetime
from pathlib import Path
from typing import Optional
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DB_PATH = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/月度预测历史.duckdb'
OUTPUT_DIR = Path('/Users/yuqingchen/Desktop/LX系统化/输出')

# 输出顺序 (与既有月报模板对齐)
GAMES = ['K3国服', 'M2G', 'M2G欧美', 'M2国服', 'ROR国服', 'SG1国服', 'StarG',
         'StarG东南亚', 'Star国服', 'UWMG', 'UWM国服', 'UWM港台', 'X36国服', 'X41']

# 行结构: (入账科目, 入账科目二级分类 or None, 是否为计算行)
ROW_LAYOUT = [
    ('流水',       None,         False),
    ('流水',       '-国服IOS',   False),
    ('流水',       '-国服安卓',  False),
    ('流水',       '-国服官网',  False),
    ('流水',       '-国服三星',  False),
    ('收入',       None,         False),
    ('收入',       '-国服IOS',   False),
    ('收入',       '-国服安卓',  False),
    ('收入',       '-国服官网',  False),
    ('收入',       '-国服三星',  False),
    ('变动成本',   None,         True),   # 计算: 渠道+CP+IP+市场+客服+手续+其他+运维
    ('运维成本',   None,         False),
    ('渠道成本',   None,         False),
    ('渠道成本',   '-国服IOS',   False),
    ('渠道成本',   '-国服安卓',  False),
    ('渠道成本',   '-国服官网',  False),
    ('渠道成本',   '-国服三星',  False),
    ('市场投入',   None,         False),
    ('市场投入',   '买量成本',   False),
    ('市场投入',   '营销费用',   False),
    ('CP成本',     None,         False),
    ('CP成本',     'CP分成1-分成金额', False),
    ('CP成本',     'CP分成3-分成金额', False),
    ('IP成本',     None,         False),
    ('IP成本',     'IP分成1-分成金额', False),
    ('IP成本',     'IP分成2-分成金额', False),
    ('IP成本',     'IP分成3-版权摊销', False),
    ('IP成本',     'IP分成4-其他', False),
    ('客服&信息处理', None,      False),
    ('手续费',     None,         False),
    ('其他费用',   None,         False),
    ('毛利',       None,         True),   # 计算: 收入 + 变动成本
    ('毛利率',     None,         True),   # 计算: 毛利 / 收入
]

# 父行 → 子分类清单(库里只有子分类落库, 父行 = 子分类求和)
PARENT_CHILDREN = {
    '流水':     ['-国服IOS', '-国服安卓', '-国服官网', '-国服三星'],
    '收入':     ['-国服IOS', '-国服安卓', '-国服官网', '-国服三星'],
    '渠道成本': ['-国服IOS', '-国服安卓', '-国服官网', '-国服三星'],
    '市场投入': ['买量成本', '营销费用'],
    'CP成本':   ['CP分成1-分成金额', 'CP分成3-分成金额'],
    'IP成本':   ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他'],
}

# 变动成本 = 这些 入账科目 父行之和
# (注意: 客服&信息处理 已在 load_pivot 中并入 客服&信息处理, 这里不重复)
VARIABLE_COST_ITEMS = ['渠道成本', 'CP成本', 'IP成本', '市场投入',
                       '客服&信息处理', '手续费', '其他费用', '运维成本']

# 客服&信息处理 + 客服&信息处理 → 统一并入"客服&信息处理"显示
CUSTOMER_SERVICE_ITEMS = ['客服&信息处理', '客服&信息处理']

# 版本对比表列宽。数据列原来是 12，金额较大时 Excel 容易显示为 ####。
LABEL_COL_WIDTH = 16
SUB_LABEL_COL_WIDTH = 22
DATA_COL_WIDTH = 16
TOTAL_COL_WIDTH = 18
GAP_COL_WIDTH = 2


# ---------- 数据读取 ----------

MONTH_SPLIT_DAY = 15  # day<15 算月初, day>=15 算月末

def get_two_versions(con) -> tuple[str, str]:
    """根据新版本所在日期段, 选择合适的旧版本作为对比基准"""
    dates = con.execute(
        "SELECT DISTINCT 生成日期 FROM 递延第六步当年数据 ORDER BY 生成日期"
    ).fetchdf()['生成日期'].tolist()

    if len(dates) < 2:
        raise RuntimeError(f'至少需要 2 个版本, 实际只有 {len(dates)} 个')

    latest = dates[-1]
    latest_dt = pd.to_datetime(latest)
    same_month = latest_dt.strftime('%Y-%m')
    prev_month = (latest_dt.to_period('M') - 1).strftime('%Y-%m')

    def month_of(d): return pd.to_datetime(d).strftime('%Y-%m')
    def day_of(d):   return pd.to_datetime(d).day

    if latest_dt.day >= MONTH_SPLIT_DAY:
        # 新版本是月末跑 → 旧版本 = 同月月初最后一版
        candidates = [d for d in dates
                      if month_of(d) == same_month
                      and day_of(d) < MONTH_SPLIT_DAY]
        scope = f'同月月初(< {MONTH_SPLIT_DAY}日)'
    else:
        # 新版本是月初跑 → 旧版本 = 上月最后一版
        candidates = [d for d in dates if month_of(d) == prev_month]
        scope = f'上月({prev_month})整月'

    if candidates:
        old = max(candidates)
    else:
        # 兜底: 在期望窗口里没有版本, 取整体里比新版早的最近一版
        fallback = [d for d in dates if d < latest]
        if not fallback:
            raise RuntimeError(f'找不到比新版本({latest})更早的版本可对比')
        old = max(fallback)
        print(f'⚠️ {scope} 没找到候选版本, 已回退为整体最近的早一版: {old}')

    return old, latest


def load_pivot(con, gen_date: str, period_filter: str) -> pd.DataFrame:
    """
    加载一个版本的数据, 透视为 (入账科目, 入账科目二级分类) × 二级游戏名称
    period_filter: 形如 "strftime(月份,'%Y-%m')='2026-05'" 或 "财年='FY26'"
    自动排除"还原"四级
    返回两个 DataFrame: (递延, 不递延), 每个都是 wide 透视表
    """
    sql = f"""
    SELECT 二级游戏名称, 入账科目, 入账科目二级分类,
           SUM(递延后金额) AS 递延后, SUM(金额) AS 原始
    FROM 递延第六步当年数据
    WHERE 生成日期 = '{gen_date}'
      AND COALESCE(四级游戏名称,'') NOT LIKE '%还原%'
      AND {period_filter}
    GROUP BY 1,2,3
    """
    df = con.execute(sql).fetchdf()

    # 客服 两个口径合并
    df.loc[df['入账科目'].isin(CUSTOMER_SERVICE_ITEMS), '入账科目'] = '客服&信息处理'
    df.loc[df['入账科目'] == '客服&信息处理', '入账科目二级分类'] = None
    df = df.groupby(['二级游戏名称', '入账科目', '入账科目二级分类'],
                    dropna=False, as_index=False)[['递延后', '原始']].sum()

    return df


def build_value_lookup(df: pd.DataFrame, kind: str) -> dict:
    """
    返回 {(入账科目, 二级分类_or_None, 二级游戏名称): value}
    kind ∈ {'递延后', '原始'}
    """
    out = {}
    for _, r in df.iterrows():
        key = (r['入账科目'],
               r['入账科目二级分类'] if pd.notna(r['入账科目二级分类']) else None,
               r['二级游戏名称'])
        out[key] = r[kind] if pd.notna(r[kind]) else 0.0
    return out


def compute_row_value(item: str, sub: Optional[str], game: str, lookup: dict) -> float:
    """计算单个 (item, sub, game) 的值, 含派生项"""
    # 派生项: 变动成本 = 所有变动成本类父行合计
    if item == '变动成本':
        return sum(compute_row_value(vc, None, game, lookup)
                   for vc in VARIABLE_COST_ITEMS)

    # 派生项: 毛利 = 收入 + 变动成本(负数)
    if item == '毛利':
        revenue = compute_row_value('收入', None, game, lookup)
        var_cost = compute_row_value('变动成本', None, game, lookup)
        return revenue + var_cost

    # 派生项: 毛利率 = 毛利 / 收入
    if item == '毛利率':
        revenue = compute_row_value('收入', None, game, lookup)
        if revenue == 0:
            return 0.0
        gross = compute_row_value('毛利', None, game, lookup)
        return gross / revenue

    # 父行: 库里无父行落库, 回退为子分类求和
    if sub is None and item in PARENT_CHILDREN:
        direct = lookup.get((item, None, game), None)
        if direct is not None and direct != 0:
            return direct
        return sum(lookup.get((item, s, game), 0.0)
                   for s in PARENT_CHILDREN[item])

    # 叶子行: 直接取
    return lookup.get((item, sub, game), 0.0)


# ---------- Excel 输出 ----------

THIN = Side(border_style='thin', color='CCCCCC')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def write_block(ws, start_row: int, title: str, version_label: str,
                lookup_def: dict, lookup_raw: dict, color: str):
    """
    写一个段(新版本/旧版本/差异), 双口径并排
    布局:
      cols A-B : 入账科目 / 二级分类
      cols C-Q : 14游戏 + 合计  (递延)
      col  R   : 空隔
      cols S-AG: 14游戏 + 合计  (不递延)
    """
    # 段标题行
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=11, color='FFFFFF')
    ws.cell(row=start_row, column=1).fill = PatternFill('solid', fgColor=color)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=17)
    ws.cell(row=start_row, column=19, value=f'{title}（不递延）').font = Font(bold=True, size=11, color='FFFFFF')
    ws.cell(row=start_row, column=19).fill = PatternFill('solid', fgColor=color)
    ws.merge_cells(start_row=start_row, start_column=19, end_row=start_row, end_column=33)

    # 版本说明行
    info_row = start_row + 1
    ws.cell(row=info_row, column=1, value=version_label).font = Font(italic=True, size=9, color='666666')
    ws.merge_cells(start_row=info_row, start_column=1, end_row=info_row, end_column=17)
    ws.cell(row=info_row, column=19, value=version_label).font = Font(italic=True, size=9, color='666666')
    ws.merge_cells(start_row=info_row, start_column=19, end_row=info_row, end_column=33)

    # 表头
    hdr_row = start_row + 2
    bold = Font(bold=True)
    grey = PatternFill('solid', fgColor='E7E6E6')
    for ws_col, val in [(1, '入账科目'), (2, '入账科目二级分类')]:
        c = ws.cell(row=hdr_row, column=ws_col, value=val)
        c.font = bold; c.fill = grey; c.alignment = Alignment(horizontal='center')
    # 递延游戏列
    for i, g in enumerate(GAMES):
        c = ws.cell(row=hdr_row, column=3 + i, value=g)
        c.font = bold; c.fill = grey; c.alignment = Alignment(horizontal='center')
    ws.cell(row=hdr_row, column=17, value='合计').font = bold
    ws.cell(row=hdr_row, column=17).fill = grey
    ws.cell(row=hdr_row, column=17).alignment = Alignment(horizontal='center')
    # 不递延游戏列
    for i, g in enumerate(GAMES):
        c = ws.cell(row=hdr_row, column=19 + i, value=g)
        c.font = bold; c.fill = grey; c.alignment = Alignment(horizontal='center')
    ws.cell(row=hdr_row, column=33, value='合计').font = bold
    ws.cell(row=hdr_row, column=33).fill = grey
    ws.cell(row=hdr_row, column=33).alignment = Alignment(horizontal='center')

    # 数据行
    data_start = hdr_row + 1
    for r_idx, (item, sub, _is_calc) in enumerate(ROW_LAYOUT):
        r = data_start + r_idx
        ws.cell(row=r, column=1, value=item)
        ws.cell(row=r, column=2, value=sub if sub else '')

        is_rate = (item == '毛利率')
        fmt = '0.00%' if is_rate else '#,##0'

        # 递延口径
        total_def = 0.0
        for i, g in enumerate(GAMES):
            v = compute_row_value(item, sub, g, lookup_def)
            c = ws.cell(row=r, column=3 + i, value=v)
            c.number_format = fmt
            if not is_rate:
                total_def += v
        # 合计 (毛利率: 用合计的毛利/合计的收入, 而不是各游戏毛利率求和)
        if is_rate:
            tot_gross = sum(compute_row_value('毛利', None, g, lookup_def) for g in GAMES)
            tot_rev = sum(compute_row_value('收入', None, g, lookup_def) for g in GAMES)
            total_def = tot_gross / tot_rev if tot_rev else 0.0
        c = ws.cell(row=r, column=17, value=total_def)
        c.font = bold; c.number_format = fmt

        # 不递延口径
        total_raw = 0.0
        for i, g in enumerate(GAMES):
            v = compute_row_value(item, sub, g, lookup_raw)
            c = ws.cell(row=r, column=19 + i, value=v)
            c.number_format = fmt
            if not is_rate:
                total_raw += v
        if is_rate:
            tot_gross = sum(compute_row_value('毛利', None, g, lookup_raw) for g in GAMES)
            tot_rev = sum(compute_row_value('收入', None, g, lookup_raw) for g in GAMES)
            total_raw = tot_gross / tot_rev if tot_rev else 0.0
        c = ws.cell(row=r, column=33, value=total_raw)
        c.font = bold; c.number_format = fmt

    return data_start + len(ROW_LAYOUT)  # 下一段起始行


def build_diff_lookup(new_lookup: dict, old_lookup: dict) -> dict:
    """逐 key 计算 new - old, 自动补 0"""
    all_keys = set(new_lookup.keys()) | set(old_lookup.keys())
    return {k: new_lookup.get(k, 0.0) - old_lookup.get(k, 0.0) for k in all_keys}


def write_sheet(wb: Workbook, sheet_name: str,
                period_label: str, period_filter: str,
                old_date: str, new_date: str, con,
                old_label: str = '旧版', new_label: str = '新版'):
    """生成一个对比 sheet"""
    new_df = load_pivot(con, new_date, period_filter)
    old_df = load_pivot(con, old_date, period_filter)

    new_def = build_value_lookup(new_df, '递延后')
    new_raw = build_value_lookup(new_df, '原始')
    old_def = build_value_lookup(old_df, '递延后')
    old_raw = build_value_lookup(old_df, '原始')

    diff_def = build_diff_lookup(new_def, old_def)
    diff_raw = build_diff_lookup(new_raw, old_raw)

    ws = wb.create_sheet(sheet_name)

    # 标题
    ws.cell(row=1, column=1, value=f'{sheet_name} 月度预测版本对比').font = Font(bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=33)
    ws.cell(row=2, column=1,
            value=f'统计期: {period_label}   |   排除还原口径   |   左半=递延后金额, 右半=原始金额(不递延)'
            ).font = Font(italic=True, color='666666')
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=33)

    # 三段
    next_row = 4
    next_row = write_block(ws, next_row, new_label,
                           f'生成时间: {new_date}',
                           new_def, new_raw, color='1F4E78')
    next_row += 2
    next_row = write_block(ws, next_row, old_label,
                           f'生成时间: {old_date}',
                           old_def, old_raw, color='548235')
    next_row += 2
    write_block(ws, next_row, '差异(新-旧)',
                f'{new_date} 减 {old_date}',
                diff_def, diff_raw, color='C00000')

    # 列宽: 数据列给足宽度, 避免大金额显示为 ####。
    ws.column_dimensions['A'].width = LABEL_COL_WIDTH
    ws.column_dimensions['B'].width = SUB_LABEL_COL_WIDTH
    for i in range(3, 18):
        ws.column_dimensions[get_column_letter(i)].width = (
            TOTAL_COL_WIDTH if i == 17 else DATA_COL_WIDTH
        )
    ws.column_dimensions['R'].width = GAP_COL_WIDTH
    for i in range(19, 34):
        ws.column_dimensions[get_column_letter(i)].width = (
            TOTAL_COL_WIDTH if i == 33 else DATA_COL_WIDTH
        )
    ws.freeze_panes = 'C5'


# ---------- 主流程 ----------

def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    con = duckdb.connect(DB_PATH, read_only=True)

    old_date, new_date = get_two_versions(con)

    # 决定段落标签
    new_dt = pd.to_datetime(new_date)
    old_dt = pd.to_datetime(old_date)
    if new_dt.day >= MONTH_SPLIT_DAY:
        new_label = f'月末新版({new_dt.strftime("%Y-%m-%d")})'
        old_label = f'月初旧版({old_dt.strftime("%Y-%m-%d")})'
    else:
        new_label = f'本月初新版({new_dt.strftime("%Y-%m-%d")})'
        old_label = f'上月末旧版({old_dt.strftime("%Y-%m-%d")})'
    print(f'旧版本: {old_date}  →  新版本: {new_date}')
    print(f'  ({old_label}  →  {new_label})')

    # 本月 = 最新版生成时所在月
    target_month = new_dt.strftime('%Y-%m')
    target_label = new_dt.strftime('%Y年%m月')

    # 找出库里所有财年
    fys = con.execute(
        f"""SELECT DISTINCT 财年 FROM 递延第六步当年数据
            WHERE 生成日期='{new_date}' AND 财年 IS NOT NULL
            ORDER BY 财年"""
    ).fetchdf()['财年'].tolist()

    wb = Workbook()
    wb.remove(wb.active)  # 删除默认 sheet

    # 本月对比
    write_sheet(wb, f'本月_{target_label}', target_label,
                f"strftime(月份, '%Y-%m') = '{target_month}'",
                old_date, new_date, con,
                old_label=old_label, new_label=new_label)

    # 各财年汇总
    for fy in fys:
        write_sheet(wb, f'{fy}汇总', fy,
                    f"财年 = '{fy}'",
                    old_date, new_date, con,
                    old_label=old_label, new_label=new_label)

    # 桌面: 带日期后缀(留档); LX输出: 不带后缀(常用)
    desktop_path = Path('/Users/yuqingchen/Desktop') / f'月度预测版本对比_{datetime.now().strftime("%Y%m%d")}.xlsx'
    stable_path = OUTPUT_DIR / '月度预测版本对比.xlsx'
    wb.save(desktop_path)
    wb.save(stable_path)
    print(f'已生成: {desktop_path}')
    print(f'已生成: {stable_path}')
    con.close()


if __name__ == '__main__':
    main()
