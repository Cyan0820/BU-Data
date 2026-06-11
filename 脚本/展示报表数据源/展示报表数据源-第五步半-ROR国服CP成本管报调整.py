#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
展示报表数据源 - 第5.2步
针对 ROR国服 CP成本，25年12月起管报口径应为0。
读取第四步 DuckDB + FY26存档 + 月度预测 db，自动生成两类管报调整对冲行：

  ① 月度/日度混合对冲（数据源标识=手工）：
     以"今天 - DAILY_WINDOW_DAYS"所在月份为分界：
       · 该月份及之后 → 按"日期"对冲（每日一行，日列/月列均归零）
       · 之前的月份   → 按"月份"对冲（日期留空，仅月列归零）
  ② FY27预测对冲（数据源标识=FY27预测）：
     读取 月度预测历史.duckdb 最新版 ROR国服 CP成本 FY27 总额，生成单行对冲；

两者分别写入 管报调整.xlsx 的：
  - ROR国服-CP成本        （日度+月度对冲）
  - ROR国服-CP成本-预测   （预测对冲）
其他 sheet 保留，由第六步自动并入数据源。

注：FY27预算列的对冲仍由 长期调整 sheet 手动维护（每次预算调整时同步）。
"""

import pandas as pd
import duckdb
from pathlib import Path
from datetime import datetime

# ── 路径配置 ────────────────────────────────────────────────────────────────
BASE_DIR        = Path('/Users/yuqingchen/Desktop/LX系统化')
INPUT_DUCKDB    = BASE_DIR / '输出中间数据/展示报表数据源/展示报表数据源-第四步-数据源合并结果.duckdb'
INPUT_ARCHIVE_DUCKDB  = BASE_DIR / '输出中间数据/历史归档/FY26/FY26及以前_存档.duckdb'
INPUT_FORECAST_DUCKDB = BASE_DIR / '输出中间数据/处理月度预测/月度预测历史.duckdb'
FORECAST_TABLE        = '递延第六步当年数据'   # 含「生成日期」，用 MAX 取最新版
OUTPUT_DIR      = BASE_DIR / '输入/handle/手工调整'
OUTPUT_FILE     = OUTPUT_DIR / '管报调整.xlsx'
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ── 参数 ─────────────────────────────────────────────────────────────────────
TARGET_GAME_L2     = 'ROR国服'      # 二级游戏名称
TARGET_SUBJECT     = 'CP成本'       # 考核科目
START_MONTH        = '2025-12-01'   # 起始月份（含）
ZERO_THRESHOLD     = 1.0            # 绝对值低于此值视为已为0，不生成调整行
FORECAST_FY        = 'FY27'         # 预测对冲针对的财年
DAILY_WINDOW_DAYS  = 15             # 最近 N 天所在月份起，按"日"对冲；之前的按"月"对冲

# ── 固定维度（从原数据取到的确定值）────────────────────────────────────────
DIM_L3          = 'ROR国服'
DIM_L2          = 'ROR国服'
DIM_L1          = 'ROR'
DIM_IS_DOMESTIC = '是'
DIM_CURRENCY    = '人民币'
DIM_DATA_SRC    = '月数据'
DIM_DATA_TYPE   = '实际数'
DIM_CALIBER     = '管报调整'
DIM_ACCUM       = '项目累计'
DIM_SOURCE_TAG  = '手工'


def get_fiscal_year(month_str: str) -> str:
    """根据月份字符串（YYYY-MM-DD）返回财年标签，如 FY26。
    财年定义：4月起算，2025-04 ~ 2026-03 = FY26。"""
    dt = pd.to_datetime(month_str)
    fy = dt.year + 1 if dt.month >= 4 else dt.year
    return f'FY{str(fy)[-2:]}'


def compute_forecast_offset(target_fy: str = FORECAST_FY):
    """读取月度预测历史 db 的最新版本，计算 ROR国服 CP成本 target_fy 总额。
    返回 (净值, 对冲行 dict)；若总额绝对值 < ZERO_THRESHOLD 则返回 (净值, None)。"""
    print(f'\n📖 读取预测源: {INPUT_FORECAST_DUCKDB.name} / {FORECAST_TABLE}')
    if not INPUT_FORECAST_DUCKDB.exists():
        print(f'   ⚠️ 文件不存在，跳过预测对冲生成')
        return 0.0, None

    con = duckdb.connect(str(INPUT_FORECAST_DUCKDB), read_only=True)
    latest = con.execute(
        f'SELECT MAX(生成日期) FROM "{FORECAST_TABLE}"'
    ).fetchone()[0]
    print(f'   最新生成日期: {latest}')

    df = con.execute(f"""
        SELECT 月份, 金额
        FROM "{FORECAST_TABLE}"
        WHERE 生成日期 = ?
          AND 二级游戏名称 = ?
          AND 入账科目     = ?
          AND 财年         = ?
        ORDER BY 月份
    """, [latest, TARGET_GAME_L2, TARGET_SUBJECT, target_fy]).df()
    con.close()

    total = float(df['金额'].sum()) if not df.empty else 0.0
    print(f'   {target_fy} ROR国服 CP成本 各月预测（共 {len(df)} 行）')
    for _, r in df.iterrows():
        print(f"     {pd.to_datetime(r['月份']).strftime('%Y-%m')}: {r['金额']:>16,.2f}")
    print(f'   合计净值: {total:,.2f}  ({total/10000:.2f} 万)')

    if abs(total) < ZERO_THRESHOLD:
        print(f'   ✅ 预测净值已为0，无需生成对冲')
        return total, None

    offset_row = {
        '考核科目':   TARGET_SUBJECT,
        '三级游戏名称': DIM_L3,
        '二级游戏名称': DIM_L2,
        '一级游戏名称': DIM_L1,
        '是否国服':   DIM_IS_DOMESTIC,
        '月份':       None,
        '数据来源':   None,
        '数据类型':   None,
        '数据口径':   DIM_CALIBER,
        '币种':       DIM_CURRENCY,
        '财年':       None,
        '日期':       None,
        '数值':       -total,
        '项目累计':   None,
        '数据源标识': f'{target_fy}预测',
    }
    print(f'   ✏️  将生成 {target_fy}预测 对冲行: 数值={-total:,.2f} ({-total/10000:.2f} 万)')
    return total, offset_row


def main():
    print('=' * 60)
    print('📊 ROR国服 CP成本 管报调整生成脚本')
    print('=' * 60)

    # ── ① 日度对冲：读取实际CP成本（第四步 + FY26存档），按"日期"对冲 ──────────
    def _load_actual(db_path: Path, label: str) -> pd.DataFrame:
        if not db_path.exists():
            print(f'   ⚠️ {label} 不存在，跳过')
            return pd.DataFrame(columns=['日期_dt', '月份_dt', '数值'])
        con = duckdb.connect(str(db_path), read_only=True)
        d = con.execute("""
            SELECT 日期, 月份, 数值
            FROM data
            WHERE 二级游戏名称 = ?
              AND 考核科目     = ?
              AND 数据口径     = '不递延理论值'
        """, [TARGET_GAME_L2, TARGET_SUBJECT]).df()
        con.close()
        # 各源日期/月份格式不一（TIMESTAMP vs VARCHAR），先各自转好再 concat，
        # 避免 pd.to_datetime 按第一行格式推断后把其他格式全判为 NaT
        d['日期_dt'] = pd.to_datetime(d['日期'], errors='coerce', format='mixed')
        d['月份_dt'] = pd.to_datetime(d['月份'], errors='coerce', format='mixed')
        d = d[['日期_dt', '月份_dt', '数值']]
        print(f'   📖 {label}: {len(d):,} 行')
        return d

    print('\n📖 读取实际 CP成本 数据源')
    df = pd.concat(
        [_load_actual(INPUT_DUCKDB, '第四步 (当期)'),
         _load_actual(INPUT_ARCHIVE_DUCKDB, 'FY26存档')],
        ignore_index=True,
    )

    start_dt = pd.to_datetime(START_MONTH)
    df = df[df['月份_dt'] >= start_dt].copy()
    # 计算"日/月"分界：今天-DAILY_WINDOW_DAYS 所在月份的 1 号
    today = pd.Timestamp(datetime.now().date())
    cutoff_dt = today - pd.Timedelta(days=DAILY_WINDOW_DAYS)
    cutoff_month_start = cutoff_dt.normalize().replace(day=1)
    print(f'   分界月份: {cutoff_month_start.strftime("%Y-%m")} '
          f'（含此月起按日对冲，之前按月对冲；今日 {today.date()} − {DAILY_WINDOW_DAYS} 天）')

    df_recent = df[df['月份_dt'] >= cutoff_month_start].copy()
    df_old    = df[df['月份_dt'] <  cutoff_month_start].copy()
    print(f'   按日对冲 ({len(df_recent):,} 行) | 按月对冲 ({len(df_old):,} 行)')

    offset_rows = []

    # ① 月度对冲（历史月份，日期留空）
    if not df_old.empty:
        monthly = (
            df_old.groupby('月份_dt', as_index=False)['数值']
            .sum()
            .sort_values('月份_dt')
        )
        monthly.columns = ['月份_dt', '净值']
        print('\n📋 月度对冲明细:')
        for _, row in monthly.iterrows():
            if abs(row['净值']) < ZERO_THRESHOLD:
                print(f"   {row['月份_dt'].strftime('%Y-%m')}: {row['净值']:>16,.2f}  ✅ 已为0")
                continue
            print(f"   {row['月份_dt'].strftime('%Y-%m')}: {row['净值']:>16,.2f}  → 对冲 {-row['净值']:>16,.2f}")
            m_dt  = row['月份_dt']
            m_str = m_dt.strftime('%Y-%m-%d')
            offset_rows.append({
                '考核科目':   TARGET_SUBJECT,
                '三级游戏名称': DIM_L3,
                '二级游戏名称': DIM_L2,
                '一级游戏名称': DIM_L1,
                '是否国服':   DIM_IS_DOMESTIC,
                '月份':       m_str,
                '数据来源':   DIM_DATA_SRC,
                '数据类型':   DIM_DATA_TYPE,
                '数据口径':   DIM_CALIBER,
                '币种':       DIM_CURRENCY,
                '财年':       get_fiscal_year(m_str),
                '日期':       None,   # 月度对冲日期留空，避免压到当日列
                '数值':       -row['净值'],
                '项目累计':   DIM_ACCUM,
                '数据源标识': DIM_SOURCE_TAG,
            })

    # ② 日度对冲（最近 N 天所在月份起，按日；日期为空的行没法按日对冲，并入月度兜底）
    if not df_recent.empty:
        no_date = df_recent[df_recent['日期_dt'].isna()]
        with_date = df_recent[df_recent['日期_dt'].notna()]

        # 兜底：无日期的部分按月汇总
        if not no_date.empty:
            monthly_extra = (
                no_date.groupby('月份_dt', as_index=False)['数值']
                .sum()
                .sort_values('月份_dt')
            )
            print(f'\n⚠️  最近期含无日期数据 {len(no_date)} 行，按月兜底对冲')
            for _, row in monthly_extra.iterrows():
                if abs(row['数值']) < ZERO_THRESHOLD:
                    continue
                m_str = row['月份_dt'].strftime('%Y-%m-%d')
                offset_rows.append({
                    '考核科目':   TARGET_SUBJECT,
                    '三级游戏名称': DIM_L3, '二级游戏名称': DIM_L2, '一级游戏名称': DIM_L1,
                    '是否国服':   DIM_IS_DOMESTIC,
                    '月份':       m_str,
                    '数据来源':   DIM_DATA_SRC, '数据类型': DIM_DATA_TYPE, '数据口径': DIM_CALIBER,
                    '币种':       DIM_CURRENCY, '财年': get_fiscal_year(m_str),
                    '日期':       None,
                    '数值':       -row['数值'],
                    '项目累计':   DIM_ACCUM, '数据源标识': DIM_SOURCE_TAG,
                })

        # 主路：有日期的按 (日期, 月份) 聚合
        if not with_date.empty:
            daily = (
                with_date.groupby(['日期_dt', '月份_dt'], as_index=False)['数值']
                .sum()
                .sort_values('日期_dt')
            )
            daily.columns = ['日期_dt', '月份_dt', '净值']
            non_zero = (daily['净值'].abs() >= ZERO_THRESHOLD).sum()
            print(f'\n📋 日度对冲: 非零日 {non_zero} / 共 {len(daily)} 天')
            for _, row in daily.iterrows():
                if abs(row['净值']) < ZERO_THRESHOLD:
                    continue
                d_str = row['日期_dt'].strftime('%Y-%m-%d')
                m_str = row['月份_dt'].strftime('%Y-%m-%d')
                offset_rows.append({
                    '考核科目':   TARGET_SUBJECT,
                    '三级游戏名称': DIM_L3, '二级游戏名称': DIM_L2, '一级游戏名称': DIM_L1,
                    '是否国服':   DIM_IS_DOMESTIC,
                    '月份':       m_str,
                    '数据来源':   DIM_DATA_SRC, '数据类型': DIM_DATA_TYPE, '数据口径': DIM_CALIBER,
                    '币种':       DIM_CURRENCY, '财年': get_fiscal_year(m_str),
                    '日期':       d_str,
                    '数值':       -row['净值'],
                    '项目累计':   DIM_ACCUM, '数据源标识': DIM_SOURCE_TAG,
                })

    # ── ② FY27预测对冲：读月度预测历史 db 最新版，整体对冲 ────────────────────
    _, forecast_row = compute_forecast_offset(FORECAST_FY)
    forecast_rows = [forecast_row] if forecast_row is not None else []

    if not offset_rows and not forecast_rows:
        print('\n✅ 所有口径均已为0，无需生成调整行。')
        return

    print(f'\n✏️  共生成 {len(offset_rows) + len(forecast_rows)} 条调整行:')
    if offset_rows:
        _df_show = pd.DataFrame(offset_rows)[['日期','月份','财年','数值','数据源标识']].fillna('')
        n_day = (pd.DataFrame(offset_rows)['日期'].notna()).sum()
        n_mon = len(offset_rows) - n_day
        print(f'  -- 主对冲（月度 {n_mon} + 日度 {n_day}），前 5 / 后 5 --')
        if len(_df_show) > 10:
            print(pd.concat([_df_show.head(5), _df_show.tail(5)]).to_string(index=False))
        else:
            print(_df_show.to_string(index=False))
    if forecast_rows:
        print('  -- 预测对冲 --')
        print(pd.DataFrame(forecast_rows)[['月份','财年','数值','数据源标识']].fillna('').to_string(index=False))

    # ── 写出 Excel（主对冲、预测对冲各占一个 sheet，其他 sheet 保留）──────────
    import openpyxl
    SHEET_MAIN     = 'ROR国服-CP成本'
    SHEET_FORECAST = 'ROR国服-CP成本-预测'
    output_file = OUTPUT_FILE

    if output_file.exists():
        wb = openpyxl.load_workbook(str(output_file))
    else:
        wb = openpyxl.Workbook()
        # 默认 active sheet 名字会被下面覆盖
        wb.active.title = '_tmp_'

    def write_sheet(name: str, rows: list):
        """重写指定 sheet（删旧建新）"""
        if not rows:
            # 没有内容时，如旧 sheet 存在则清空它
            if name in wb.sheetnames:
                del wb[name]
            return
        if name in wb.sheetnames:
            del wb[name]
        ws_new = wb.create_sheet(name, 0)
        cols = list(rows[0].keys())
        ws_new.append(cols)
        for r in rows:
            ws_new.append([r.get(c) for c in cols])

    write_sheet(SHEET_MAIN,     offset_rows)
    write_sheet(SHEET_FORECAST, forecast_rows)

    # 清掉初次创建时的占位 sheet
    if '_tmp_' in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb['_tmp_']

    wb.save(str(output_file))

    print(f'\n💾 已保存: {output_file}')
    print('\n' + '=' * 60)
    print('✅ 完成')
    print('=' * 60)


if __name__ == '__main__':
    main()
