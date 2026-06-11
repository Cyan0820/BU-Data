"""
月度预测-不递延-第七步-一级游戏转预测游戏（新版 · 四级横表直录）

改造说明（2026-06-03）:
  旧: 读「月度预测流水.xlsx」二级竖表 (14 sheet) + 「分地区流水占比」做拆分 → 四级
  新: 读「月度预测流水_新格式.xlsx」四级横表直录 → 直接 melt 输出长格式
      「分地区流水占比」改为双向校验, 不再用于拆分
  下游 (第八/九步) 消费的 schema 不变:
      [一级游戏名称, 二级游戏名称, 三级游戏名称, 四级游戏名称,
       入账科目二级分类, 月份, 数值, 比例, 预测值, 入账科目]
"""

import os
import sys
import pandas as pd
import numpy as np
from openpyxl import load_workbook

LX_SCRIPT_DIR = '/Users/yuqingchen/Desktop/LX系统化/脚本'
if LX_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, LX_SCRIPT_DIR)
try:
    from dataless_safe import safe_read_excel  # type: ignore
except Exception:
    def safe_read_excel(p, **k):
        return pd.read_excel(p, **k)


METRIC_TO_TOPLEVEL = {  # 入账科目二级分类 → 入账科目
    '流水': '流水',
    '买量成本': '市场投入',
    '营销费用': '市场投入',
}

VALID_METRICS = list(METRIC_TO_TOPLEVEL.keys())
ACTUAL_FILL_RGB = {'C6EFCE'}

ID_COLUMNS = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称']


def ensure_dir_exists(dir_path: str):
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)


def _parse_month(v):
    """月份列头 → pd.Timestamp(year, month, 1)"""
    if pd.isna(v):
        return pd.NaT
    if isinstance(v, pd.Timestamp):
        return pd.Timestamp(v.year, v.month, 1)
    if isinstance(v, (int, float)):
        try:
            ts = pd.Timestamp('1899-12-30') + pd.Timedelta(days=float(v))
            return pd.Timestamp(ts.year, ts.month, 1)
        except Exception:
            return pd.NaT
    s = str(v).strip()
    try:
        ts = pd.to_datetime(s, errors='coerce')
        if pd.isna(ts):
            return pd.NaT
        return pd.Timestamp(ts.year, ts.month, 1)
    except Exception:
        return pd.NaT


def _month_key(v):
    ts = _parse_month(v)
    if pd.isna(ts):
        return None
    return ts.strftime('%Y%m')


def _is_actual_fill(cell) -> bool:
    fill = cell.fill
    if fill is None or fill.fill_type != 'solid':
        return False
    color = fill.fgColor
    rgb = getattr(color, 'rgb', None)
    return isinstance(rgb, str) and rgb.upper()[-6:] in ACTUAL_FILL_RGB


def get_actual_month_keys_from_template(file_path: str) -> set:
    """读取模板样式: 浅绿月份列视为已回填实际数, 第七步不再作为预测读入。"""
    try:
        wb = load_workbook(file_path, read_only=False, data_only=False)
        ws = wb['预测流水'] if '预测流水' in wb.sheetnames else wb.worksheets[0]
        actual_months = set()
        for col_idx in range(1, ws.max_column + 1):
            month_key = _month_key(ws.cell(1, col_idx).value)
            if not month_key:
                continue
            header_is_actual = _is_actual_fill(ws.cell(1, col_idx))
            data_is_actual = any(
                _is_actual_fill(ws.cell(row_idx, col_idx))
                for row_idx in range(2, ws.max_row + 1)
            )
            if header_is_actual or data_is_actual:
                actual_months.add(month_key)
        return actual_months
    except Exception as e:
        print(f"  [warn] 无法读取实际数标色, 将按全部非空月份处理: {e}")
        return set()


def read_new_forecast_template(file_path: str) -> pd.DataFrame:
    """读新「月度预测流水_新格式.xlsx」横表 → 长格式
    输出: [一级, 二级, 三级, 四级, 入账科目二级分类, 月份, 数值]
    """
    actual_months = get_actual_month_keys_from_template(file_path)
    df = pd.read_excel(file_path)

    required = set(ID_COLUMNS) | {'入账科目'}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"新模板缺列: {missing}")

    # 丢弃空行 (按二级分组的分隔空行)
    df = df.dropna(subset=['二级游戏名称', '四级游戏名称', '入账科目'], how='any').reset_index(drop=True)

    # 校验入账科目枚举
    bad = df[~df['入账科目'].isin(VALID_METRICS)]
    if not bad.empty:
        raise ValueError(f"入账科目存在非法值: {bad['入账科目'].unique().tolist()}\n"
                         f"  允许值: {VALID_METRICS}")

    # 月份列 = 非 id 列
    non_month = set(ID_COLUMNS) | {'入账科目', '币种'}
    month_cols_all = [c for c in df.columns if c not in non_month]
    if actual_months:
        month_cols_skip = [c for c in month_cols_all if _month_key(c) not in actual_months]
        skipped = len(month_cols_all) - len(month_cols_skip)
        if skipped:
            print(f"  跳过已标绿实际月份: {', '.join(sorted(actual_months))}")
    else:
        month_cols_skip = month_cols_all

    # 「X-还原」行不受月份标绿影响 (step1/DB 无还原行, 必须从模板读全部月份)
    is_restore = df['四级游戏名称'].astype(str).str.contains('还原', na=False)
    df_main = df[~is_restore]
    df_restore = df[is_restore]

    long_main = pd.melt(
        df_main,
        id_vars=ID_COLUMNS + ['入账科目'],
        value_vars=month_cols_skip,
        var_name='月份', value_name='数值',
    )
    long_restore = pd.melt(
        df_restore,
        id_vars=ID_COLUMNS + ['入账科目'],
        value_vars=month_cols_all,
        var_name='月份', value_name='数值',
    )
    long = pd.concat([long_main, long_restore], ignore_index=True)
    long['月份'] = long['月份'].apply(_parse_month)
    long = long.dropna(subset=['月份'])
    long['数值'] = pd.to_numeric(long['数值'], errors='coerce')
    long = long.dropna(subset=['数值'])

    long = long.rename(columns={'入账科目': '入账科目二级分类'})
    return long


def to_step7_schema(long_df: pd.DataFrame) -> pd.DataFrame:
    """补齐下游 schema 所需字段"""
    out = long_df.copy()
    out['比例'] = 1.0
    out['预测值'] = out['数值']
    out['入账科目'] = out['入账科目二级分类'].map(METRIC_TO_TOPLEVEL)
    return out[ID_COLUMNS + ['入账科目二级分类', '月份', '数值', '比例', '预测值', '入账科目']]


def drop_taiwan_market_cost(result_data: pd.DataFrame) -> pd.DataFrame:
    """删 M2G台湾/StarG台湾 的市场投入行 (下游用还原行承接)"""
    taiwan_mask = result_data['四级游戏名称'].isin(['M2G台湾', 'StarG台湾'])
    market_mask = result_data['入账科目'] == '市场投入'
    return result_data[~(taiwan_mask & market_mask)].copy()


def append_actual_taiwan_restore_flow(result_data: pd.DataFrame, actual_file_path: str,
                                      skipped_actual_months=None) -> pd.DataFrame:
    """台湾-还原最新实际月份补流水 (沿用旧逻辑)"""
    try:
        if not os.path.exists(actual_file_path):
            print(f"  [skip] 第一步入账实际数文件不存在: {actual_file_path}")
            return result_data

        actual_df = pd.read_parquet(actual_file_path)
        required_columns = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称',
                            '入账科目', '入账月份', '金额']
        missing = [c for c in required_columns if c not in actual_df.columns]
        if missing:
            print(f"  [skip] 第一步入账实际数缺列 {missing}")
            return result_data

        actual_df = actual_df.copy()

        def parse_actual_month(v):
            if pd.isna(v):
                return pd.NaT
            if isinstance(v, pd.Timestamp):
                return pd.Timestamp(v.year, v.month, 1)
            t = str(v).strip()
            if '年' in t and '月' in t:
                try:
                    y = int(t.split('年')[0])
                    m = int(t.split('年')[1].replace('月', ''))
                    return pd.Timestamp(year=y, month=m, day=1)
                except Exception:
                    return pd.NaT
            ts = pd.to_datetime(t, errors='coerce')
            return pd.NaT if pd.isna(ts) else pd.Timestamp(ts.year, ts.month, 1)

        actual_df['月份'] = actual_df['入账月份'].apply(parse_actual_month)
        latest = actual_df['月份'].max()
        if pd.isna(latest):
            print("  [skip] 实际数无法识别最新月份")
            return result_data
        if skipped_actual_months and latest.strftime('%Y%m') in skipped_actual_months:
            print(f"  [skip] 台湾-还原 {latest:%Y-%m} 已是标绿实际月份, 不重复追加")
            return result_data

        taiwan_flow = actual_df[
            (actual_df['月份'] == latest) &
            (actual_df['四级游戏名称'].isin(['M2G台湾', 'StarG台湾'])) &
            (actual_df['入账科目'] == '流水')
        ].copy()
        if taiwan_flow.empty:
            print(f"  [skip] 最新实际月份 {latest:%Y-%m} 无台湾流水")
            return result_data

        gp = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '月份']
        taiwan_flow = taiwan_flow.groupby(gp, as_index=False)['金额'].sum()
        taiwan_flow['四级游戏名称'] = taiwan_flow['四级游戏名称'].str.replace('台湾', '台湾-还原', regex=False)
        taiwan_flow['入账科目二级分类'] = '流水'
        taiwan_flow['入账科目'] = '流水'
        taiwan_flow['数值'] = taiwan_flow['金额']
        taiwan_flow['比例'] = 1.0
        taiwan_flow['预测值'] = taiwan_flow['金额']
        taiwan_flow = taiwan_flow.drop(columns=['金额'])
        taiwan_flow = taiwan_flow[ID_COLUMNS + ['入账科目二级分类', '月份', '数值', '比例', '预测值', '入账科目']]

        # 同 key 已存在则不追加 (尊重新模板里用户填的还原值)
        keys = set(zip(
            result_data['四级游戏名称'].astype(str),
            pd.to_datetime(result_data['月份']).dt.strftime('%Y-%m'),
            result_data['入账科目'].astype(str),
        ))
        taiwan_flow['_k'] = taiwan_flow['月份'].dt.strftime('%Y-%m')
        new_rows = taiwan_flow[~taiwan_flow.apply(
            lambda r: (str(r['四级游戏名称']), r['_k'], str(r['入账科目'])) in keys, axis=1
        )].drop(columns=['_k'])

        if new_rows.empty:
            print(f"  [skip] 台湾-还原 {latest:%Y-%m} 实际流水已存在")
            return result_data

        print(f"  追加台湾-还原 {latest:%Y-%m} 实际流水 {len(new_rows)} 行")
        return pd.concat([result_data, new_rows], ignore_index=True)
    except Exception as e:
        print(f"  [warn] 台湾-还原追加失败, 沿用原结果: {e}")
        return result_data


def cross_check_against_region_ratio(result_data: pd.DataFrame, ratio_path: str, output_dir: str,
                                     rel_tol: float = 0.01, abs_tol: float = 1.0) -> None:
    """双向校验:
       把新四级流水 (排除还原行) 按二级合计 → 反推每个四级的实际占比
       与「分地区流水占比」sheet 对比, 差异超阈值输出告警
    """
    try:
        ratio_df = pd.read_excel(ratio_path, sheet_name='分地区流水占比')
        ratio_df = ratio_df.dropna(subset=['二级游戏名称', '四级游戏名称']).reset_index(drop=True)
        mon_cols = [c for c in ratio_df.columns if isinstance(c, (int, float))]
        ratio_df[mon_cols] = ratio_df[mon_cols].apply(pd.to_numeric, errors='coerce').ffill(axis=1)

        # melt ratio
        ratio_long = pd.melt(
            ratio_df, id_vars=['二级游戏名称', '四级游戏名称'],
            value_vars=mon_cols, var_name='月份', value_name='官方占比',
        )
        ratio_long['月份'] = ratio_long['月份'].apply(_parse_month)
        ratio_long = ratio_long.dropna(subset=['月份'])

        # 新四级流水 (去还原)
        flow = result_data[(result_data['入账科目二级分类'] == '流水') &
                           (~result_data['四级游戏名称'].astype(str).str.contains('还原'))].copy()
        if flow.empty:
            print("  [skip] 无可校验流水")
            return

        # 二级合计 → 反算占比
        sec_sum = flow.groupby(['二级游戏名称', '月份'], as_index=False)['预测值'].sum().rename(columns={'预测值': '二级合计'})
        flow2 = flow.merge(sec_sum, on=['二级游戏名称', '月份'], how='left')
        flow2['反算占比'] = np.where(flow2['二级合计'] > 0, flow2['预测值'] / flow2['二级合计'], 0.0)

        cmp = flow2.merge(ratio_long, on=['二级游戏名称', '四级游戏名称', '月份'], how='left')
        cmp['差异'] = cmp['反算占比'] - cmp['官方占比']
        cmp['差异绝对值'] = cmp['差异'].abs()

        alert = cmp[(cmp['官方占比'].notna()) & (cmp['差异绝对值'] > rel_tol)]
        alert = alert.sort_values('差异绝对值', ascending=False)

        if alert.empty:
            print(f"  ✓ 双向校验通过 (容差 {rel_tol*100:.1f}%)")
            return

        out = os.path.join(output_dir, '月度预测-不递延-第七步-地区占比偏离告警.xlsx')
        alert[['二级游戏名称', '四级游戏名称', '月份', '预测值', '二级合计',
               '反算占比', '官方占比', '差异']].to_excel(out, index=False)
        print(f"  ⚠ 双向校验发现 {len(alert)} 条偏离 (>{rel_tol*100:.1f}%), 已保存至: {out}")
    except Exception as e:
        print(f"  [warn] 双向校验失败: {e}")


def main():
    # 旧模式分流: LX_FORECAST_NEW_MODE 未设 → 代理到旧模式脚本 (二级竖表 + 比例拆分)
    if os.getenv('LX_FORECAST_NEW_MODE') != '1':
        import subprocess
        legacy_script = os.path.join(os.path.dirname(__file__),
                                     '月度预测-不递延-第七步-一级游戏转预测游戏-旧模式.py')
        print(f"[旧模式] 代理到: {legacy_script}")
        subprocess.run(['python3', legacy_script], check=True)
        return

    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    input_dir = os.path.join(base_dir, '输入', '预测')
    output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延'
    ensure_dir_exists(output_dir)

    # 新模式: 必须读新模板; 不存在直接报错 (不静默回退, 避免坑)
    template_path = os.path.join(input_dir, '月度预测流水_新格式.xlsx')
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"[新模式] 缺新模板: {template_path}")
    print(f"[新模式] 读输入: {template_path}")

    ratio_path = os.path.join(input_dir, '月度预测比例-已刷新.xlsx')

    # 1. 读四级横表 → 长格式
    actual_months = get_actual_month_keys_from_template(template_path)
    long_df = read_new_forecast_template(template_path)
    print(f"  读到长表 {len(long_df)} 行 (四级数={long_df['四级游戏名称'].nunique()}, "
          f"月份数={long_df['月份'].nunique()}, 指标数={long_df['入账科目二级分类'].nunique()})")

    # 2. 补 schema
    result_data = to_step7_schema(long_df)

    # 3. 删台湾市场投入行
    result_data = drop_taiwan_market_cost(result_data)

    # 4. 追加台湾-还原最新月份实际数
    actual_file_path = os.path.join(output_dir, '月度预测-不递延-第一步-入账数值.parquet')
    result_data = append_actual_taiwan_restore_flow(result_data, actual_file_path, actual_months)

    # 5. 双向校验
    cross_check_against_region_ratio(result_data, ratio_path, output_dir)

    # 6. 保存
    out_path = os.path.join(output_dir, '月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx')
    result_data.to_excel(out_path, index=False)
    print(f"✅ 已保存: {out_path}")


if __name__ == '__main__':
    main()
