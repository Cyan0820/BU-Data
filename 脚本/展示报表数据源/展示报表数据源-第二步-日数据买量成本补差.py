import pandas as pd
import os

# ── 输入配置 ────────────────────────────────────────────────────────────────
input_daily_parquet    = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第六步-合并处理结果-全币种.parquet'
input_monthly_parquet  = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第四步-固定成本筛选（考核）-全币种.parquet'

# ── 输出配置 ────────────────────────────────────────────────────────────────
output_dir     = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/'
output_parquet = os.path.join(output_dir, '展示报表数据源-第二步-日数据买量成本补差结果.parquet')
os.makedirs(output_dir, exist_ok=True)

# 匹配维度（月数据与日数据聚合后的共同维度）
GROUP_KEYS = ['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '月份', '币种']

try:
    # ── 1. 读取日数据 ────────────────────────────────────────────────────────
    df_daily = pd.read_parquet(input_daily_parquet)
    df_daily = df_daily.rename(columns={'指标': '考核科目'})
    df_daily['月份'] = pd.to_datetime(df_daily['月份'])
    df_daily['日期'] = pd.to_datetime(df_daily['日期'])
    print(f'读取日数据完成，共 {len(df_daily):,} 行')

    # ── 2. 读取月度固定成本（考核）买量成本，只取实际数 ──────────────────────
    df_monthly = pd.read_parquet(input_monthly_parquet)
    df_monthly['月份'] = pd.to_datetime(df_monthly['月份'])
    df_monthly_buy = df_monthly[
        (df_monthly['考核科目'] == '买量成本') &
        (df_monthly['数据类型'] == '实际数')
    ].copy()
    print(f'月度买量成本（实际数）共 {len(df_monthly_buy):,} 行，'
          f'涉及 {df_monthly_buy["月份"].nunique()} 个月份')

    # 月数据按 GROUP_KEYS 聚合（四级→三级归并）
    monthly_agg = (
        df_monthly_buy
        .groupby(GROUP_KEYS, as_index=False)['数值']
        .sum()
        .rename(columns={'数值': '月数据买量成本'})
    )

    # ── 3. 日数据买量成本按月聚合 ──────────────────────────────────────────
    df_daily_buy = df_daily[df_daily['考核科目'] == '买量成本'].copy()
    daily_agg = (
        df_daily_buy
        .groupby(GROUP_KEYS, as_index=False)['数值']
        .sum()
        .rename(columns={'数值': '日数据买量成本合计'})
    )
    if '经分游戏名称' in df_daily_buy.columns:
        daily_jingfen = (
            df_daily_buy
            .groupby(GROUP_KEYS, as_index=False)['经分游戏名称']
            .first()
        )
        daily_jingfen_fallback = (
            df_daily_buy
            .dropna(subset=['经分游戏名称'])
            .groupby(['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '币种'], as_index=False)['经分游戏名称']
            .first()
        )
    else:
        daily_jingfen = pd.DataFrame(columns=GROUP_KEYS + ['经分游戏名称'])
        daily_jingfen_fallback = pd.DataFrame(columns=['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '币种', '经分游戏名称'])

    # ── 4. 计算差异 ────────────────────────────────────────────────────────
    diff = monthly_agg.merge(daily_agg, on=GROUP_KEYS, how='left')
    diff['日数据买量成本合计'] = diff['日数据买量成本合计'].fillna(0)
    diff['差异'] = diff['月数据买量成本'] - diff['日数据买量成本合计']

    # 只保留差异不为 0 的月份（允许微小浮点误差）
    diff = diff[diff['差异'].abs() > 1e-6].copy()
    print(f'需要补差异的月份×游戏组合：{len(diff)} 个')

    # ── 5. 构造差异调整记录（挂在每月 1 号） ──────────────────────────────
    # 从月度固定成本取辅助列（财年等），取每组第一条
    aux_cols = ['财年', '数据来源', '数据类型']
    aux = (
        df_monthly_buy
        .groupby(GROUP_KEYS, as_index=False)[aux_cols]
        .first()
    )
    diff = diff.merge(aux, on=GROUP_KEYS, how='left')
    diff = diff.merge(daily_jingfen, on=GROUP_KEYS, how='left')
    diff = diff.merge(
        daily_jingfen_fallback,
        on=['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '币种'],
        how='left',
        suffixes=('', '_fallback')
    )
    diff['经分游戏名称'] = (
        diff['经分游戏名称'].astype('string')
        .combine_first(diff.pop('经分游戏名称_fallback').astype('string'))
        .fillna(diff['三级游戏名称'].astype('string'))
    )

    # 日期 = 月份第 1 天
    diff['日期'] = diff['月份']
    diff['考核科目'] = '买量成本'
    diff['数值'] = diff['差异']
    diff['数据来源'] = '月数据差异调整'

    # 对齐列结构
    keep_cols = [c for c in df_daily.columns if c in diff.columns]
    adj_records = diff[keep_cols].copy()
    print(f'生成差异调整记录 {len(adj_records):,} 条')
    if len(adj_records):
        top_n = 5
        preview_cols = ['月份', '三级游戏名称', '币种', '月数据买量成本', '日数据买量成本合计', '差异']
        preview = (
            diff.assign(_abs=diff['差异'].abs())
            .nlargest(top_n, '_abs')[preview_cols]
            .copy()
        )
        preview['月份'] = preview['月份'].dt.strftime('%Y-%m')
        print(f'  绝对差异 Top {min(top_n, len(diff))}（完整明细见 Excel）：')
        print(preview.to_string(index=False))

    # ── 6. 输出：仅差异调整记录 ────────────────────────────────────────
    adj_records['数据口径'] = '补差'
    # 补充日数据维度列，避免第四步 groupby dropna=True 丢弃补差行
    for col in ['地区', '平台', '渠道']:
        if col not in adj_records.columns:
            adj_records[col] = ''
    if '经分游戏名称' not in adj_records.columns:
        adj_records['经分游戏名称'] = pd.NA
    adj_records.to_parquet(output_parquet)
    print(f'\n✅ 结果已保存至: {output_parquet}')
    print(f'   买量成本差异调整记录: {len(adj_records):,} 行')

    # ── 7. 额外输出 Excel（便于核查）────────────────────────────────────
    output_excel = os.path.join(output_dir, '展示报表数据源-第二步-日数据买量成本补差结果.xlsx')
    excel_out = diff[GROUP_KEYS + ['月数据买量成本', '日数据买量成本合计', '差异']].copy()
    excel_out['月份'] = excel_out['月份'].dt.strftime('%Y-%m')
    excel_out.to_excel(output_excel, index=False, engine='openpyxl')
    print(f'   Excel已保存: {output_excel}')

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    raise
