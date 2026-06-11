import pandas as pd
import os

# ── 输入配置 ────────────────────────────────────────────────────────────────
# 直接读取日数据第六步全量
input_daily_parquet   = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第六步-合并处理结果-全币种.parquet'
# 递延变动成本月数据（收入、渠道成本等递延入账科目）
input_monthly_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动/月数据-第三步-变动成本筛选（入账）-递延-全币种.parquet'
input_mapping_excel   = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'

# ── 输出配置 ────────────────────────────────────────────────────────────────
output_dir     = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/'
output_parquet = os.path.join(output_dir, '展示报表数据源-第三步-无理论值游戏递延科目补差结果.parquet')
os.makedirs(output_dir, exist_ok=True)

# 匹配维度
GROUP_KEYS = ['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '月份', '币种']

try:
    # ── 1. 读取 mapping 表，找出「是否有理论值=否」的游戏 ────────────────────
    df_mapping = pd.read_excel(input_mapping_excel, sheet_name='日报表')
    no_theory_games = set(
        df_mapping.loc[df_mapping['是否有理论值'] == '否', '三级游戏名称'].dropna()
    )
    print(f'是否有理论值=否 的游戏（共 {len(no_theory_games)} 个）: {sorted(no_theory_games)}')

    # 用于补充一级游戏名称（递延变动 parquet 中缺少此列）
    df_name_mapping = pd.read_excel(
        input_mapping_excel, sheet_name='通用',
        usecols=['三级游戏名称', '一级游戏名称']
    ).drop_duplicates(subset=['三级游戏名称'])

    # ── 2. 读取递延变动成本月数据，只取实际数 × 无理论值游戏 ─────────────────
    df_monthly = pd.read_parquet(input_monthly_parquet)
    df_monthly['月份'] = pd.to_datetime(df_monthly['月份'])
    # 入账科目名称 → 考核科目
    df_monthly = df_monthly.rename(columns={'入账科目名称': '考核科目'})
    # 补充一级游戏名称
    df_monthly = df_monthly.merge(df_name_mapping, on='三级游戏名称', how='left')

    df_monthly_target = df_monthly[
        (df_monthly['数据类型'] == '实际数') &
        (df_monthly['三级游戏名称'].isin(no_theory_games))
    ].copy()
    print(f'筛选后月度数据：{len(df_monthly_target):,} 行，'
          f'涉及 {df_monthly_target["月份"].nunique()} 个月份，'
          f'科目：{sorted(df_monthly_target["考核科目"].unique())}')

    # 月数据按 GROUP_KEYS + 考核科目 聚合
    monthly_agg = (
        df_monthly_target
        .groupby(GROUP_KEYS + ['考核科目'], as_index=False)['数值']
        .sum()
        .rename(columns={'数值': '月数据合计'})
    )

    # ── 3. 读取日数据第六步全量，按相同维度聚合 ─────────────────────────────
    df_daily = pd.read_parquet(input_daily_parquet)
    df_daily = df_daily.rename(columns={'指标': '考核科目'})
    df_daily['月份'] = pd.to_datetime(df_daily['月份'])
    df_daily['日期'] = pd.to_datetime(df_daily['日期'])

    target_subjects = set(df_monthly_target['考核科目'].unique())

    df_daily_target = df_daily[
        (df_daily['三级游戏名称'].isin(no_theory_games)) &
        (df_daily['考核科目'].isin(target_subjects))
    ].copy()

    daily_agg = (
        df_daily_target
        .groupby(GROUP_KEYS + ['考核科目'], as_index=False)['数值']
        .sum()
        .rename(columns={'数值': '日数据合计'})
    )
    if '经分游戏名称' in df_daily_target.columns:
        daily_jingfen = (
            df_daily_target
            .groupby(GROUP_KEYS + ['考核科目'], as_index=False)['经分游戏名称']
            .first()
        )
        daily_jingfen_fallback = (
            df_daily_target
            .dropna(subset=['经分游戏名称'])
            .groupby(['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '币种', '考核科目'], as_index=False)['经分游戏名称']
            .first()
        )
    else:
        daily_jingfen = pd.DataFrame(columns=GROUP_KEYS + ['考核科目', '经分游戏名称'])
        daily_jingfen_fallback = pd.DataFrame(columns=['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '币种', '考核科目', '经分游戏名称'])

    # ── 4. 计算差异 ────────────────────────────────────────────────────────
    diff = monthly_agg.merge(daily_agg, on=GROUP_KEYS + ['考核科目'], how='left')
    diff['日数据合计'] = diff['日数据合计'].fillna(0)
    diff['差异'] = diff['月数据合计'] - diff['日数据合计']

    diff = diff[diff['差异'].abs() > 1e-6].copy()
    print(f'\n需要补差异的月份×游戏×科目组合：{len(diff)} 个')

    # ── 5. 构造差异调整记录（挂在每月 1 号） ──────────────────────────────
    aux_cols = ['财年', '数据来源', '数据类型']
    aux = (
        df_monthly_target
        .groupby(GROUP_KEYS + ['考核科目'], as_index=False)[aux_cols]
        .first()
    )
    diff = diff.merge(aux, on=GROUP_KEYS + ['考核科目'], how='left')
    diff = diff.merge(daily_jingfen, on=GROUP_KEYS + ['考核科目'], how='left')
    diff = diff.merge(
        daily_jingfen_fallback,
        on=['三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '币种', '考核科目'],
        how='left',
        suffixes=('', '_fallback')
    )
    diff['经分游戏名称'] = (
        diff['经分游戏名称'].astype('string')
        .combine_first(diff.pop('经分游戏名称_fallback').astype('string'))
        .fillna(diff['三级游戏名称'].astype('string'))
    )

    diff['日期'] = diff['月份']
    diff['数值'] = diff['差异']
    diff['数据来源'] = '月数据差异调整'

    keep_cols = [c for c in df_daily.columns if c in diff.columns]
    adj_records = diff[keep_cols].copy()
    print(f'生成差异调整记录 {len(adj_records):,} 条')

    if len(diff):
        summary = (
            diff.groupby(['三级游戏名称', '考核科目'])
            .agg(月份数=('月份', 'nunique'), 差异合计=('差异', 'sum'))
            .reset_index()
        )
        print(summary.to_string(index=False))

    # ── 6. 输出：仅无理论值游戏递延科目差异调整记录 ──────────────────────────
    adj_records['数据口径'] = '补差'
    # 补充日数据维度列，避免第四步 groupby dropna=True 丢弃补差行
    for col in ['地区', '平台', '渠道']:
        if col not in adj_records.columns:
            adj_records[col] = ''
    if '经分游戏名称' not in adj_records.columns:
        adj_records['经分游戏名称'] = pd.NA
    adj_records.to_parquet(output_parquet)
    print(f'\n✅ 结果已保存至: {output_parquet}')
    print(f'   无理论值游戏递延科目差异调整记录: {len(adj_records):,} 行')

    # ── 7. 额外输出 Excel（便于核查）────────────────────────────────────
    output_excel = os.path.join(output_dir, '展示报表数据源-第三步-无理论值游戏递延科目补差结果.xlsx')
    excel_out = diff[GROUP_KEYS + ['考核科目', '月数据合计', '日数据合计', '差异']].copy()
    excel_out['月份'] = excel_out['月份'].dt.strftime('%Y-%m')
    excel_out.to_excel(output_excel, index=False, engine='openpyxl')
    print(f'   Excel已保存: {output_excel}')

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    raise
