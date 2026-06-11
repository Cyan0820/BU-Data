import pandas as pd

# 步骤1: 读取月数据-第三步-变动成本筛选（入账）-递延.xlsx并筛选收入科目
df_step3 = pd.read_excel('/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动/月数据-第三步-变动成本筛选（入账）-递延.xlsx')
df_income = df_step3[df_step3['入账科目名称'].isin(['收入'])]
# 只保留需要的数值列（假设数值列名为'变动成本金额'，请根据实际情况调整）
df_income = df_income[['月份', '四级游戏名称', '数值']]

# 步骤2: 读取月度预测-不递延-第九步-当年数据的输出结果并处理
# 修正列名（假设实际列名为'科目名称'而非'入账科目名称'，请根据实际情况调整）
df_nondefer = pd.read_excel('/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第十一步-当年数据.xlsx')
df_nondefer_income = df_nondefer[df_nondefer['入账科目'].isin(['收入'])]
# 删除入账科目二级分类列
df_nondefer_income = df_nondefer_income.drop(columns=['入账科目二级分类'])
# 按所有非数值列分组，仅对'金额'列求和聚合
non_numeric_cols = [col for col in df_nondefer_income.columns if col != '金额']
df_aggregated = df_nondefer_income.groupby(non_numeric_cols)['金额'].sum().reset_index()

# 步骤2.5: 筛选并复制“四级游戏名称”含“台湾”且不含“还原”的行，将名称改为“港澳”，金额取负，金额列名改为“数值”，合并到步骤1结果并聚合
mask_tw = df_aggregated['四级游戏名称'].astype(str).str.contains('台湾', na=False) & ~df_aggregated['四级游戏名称'].astype(str).str.contains('还原', na=False)
df_tw = df_aggregated[mask_tw].copy()
if not df_tw.empty:
    df_tw['四级游戏名称'] = df_tw['四级游戏名称'].str.replace('台湾', '港澳', regex=False)
    df_tw['金额'] = -df_tw['金额']
    df_tw = df_tw[['月份', '四级游戏名称', '金额']].rename(columns={'金额': '数值'})
    # 仅保留不晚于步骤1最新月份的数据
    latest_month = pd.to_datetime(df_income['月份'], errors='coerce').max()
    if pd.notna(latest_month):
        df_tw = df_tw[pd.to_datetime(df_tw['月份'], errors='coerce') <= latest_month].copy()
    df_income = pd.concat([df_income, df_tw], ignore_index=True)
    df_income = df_income.groupby(['月份', '四级游戏名称'], as_index=False)['数值'].sum()

# 步骤3: 按照月份和四级游戏名称匹配数据（只匹配数值列）
df_merged = pd.merge(df_aggregated, df_income, on=['月份', '四级游戏名称'], how='left')

# 步骤4: 处理数据
# 1. 保留数值列不为空的行
df_merged = df_merged[df_merged['数值'].notna()]
# 2. 重命名列
df_merged = df_merged.rename(columns={'金额': '递延前', '数值': '递延后'})
# 3. 计算递延率
df_merged['收入递延率'] = df_merged['递延后'] / df_merged['递延前']

# 筛选指定列并保存结果
keep_columns = ['月份', '二级游戏名称', '三级游戏名称', '四级游戏名称', '递延前', '递延后', '收入递延率']
df_merged = df_merged[keep_columns]

# 只保留2026年3月及之后的数据
df_merged = df_merged[pd.to_datetime(df_merged['月份'], errors='coerce') >= '2026-03-01']

df_merged.to_excel('/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第四步-实际数月递延率.xlsx', index=False)
print('✅实际数月递延率计算完成，结果已保存')


