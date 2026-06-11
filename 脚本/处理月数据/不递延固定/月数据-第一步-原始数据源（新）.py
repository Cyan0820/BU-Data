"""
月数据-第一步-原始数据源（新）

数据源切换说明：自 202606 起，月数据原始来源从【自研运营期项目】分月PL.xlsx
改为 /输入/system/月数据/项目毛利数据/ 文件夹下的 项目毛利数据*.xlsx：
  - D8明细 sheet: 财年期间 / 自研项目 / 报表项 / 报告币CNY_金额
  - 客服标准成本 sheet: 月份 / FBI四级项目 / 报表项 / 标准成本

输出列与历史第一步不同（直接给到四级游戏名称）：
  - 月份 / 四级游戏名称 / 考核科目 / 金额
第三步会用 mapping 表通过四级游戏名称反查 三级/二级/一级/是否国服。
"""

import pandas as pd
import os
import glob

try:
    import pyarrow  # noqa: F401
except ImportError:
    print('缺少依赖：pip3 install pyarrow')
    exit(1)

input_dir = r'/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/项目毛利数据'
output_dir = r'/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定'
mapping_path = r'/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
subject_mapping_path = r'/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-D8科目代码mapping.xlsx'

# D8明细/客服 里的"自研项目"/"FBI四级项目"命名 → mapping 表"通用".四级游戏名称 的对齐
NAME_ALIAS = {
    'StarG港澳台': 'StarG港澳',
    'M2G港澳台': 'M2G港澳',
    'UWM港澳台': 'UWM港台',
    'K3': 'K3国服',
    'ROR': 'ROR国服',
}


def normalize_scope(value):
    if pd.isna(value):
        return pd.NA
    value = str(value).strip()
    return value if value else pd.NA


def read_subject_scope_mapping(path):
    subject_mapping = pd.read_excel(path, engine='openpyxl')
    required_columns = ['入账科目名称']
    missing_columns = [col for col in required_columns if col not in subject_mapping.columns]
    if missing_columns:
        raise ValueError(f'科目代码mapping缺少必要列: {missing_columns}')

    if '数据口径' not in subject_mapping.columns:
        unnamed_columns = [col for col in subject_mapping.columns if str(col).startswith('Unnamed')]
        data_scope_column = next(
            (col for col in unnamed_columns if subject_mapping[col].notna().any()),
            None
        )
        if data_scope_column:
            subject_mapping = subject_mapping.rename(columns={data_scope_column: '数据口径'})
        else:
            subject_mapping['数据口径'] = pd.NA

    subject_mapping = subject_mapping[['入账科目名称', '数据口径']].copy()
    subject_mapping['入账科目名称'] = subject_mapping['入账科目名称'].astype('string').str.strip()
    subject_mapping['数据口径'] = subject_mapping['数据口径'].map(normalize_scope)
    subject_mapping = subject_mapping.dropna(subset=['入账科目名称'])

    conflicts = []
    collapsed_rows = []
    for subject, group in subject_mapping.groupby('入账科目名称', dropna=False):
        scopes = sorted({scope for scope in group['数据口径'].dropna()})
        has_blank_scope = group['数据口径'].isna().any()
        if len(scopes) > 1 or (has_blank_scope and scopes):
            display_scopes = scopes + (['<空>'] if has_blank_scope else [])
            conflicts.append(f'{subject}: {display_scopes}')
            continue
        collapsed_rows.append({
            '考核科目': subject,
            '数据口径': scopes[0] if scopes else pd.NA,
        })

    if conflicts:
        raise ValueError(
            '科目代码mapping存在同一科目对应多个数据口径，无法安全聚合：\n'
            + '\n'.join(conflicts)
        )

    return pd.DataFrame(collapsed_rows)

candidates = sorted(
    f for f in glob.glob(os.path.join(input_dir, '项目毛利数据*.xlsx'))
    if not os.path.basename(f).startswith('~$') and 'Conflict' not in f
)
if not candidates:
    raise FileNotFoundError(f'未在 {input_dir} 找到 项目毛利数据*.xlsx')

print(f'共读取 {len(candidates)} 个文件:')
for f in candidates:
    print(' -', os.path.basename(f))

os.makedirs(output_dir, exist_ok=True)

d8_parts, ks_parts = [], []
for f in candidates:
    d8 = pd.read_excel(
        f, sheet_name='D8明细',
        usecols=['财年期间', '自研项目', '报表项', '报告币CNY_金额'],
    ).rename(columns={
        '财年期间': '月份',
        '自研项目': '四级游戏名称',
        '报表项': '考核科目',
        '报告币CNY_金额': '金额',
    })
    # D8明细的报告币CNY_金额是会计符号：收入为负、成本费用为正。
    # 下游和D8汇总的「金额（报表符号）」口径要求收入为正、成本费用为负。
    d8['金额'] = pd.to_numeric(d8['金额'], errors='coerce') * -1
    d8_parts.append(d8)

    ks = pd.read_excel(
        f, sheet_name='客服标准成本',
        usecols=['月份', 'FBI四级项目', '报表项', '标准成本'],
    ).rename(columns={
        'FBI四级项目': '四级游戏名称',
        '报表项': '考核科目',
        '标准成本': '金额',
    })
    # 客服标准成本源表给的是成本金额正数，月报成本口径应为负数。
    ks['金额'] = -pd.to_numeric(ks['金额'], errors='coerce').abs()
    ks_parts.append(ks)

df = pd.concat(d8_parts + ks_parts, ignore_index=True)
df['月份'] = pd.to_datetime(df['月份'])
df['金额'] = pd.to_numeric(df['金额'], errors='coerce')
df['四级游戏名称'] = df['四级游戏名称'].astype('string').str.strip()
df['考核科目'] = df['考核科目'].astype('string').str.strip()

# 四级游戏名称别名对齐
df['四级游戏名称'] = df['四级游戏名称'].replace(NAME_ALIAS)

# 丢弃没游戏名 / 没金额的行
df = df.dropna(subset=['四级游戏名称', '金额']).reset_index(drop=True)
raw_count = len(df)

# 先将科目口径表聚合成每个科目一行，再匹配，避免同一科目多行导致数据重复放大
subject_scope = read_subject_scope_mapping(subject_mapping_path)
df = df.merge(subject_scope, on='考核科目', how='left')
unmapped_subjects = sorted(set(df.loc[df['数据口径'].isna(), '考核科目'].dropna()) - set(subject_scope['考核科目'].dropna()))

# 同一月份/游戏/科目/口径下可能有多条明细，第一步统一汇总到月颗粒度
df = (
    df.groupby(['月份', '四级游戏名称', '考核科目', '数据口径'], dropna=False, as_index=False)['金额']
    .sum()
)
df = df[['月份', '金额', '四级游戏名称', '考核科目', '数据口径']]

csv_path = os.path.join(output_dir, '月数据-第一步-原始数据整理结果（新）.csv')
parquet_path = os.path.join(output_dir, '月数据-第一步-原始数据整理结果（新）.parquet')
df.to_csv(csv_path, index=False)
df.to_parquet(parquet_path, engine='pyarrow')

print(f'\n✅CSV:     {csv_path}')
print(f'✅Parquet: {parquet_path}')
print(f'明细 {raw_count} 行，聚合后 {len(df)} 行；月份范围 {df["月份"].min().date()} ~ {df["月份"].max().date()}')

if unmapped_subjects:
    print('\n⚠️ 下列"考核科目"在 handle-D8科目代码mapping.xlsx 找不到，数据口径按空处理:')
    for subject in unmapped_subjects:
        print(f'  - {subject}')

# mapping 校验：列出无法 lookup 的四级游戏名称，第三步会过滤掉这些行
mp = pd.read_excel(mapping_path, sheet_name='通用', usecols=['四级游戏名称'])
known = set(mp['四级游戏名称'].dropna().unique())
unmapped = sorted(set(df['四级游戏名称'].dropna().unique()) - known)
if unmapped:
    print('\n⚠️ 下列"四级游戏名称"在 mapping 表"通用"找不到（第三步会过滤）:')
    for x in unmapped:
        sub = df[df['四级游戏名称'] == x]
        print(f'  - {x:<14s}  {len(sub):>4d} 行  科目: {sorted(sub["考核科目"].unique())}')
