import pandas as pd
import os
import shutil
import tempfile

# 打印当前工作目录，帮助调试
print(f"当前工作目录: {os.getcwd()}")

# 读取日数据整合文件
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第六步-合并处理结果-全币种.parquet'
print(f"尝试读取文件: {input_file}")
print(f"文件是否存在: {os.path.exists(input_file)}")

if not os.path.exists(input_file):
    print(f"错误：找不到输入文件 {input_file}")
    exit(1)

# 读取台湾分成比例文件
ratio_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-台湾分成比例.xlsx'
print(f"尝试读取台湾分成比例文件: {ratio_file}")
print(f"文件是否存在: {os.path.exists(ratio_file)}")

if not os.path.exists(ratio_file):
    print(f"错误：找不到台湾分成比例文件 {ratio_file}")
    exit(1)

# 读取Parquet文件
df = pd.read_parquet(input_file)

# 读取台湾分成比例（所有sheet）
excel_file = pd.ExcelFile(ratio_file)
sheet_names = excel_file.sheet_names
print(f"\n发现以下sheet：{sheet_names}")

# 读取并合并所有sheet
df_ratio_list = []
for sheet in sheet_names:
    df_sheet = pd.read_excel(ratio_file, sheet_name=sheet)
    print(f"读取sheet '{sheet}', 包含 {len(df_sheet)} 行数据")
    df_ratio_list.append(df_sheet)

# 合并所有sheet
df_ratio = pd.concat(df_ratio_list, ignore_index=True)
print(f"\n合并后共有 {len(df_ratio)} 行数据")

# 筛选条件：地区为TW，指标为收入和渠道成本
df_filtered = df[
    (df['地区'] == 'TW') & 
    (df['指标'].isin(['收入', '渠道成本']))
]

# 删除不需要的列
columns_to_drop = ['平台', '渠道', '地区']
df_filtered = df_filtered.drop(columns=columns_to_drop)

# 透视指标列
df_pivoted = df_filtered.pivot_table(
    index=df_filtered.columns.difference(['指标', '数值']).tolist(),
    columns='指标',
    values='数值',
    aggfunc='sum',
    fill_value=0
).reset_index()

# 重命名收入列
df_pivoted = df_pivoted.rename(columns={'收入': '台湾不含税收入'})

# 提取月份信息（假设日期列的格式为 YYYY-MM-DD）
df_pivoted['月份'] = pd.to_datetime(df_pivoted['日期']).dt.strftime('%Y-%m')

# 确保分成比例文件中的月份格式一致
df_ratio['月份'] = pd.to_datetime(df_ratio['月份']).dt.strftime('%Y-%m')

# 与台湾分成比例文件合并
df_final = pd.merge(
    df_pivoted,
    df_ratio,
    on=['三级游戏名称', '月份'],
    how='left'
)

# 检查是否有未匹配上的记录
unmatched = df_final[df_final['比例'].isna()]
if not unmatched.empty:
    print("\n⚠️ 警告：以下记录未找到对应的分成比例：")
    print(unmatched[['三级游戏名称', '月份']].drop_duplicates())

# 计算台湾结算简悦分成
df_final['台湾结算简悦分成'] = (df_final['台湾不含税收入'] + df_final['渠道成本']) * df_final['比例']

# 删除不需要的列
df_final = df_final.drop(columns=['渠道成本', '比例'])

# 逆透视台湾不含税收入和结算简悦分成列
df_unpivoted = pd.melt(
    df_final,
    id_vars=[col for col in df_final.columns if col not in ['台湾不含税收入', '台湾结算简悦分成']],
    value_vars=['台湾不含税收入', '台湾结算简悦分成'],
    var_name='考核科目',
    value_name='数值'
)

# 将月份转换为带时间的日期格式
df_unpivoted['月份'] = pd.to_datetime(df_unpivoted['月份']).dt.strftime('%Y-%m-01 00:00:00')

df_unpivoted['数据口径'] = '不递延理论值'

# 保存结果
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源'
if not os.path.exists(output_dir):
    os.makedirs(output_dir)
    
output_file = os.path.join(output_dir, '展示报表数据源-第一步-生成台湾分成数据源.xlsx')

# 先写入临时文件再原子替换，避免 iCloud 同步/Excel 占用导致写入超时
with tempfile.NamedTemporaryFile(
    prefix='台湾分成数据源_', suffix='.xlsx', dir=output_dir, delete=False
) as tmp:
    tmp_path = tmp.name
try:
    df_unpivoted.to_excel(tmp_path, index=False, engine='openpyxl')
    shutil.move(tmp_path, output_file)
finally:
    if os.path.exists(tmp_path):
        try:
            os.remove(tmp_path)
        except OSError:
            pass

print(f"✅处理完成，结果已保存至 {output_file}")