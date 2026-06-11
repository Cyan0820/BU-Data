# 输入输出路径配置
import pandas as pd

monthly_input = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/人力/人力-第二步-HC.xlsx'  # 修改为Excel文件路径
output_forecast = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成预测数/生成预测数-第二步-日数据HC预测数.xlsx'

# 读取月度数据（修改为读取Excel）
df = pd.read_excel(monthly_input).drop(columns=['财年'])  # 删除财年列

# 筛选最新月份数据（移除active_df相关操作）
# 先分组聚合相同维度数据，再筛选最新月份
hc_data = (
    df.groupby(
        ['三级游戏名称', '二级游戏名称','一级游戏名称', '考核科目', '月份', '是否国服', '币种', '数据来源'],
        as_index=False
    ).agg({'数值': 'sum'})  # 聚合数值列，保留所有维度列
    .sort_values('月份', ascending=False)
    .groupby(['三级游戏名称', '二级游戏名称','一级游戏名称', '考核科目', '币种', '是否国服'], group_keys=False)
    .head(1)
)

# 日期生成模块（简化日期处理）
hc_data['日期'] = hc_data['月份'].apply(
    lambda m: pd.date_range(
        start=pd.to_datetime(m) + pd.offsets.MonthBegin(1),
        periods=62
    )
)

# 生成预测数并保存（简化计算逻辑）
# 生成预测数并保存（保留财年参数）
with pd.ExcelWriter(output_forecast) as writer:
    # 读取财年参数文件（保留此部分）
    fiscal_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-财年.xlsx'
    fiscal_df = pd.read_excel(fiscal_path, parse_dates=['起始日期'])

    predict_df = (
        hc_data.explode('日期')
        .assign(
            数据类型='预测',
            实际数月份=lambda x: x['月份'],
            月份=lambda x: x['日期'].dt.to_period('M').dt.to_timestamp()
        )
        # 合并财年信息（新增）
        .pipe(lambda df: pd.merge_asof(
            df.sort_values('日期'),
            fiscal_df.sort_values('起始日期'),
            left_on='日期',
            right_on='起始日期',
            direction='backward'
        ))
        .drop(columns=['起始日期'])
        [['三级游戏名称', '二级游戏名称','一级游戏名称', '是否国服', '币种', '实际数月份', 
          '月份', '日期', '考核科目', '数值', '数据类型', '数据来源', '财年']]
    )
    
    # 单独保存预测数据
    predict_df.to_excel(writer, sheet_name='预测数据', index=False)
    print(f'✅ 处理完成：')
    print(f'  筛选的最新月份：{hc_data["月份"].max()}')
    print(f'  生成的日期数据范围：{predict_df["日期"].min()} 至 {predict_df["日期"].max()}')
    print(f'✅ 文件已保存：{output_forecast}')
