import pandas as pd
import os

# 输入输出配置
input_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-合并处理结果.parquet'
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/整合数据/'
output_file = os.path.join(output_dir, '整合数据-第一步-活跃账号预处理.parquet')

try:
    # 读取日数据
    if not os.path.exists(input_parquet):
        raise FileNotFoundError(f'日数据文件不存在: {input_parquet}')
    
    df = pd.read_parquet(input_parquet)
    df = df.rename(columns={'指标': '考核科目'})

    # 筛选活跃账号指标
    active_df = df[df['考核科目'] == '活跃账号'].copy()
    
    # 日期转换并提取月份
    active_df['日期'] = pd.to_datetime(active_df['日期'])
    active_df['月份'] = active_df['日期'].dt.to_period('M').dt.to_timestamp()
    
    # 分组聚合
    group_keys = ['项目损益表游戏名称', '一级游戏名称', '财年', '年份', '季度', '月份','考核科目' , '币种', '是否国服' ,'数据类型', '数据来源']
    agg_df = active_df.groupby(group_keys).agg(
        原始数值=('数值', 'sum'),
        天数=('日期', 'nunique')
    ).reset_index()
    
    # 新增计算列
    agg_df['数值'] = agg_df['原始数值'] / agg_df['天数']
    
    # 保存结果
    os.makedirs(output_dir, exist_ok=True)
    agg_df.to_parquet(output_file)
    
    # 新增Excel格式输出
    excel_output = os.path.join(output_dir, '整合数据-第一步-活跃账号预处理.xlsx')
    agg_df.to_excel(excel_output, index=False)
    print(f'预处理完成，Parquet文件已保存至: {output_file}')
    print(f'Excel文件已保存至: {excel_output}')

except Exception as e:
    print(f'预处理失败: {str(e)}')
    raise