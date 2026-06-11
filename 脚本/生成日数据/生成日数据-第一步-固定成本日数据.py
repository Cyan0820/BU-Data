import pandas as pd
import os
from datetime import datetime, timedelta

# 输入输出配置
input_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第四步-固定成本筛选（考核）-全币种.parquet'
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成日数据/'
output_file = os.path.join(output_dir, '生成日数据-第一步-固定成本日数据.parquet')

try:
    # 读取月数据
    if not os.path.exists(input_parquet):
        raise FileNotFoundError(f'月数据文件不存在: {input_parquet}')
    
    df = pd.read_parquet(input_parquet)

    # 删除备注列
    df = df.drop(columns=['备注'], errors='ignore')

    # 排除买量成本（由数据源2日数据+补差提供，避免重复计算）
    df = df[df['考核科目'] != '买量成本']
    
    # 分组聚合（根据实际数据调整分组字段）
    group_keys = [
        '考核科目',
        '三级游戏名称',
        '二级游戏名称',
        '一级游戏名称',
        '是否国服',
        '月份',
        '数据来源',
        '数据类型',
        '币种',
        '财年'
    ]
    agg_df = df.groupby(group_keys).agg(
        数值=('数值', 'sum')
    ).reset_index()
    
    # 计算月份天数（修复类型错误）
    agg_df['日期'] = pd.to_datetime(agg_df['月份']).dt.to_period('M').dt.to_timestamp()
    agg_df['天数'] = agg_df['日期'].dt.daysinmonth
    
    # 计算日均值
    agg_df['日均值'] = agg_df['数值'] / agg_df['天数']
    
    # 计算日均值后新增日期扩展逻辑
    # 生成当月所有日期列表
    agg_df['日期列表'] = agg_df.apply(lambda x: pd.date_range(
        start=x['日期'], 
        periods=x['天数'],
        freq='D'
    ).tolist(), axis=1)
    
    # 展开日期列表为独立行
    daily_df = agg_df.explode('日期列表')
    
    # 调整保留列并重置数值（移除天数、日均值、原日期列）
    keep_columns = group_keys + ['日期列表']
    daily_df = daily_df[keep_columns].assign(数值=daily_df['日均值'])
    # 重命名日期列
    daily_df = daily_df.rename(columns={'日期列表': '日期'})
    daily_df['数据口径'] = ''

    # 保存结果（Parquet文件保存完整的日粒度数据）
    os.makedirs(output_dir, exist_ok=True)
    daily_df.to_parquet(output_file)  # Parquet文件保存完整数据
    print(f'✅Parquet文件已保存至: {output_file}，包含完整数据共 {len(daily_df)} 行')
    
    # 定义Excel输出路径
    excel_output = os.path.join(output_dir, '生成日数据-第一步-固定成本日数据.xlsx')
    
    # 筛选最近31天的数据仅用于Excel输出
    today = datetime.now().date()
    days_31_ago = today - timedelta(days=35)
    excel_df = daily_df[daily_df['日期'].dt.date >= days_31_ago]
    print(f'最近31天数据行数: {len(excel_df)}')
    
    # 保存筛选后的日粒度数据到Excel
    try:
        excel_df.to_excel(
            excel_output,
            sheet_name='日粒度数据',
            index=False,
            engine='openpyxl'
        )
        print(f'✅Excel文件已保存至: {excel_output}，包含最近31天数据')
    except Exception as e:
        print(f'⚠️Excel文件保存失败: {str(e)}，但Parquet文件已成功保存')
        print(f'⚠️请使用Parquet文件: {output_file}')

    
    print(f'✅处理完成')
    print(f'  - Parquet文件: {output_file} (完整数据，{len(daily_df)} 行)')
    print(f'  - Excel文件: {excel_output} (最近31天数据，{len(excel_df)} 行)')

except Exception as e:
    print(f'处理失败: {str(e)}')
    raise