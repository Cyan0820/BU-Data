import pandas as pd
import os

# 输入输出路径配置
base_dir = '/Users/yuqingchen/Desktop/LX系统化'
input_excel = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx')
output_parquet = os.path.join(base_dir, '输出中间数据', '处理月度预测', '递延','月度预测-递延-第一步-月流水转日流水.parquet')

try:
    # 读取Excel所有sheet
    if not os.path.exists(input_excel):
        raise FileNotFoundError(f'预测文件不存在: {input_excel}')
    
    all_sheets = pd.read_excel(input_excel, sheet_name=None)
    merged_df = pd.concat(all_sheets.values(), ignore_index=True)
    
    # 筛选入账科目为预测值的行
    merged_df = merged_df[merged_df['入账科目'] == '流水']

    # 日期处理
    merged_df['月份'] = pd.to_datetime(merged_df['月份'], errors='coerce')

    # 剔除月份为空的行（pd.date_range 不接受 NaT，会触发 ValueError）
    before = len(merged_df)
    merged_df = merged_df.dropna(subset=['月份']).copy()
    dropped = before - len(merged_df)
    if dropped:
        print(f'⚠️ 已剔除 {dropped} 行月份为空的数据')

    merged_df['每月天数'] = merged_df['月份'].dt.days_in_month
    merged_df['日均值'] = merged_df['预测值'] / merged_df['每月天数']

    # 生成日期序列
    result_rows = []
    for _, row in merged_df.iterrows():
        if pd.isna(row['月份']):
            continue
        month_dates = pd.date_range(row['月份'], row['月份'] + pd.offsets.MonthEnd(0), freq='D')
        for date in month_dates:
            result_rows.append({
                '二级游戏名称': row['二级游戏名称'],
                '三级游戏名称': row['三级游戏名称'],
                '四级游戏名称': row['四级游戏名称'],
                '二级游戏名称': row['二级游戏名称'],
                '日期': date,
                '预测值': row['日均值']
            })

    # 展开为日数据
    daily_df = pd.DataFrame(result_rows)
    daily_df['数值'] = daily_df['预测值'].astype(float)  # 确保数值类型
    # 新增数据类型列
    daily_df['数据类型'] = '预测数'  # 添加固定值列

    # 删除数值为空的行
    daily_df = daily_df.dropna(subset=['数值'])

    # 保存结果
    os.makedirs(os.path.dirname(output_parquet), exist_ok=True)
    daily_df[['二级游戏名称','三级游戏名称','四级游戏名称', '日期', '数值', '数据类型']].to_parquet(output_parquet)  # 包含新列
    
    # 生成Excel验证文件
    excel_output = output_parquet.replace('.parquet', '.xlsx')
    daily_df[['二级游戏名称','三级游戏名称','四级游戏名称', '日期', '数值', '数据类型']].to_excel(excel_output, index=False)  # 包含新列
    print(f'✅处理完成，Parquet文件已保存至: {output_parquet}')
    print(f'Excel验证文件已生成: {excel_output}')

except Exception as e:
    print(f'处理失败: {str(e)}')
    raise