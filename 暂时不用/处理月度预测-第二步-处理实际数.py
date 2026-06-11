import pandas as pd
import os

# 输入输出路径配置
input_source = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第一步-项目损益表数据源.parquet'
output_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/处理月度预测-第二步-处理好的实际数.parquet'

try:
    # 读取项目损益表数据源
    df_source = pd.read_parquet(input_source)
    
    # 步骤2-3：筛选流水指标并删除列
    filtered = df_source[
        (df_source['指标'] == '流水') & 
        (df_source['地区'] != 'TW')
    ].drop(columns=['地区', '平台', '渠道', '年份', '月份', '季度'], errors='ignore')

    # 步骤2-4：按项目名称和日期维度聚合数值
    filtered = filtered.groupby(
        ['项目损益表游戏名称', '日期', '指标'], 
        as_index=False
    )['数值'].sum()

    # 新增数据类型列标识实际数
    filtered['数据类型'] = '实际数'

    # 读取月流水转日流水数据
    df_monthly = pd.read_parquet(input_monthly)
    
    # 步骤4：获取前59天阈值日期
    min_date = df_monthly['日期'].min() - pd.Timedelta(days=59)
    print(f'日期筛选阈值: {min_date}')

    # 步骤5：筛选源数据
    filtered = filtered[filtered['日期'] >= min_date]

    # 重命名考核科目列为入账科目
    filtered = filtered.rename(columns={'指标': '入账科目'})
    
    # 步骤6：合并数据集
    merged = pd.concat([filtered, df_monthly], ignore_index=True)
    
    # 数据验证
    print('合并后数据量:', len(merged))
    print('日期范围:', merged['日期'].min(), '至', merged['日期'].max())
    
    # 保存结果
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    merged.to_parquet(output_path)
    print(f'处理完成，结果已保存至: {output_path}')

    # 生成Excel备份
    excel_path = output_path.replace('.parquet', '.xlsx')
    merged.to_excel(excel_path, index=False)
    print(f'Excel备份文件已生成: {excel_path}')

except Exception as e:
    print(f'处理失败: {str(e)}')
    raise