import pandas as pd
import os

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第一步-全部数值.parquet'
step5_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第五步-月度预测游戏流水及市场投入.xlsx'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第六步-追加台湾还原数据.xlsx'
output_file_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第六步-追加台湾还原数据.parquet'

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'输入文件不存在: {input_file}')

    # 读取第一步全部数值文件
    df = pd.read_parquet(input_file)
    print(f'✅成功读取数据，共{len(df)}行')
    
    # 筛选条件：月度预测名称含"-还原"且入账科目为流水
    filtered_df = df[
        (df['月度预测游戏名称'].str.contains('-还原', na=False)) & 
        (df['入账科目'] == '流水')
    ].copy()
    
    print(f'✅筛选后数据，共{len(filtered_df)}行')
    
    if filtered_df.empty:
        print('⚠️ 警告：筛选后没有数据')
        
        # 仍然创建空的输出文件
        result_df = pd.DataFrame(columns=[
            '一级游戏名称', '项目损益表游戏名称', '月度预测游戏名称', 
            '月份', '入账科目二级分类', '数值', '预测值', '比例'
        ])
    else:
        # 保留指定列：一级游戏名称、项目损益表游戏名称、月度预测游戏名称、月份、金额
        # 注意：根据数据结构，月份对应的是'入账月份'列
        keep_columns = ['一级游戏名称', '项目损益表游戏名称', '月度预测游戏名称', '入账月份', '入账科目', '金额']
        
        # 检查必要列是否存在
        missing_cols = [col for col in keep_columns if col not in filtered_df.columns]
        if missing_cols:
            raise ValueError(f'数据缺少必要列: {missing_cols}')
        
        # 选择保留的列
        selected_df = filtered_df[keep_columns].copy()
        
        # 按其他列为key，聚合金额列
        group_columns = ['一级游戏名称', '项目损益表游戏名称', '月度预测游戏名称', '入账月份', '入账科目']
        result_df = selected_df.groupby(group_columns, as_index=False)['金额'].sum()
        
        # 重命名列
        result_df = result_df.rename(columns={
            '入账月份': '月份',
            '金额': '数值'
        })
        
        # 新增列
        result_df['入账科目二级分类'] = '流水'
        result_df['预测值'] = result_df['数值']  # 预测值 = 金额
        result_df['比例'] = None  # 比例列为空
        
        # 调整列顺序
        result_df = result_df[[
            '一级游戏名称', '项目损益表游戏名称', '月度预测游戏名称', 
            '月份', '入账科目', '入账科目二级分类', '数值', '预测值', '比例'
        ]]
        
        print(f'聚合处理完成，最终数据共{len(result_df)}行')
    
    # 读取第五步文件并进行纵向合并
    if os.path.exists(step5_file):
        try:
            step5_df = pd.read_excel(step5_file)
            print(f'✅成功读取第五步文件，共{len(step5_df)}行')
            
            # 统一数据类型，确保合并兼容性
            if not result_df.empty and not step5_df.empty:
                # 将台湾还原数据的月份列转换为与第五步文件相同的格式
                if '月份' in result_df.columns:
                    # 处理台湾数据的月份格式，转换为'2025-07-01 00:00:00'格式
                    try:
                        # 先尝试标准格式
                        result_df['月份'] = pd.to_datetime(result_df['月份'], format='%Y-%m').dt.strftime('%Y-%m-01 00:00:00')
                    except ValueError:
                        try:
                            # 如果失败，尝试中文格式
                            result_df['月份'] = pd.to_datetime(result_df['月份'], format='%Y年%m月').dt.strftime('%Y-%m-01 00:00:00')
                        except ValueError:
                            # 如果都失败，使用mixed格式
                            result_df['月份'] = pd.to_datetime(result_df['月份'], format='mixed').dt.strftime('%Y-%m-01 00:00:00')
                
                # 第五步文件的月份格式已经是正确的，无需转换
                # 但为了保险起见，确保格式一致
                if '月份' in step5_df.columns:
                    # 确保第五步文件的月份格式为字符串类型
                    step5_df['月份'] = step5_df['月份'].astype(str)
                    # 如果不是标准格式，进行转换
                    if not step5_df['月份'].str.match(r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}').all():
                        try:
                            step5_df['月份'] = pd.to_datetime(step5_df['月份'], format='mixed').dt.strftime('%Y-%m-01 00:00:00')
                        except:
                            pass  # 如果转换失败，保持原格式
                
                # 确保两个数据框有相同的列结构
                # 获取两个数据框的列集合
                step5_cols = set(step5_df.columns)
                result_cols = set(result_df.columns)
                
                # 为缺失的列添加空值
                for col in result_cols - step5_cols:
                    step5_df[col] = None
                for col in step5_cols - result_cols:
                    result_df[col] = None
                
                # 确保列顺序一致
                all_cols = list(step5_df.columns)
                result_df = result_df[all_cols]
            
            # 纵向合并数据
            combined_df = pd.concat([step5_df, result_df], ignore_index=True)
            print(f'✅纵向合并完成，合并后数据共{len(combined_df)}行')
            
            # 使用合并后的数据作为最终结果
            result_df = combined_df
            
        except Exception as e:
            print(f'⚠️ 读取第五步文件失败: {str(e)}，将只保存台湾还原数据')
    else:
        print(f'⚠️ 第五步文件不存在: {step5_file}，将只保存台湾还原数据')
        # 如果没有第五步文件，也要格式化台湾数据的月份
        if not result_df.empty and '月份' in result_df.columns:
            result_df['月份'] = pd.to_datetime(result_df['月份'], format='%Y-%m').dt.strftime('%Y-%m-01 00:00:00')
    
    # 确保输出目录存在
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    
    # 保存为Excel和parquet格式
    result_df.to_excel(output_file, index=False)
    result_df.to_parquet(output_file_parquet)
    
    print(f'✅数据已保存至: {output_file}')
    print(f'✅数据已保存至: {output_file_parquet}')
    
except Exception as e:
    print(f'❌ 数据处理失败: {str(e)}')
    raise