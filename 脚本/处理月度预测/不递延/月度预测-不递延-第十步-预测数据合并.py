import pandas as pd
import numpy as np
from datetime import datetime
import os

def ensure_dir_exists(dir_path):
    """
    确保目录存在，如果不存在则创建
    """
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)

def read_step5_data(file_path):
    """
    读取第五步数据，删除入账科目为流水的行
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        
        # 删除入账科目为"流水"的行
        filtered_df = df[df['入账科目'] != '流水'].copy()
        
        # 确保有分摊金额列
        if '预测值' not in filtered_df.columns:
            raise Exception("第五步数据中未找到预测值列")
            
        # 将分摊金额重命名为数值
        filtered_df.rename(columns={'预测值': '金额'}, inplace=True)
        
        return filtered_df
        
    except Exception as e:
        print(f"读取第五步数据出错: {str(e)}")
        return None

def read_step6_data(file_path):
    """
    读取第六步数据
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        
        # 确保有分摊金额列
        if '分摊金额' not in df.columns:
            raise Exception("第六步数据中未找到分摊金额列")
            
        # 将分摊金额重命名为数值
        df.rename(columns={'分摊金额': '金额'}, inplace=True)
        
        return df
        
    except Exception as e:
        print(f"读取第六步数据出错: {str(e)}")
        return None

def read_step7_data(file_path):
    """
    读取第七步数据
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        
        # 确保有二级分摊金额列
        if '二级分摊金额' not in df.columns:
            raise Exception("第七步数据中未找到二级分摊金额列")
            
        # 将二级分摊金额重命名为数值
        df.rename(columns={'二级分摊金额': '金额'}, inplace=True)
        
        return df
        
    except Exception as e:
        print(f"读取第七步数据出错: {str(e)}")
        return None

def merge_data(step5_data, step6_data, step7_data):
    """
    合并第五步、第六步和第七步的数据
    """
    try:
        # 确保所有数据都有需要的列
        required_columns = ['二级游戏名称', '三级游戏名称', '四级游戏名称', '一级游戏名称',
                            '入账科目', '入账科目二级分类', '月份']
        
        # 添加来源标识列，以便后续处理
        if step5_data is not None:
            step5_data['数据来源'] = '第七步'
        
        if step6_data is not None:
            step6_data['数据来源'] = '第八步'
        
        if step7_data is not None:
            step7_data['数据来源'] = '第九步'
        
        # 准备合并列表
        dfs_to_merge = []
        
        if step5_data is not None:
            dfs_to_merge.append(step5_data.copy())
        
        if step6_data is not None:
            dfs_to_merge.append(step6_data.copy())
        
        if step7_data is not None:
            dfs_to_merge.append(step7_data.copy())
        
        # 如果没有数据可合并，返回空DataFrame
        if not dfs_to_merge:
            raise Exception("没有可合并的数据")
        
        # 使用pandas的concat函数纵向合并数据
        merged_df = pd.concat(dfs_to_merge, ignore_index=True)
        
        # 只保留需要的列
        final_columns = required_columns + ['金额', '数据来源']
        
        # 确保所有需要的列都存在
        for col in final_columns:
            if col not in merged_df.columns:
                merged_df[col] = None
        
        return merged_df[final_columns]
        
    except Exception as e:
        print(f"合并数据时出错: {str(e)}")
        return None

def main():
    # 设置输入和输出路径
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    middle_output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
    output_dir = middle_output_dir
    
    # 确保输出目录存在
    ensure_dir_exists(output_dir)
    
    # 设置输入文件路径
    step5_file_path = os.path.join(middle_output_dir, '月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx')
    step6_file_path = os.path.join(middle_output_dir, '月度预测-不递延-第八步-占流水比例科目匹配.xlsx')
    step7_file_path = os.path.join(middle_output_dir, '月度预测-不递延-第九步-占二级流水比例科目匹配.xlsx')
    
    # 1. 读取第五步数据并删除入账科目为流水的行
    print("正在读取第七步数据...")
    step5_data = read_step5_data(step5_file_path)
    if step5_data is None:
        print("警告: 无法读取第七步数据，将继续处理其他数据")
    else:
        print(f"读取到第七步数据 {len(step5_data)} 行")

    # 2. 读取第六步数据
    print("正在读取第八步数据...")
    step6_data = read_step6_data(step6_file_path)
    if step6_data is None:
        print("警告: 无法读取第八步数据，将继续处理其他数据")
    else:
        print(f"读取到第八步数据 {len(step6_data)} 行")
    
    # 3. 读取第七步数据
    print("正在读取第九步数据...")
    step7_data = read_step7_data(step7_file_path)
    if step7_data is None:
        print("警告: 无法读取第九步数据，将继续处理其他数据")
    else:
        print(f"读取到第九步数据 {len(step7_data)} 行")
    
    # 4. 合并数据
    print("正在合并数据...")
    merged_data = merge_data(step5_data, step6_data, step7_data)
    if merged_data is None:
        print("错误: 数据合并失败")
        return
    
    print(f"成功合并 {len(merged_data)} 行数据")
    
    # 统一月份列的数据类型，确保与parquet兼容
    if '月份' in merged_data.columns:
        merged_data['月份'] = pd.to_datetime(merged_data['月份']).dt.strftime('%Y-%m-%d %H:%M:%S')
    
    # 5. 保存处理后的数据
    output_filename = f'月度预测-不递延-第十步-预测数据合并.xlsx'
    output_path = os.path.join(output_dir, output_filename)
    
    merged_data.to_excel(output_path, index=False)
    print(f"✅ Excel数据已保存至: {output_path}")
    
    # 同时保存为Parquet格式
    parquet_filename = f'月度预测-不递延-第十步-预测数据合并.parquet'
    parquet_path = os.path.join(output_dir, parquet_filename)
    merged_data.to_parquet(parquet_path, index=False)
    print(f"✅ Parquet数据已保存至: {parquet_path}")

if __name__ == "__main__":
    main()