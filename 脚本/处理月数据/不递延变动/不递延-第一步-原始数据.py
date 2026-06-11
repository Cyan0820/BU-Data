import pandas as pd
import os
import re
from pathlib import Path
from zipfile import BadZipFile

def clean_overseas_sheet(df):
    """清洗海外sheet数据"""
    # 基础列（必须存在）
    base_columns = [
        '平台', '入账月份', '类型', '类型二', '游戏', '渠道', '地区',
        '本月流水-RMB', '我方收入-RMB', '渠道成本-RMB'
    ]
    
    # 可选列（如果存在就处理，不存在就跳过）
    optional_columns = [
        '内容采集-IP分成-天戏-RMB（不含税）',
        '内容采集-IP分成-光荣-RMB（不含税）',
        '内容采集-版金摊销-RMB（不含税）',
        '内容采集-其他-RMB（不含税）'
    ]
    
    # 检查哪些可选列实际存在
    existing_optional_columns = [col for col in optional_columns if col in df.columns]
    print(f"海外sheet中找到的可选列: {existing_optional_columns}")
    
    # 合并基础列和存在的可选列
    columns_to_keep = base_columns + existing_optional_columns
    
    # 列名清洗映射
    rename_map = {
        '类型': '类型一',
        '本月流水-RMB': '流水',
        '我方收入-RMB': '渠道分成后收入',
        '渠道成本-RMB': '渠道成本',
        '内容采集-IP分成-天戏-RMB（不含税）': 'IP分成1-分成金额',
        '内容采集-IP分成-光荣-RMB（不含税）': 'IP分成2-分成金额',
        '内容采集-版金摊销-RMB（不含税）': 'IP分成3-版权摊销',
        '内容采集-其他-RMB（不含税）': 'IP分成4-其他'
    }
    
    # 筛选并重命名列
    df = df[columns_to_keep]
    df = df.rename(columns=rename_map)
    
    return df

def clean_domestic_sheet(df):
    """清洗国服sheet数据"""
    # 基础列（必须存在）
    base_columns = [
        '平台', '入账月份', '类型', '类型二', '游戏', '渠道',
        '本月流水', '我方收入', '渠道成本'
    ]
    
    # 可选列（如果存在就处理，不存在就跳过）
    optional_columns = [
        'IP分成1-分成金额', 'IP分成2-分成金额', 'CP分成3-分成金额', '其他'
    ]
    
    # 检查哪些可选列实际存在
    existing_optional_columns = [col for col in optional_columns if col in df.columns]
    print(f"国服sheet中找到的可选列: {existing_optional_columns}")
    
    # 合并基础列和存在的可选列
    columns_to_keep = base_columns + existing_optional_columns
    
    # 列名清洗映射
    rename_map = {'类型': '类型一','本月流水':'流水', '我方收入': '渠道分成后收入', '其他': 'IP分成4-其他'}
    
    # 筛选并重命名列
    df = df[columns_to_keep]
    df = df.rename(columns=rename_map)
    
    # 添加数据来源列和地区列
    df['地区'] = '国服'  # 为国服数据添加默认地区
    
    return df

def process_excel_file(file_path, output_base):
    """处理单个Excel文件"""
    print(f'▶ 开始处理文件: {os.path.basename(file_path)}')
    
    try:
        # 前置校验
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"文件路径不存在: {file_path}")
        if not file_path.lower().endswith(('.xlsx', '.xls')):
            raise ValueError("仅支持Excel文件格式")

        all_sheets = pd.read_excel(file_path, sheet_name=None, engine='openpyxl')
        processed_data = []

        # 处理海外sheet
        if '海外-未递延基础数据' in all_sheets:
            df = clean_overseas_sheet(all_sheets['海外-未递延基础数据'])
            processed_data.append(df)
        
        # 处理国服sheet
        if '国服-未递延基础数据' in all_sheets:
            df = clean_domestic_sheet(all_sheets['国服-未递延基础数据'])
            processed_data.append(df)

        if not processed_data:
            raise ValueError('未找到有效的sheet数据')

        merged_df = pd.concat(processed_data, ignore_index=True)


        # 合并mapping表 - 第一次mapping
        mapping_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
        mapping_df = pd.read_excel(mapping_path, sheet_name='defferPL', usecols=['游戏','四级游戏名称'], engine='openpyxl')
        final_df = pd.merge(merged_df.copy(), mapping_df, left_on='游戏', right_on='游戏', how='left')

        # 第二次mapping - 获取三级游戏名称和二级游戏名称
        mapping_second_df = pd.read_excel(mapping_path, sheet_name='递延使用', usecols=['四级游戏名称', '三级游戏名称', '二级游戏名称'], engine='openpyxl')
        final_df = pd.merge(final_df, mapping_second_df, on='四级游戏名称', how='left')

        # 第三次mapping - 从通用sheet获取一级游戏名称
        mapping_third_df = pd.read_excel(mapping_path, sheet_name='日报表', usecols=['三级游戏名称', '一级游戏名称'], engine='openpyxl')
        final_df = pd.merge(final_df, mapping_third_df, on='三级游戏名称', how='left')

        # 删除游戏列
        final_df = final_df.drop('游戏', axis=1)

        return final_df
    
    except Exception as e:
        print(f"处理文件时发生错误: {str(e)}")
        raise

def merge_all_files(input_dir, output_file):
    """合并所有处理过的Excel文件"""
    print(f'开始合并目录: {input_dir}')
    
    excel_files = [f for f in os.listdir(input_dir) if f.endswith('.xlsx') and not f.startswith('~$')]
    total_files = len(excel_files)
    success_count = 0
    print(f'发现待处理文件: {total_files} 个')

    all_data = []
    for i, file_name in enumerate(excel_files, 1):
        file_path = os.path.join(input_dir, file_name)
        try:
            processed_df = process_excel_file(file_path, None)
            all_data.append(processed_df)
            success_count += 1
            print(f'[{i}/{total_files}] 已处理: {file_name}')
        except Exception as e:
            print(f'[{i}/{total_files}] 处理失败: {file_name} - {str(e)}')

    print(f'\n处理完成汇总: 成功 {success_count}/{total_files} 个文件')

    if not all_data:
        raise ValueError('未找到任何有效的中间文件')

    merged_df = pd.concat(all_data, ignore_index=True)
    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    # 生成parquet文件路径
    output_parquet = output_file.replace('.xlsx', '.parquet')
    
    # 保存最终结果
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        merged_df.to_excel(writer, sheet_name='合并数据', index=False)
    
    # 保存parquet前，将可能包含混合类型的列转换为字符串
    parquet_df = merged_df.copy()
    mixed_type_columns = ['渠道', 'IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
    for col in mixed_type_columns:
        if col in parquet_df.columns:
            parquet_df[col] = parquet_df[col].astype(str)
    
    parquet_df.to_parquet(output_parquet, engine='pyarrow')
    
    print(f'✅ 最终文件已保存: {output_file}')
    print(f'✅ Parquet文件已保存: {output_parquet}')
    print(f'数据总量: {len(merged_df)} 行')
    
    # 输出未匹配数据
    unmatched_df = merged_df[merged_df['三级游戏名称'].isna()]
    if not unmatched_df.empty:
        # 添加游戏列到未匹配数据中
        # 需要从原始数据中获取游戏列，因为之前被删除了
        # 重新处理以保留游戏列用于未匹配数据
        all_data_with_game = []
        excel_files = [f for f in os.listdir(input_dir) if f.endswith('.xlsx') and not f.startswith('~$')]
        
        for file_name in excel_files:
            file_path = os.path.join(input_dir, file_name)
            try:
                all_sheets = pd.read_excel(file_path, sheet_name=None, engine='openpyxl')
                processed_data = []
                
                # 处理海外sheet（保留游戏列）
                if '海外-未递延基础数据' in all_sheets:
                    df = clean_overseas_sheet(all_sheets['海外-未递延基础数据'])
                    processed_data.append(df)
                
                # 处理国服sheet（保留游戏列）
                if '国服-未递延基础数据' in all_sheets:
                    df = clean_domestic_sheet(all_sheets['国服-未递延基础数据'])
                    processed_data.append(df)
                
                if processed_data:
                    file_df = pd.concat(processed_data, ignore_index=True)
                    all_data_with_game.append(file_df)
            except Exception as e:
                print(f'重新处理文件时出错 {file_name}: {str(e)}')
        
        if all_data_with_game:
            merged_df_with_game = pd.concat(all_data_with_game, ignore_index=True)
            
            # 进行mapping以获取未匹配数据
            mapping_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
            mapping_df = pd.read_excel(mapping_path, sheet_name='defferPL', usecols=['游戏','四级游戏名称'], engine='openpyxl')
            temp_df = pd.merge(merged_df_with_game.copy(), mapping_df, left_on='游戏', right_on='游戏', how='left')
            
            mapping_second_df = pd.read_excel(mapping_path, sheet_name='递延使用', usecols=['四级游戏名称', '三级游戏名称', '二级游戏名称'], engine='openpyxl')
            temp_df = pd.merge(temp_df, mapping_second_df, on='四级游戏名称', how='left')
            
            # 获取未匹配数据（包含游戏列）
            unmatched_df_with_game = temp_df[temp_df['三级游戏名称'].isna()]
            
            # 输出到原目录
            output_unmatched = output_file.replace('不递延-第一步-原始数据整理结果.xlsx', '未匹配游戏名称.xlsx')
            os.makedirs(os.path.dirname(output_unmatched), exist_ok=True)
            with pd.ExcelWriter(output_unmatched, engine='openpyxl') as writer:
                unmatched_df_with_game.to_excel(writer, sheet_name='未匹配数据', index=False)
            
            # 同时输出到桌面
            desktop_output = '/Users/yuqingchen/Desktop/未匹配游戏名称.xlsx'
            with pd.ExcelWriter(desktop_output, engine='openpyxl') as writer:
                unmatched_df_with_game.to_excel(writer, sheet_name='未匹配数据', index=False)
            
            print(f'⚠️ 发现未匹配游戏名称 {len(unmatched_df_with_game)} 行')
            
            # 获取唯一未匹配的游戏名称
            if '游戏' in unmatched_df_with_game.columns:
                unique_games = unmatched_df_with_game['游戏'].unique()
                print(f'未匹配的游戏名称: {", ".join(unique_games)}')
            
            print(f'📁 已保存至原目录: {output_unmatched}')
            print(f'🖥️ 已同步保存至桌面: {desktop_output}')
    
    return merged_df


def main():
    try:
        # 实际调用合并方法
        input_dir = '/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/不递延变动'
        output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第一步-原始数据整理结果.xlsx'
        merge_all_files(input_dir, output_file)
    except Exception as e:
        print(f'主程序执行出错：{str(e)}')

if __name__ == '__main__':
    main()