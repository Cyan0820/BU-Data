import pandas as pd
import os
import re
import time
import datetime

# 设置超时重试函数
def retry_operation(operation, max_retries=3, timeout=60):
    for attempt in range(max_retries):
        try:
            return operation()
        except Exception as e:
            if 'timed out' in str(e).lower() and attempt < max_retries - 1:
                print(f"操作超时，正在进行第{attempt+1}次重试...")
                time.sleep(2)  # 短暂等待后重试
            else:
                raise

input_folder = '/Users/yuqingchen/Desktop/LX系统化/输入/system/日数据/项目损益表数据源'
mapping_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
# 移除Excel输出路径，只保留Parquet输出

merged_data = pd.DataFrame()

# 读取handle-mapping表
print("正在读取handle-mapping表...")
try:
    # 从日报表sheet读取游戏名称映射（游戏 -> 三级游戏名称、二级游戏名称）
    mapping_df = pd.read_excel(mapping_file, sheet_name='日报表', usecols=['游戏', '三级游戏名称', '二级游戏名称'], engine='openpyxl')
    print(f"✅ 成功读取handle-mapping表日报表sheet，共{len(mapping_df)}条映射记录")
except Exception as e:
    print(f"⚠️ 读取handle-mapping表失败: {str(e)}")
    mapping_df = pd.DataFrame()

try:
    # 遍历输入文件夹（跳过Excel临时文件）
    for filename in [f for f in os.listdir(input_folder) 
                     if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$')]:
        file_path = os.path.join(input_folder, filename)
        
        # 读取Excel文件（支持多sheet、双行表头的手工下载格式）
        print(f"正在处理文件: {filename}")
        xl = pd.ExcelFile(file_path, engine='openpyxl')
        sheet_dfs = []
        for sheet in xl.sheet_names:
            raw = pd.read_excel(xl, sheet_name=sheet, header=None)
            # 判断是否双行表头（第0行第0列为"日期"且第1行第0列为游戏相关字段名）
            is_double_header = (
                str(raw.iloc[0, 0]).strip() == '日期' and
                str(raw.iloc[1, 0]).strip() in ['经分游戏名称', '游戏']
            )
            if is_double_header:
                # 第0行：前5列忽略，后续列为日期数字
                # 第1行：前5列为字段名，后续列均为"金额"
                id_col_names = [str(raw.iloc[1, i]).strip() for i in range(5)]
                date_col_names = [str(raw.iloc[0, i]).strip() for i in range(5, raw.shape[1])]
                all_col_names = id_col_names + date_col_names
                sheet_df = raw.iloc[2:].copy()
                sheet_df.columns = all_col_names
                sheet_df = sheet_df.rename(columns={
                    '经分游戏名称': '游戏',
                    '一级科目名称': '指标',
                })
            else:
                # 单行表头（旧格式）
                sheet_df = pd.read_excel(xl, sheet_name=sheet, engine='openpyxl')
            # 渠道'-'视为空
            if '渠道' in sheet_df.columns:
                sheet_df['渠道'] = sheet_df['渠道'].replace('-', '')
            sheet_dfs.append(sheet_df)
        df = pd.concat(sheet_dfs, ignore_index=True)

        # 设置固定列和需要逆透视的列
        fixed_columns = df.columns[:5].tolist()
        melt_columns = df.columns[5:]

        # 清洗列名生成日期列
        date_columns = [re.findall(r'(\d{6,8})', col)[-1] if re.findall(r'(\d{6,8})', col) else '' for col in melt_columns]
        valid_dates = [col for col in date_columns if 6 <= len(col) <= 8 and col.isdigit()]

        # 执行逆透视
        melted = pd.melt(df,
                        id_vars=fixed_columns,
                        value_vars=melt_columns,
                        var_name='原始列名',
                        value_name='数值')
        
        # 添加清洗后的日期列
        melted['日期'] = pd.to_datetime(
            melted['原始列名'].map(dict(zip(melt_columns, date_columns))),
            format='%Y%m%d',
            errors='coerce'
        )
        melted = melted.drop(columns=['原始列名'])
        melted = melted.dropna(subset=['日期'])
        
        # 清洗数值列：确保只包含数字
        # 1. 将数值列转换为字符串，便于检查
        melted['数值'] = melted['数值'].astype(str)
        # 2. 过滤掉非数字值（保留数字、小数点、负号）
        melted = melted[melted['数值'].str.match(r'^-?\d+\.?\d*$', na=False)]
        # 3. 转换为浮点数
        melted['数值'] = pd.to_numeric(melted['数值'], errors='coerce')
        # 4. 删除转换失败的行（NaN）
        melted = melted.dropna(subset=['数值'])
        
        # 新增日期处理逻辑
        melted['年份'] = melted['日期'].dt.year
        melted['月份'] = melted['日期'].dt.month.astype(str).str.zfill(2)
        
        # 添加季度列计算
        melted['季度'] = (pd.to_numeric(melted['月份'], errors='coerce') - 1) // 3 + 1
        
        # 添加有效性检查
        valid_months = melted['月份'].notna() & melted['月份'].between('01','12')
        melted = melted[valid_months]
        
        # 过滤空值并转换类型
        melted = melted.dropna(subset=['月份'])
        
        # 合并前检查数据量
        if not melted.empty:
            merged_data = pd.concat([merged_data, melted], ignore_index=True)
        else:
            print(f'⚠️ 文件 {filename} 无有效数据')
    
    # 最终保存前检查
    if not merged_data.empty:
        print(f"\n开始统一生成游戏名称列...")
        
        # 统一生成三级游戏名称列
        if '游戏' in merged_data.columns:
            merged_data = merged_data.rename(columns={'游戏': '经分游戏名称'})

            def generate_三级游戏名称(row):
                游戏 = row['经分游戏名称']
                地区 = row.get('地区', '')
                
                # M2G的特殊处理
                if 游戏 == 'M2G':
                    if 地区 in ['HK', 'HKMO', 'OTHER', 'TW']:
                        return 'M2G港台'
                    elif 地区 == 'JP':
                        return 'M2G日本'
                    elif 地区 == 'KR':
                        return 'M2G韩国'
                    elif 地区 in ['SEA', 'VN', 'VNSEA']:
                        return 'M2G东南亚'
                    else:
                        return 游戏
                
                # 其他游戏从mapping表的"游戏"列匹配
                if not mapping_df.empty:
                    matched = mapping_df[mapping_df['游戏'] == 游戏]
                    if not matched.empty and pd.notna(matched.iloc[0]['三级游戏名称']):
                        return matched.iloc[0]['三级游戏名称']
                
                return 游戏
            
            def generate_二级游戏名称(row):
                游戏 = row['经分游戏名称']
                
                # M2G的特殊处理 - 二级都是M2G
                if 游戏 == 'M2G':
                    return 'M2G'
                
                # 其他游戏从mapping表的"游戏"列匹配
                if not mapping_df.empty and '二级游戏名称' in mapping_df.columns:
                    matched = mapping_df[mapping_df['游戏'] == 游戏]
                    if not matched.empty and pd.notna(matched.iloc[0]['二级游戏名称']):
                        return matched.iloc[0]['二级游戏名称']
                
                return 游戏
            
            print("正在生成三级游戏名称列...")
            merged_data['三级游戏名称'] = merged_data.apply(generate_三级游戏名称, axis=1)
            print(f"✅ 三级游戏名称列生成完成，包含 {merged_data['三级游戏名称'].nunique()} 个不同游戏")
            
            print("正在生成二级游戏名称列...")
            merged_data['二级游戏名称'] = merged_data.apply(generate_二级游戏名称, axis=1)
            print(f"✅ 二级游戏名称列生成完成，包含 {merged_data['二级游戏名称'].nunique()} 个不同游戏")
            
            print(f"✅ 已保留原始'游戏'列并改名为'经分游戏名称'")
        
        # 创建parquet子目录
        parquet_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据'
        os.makedirs(parquet_dir, exist_ok=True)
        
        # 使用优化的Parquet保存工具
        parquet_path = os.path.join(parquet_dir, '日数据-第一步-项目损益表数据源.parquet')
        try:
            # 导入优化工具
            import sys
            sys.path.append('/Users/yuqingchen/Desktop/LX系统化/优化工具')
            from parquet_optimizer import ParquetOptimizer
            
            # 扩展文本字段转换范围
            text_columns = ['经分游戏名称', '渠道', '平台', '三级游戏名称', '指标', '是否国服', '地区', '季度']
            for col in text_columns:
                if col in merged_data.columns:
                    merged_data[col] = merged_data[col].astype(str)
            
            # 使用优化的保存工具
            optimizer = ParquetOptimizer(max_retries=5, base_timeout=30)
            parquet_success = optimizer.save_parquet_chunked(merged_data, parquet_path, chunk_size=100000)
            
            if parquet_success:
                print(f'✅ Parquet文件已保存: {parquet_path}')
                
                # 新增：筛选最近31天数据并保存为Excel
                today = datetime.datetime.now().date()
                days_31_ago = today - datetime.timedelta(days=31)
                recent_data = merged_data[merged_data['日期'].dt.date >= days_31_ago]
                
                if not recent_data.empty:
                    excel_path = os.path.join(parquet_dir, '日数据-第一步-最近31天数据.xlsx')
                    excel_success = optimizer.save_excel_with_retry(recent_data, excel_path)
                    
                    if excel_success:
                        print(f'✅ 最近31天数据Excel文件已保存: {excel_path}')
                        print(f'✅ 最近31天数据共 {len(recent_data)} 条')
                    else:
                        print('⚠️ Excel文件保存失败，但Parquet文件已保存')
                else:
                    print('⚠️ 最近31天无有效数据，未生成Excel文件')
                    
                print(f'✅ 处理完成，共合并 {len(merged_data)} 条数据')
            else:
                print('❌ Parquet文件保存失败')
                
        except ImportError:
            # 如果优化工具不可用，回退到原始方法
            print('⚠️ 优化工具不可用，使用原始保存方法')
            import pyarrow
            retry_operation(lambda: merged_data.to_parquet(parquet_path, engine='pyarrow'))
            print(f'✅ Parquet文件已保存: {parquet_path}')
            
            # 保存Excel文件
            today = datetime.datetime.now().date()
            days_31_ago = today - datetime.timedelta(days=31)
            recent_data = merged_data[merged_data['日期'].dt.date >= days_31_ago]
            
            if not recent_data.empty:
                excel_path = os.path.join(parquet_dir, '日数据-第一步-最近31天数据.xlsx')
                retry_operation(lambda: recent_data.to_excel(excel_path, index=False, engine='openpyxl'))
                print(f'✅ 最近31天数据Excel文件已保存: {excel_path}')
                print(f'✅ 最近31天数据共 {len(recent_data)} 条')
            else:
                print('⚠️ 最近31天无有效数据，未生成Excel文件')
                
            print(f'✅ 处理完成，共合并 {len(merged_data)} 条数据')
            
        except Exception as parquet_error:
            print(f'❌ Parquet保存失败：{str(parquet_error)}')
            if 'No module named' in str(parquet_error):
                print('💡 请执行安装命令：pip3 install pyarrow')
            elif 'Permission denied' in str(parquet_error):
                print(f'❌ 目录无写入权限：{parquet_dir}')
    else:
        print('❌ 所有文件数据均被过滤，未生成有效数据')

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    if 'merged_data' in locals() and not merged_data.empty:
        print(f'💡 已成功合并 {len(merged_data)} 条数据')
