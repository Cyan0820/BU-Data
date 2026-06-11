import pandas as pd
import os
import duckdb

# 输入配置
input_duckdb = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第四步-数据源合并结果.duckdb'

# 输出配置
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/'
os.makedirs(output_dir, exist_ok=True)

try:
    print("="*60)
    print("📊 开始处理SG1的CP分成")
    print("="*60)
    
    # 1. 读取第四步的查询数据源
    print("\n📖 读取第四步的查询数据源...")
    con = duckdb.connect(input_duckdb, read_only=True)
    merged_df = con.execute("SELECT * FROM data").df()
    con.close()
    print(f"   ✅ 读取完成，共 {len(merged_df):,} 行")
    
    # 2. 筛选SG1产品且符合特定考核科目的数据
    print("\n🔍 筛选SG1数据...")
    sg1_subjects = ['收入', '渠道成本', '运维成本', '买量成本', '营销费用', 'IP成本', '客服&信息处理', '手续费', '其他费用']
    sg1_mask = (merged_df['三级游戏名称'] == 'SG1国服') & (merged_df['考核科目'].isin(sg1_subjects))
    df_sg1 = merged_df[sg1_mask].copy()
    print(f"   ✅ 筛选出SG1数据: {len(df_sg1):,} 行")
    
    if len(df_sg1) > 0:
        # 3. 计算CP成本
        print("\n💰 计算CP成本...")
        # 收入、渠道成本：×0.5/1.06；其余成本科目：×0.5
        subjects_div106 = {'收入', '渠道成本'}
        df_sg1['CP成本'] = df_sg1.apply(
            lambda row: -row['数值'] * 0.5 / 1.06
                        if row['考核科目'] in subjects_div106
                        else -row['数值'] * 0.5,
            axis=1
        )
        
        # 4. 删除可能已存在的原始科目和原始数值列（避免重复）
        df_sg1 = df_sg1.drop(columns=['原始科目', '原始数值'], errors='ignore')
        
        # 5. 保留原始科目和原始数值
        df_sg1 = df_sg1.rename(columns={'考核科目': '原始科目', '数值': '原始数值'})
        
        # 6. 新建考核科目和数值列
        df_sg1['考核科目'] = 'CP成本'
        df_sg1 = df_sg1.rename(columns={'CP成本': '数值'})
        
        df_sg1['数据口径'] = '不递延理论值'
        final_df = df_sg1
        print(f"   ✅ CP成本计算完成: {len(final_df):,} 行")
    else:
        print("\n   ⚠️ 未找到符合条件的SG1数据")
        final_df = pd.DataFrame()
    
    # 6. 保存结果
    print("\n💾 保存结果文件...")
    output_path_parquet = os.path.join(output_dir, '展示报表数据源-第五步-SG1的CP成本.parquet')
    output_path_excel = os.path.join(output_dir, '展示报表数据源-第五步-SG1的CP成本.xlsx')

    # 保存parquet文件
    final_df.to_parquet(output_path_parquet, index=False, engine='pyarrow')
    print(f'   ✅ parquet文件已保存: {output_path_parquet}')
    
    # 保存Excel文件
    latest_fiscal_year = None
    try:
        if len(final_df) > 0:
            final_df['财年'] = final_df['财年'].astype(str)
            valid_fiscal_years = [fy for fy in final_df['财年'].unique() if fy != 'nan' and fy.strip() != '']
            
            if valid_fiscal_years:
                unique_fiscal_years = sorted(valid_fiscal_years, reverse=True)
                latest_fiscal_year = unique_fiscal_years[0]
                print(f'   📅 最新财年: {latest_fiscal_year}')
                
                excel_df = final_df[(final_df['财年'] == latest_fiscal_year) | 
                                    (final_df['财年'] == 'nan') | 
                                    (final_df['财年'].isna())]
                excel_df.to_excel(output_path_excel, index=False, engine='openpyxl')
                print(f'   ✅ Excel文件已保存: {output_path_excel}')
                print(f'   📊 Excel数据行数: {len(excel_df):,}')
            else:
                final_df.to_excel(output_path_excel, index=False, engine='openpyxl')
                print(f'   ✅ Excel文件已保存: {output_path_excel}')
        else:
            print('   ⚠️ 没有数据，跳过Excel保存')
    except Exception as e:
        print(f'   ⚠️ Excel保存失败: {str(e)}')
        print(f'   💡 请使用DuckDB文件: {output_path_duckdb}')
    
    # 处理统计
    print("\n" + "="*60)
    print("📈 处理完成统计")
    print("="*60)
    print(f"输入数据（第二步结果）: {len(merged_df):,} 行")
    print(f"最终SG1 CP成本数据: {len(final_df):,} 行")
    print("="*60)
    print("✅ 处理完成！")
    print("="*60)

except Exception as e:
    print(f'❌数据处理失败: {str(e)}')
    raise