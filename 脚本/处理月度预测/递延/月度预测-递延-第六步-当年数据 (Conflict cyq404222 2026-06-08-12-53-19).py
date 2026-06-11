import pandas as pd
import numpy as np
import os
import duckdb
from datetime import datetime

def get_start_month() -> pd.Timestamp:
    start_month = os.getenv('LX_FORECAST_START_MONTH', '').strip()
    if not start_month:
        return None
    try:
        return pd.to_datetime(start_month, format='%Y%m')
    except ValueError as exc:
        raise ValueError(f'LX_FORECAST_START_MONTH 格式应为 YYYYMM，当前值: {start_month}') from exc


def process_monthly_forecast_defer_step5():
    # 设置基础路径
    base_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(__file__))))
    
    # 设置输入输出路径
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测')
    
    # 读取月度预测-不递延-第九步数据
    input_parquet = os.path.join(output_dir, '不递延', '月度预测-不递延-第十一步-当年数据.parquet')
    df_forecast = pd.read_parquet(input_parquet)
    
    # 读取递延率数据
    input_excel = os.path.join(output_dir, '递延', '月度预测-递延-第五步-月递延率.xlsx')
    df_defer_rates = pd.read_excel(input_excel)

    # 读取是否递延配置；是否递延=否的游戏，递延前后应保持一致。
    mapping_file = os.path.join(base_dir, '输入', 'handle', '初始参数', 'handle-mapping表.xlsx')
    df_mapping = pd.read_excel(mapping_file, sheet_name='递延使用')
    df_mapping = df_mapping[['四级游戏名称', '是否递延']].dropna(subset=['四级游戏名称']).drop_duplicates('四级游戏名称')
   
    # 按照四级游戏名称与月份进行匹配（引入收入递延率与渠道成本递延率）
    df_merged = pd.merge(
        df_forecast,
        df_defer_rates[['四级游戏名称', '月份', '收入递延率', '渠道成本递延率']],
        on=['四级游戏名称', '月份'],
        how='left'
    )
    df_merged = pd.merge(
        df_merged,
        df_mapping,
        on='四级游戏名称',
        how='left'
    )
    
    # 填充可能的空值（不存在的递延率按1处理）
    if '收入递延率' not in df_merged.columns:
        df_merged['收入递延率'] = 1
    else:
        df_merged['收入递延率'] = df_merged['收入递延率'].fillna(1)
    if '渠道成本递延率' not in df_merged.columns:
        df_merged['渠道成本递延率'] = 1
    else:
        df_merged['渠道成本递延率'] = df_merged['渠道成本递延率'].fillna(1)

    non_deferred_mask = df_merged['是否递延'].astype(str).str.strip().eq('否')
    non_deferred_rows = int(non_deferred_mask.sum())
    if non_deferred_rows:
        df_merged.loc[non_deferred_mask, ['收入递延率', '渠道成本递延率']] = 1
        print(f"是否递延=否的 {non_deferred_rows} 行已固定递延率为1，递延前后保持一致")
    
    # 根据入账科目计算递延后金额
    def calculate_deferred_amount(row):
        if row['入账科目'] == '收入':
            return row['金额'] * row['收入递延率']
        if row['入账科目'] == '渠道成本':
            return row['金额'] * row['渠道成本递延率']
        if row['入账科目'] == 'CP成本':
            return row['金额'] * row['收入递延率']
        return row['金额']
        
    df_merged['递延后金额'] = df_merged.apply(calculate_deferred_amount, axis=1)
    df_merged = df_merged.drop(columns=['是否递延'], errors='ignore')

    # FY26 不再输出 (无论新旧模式), 只保留 FY27 起
    start_month = get_start_month()
    df_merged['月份'] = pd.to_datetime(df_merged['月份'], errors='coerce')
    if '财年' in df_merged.columns:
        def _fy_num(v):
            try:
                s = str(v).strip().upper()
                return int(s.replace('FY', '')) if s.startswith('FY') else None
            except Exception:
                return None
        before_fy = len(df_merged)
        df_merged = df_merged[df_merged['财年'].apply(_fy_num).apply(lambda x: x is not None and x >= 27)].copy()
        print(f"递延第六步过滤 FY26: {before_fy} -> {len(df_merged)} 行 (只保留 FY27+)")
    else:
        print("递延第六步未找到「财年」列, 未过滤")

    # 新增生成日期列（精确到秒，便于DB中区分同天多次运行）
    now = datetime.now()
    today_str = now.strftime('%Y%m%d')
    df_merged['生成日期'] = now.strftime('%Y-%m-%d %H:%M:%S')

    # 保存结果
    output_path = os.path.join(output_dir, '递延')
    os.makedirs(output_path, exist_ok=True)

    # 保存为parquet格式
    output_parquet = os.path.join(output_path, '月度预测-递延-第六步-当年数据.parquet')
    df_merged.to_parquet(output_parquet)

    # 保存为excel格式
    output_excel = os.path.join(output_path, '月度预测-递延-第六步-当年数据.xlsx')
    df_merged.to_excel(output_excel, index=False)

    # 同时保存一份到桌面（带当天日期）
    desktop_excel = os.path.expanduser(f'~/Desktop/月度预测-递延-第六步-当年数据_{today_str}.xlsx')
    df_merged.to_excel(desktop_excel, index=False)

    # 写入DuckDB（同一天的数据覆盖，只保留最新一次）
    db_path = os.path.join(output_dir, '月度预测历史.duckdb')
    con = duckdb.connect(db_path)
    con.execute("""
        CREATE TABLE IF NOT EXISTS 递延第六步当年数据 AS
        SELECT * FROM df_merged WHERE 1=0
    """)
    # 删除今天的旧数据，再插入最新的
    con.execute(f"DELETE FROM 递延第六步当年数据 WHERE CAST(生成日期 AS DATE) = '{now.strftime('%Y-%m-%d')}'")
    con.execute("INSERT INTO 递延第六步当年数据 SELECT * FROM df_merged")
    row_count_db = con.execute("SELECT COUNT(*) FROM 递延第六步当年数据").fetchone()[0]
    day_count = con.execute("SELECT COUNT(DISTINCT CAST(生成日期 AS DATE)) FROM 递延第六步当年数据").fetchone()[0]
    con.close()

    print(f"✅处理完成，结果已保存至:")
    print(f"- Parquet文件: {output_parquet}")
    print(f"- Excel文件: {output_excel}")
    print(f"- 桌面Excel: {desktop_excel}")
    print(f"- DuckDB: {db_path}（共 {day_count} 天历史数据，总行数 {row_count_db}）")
    print(f"本次数据行数: {len(df_merged)}")

if __name__ == "__main__":
    process_monthly_forecast_defer_step5() 
