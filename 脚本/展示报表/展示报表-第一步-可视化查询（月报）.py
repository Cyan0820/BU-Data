import pandas as pd
import re
from openpyxl import load_workbook
from pathlib import Path
from datetime import datetime
import sys
import os
import numpy as np
from collections import defaultdict

# 单位换算系数
UNIT_FACTORS = {
    '万': 10000,
    '千': 1000,
    '百万': 1000000,
    '亿': 100000000
}

def print_flush(message):
    print(message)
    sys.stdout.flush()

def load_template():
    template_path = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核月报.xlsx'
    if not os.path.exists(template_path):
        raise FileNotFoundError(f'模板文件不存在: {template_path}')
    try:
        wb = load_workbook(template_path)
        return wb
    except Exception as e:
        raise Exception(f'加载模板文件失败: {str(e)}')

def load_source_data():
    import duckdb
    duckdb_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb'
    excel_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.xlsx'

    # 优先加载DuckDB文件
    if os.path.exists(duckdb_path):
        try:
            print_flush('加载DuckDB文件...')
            con = duckdb.connect(duckdb_path, read_only=True)
            df = con.execute("SELECT * FROM data").df()
            con.close()
            return df
        except Exception as e:
            print_flush(f'DuckDB文件加载失败: {str(e)}，尝试Excel文件...')

    # 备选：加载Excel文件
    if os.path.exists(excel_path):
        try:
            print_flush('加载Excel文件...')
            return pd.read_excel(excel_path)
        except Exception as e:
            raise Exception(f'Excel文件加载失败: {str(e)}')

    raise FileNotFoundError(f'数据源文件不存在: {duckdb_path} 或 {excel_path}')

def process_header(ws):
    # 从第2单元格获取单位
    unit = ws.cell(2, 1).value
    return unit

def get_time_filter(col_name, filter_value, df):
    # 根据模板列名和筛选值匹配数据
    if col_name not in df.columns:
        return pd.Series([False] * len(df), index=df.index)

    # 特殊处理数据源标识列
    if col_name == '数据源标识':
        return df[col_name].fillna('').astype(str).str.contains(str(filter_value), na=False)

    # 处理日期类型转换
    if '日期' in col_name or '月份' in col_name:
        try:
            # 处理Excel日期格式(自1900年1月1日以来的天数)
            if isinstance(filter_value, (int, float)):
                # Excel日期到Python datetime转换
                excel_epoch = pd.Timestamp('1899-12-30')
                filter_date = excel_epoch + pd.Timedelta(days=filter_value)
            else:
                # 统一转换为datetime格式
                filter_date = pd.to_datetime(filter_value)
            
            # 处理数据源列
            if pd.api.types.is_datetime64_any_dtype(df[col_name]):
                df_date = df[col_name]
            else:
                df_date = pd.to_datetime(df[col_name])
            
            # 根据列名类型返回不同比较结果
            if '月份' in col_name:
                return df_date.dt.strftime('%Y年%m月') == filter_date.strftime('%Y年%m月')
            else:
                return df_date.dt.date == filter_date.date()
        except Exception as e:
            print(f'日期转换失败: {e}')
            return pd.Series([False] * len(df), index=df.index)

    return df[col_name].astype(str) == str(filter_value)

def preprocess_data_for_game(merged_df, game):
    """为特定游戏预处理数据，创建索引以加速查询"""
    game_data = merged_df[merged_df['三级游戏名称'] == game].copy()
    
    # 创建多级索引以加速查询
    game_data = game_data.set_index(['考核科目'])
    
    return game_data

def get_worksheet_structure(ws):
    """预先获取工作表结构，避免重复扫描"""
    structure = {
        'subjects': {},  # 科目名称到行号的映射
        'columns': {},   # 列名到列号的映射
        'filters': {},   # 列号到筛选值的映射
        'max_row': ws.max_row,
        'max_column': ws.max_column
    }
    
    # 扫描科目行
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if subject:
            structure['subjects'][str(subject).strip()] = row_idx
    
    # 扫描列头和筛选条件
    for col_idx in range(2, ws.max_column + 1):
        col_name = ws.cell(1, col_idx).value
        filter_value = ws.cell(2, col_idx).value
        if col_name:
            structure['columns'][col_name] = col_idx
            structure['filters'][col_idx] = filter_value
    
    return structure

def fill_sheet_optimized_smart(ws, merged_df, game):
    """智能优化版本：保持功能完整但大幅提升性能"""
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)
    
    # 获取币种信息
    currency = merged_df[merged_df['三级游戏名称'] == game]['币种'].iloc[0]
    
    # 预筛选游戏数据以提高性能
    game_data = merged_df[merged_df['三级游戏名称'] == game].copy()
    
    # 预先获取工作表结构，避免重复扫描
    row_map = {}  # 科目名称到行号的映射
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if subject:
            row_map[str(subject).strip()] = row_idx
    
    # 预先获取列信息
    col_info = {}  # 列号到(列名, 筛选值)的映射
    for col_idx in range(2, ws.max_column + 1):
        col_name = ws.cell(1, col_idx).value
        filter_value = ws.cell(2, col_idx).value
        if col_name and filter_value:
            col_info[col_idx] = (col_name, filter_value)
    
    # 预计算所有筛选条件
    column_filters = {}
    for col_idx, (col_name, filter_value) in col_info.items():
        column_filters[col_idx] = get_time_filter(col_name, filter_value, merged_df)
    
    # 批量处理基础数据
    for subject, row_idx in row_map.items():
        # 跳过计算行
        if subject in ['渠道分成后收入','税金','市场投入','市场投入%','发行毛利','毛利%','活跃天数','DAU','正式','外包','客服','发行HC','HC天数','项目利润','项目利润%']:
            continue
        
        # 预筛选该科目的数据
        subject_data = game_data[game_data['考核科目'] == subject]
        if subject_data.empty:
            continue
        
        for col_idx, col_filter in column_filters.items():
            # 应用时间筛选
            try:
                filtered = subject_data[col_filter.loc[subject_data.index]]
            except KeyError:
                # 处理索引不匹配的情况
                filtered = subject_data[subject_data.index.isin(col_filter[col_filter].index)]
            
            if not filtered.empty:
                value = filtered['数值'].sum() / UNIT_FACTORS.get(unit, 1)
                # HC科目单位豁免逻辑
                if any(s in subject for s in ['正式HC', '外包HC', '客服HC']):
                    value = filtered['数值'].sum()  # 取消单位换算
                
                ws.cell(row_idx, col_idx).value = value
                
                # 处理活跃账号的天数统计
                if '活跃账号' in subject and '活跃天数' in row_map:
                    day_count = int(filtered['日期'].nunique()) if not filtered.empty else 0
                    ws.cell(row_map['活跃天数'], col_idx).value = day_count
                    ws.cell(row_map['活跃天数'], col_idx).data_type = 'n'
                
                # 处理正式HC的天数统计
                if '正式HC' in subject and 'HC天数' in row_map:
                    day_count_hc = int(filtered['日期'].nunique()) if not filtered.empty else 0
                    ws.cell(row_map['HC天数'], col_idx).value = day_count_hc
                    ws.cell(row_map['HC天数'], col_idx).data_type = 'n'
    
    # 批量处理计算字段 - 优化版本
    calculate_derived_fields_optimized(ws, row_map, merged_df, game)
    
    # 更新表头
    ws.cell(3, 1).value = f"{game} {currency} {unit}"
    print_flush(f'完成游戏: {game}')

def fill_sheet_optimized(ws, merged_df, game):
    """优化版本的填表函数"""
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)
    
    # 获取币种信息
    currency = merged_df[merged_df['三级游戏名称'] == game]['币种'].iloc[0]
    
    # 预处理数据和工作表结构
    game_data = preprocess_data_for_game(merged_df, game)
    structure = get_worksheet_structure(ws)
    
    # 批量筛选数据
    filtered_data = batch_filter_data(game_data, structure, merged_df, game)
    
    # 批量写入基础数据
    for (subject, col_idx), data in filtered_data.items():
        if subject in structure['subjects']:
            row_idx = structure['subjects'][subject]
            
            value = data['sum'] / UNIT_FACTORS.get(unit, 1)
            # HC科目单位豁免逻辑
            if any(s in subject for s in ['正式HC', '外包HC', '客服HC']):
                value = data['sum']  # 取消单位换算
            
            ws.cell(row_idx, col_idx).value = value
            
            # 处理活跃账号的天数统计
            if '活跃账号' in subject and '活跃天数' in structure['subjects']:
                day_count = int(data['date_count']) if pd.notnull(data['date_count']) else 0
                day_row = structure['subjects']['活跃天数']
                ws.cell(day_row, col_idx).value = day_count
                ws.cell(day_row, col_idx).data_type = 'n'
            
            # 处理正式HC的天数统计
            if '正式HC' in subject and 'HC天数' in structure['subjects']:
                day_count_hc = int(data['date_count']) if pd.notnull(data['date_count']) else 0
                hc_day_row = structure['subjects']['HC天数']
                ws.cell(hc_day_row, col_idx).value = day_count_hc
                ws.cell(hc_day_row, col_idx).data_type = 'n'
    
    # 批量处理计算字段
    calculate_derived_fields(ws, structure, merged_df, game)
    
    # 更新表头
    ws.cell(3, 1).value = f"{game} {currency} {unit}"
    print_flush(f'完成游戏: {game}')

def calculate_derived_fields_optimized(ws, row_map, merged_df, game):
    """优化版本的计算字段处理"""
    
    # 批量处理所有列
    for col_idx in range(2, ws.max_column + 1):
        
        # DAU计算
        if 'DAU' in row_map and '活跃账号' in row_map and '活跃天数' in row_map:
            active_value = ws.cell(row_map['活跃账号'], col_idx).value
            day_value = ws.cell(row_map['活跃天数'], col_idx).value
            
            if active_value is not None and day_value is not None and day_value != 0:
                ws.cell(row_map['DAU'], col_idx).value = active_value / day_value
            else:
                ws.cell(row_map['DAU'], col_idx).value = None
        
        # 正式、外包、客服计算
        for hc_type in ['正式', '外包', '客服']:
            if hc_type in row_map and f'{hc_type}HC' in row_map and 'HC天数' in row_map:
                hc_value = ws.cell(row_map[f'{hc_type}HC'], col_idx).value or 0
                hc_days = ws.cell(row_map['HC天数'], col_idx).value or 0
                
                if hc_days != 0:
                    ws.cell(row_map[hc_type], col_idx).value = hc_value / hc_days
                else:
                    ws.cell(row_map[hc_type], col_idx).value = None
        
        # 渠道分成后收入
        if '渠道分成后收入' in row_map and '收入' in row_map and '渠道成本' in row_map:
            income = ws.cell(row_map['收入'], col_idx).value or 0
            cost = ws.cell(row_map['渠道成本'], col_idx).value or 0
            ws.cell(row_map['渠道分成后收入'], col_idx).value = income + cost
        
        # 市场投入
        if '市场投入' in row_map and '营销费用' in row_map and '买量成本' in row_map:
            marketing = ws.cell(row_map['营销费用'], col_idx).value or 0
            buy_cost = ws.cell(row_map['买量成本'], col_idx).value or 0
            ws.cell(row_map['市场投入'], col_idx).value = marketing + buy_cost
        
        # 税金计算
        if '税金' in row_map:
            calculate_tax_optimized(ws, row_map, col_idx, merged_df, game)
        
        # 市场投入%
        if '市场投入%' in row_map and '市场投入' in row_map and '流水' in row_map:
            market = ws.cell(row_map['市场投入'], col_idx).value or 0
            revenue = ws.cell(row_map['流水'], col_idx).value or 0
            
            if revenue != 0:
                ws.cell(row_map['市场投入%'], col_idx).value = market / revenue
                ws.cell(row_map['市场投入%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['市场投入%'], col_idx).value = 0
                ws.cell(row_map['市场投入%'], col_idx).number_format = '0%'
        
        # 发行毛利
        if '发行毛利' in row_map:
            calculate_gross_profit_optimized(ws, row_map, col_idx)
        
        # 毛利%
        if '毛利%' in row_map and '发行毛利' in row_map and '流水' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value
            revenue = ws.cell(row_map['流水'], col_idx).value
            
            if profit is not None and revenue is not None and revenue != 0:
                ws.cell(row_map['毛利%'], col_idx).value = round(profit / revenue * 100) / 100
                ws.cell(row_map['毛利%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['毛利%'], col_idx).value = None
        
        # 项目利润
        if '项目利润' in row_map and '发行毛利' in row_map and '研发成本' in row_map and '发行人力' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value or 0
            cost = ws.cell(row_map['研发成本'], col_idx).value or 0
            hc = ws.cell(row_map['发行人力'], col_idx).value or 0
            
            ws.cell(row_map['项目利润'], col_idx).value = profit + cost + hc
    
    # 发行HC计算（需要在正式、外包、客服计算完成后）
    if '发行HC' in row_map and '正式' in row_map and '外包' in row_map and '客服' in row_map:
        for col_idx in range(2, ws.max_column + 1):
            formal = ws.cell(row_map['正式'], col_idx).value or 0
            outsource = ws.cell(row_map['外包'], col_idx).value or 0
            service = ws.cell(row_map['客服'], col_idx).value or 0
            ws.cell(row_map['发行HC'], col_idx).value = formal + outsource + service
    
    # 项目利润%计算（需要在项目利润计算完成后）
    if '项目利润%' in row_map and '项目利润' in row_map and '流水' in row_map:
        for col_idx in range(2, ws.max_column + 1):
            profit = ws.cell(row_map['项目利润'], col_idx).value
            revenue = ws.cell(row_map['流水'], col_idx).value
            
            if profit is not None and revenue is not None and revenue != 0:
                ws.cell(row_map['项目利润%'], col_idx).value = profit / revenue
                ws.cell(row_map['项目利润%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['项目利润%'], col_idx).value = None

def calculate_tax_optimized(ws, row_map, col_idx, merged_df, game):
    """优化版税金计算"""
    is_domestic = merged_df[merged_df['三级游戏名称'] == game]['是否国服'].iloc[0]
    
    if is_domestic == '是':  # 只有国服游戏才计算税金
        required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本', 
                        '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本']
        
        if all(row in row_map for row in required_rows):
            tax_base = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
            ws.cell(row_map['税金'], col_idx).value = -tax_base * 0.0072
        else:
            ws.cell(row_map['税金'], col_idx).value = 0
    else:  # 非国服游戏税金为0
        ws.cell(row_map['税金'], col_idx).value = 0

def calculate_gross_profit_optimized(ws, row_map, col_idx):
    """优化版发行毛利计算"""
    required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本', 
                    '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本', '税金']
    
    if all(row in row_map for row in required_rows):
        total = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
        ws.cell(row_map['发行毛利'], col_idx).value = total

def calculate_derived_fields_original(ws, merged_df, game):
    """使用原版本的完整计算逻辑"""
    
    # 处理基础计算字段（DAU、正式、外包、客服等）
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if not subject:
            continue
            
        # DAU计算
        if subject == 'DAU':
            active_account_row = None
            day_count_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '活跃账号':
                    active_account_row = r
                if ws.cell(r, 1).value == '活跃天数':
                    day_count_row = r
            
            if active_account_row and day_count_row:
                for col_idx in range(2, ws.max_column + 1):
                    active_value = ws.cell(active_account_row, col_idx).value
                    day_value = ws.cell(day_count_row, col_idx).value
                    
                    if active_value is None or day_value is None:
                        ws.cell(row_idx, col_idx).value = None
                    elif day_value == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        result = active_value / day_value
                        ws.cell(row_idx, col_idx).value = result

        # 正式
        if subject == '正式':
            hc_row = None
            hc_days_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '正式HC':
                    hc_row = r
                if ws.cell(r, 1).value == 'HC天数':
                    hc_days_row = r
            
            if hc_row and hc_days_row:
                for col_idx in range(2, ws.max_column + 1):
                    hc_value = ws.cell(hc_row, col_idx).value or 0
                    hc_days = ws.cell(hc_days_row, col_idx).value or 0
                    if hc_days == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        result = hc_value / hc_days
                        ws.cell(row_idx, col_idx).value = result

        # 外包
        elif subject == '外包':
            outsource_row = None
            outsource_days_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '外包HC':
                    outsource_row = r
                if ws.cell(r, 1).value == 'HC天数':
                    outsource_days_row = r
            
            if outsource_row and outsource_days_row:
                for col_idx in range(2, ws.max_column + 1):
                    outsource_value = ws.cell(outsource_row, col_idx).value or 0
                    outsource_days = ws.cell(outsource_days_row, col_idx).value or 0
                    if outsource_days == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        result = outsource_value / outsource_days
                        ws.cell(row_idx, col_idx).value = result

        # 客服
        elif subject == '客服':
            service_row = None
            service_days_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '客服HC':
                    service_row = r
                if ws.cell(r, 1).value == 'HC天数':
                    service_days_row = r
            
            if service_row and service_days_row:
                for col_idx in range(2, ws.max_column + 1):
                    service_value = ws.cell(service_row, col_idx).value or 0
                    service_days = ws.cell(service_days_row, col_idx).value or 0
                    if service_days == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        result = service_value / service_days
                        ws.cell(row_idx, col_idx).value = result

        # 渠道后分成收入
        elif subject == '渠道分成后收入':
            income_row = None
            channel_cost_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '收入':
                    income_row = r
                if ws.cell(r, 1).value == '渠道成本':
                    channel_cost_row = r
            
            if income_row and channel_cost_row:
                for col_idx in range(2, ws.max_column + 1):
                    income = ws.cell(income_row, col_idx).value or 0
                    cost = ws.cell(channel_cost_row, col_idx).value or 0
                    ws.cell(row_idx, col_idx).value = income + cost
        
        # 市场投入
        elif subject == '市场投入':
            marketing_row = None
            buy_cost_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '营销费用':
                    marketing_row = r
                if ws.cell(r, 1).value == '买量成本':
                    buy_cost_row = r
            
            if marketing_row and buy_cost_row:
                for col_idx in range(2, ws.max_column + 1):
                    marketing = ws.cell(marketing_row, col_idx).value or 0
                    buy_cost = ws.cell(buy_cost_row, col_idx).value or 0
                    ws.cell(row_idx, col_idx).value = marketing + buy_cost
        
        # 税金
        elif subject == '税金':
            is_domestic = merged_df[merged_df['三级游戏名称'] == game]['是否国服'].iloc[0]
            
            if is_domestic == '是':  # 只有国服游戏才计算税金
                income_row = None
                channel_row = None
                ip_row = None
                cp_row = None
                ops_row = None
                service_row = None
                fee_row = None
                other_row = None
                marketing_row = None
                buy_cost_row = None
                
                for r in range(5, ws.max_row + 1):
                    if ws.cell(r, 1).value == '收入':
                        income_row = r
                    if ws.cell(r, 1).value == '渠道成本':
                        channel_row = r
                    if ws.cell(r, 1).value == 'IP成本':
                        ip_row = r
                    if ws.cell(r, 1).value == 'CP成本':
                        cp_row = r
                    if ws.cell(r, 1).value == '运维成本':
                        ops_row = r
                    if ws.cell(r, 1).value == '客服&信息处理':
                        service_row = r
                    if ws.cell(r, 1).value == '手续费':
                        fee_row = r
                    if ws.cell(r, 1).value == '其他费用':
                        other_row = r
                    if ws.cell(r, 1).value == '营销费用':
                        marketing_row = r
                    if ws.cell(r, 1).value == '买量成本':
                        buy_cost_row = r
                
                if all([income_row, channel_row, ip_row, cp_row, ops_row, service_row, fee_row, other_row, marketing_row, buy_cost_row]):
                    for col_idx in range(2, ws.max_column + 1):
                        values = {}
                        for name, row in [('收入', income_row), ('渠道成本', channel_row), 
                                        ('IP成本', ip_row), ('CP成本', cp_row), ('运维成本', ops_row),
                                        ('客服&信息处理', service_row), ('手续费', fee_row),
                                        ('其他费用', other_row), ('营销费用', marketing_row),
                                        ('买量成本', buy_cost_row)]:
                            value = ws.cell(row, col_idx).value
                            values[name] = value if value is not None else 0
                        
                        tax_base = sum(values.values())
                        tax_value = -tax_base * 0.0072
                        ws.cell(row_idx, col_idx).value = tax_value
                else:
                    for col_idx in range(2, ws.max_column + 1):
                        ws.cell(row_idx, col_idx).value = 0
            else:  # 非国服游戏税金为0
                for col_idx in range(2, ws.max_column + 1):
                    ws.cell(row_idx, col_idx).value = 0

        # 市场投入%
        elif subject == '市场投入%':
            market_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '市场投入':
                    market_row = r
                if ws.cell(r, 1).value == '流水':
                    revenue_row = r
            
            if market_row and revenue_row:
                for col_idx in range(2, ws.max_column + 1):
                    market = ws.cell(market_row, col_idx).value
                    revenue = ws.cell(revenue_row, col_idx).value
                    
                    # 如果任一值为None，设为0
                    market = market if market is not None else 0
                    revenue = revenue if revenue is not None else 0
                    
                    if revenue != 0:
                        result = market / revenue
                        ws.cell(row_idx, col_idx).value = result
                        ws.cell(row_idx, col_idx).number_format = '0%'
                    else:
                        ws.cell(row_idx, col_idx).value = 0
                        ws.cell(row_idx, col_idx).number_format = '0%'

        # 发行毛利
        elif subject == '发行毛利':
            rows_to_find = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本', '客服&信息处理', 
                           '手续费', '其他费用', '营销费用', '买量成本', '税金']
            row_dict = {}
            
            for r in range(5, ws.max_row + 1):
                cell_value = ws.cell(r, 1).value
                if cell_value in rows_to_find:
                    row_dict[cell_value] = r
            
            if len(row_dict) == len(rows_to_find):
                for col_idx in range(2, ws.max_column + 1):
                    total = 0
                    for row_name in rows_to_find:
                        value = ws.cell(row_dict[row_name], col_idx).value
                        if value is not None:
                            total += value
                    ws.cell(row_idx, col_idx).value = total

        # 毛利%
        elif subject == '毛利%':
            profit_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '发行毛利':
                    profit_row = r
                if ws.cell(r, 1).value == '流水':
                    revenue_row = r
            
            if profit_row and revenue_row:
                for col_idx in range(2, ws.max_column + 1):
                    profit = ws.cell(profit_row, col_idx).value
                    revenue = ws.cell(revenue_row, col_idx).value
                    
                    if profit is not None and revenue is not None and revenue != 0:
                        result = round(profit / revenue * 100) / 100
                        ws.cell(row_idx, col_idx).value = result
                        ws.cell(row_idx, col_idx).number_format = '0%'
                    else:
                        ws.cell(row_idx, col_idx).value = None

        # 发行HC
        elif subject == '发行HC':
            formal_row = None
            outsource_row = None
            service_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '正式':
                    formal_row = r
                if ws.cell(r, 1).value == '外包':
                    outsource_row = r
                if ws.cell(r, 1).value == '客服':
                    service_row = r
            
            if formal_row and outsource_row and service_row:
                for col_idx in range(2, ws.max_column + 1):
                    formal = ws.cell(formal_row, col_idx).value or 0
                    outsource = ws.cell(outsource_row, col_idx).value or 0
                    service = ws.cell(service_row, col_idx).value or 0
                    ws.cell(row_idx, col_idx).value = formal + outsource + service

        # 项目利润
        elif subject == '项目利润':
            profit_row = None
            cost_row = None
            hc_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '发行毛利':
                    profit_row = r
                if ws.cell(r, 1).value == '研发成本':
                    cost_row = r
                if ws.cell(r, 1).value == '发行人力':
                    hc_row = r
            
            if profit_row and cost_row and hc_row:
                for col_idx in range(2, ws.max_column + 1):
                    profit = ws.cell(profit_row, col_idx).value
                    cost = ws.cell(cost_row, col_idx).value
                    hc = ws.cell(hc_row, col_idx).value
                    
                    if all(v is not None for v in [profit, cost, hc]):
                        ws.cell(row_idx, col_idx).value = profit + cost + hc
                    else:
                        ws.cell(row_idx, col_idx).value = None

def calculate_derived_fields(ws, structure, merged_df, game):
    """批量计算派生字段"""
    
    # 预定义需要的行映射
    row_map = {}
    for subject, row_idx in structure['subjects'].items():
        row_map[subject] = row_idx
    
    # 批量处理所有列
    for col_idx in range(2, structure['max_column'] + 1):
        
        # DAU计算
        if 'DAU' in row_map and '活跃账号' in row_map and '活跃天数' in row_map:
            active_value = ws.cell(row_map['活跃账号'], col_idx).value
            day_value = ws.cell(row_map['活跃天数'], col_idx).value
            
            if active_value is not None and day_value is not None and day_value != 0:
                ws.cell(row_map['DAU'], col_idx).value = active_value / day_value
            else:
                ws.cell(row_map['DAU'], col_idx).value = None
        
        # 正式、外包、客服计算
        for hc_type in ['正式', '外包', '客服']:
            if hc_type in row_map and f'{hc_type}HC' in row_map and 'HC天数' in row_map:
                hc_value = ws.cell(row_map[f'{hc_type}HC'], col_idx).value or 0
                hc_days = ws.cell(row_map['HC天数'], col_idx).value or 0
                
                if hc_days != 0:
                    ws.cell(row_map[hc_type], col_idx).value = hc_value / hc_days
                else:
                    ws.cell(row_map[hc_type], col_idx).value = None
        
        # 渠道分成后收入
        if '渠道分成后收入' in row_map and '收入' in row_map and '渠道成本' in row_map:
            income = ws.cell(row_map['收入'], col_idx).value or 0
            cost = ws.cell(row_map['渠道成本'], col_idx).value or 0
            ws.cell(row_map['渠道分成后收入'], col_idx).value = income + cost
        
        # 市场投入
        if '市场投入' in row_map and '营销费用' in row_map and '买量成本' in row_map:
            marketing = ws.cell(row_map['营销费用'], col_idx).value or 0
            buy_cost = ws.cell(row_map['买量成本'], col_idx).value or 0
            ws.cell(row_map['市场投入'], col_idx).value = marketing + buy_cost
        
        # 税金计算
        if '税金' in row_map:
            calculate_tax(ws, row_map, col_idx, merged_df, game)
        
        # 市场投入%
        if '市场投入%' in row_map and '市场投入' in row_map and '流水' in row_map:
            market = ws.cell(row_map['市场投入'], col_idx).value or 0
            revenue = ws.cell(row_map['流水'], col_idx).value or 0
            
            if revenue != 0:
                ws.cell(row_map['市场投入%'], col_idx).value = market / revenue
                ws.cell(row_map['市场投入%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['市场投入%'], col_idx).value = 0
                ws.cell(row_map['市场投入%'], col_idx).number_format = '0%'
        
        # 发行毛利
        if '发行毛利' in row_map:
            calculate_gross_profit(ws, row_map, col_idx)
        
        # 毛利%
        if '毛利%' in row_map and '发行毛利' in row_map and '流水' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value
            revenue = ws.cell(row_map['流水'], col_idx).value
            
            if profit is not None and revenue is not None and revenue != 0:
                ws.cell(row_map['毛利%'], col_idx).value = round(profit / revenue * 100) / 100
                ws.cell(row_map['毛利%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['毛利%'], col_idx).value = None
        
        # 项目利润
        if '项目利润' in row_map and '发行毛利' in row_map and '研发成本' in row_map and '发行人力' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value or 0
            cost = ws.cell(row_map['研发成本'], col_idx).value or 0
            hc = ws.cell(row_map['发行人力'], col_idx).value or 0
            
            ws.cell(row_map['项目利润'], col_idx).value = profit + cost + hc
    
    # 发行HC计算（需要在正式、外包、客服计算完成后）
    if '发行HC' in row_map and '正式' in row_map and '外包' in row_map and '客服' in row_map:
        for col_idx in range(2, structure['max_column'] + 1):
            formal = ws.cell(row_map['正式'], col_idx).value or 0
            outsource = ws.cell(row_map['外包'], col_idx).value or 0
            service = ws.cell(row_map['客服'], col_idx).value or 0
            ws.cell(row_map['发行HC'], col_idx).value = formal + outsource + service

def calculate_tax(ws, row_map, col_idx, merged_df, game):
    """计算税金"""
    is_domestic = merged_df[merged_df['三级游戏名称'] == game]['是否国服'].iloc[0]
    
    if is_domestic == '是':  # 只有国服游戏才计算税金
        required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本', 
                        '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本']
        
        if all(row in row_map for row in required_rows):
            tax_base = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
            ws.cell(row_map['税金'], col_idx).value = -tax_base * 0.0072
        else:
            ws.cell(row_map['税金'], col_idx).value = 0
    else:  # 非国服游戏税金为0
        ws.cell(row_map['税金'], col_idx).value = 0

def calculate_gross_profit(ws, row_map, col_idx):
    """计算发行毛利"""
    required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本', 
                    '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本', '税金']
    
    if all(row in row_map for row in required_rows):
        total = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
        ws.cell(row_map['发行毛利'], col_idx).value = total

def get_max_date_from_template(ws):
    """从模板第二行获取最大日期"""
    max_date = None
    for col_idx in range(2, ws.max_column + 1):
        cell_value = ws.cell(2, col_idx).value
        if cell_value and (ws.cell(1, col_idx).value in ['日期', '月份']):
            # 转换Excel日期格式
            if isinstance(cell_value, (int, float)):
                excel_epoch = pd.Timestamp('1899-12-30')
                current_date = excel_epoch + pd.Timedelta(days=cell_value)
            else:
                current_date = pd.to_datetime(cell_value)
            
            if max_date is None or current_date > max_date:
                max_date = current_date
    return max_date

def get_exchange_rate():
    """获取汇率数据，返回一个按月份索引的汇率字典"""
    exchange_rate_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'
    if not os.path.exists(exchange_rate_path):
        raise FileNotFoundError(f'汇率文件不存在: {exchange_rate_path}')
    try:
        wb = load_workbook(exchange_rate_path)
        ws = wb.active
        
        # 创建月份-汇率映射字典
        exchange_rates = {}
        
        # 假设第一行是表头，从第二行开始读取
        for row in list(ws.rows)[1:]:
            # 假设第一列是月份，第二列是汇率
            month_cell = row[0]
            rate_cell = row[1]
            
            if month_cell.value and rate_cell.value:
                # 确保月份格式为 'YYYY年MM月'
                try:
                    if isinstance(month_cell.value, datetime):
                        month_str = month_cell.value.strftime('%Y年%m月')
                    else:
                        # 如果是字符串，确保格式正确
                        month_str = str(month_cell.value).strip()
                    
                    if isinstance(rate_cell.value, (int, float)):
                        exchange_rates[month_str] = float(rate_cell.value)
                except Exception as e:
                    print_flush(f'警告：处理月份 {month_cell.value} 时出错：{str(e)}')
                    continue
        
        if not exchange_rates:
            raise ValueError('未找到有效的汇率数据')
            
        return exchange_rates
    except Exception as e:
        raise Exception(f'读取汇率文件失败: {str(e)}')

def main():
    try:
        print_flush('脚本开始执行')
        template_wb = load_template()
        df = load_source_data()
        print_flush(f'数据源加载完成，共 {len(df)} 条记录')
        
        # 获取汇率字典
        exchange_rates = get_exchange_rate()
        print_flush(f'已加载汇率数据，共 {len(exchange_rates)} 个月份')
        
        template_ws = template_wb['模板']
        max_date = get_max_date_from_template(template_ws)
        
        if max_date:
            print_flush(f'过滤掉日期晚于 {max_date.strftime("%Y-%m-%d")} 的数据')
            df['日期'] = pd.to_datetime(df['日期'])
            filtered_df = df[df['日期'].isna() | (df['日期'] <= max_date)]
            print_flush(f'过滤后数据条数: {len(filtered_df)}')
        else:
            filtered_df = df
            print_flush('未找到有效日期限制，使用全部数据')

        output_wb = template_wb
        
        game_names = filtered_df['三级游戏名称'].where(filtered_df['三级游戏名称'].notna(), '').astype(str).str.strip()
        valid_game_mask = game_names != ''
        skipped_blank_games = int((~valid_game_mask).sum())
        if skipped_blank_games:
            print_flush(f'跳过空三级游戏名称记录: {skipped_blank_games} 条')
        filtered_df = filtered_df.loc[valid_game_mask].copy()
        filtered_df['三级游戏名称'] = game_names[valid_game_mask]
        unique_games = filtered_df['三级游戏名称'].drop_duplicates().tolist()
        print_flush(f'开始处理 {len(unique_games)} 个游戏...')
        
        for i, game in enumerate(unique_games, 1):
            print_flush(f'处理第 {i}/{len(unique_games)} 个游戏: {game}')
            new_ws = output_wb.copy_worksheet(template_ws)
            new_ws.title = game
            fill_sheet_optimized_smart(new_ws, filtered_df, game)  # 使用智能优化版本
            new_ws.sheet_view.showGridLines = False
        
        print_flush('删除模板工作表...')
        output_wb.remove(template_ws)
        
        current_date = datetime.now().strftime('%Y%m%d')
        
        # 确保输出目录存在
        output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表'
        os.makedirs(output_dir, exist_ok=True)
        
        output_path = f'{output_dir}/展示报表-第一步-可视化查询结果（月报）.xlsx'
        desktop_path = f'/Users/yuqingchen/Desktop/考核月报_{current_date}.xlsx'
        
        output_wb.save(output_path)
        output_wb.save(desktop_path)
        print_flush(f'文件已保存到: {desktop_path}')
        print_flush('✅脚本执行完成')
        
    except Exception as e:
        print_flush(f'❌执行失败: {str(e)}')
        raise

if __name__ == '__main__':
    main()
