import pandas as pd
import re
from openpyxl import load_workbook
from pathlib import Path
from datetime import datetime
import sys
import os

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
    template_path = '/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核日报.xlsx'
    if not os.path.exists(template_path):
        raise FileNotFoundError(f'模板文件不存在: {template_path}')
    try:
        # 读取公式缓存值；第3行标题公式如果缓存为空，会在生成前补回显示值。
        wb = load_workbook(template_path, data_only=True)
        return wb
    except Exception as e:
        raise Exception(f'加载模板文件失败: {str(e)}')

def get_template_sheet_name(game_name):
    """根据游戏名称返回对应的模板工作表名称"""
    if game_name == 'X36国服':
        return 'X36国服2'
    elif game_name == 'UWM国服':
        return 'UWM国服2'
    elif game_name in ['ROR国服', 'SG1国服']:
        return '代理自发'
    elif game_name in ['StarG东南亚', 'M2G欧美']:
        return '自研外发'
    else:
        return '自研'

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
    game_data = merged_df[merged_df['二级游戏名称'] == game].copy()
    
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

def batch_filter_data(game_data, structure, merged_df, game):
    """批量筛选数据，减少重复操作"""
    filtered_data = {}
    
    # 为每个列筛选条件预计算过滤器
    column_filters = {}
    for col_idx, filter_value in structure['filters'].items():
        if filter_value:
            col_name = None
            for name, idx in structure['columns'].items():
                if idx == col_idx:
                    col_name = name
                    break
            if col_name:
                column_filters[col_idx] = get_time_filter(col_name, filter_value, merged_df)
    
    # 为每个科目和列组合预计算数据
    for subject, row_idx in structure['subjects'].items():
        # 跳过计算行
        if subject in ['渠道分成后收入','CP收入','税金','市场投入','市场投入%','发行毛利','毛利%','活跃天数','DAU','正式','外包','客服','发行HC','HC天数','项目利润','项目利润%']:
            continue
            
        if subject in game_data.index:
            subject_data = game_data.loc[subject]
            if isinstance(subject_data, pd.Series):
                subject_data = subject_data.to_frame().T
            
            for col_idx, col_filter in column_filters.items():
                # 应用时间筛选
                if len(subject_data) > 0:
                    # 使用原始DataFrame进行筛选，避免索引不匹配问题
                    game_subject_filter = (merged_df['二级游戏名称'] == game) & (merged_df['考核科目'] == subject)
                    combined_filter = game_subject_filter & col_filter
                    filtered = merged_df[combined_filter]
                    
                    key = (subject, col_idx)
                    filtered_data[key] = {
                        'sum': filtered['数值'].sum() if not filtered.empty else 0,
                        'date_count': filtered['日期'].nunique() if not filtered.empty else 0,
                        'data': filtered
                    }
    
    return filtered_data

def fill_sheet_optimized_smart(ws, merged_df, game):
    """智能优化版本：游戏级预聚合，每列一次groupby替代逐行过滤"""
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)
    unit_factor = UNIT_FACTORS.get(unit, 1)

    # 游戏级预筛选（只做一次）
    game_data = merged_df[merged_df['二级游戏名称'] == game].copy()
    currency = game_data['币种'].iloc[0] if not game_data.empty else ''
    is_domestic = game_data['是否国服'].iloc[0] if not game_data.empty else '否'

    # 扫描工作表结构（只扫描一次）
    row_map = {}
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if subject:
            row_map[str(subject).strip()] = row_idx

    col_info = {}
    for col_idx in range(2, ws.max_column + 1):
        col_name = ws.cell(1, col_idx).value
        filter_value = ws.cell(2, col_idx).value
        if col_name and filter_value:
            col_info[col_idx] = (col_name, filter_value)

    CALC_SUBJECTS = {
        '渠道分成后收入', 'CP收入', '税金', '市场投入', '市场投入%',
        '发行毛利', '毛利%', '活跃天数', 'DAU', '正式', '外包', '客服',
        '发行HC', 'HC天数', '项目利润', '项目利润%'
    }

    # 核心优化：每列在 game_data 上做一次 groupby，得到 {科目: sum} 字典
    # 彻底消除 N_subjects × N_cols 次 pandas 过滤操作
    col_values = {}      # col_idx → {考核科目: 数值之和}
    col_day_counts = {}  # col_idx → {考核科目: 唯一日期数}

    for col_idx, (col_name, filter_value) in col_info.items():
        col_mask = get_time_filter(col_name, filter_value, game_data)
        col_data = game_data[col_mask]
        if not col_data.empty:
            agg = col_data.groupby('考核科目', observed=True)['数值'].sum()
            col_values[col_idx] = agg.to_dict()
            if '日期' in col_data.columns:
                date_agg = col_data.groupby('考核科目', observed=True)['日期'].nunique()
                col_day_counts[col_idx] = date_agg.to_dict()
            else:
                col_day_counts[col_idx] = {}
        else:
            col_values[col_idx] = {}
            col_day_counts[col_idx] = {}

    # 批量写入基础数据（dict 查找替代 pandas 过滤）
    for subject, row_idx in row_map.items():
        if subject in CALC_SUBJECTS:
            continue
        is_hc = any(s in subject for s in ['正式HC', '外包HC', '客服HC'])

        for col_idx, subject_vals in col_values.items():
            if subject not in subject_vals:
                continue
            raw_value = subject_vals[subject] or 0
            value = raw_value if is_hc else raw_value / unit_factor
            ws.cell(row_idx, col_idx).value = value

            if '活跃账号' in subject and '活跃天数' in row_map:
                day_count = int(col_day_counts[col_idx].get(subject, 0))
                ws.cell(row_map['活跃天数'], col_idx).value = day_count
                ws.cell(row_map['活跃天数'], col_idx).data_type = 'n'

            if '正式HC' in subject and 'HC天数' in row_map:
                day_count = int(col_day_counts[col_idx].get(subject, 0))
                ws.cell(row_map['HC天数'], col_idx).value = day_count
                ws.cell(row_map['HC天数'], col_idx).data_type = 'n'

    # 计算派生字段（is_domestic 已缓存，不再重复扫描 df）
    calculate_derived_fields_optimized_daily(ws, row_map, is_domestic)

    # 更新表头
    ws.cell(3, 1).value = f"{game} {currency} {unit}"
    print_flush(f'完成游戏: {game}')

def calculate_derived_fields_optimized_daily(ws, row_map, is_domestic):
    """日报优化版本的计算字段处理（is_domestic 由调用方缓存传入，避免重复扫描df）"""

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
        
        # CP收入计算
        if 'CP收入' in row_map and '收入' in row_map and 'CP成本' in row_map:
            income = ws.cell(row_map['收入'], col_idx).value or 0
            cp_cost = ws.cell(row_map['CP成本'], col_idx).value or 0
            ws.cell(row_map['CP收入'], col_idx).value = income + cp_cost
        
        # 市场投入
        if '市场投入' in row_map and '营销费用' in row_map and '买量成本' in row_map:
            marketing = ws.cell(row_map['营销费用'], col_idx).value or 0
            buy_cost = ws.cell(row_map['买量成本'], col_idx).value or 0
            ws.cell(row_map['市场投入'], col_idx).value = marketing + buy_cost
        
        # 税金计算
        if '税金' in row_map:
            calculate_tax_optimized_daily(ws, row_map, col_idx, is_domestic)
        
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
            calculate_gross_profit_optimized_daily(ws, row_map, col_idx)
        
        # 毛利%
        if '毛利%' in row_map and '发行毛利' in row_map and '流水' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value
            revenue = ws.cell(row_map['流水'], col_idx).value
            
            if profit is not None and revenue is not None and revenue != 0:
                ws.cell(row_map['毛利%'], col_idx).value = round(profit / revenue * 100) / 100
                ws.cell(row_map['毛利%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['毛利%'], col_idx).value = None
        
        # 项目利润（缺失科目按0处理）
        if '项目利润' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value or 0 if '发行毛利' in row_map else 0
            cost = ws.cell(row_map['研发成本'], col_idx).value or 0 if '研发成本' in row_map else 0
            hc = ws.cell(row_map['发行人力'], col_idx).value or 0 if '发行人力' in row_map else 0
            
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

def calculate_tax_optimized_daily(ws, row_map, col_idx, is_domestic):
    """日报优化版税金计算"""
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

def calculate_gross_profit_optimized_daily(ws, row_map, col_idx):
    """日报优化版发行毛利计算"""
    required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本', 
                    '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本', '税金']
    
    if all(row in row_map for row in required_rows):
        total = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
        ws.cell(row_map['发行毛利'], col_idx).value = total

def fill_sheet_original_logic(ws, merged_df, game):
    """使用原版本逻辑但优化性能的填表函数"""
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)
    
    # 获取币种信息
    currency = merged_df[merged_df['二级游戏名称'] == game]['币种'].iloc[0]
    
    # 预筛选游戏数据以提高性能
    game_data = merged_df[merged_df['二级游戏名称'] == game]
    
    # 从第5行开始处理考核科目
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if not subject:  # 空值检查
            continue
        # 增强计算行跳过机制
        if any(calc == str(subject).strip() for calc in ['渠道分成后收入','CP收入','税金','市场投入','市场投入%','发行毛利','毛利%','活跃天数','DAU','正式','外包','客服','发行HC','HC天数','项目利润','项目利润%']):
            continue
        
        # 统一处理所有列
        for col_idx in range(2, ws.max_column + 1):
            col_name = ws.cell(1, col_idx).value
            filter_value = ws.cell(2, col_idx).value
            if not col_name or not filter_value:
                continue
            
            # 统一数据源查询
            filter_cond = get_time_filter(col_name, filter_value, merged_df)
            filtered = game_data[
                (game_data['考核科目'] == subject) & 
                filter_cond.loc[game_data.index]
            ]
            
            value = filtered['数值'].sum() / UNIT_FACTORS.get(unit, 1)
            # 新增HC科目单位豁免逻辑
            if any(s in str(subject) for s in ['正式HC', '外包HC', '客服HC']):
                value = filtered['数值'].sum()  # 取消单位换算
            
            # 确保不处理计算行
            if not any(calc == str(subject).strip() for calc in ['渠道分成后收入','CP收入','税金','市场投入','市场投入%','发行毛利','毛利%','活跃天数','DAU','正式','外包','客服','发行HC','HC天数','项目利润','项目利润%']):
                ws.cell(row_idx, col_idx).value = value
            
            # 如果是活跃账号科目，统计不同日期数量
            if '活跃账号' in str(subject):
                day_count = filtered['日期'].nunique()                
                
                # 新增数值转换和空值处理
                day_count = int(day_count) if pd.notnull(day_count) else 0
                
                found = False
                for r in range(5, ws.max_row + 1):
                    cell_value = str(ws.cell(r, 1).value).strip()
                    if cell_value == '活跃天数':
                        ws.cell(r, col_idx).value = day_count
                        # 强制刷新单元格数据类型
                        ws.cell(r, col_idx).data_type = 'n'  # 设置为数值类型
                        found = True
                        break
                if not found:
                    pass

            # 处理正式HC科目（新增日期统计）
            if '正式HC' in str(subject):
                day_count_hc = filtered['日期'].nunique()
                day_count_hc = int(day_count_hc) if pd.notnull(day_count_hc) else 0
                
                found_hc = False
                for r in range(5, ws.max_row + 1):
                    cell_value = str(ws.cell(r, 1).value).strip()
                    if cell_value == 'HC天数':
                        ws.cell(r, col_idx).value = day_count_hc
                        ws.cell(r, col_idx).data_type = 'n'  # 设置为数值类型
                        found_hc = True
                        break
                if not found_hc:
                    pass

    # 处理基础计算字段（DAU、正式、外包、客服等）- 使用原版本逻辑
    calculate_derived_fields_original(ws, merged_df, game)
    
    # 更新表头
    ws.cell(3, 1).value = f"{game} {currency} {unit}"
    print_flush(f'完成游戏: {game}')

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
        
        # CP收入计算
        elif subject == 'CP收入':
            income_row = None
            cp_cost_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '收入':
                    income_row = r
                if ws.cell(r, 1).value == 'CP成本':
                    cp_cost_row = r
            
            if income_row and cp_cost_row:
                for col_idx in range(2, ws.max_column + 1):
                    income = ws.cell(income_row, col_idx).value or 0
                    cp_cost = ws.cell(cp_cost_row, col_idx).value or 0
                    ws.cell(row_idx, col_idx).value = income + cp_cost
        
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
            is_domestic = merged_df[merged_df['二级游戏名称'] == game]['是否国服'].iloc[0]
            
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

        # 项目利润（缺失科目按0处理）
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
            
            # 即使有科目缺失也继续计算，缺失的按0处理
            for col_idx in range(2, ws.max_column + 1):
                profit = ws.cell(profit_row, col_idx).value or 0 if profit_row else 0
                cost = ws.cell(cost_row, col_idx).value or 0 if cost_row else 0
                hc = ws.cell(hc_row, col_idx).value or 0 if hc_row else 0
                
                ws.cell(row_idx, col_idx).value = profit + cost + hc
        
        # 项目利润%
        elif subject == '项目利润%':
            project_profit_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '项目利润':
                    project_profit_row = r
                if ws.cell(r, 1).value == '流水':
                    revenue_row = r
            
            if project_profit_row and revenue_row:
                for col_idx in range(2, ws.max_column + 1):
                    profit = ws.cell(project_profit_row, col_idx).value
                    revenue = ws.cell(revenue_row, col_idx).value
                    
                    if profit is not None and revenue is not None and revenue != 0:
                        ws.cell(row_idx, col_idx).value = profit / revenue
                        ws.cell(row_idx, col_idx).number_format = '0%'
                    else:
                        ws.cell(row_idx, col_idx).value = None

def fill_sheet_optimized(ws, merged_df, game):
    """优化版本的填表函数"""
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)
    
    # 获取币种信息
    currency = merged_df[merged_df['二级游戏名称'] == game]['币种'].iloc[0]
    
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
        
        # CP收入计算
        if 'CP收入' in row_map and '收入' in row_map and 'CP成本' in row_map:
            income = ws.cell(row_map['收入'], col_idx).value or 0
            cp_cost = ws.cell(row_map['CP成本'], col_idx).value or 0
            ws.cell(row_map['CP收入'], col_idx).value = income + cp_cost
        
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
        
        # 项目利润（缺失科目按0处理）
        if '项目利润' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value or 0 if '发行毛利' in row_map else 0
            cost = ws.cell(row_map['研发成本'], col_idx).value or 0 if '研发成本' in row_map else 0
            hc = ws.cell(row_map['发行人力'], col_idx).value or 0 if '发行人力' in row_map else 0
            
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
    is_domestic = merged_df[merged_df['二级游戏名称'] == game]['是否国服'].iloc[0]
    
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
            try:
                # 转换Excel日期格式
                if isinstance(cell_value, (int, float)):
                    excel_epoch = pd.Timestamp('1899-12-30')
                    current_date = excel_epoch + pd.Timedelta(days=cell_value)
                else:
                    current_date = pd.to_datetime(cell_value)
                
                if max_date is None or current_date > max_date:
                    max_date = current_date
            except Exception:
                # 跳过无法解析的日期值（如果文件未保存计算值）
                continue
    return max_date

def get_active_date_columns(ws):
    """获取有效日期列：只保留到最大日期所在列为止，避免右侧旧日期列把最新日期挤到后面。"""
    date_cols = []
    max_date = None
    max_date_col = None

    for col_idx in range(2, ws.max_column + 1):
        if ws.cell(1, col_idx).value != '日期':
            continue

        date_cols.append(col_idx)
        cell_value = ws.cell(2, col_idx).value
        if not cell_value:
            continue

        try:
            if isinstance(cell_value, (int, float)):
                excel_epoch = pd.Timestamp('1899-12-30')
                current_date = excel_epoch + pd.Timedelta(days=cell_value)
            else:
                current_date = pd.to_datetime(cell_value)
        except Exception:
            continue

        if max_date is None or current_date > max_date:
            max_date = current_date
            max_date_col = col_idx

    if max_date_col is None:
        return date_cols

    return [col_idx for col_idx in date_cols if col_idx <= max_date_col]

def restore_header_display_values(ws):
    """补回模板第3行显示标题；data_only=True 读取公式缓存为空时会把这些格子读成空白。"""
    for col_idx in range(2, ws.max_column + 1):
        header_name = ws.cell(1, col_idx).value
        if header_name not in ['数据源标识', '月份', '日期']:
            continue

        row2_value = ws.cell(2, col_idx).value
        row3_cell = ws.cell(3, col_idx)
        if row3_cell.value in [None, ''] and row2_value not in [None, '']:
            row3_cell.value = row2_value

def main():
    try:
        print_flush('日报优化版脚本开始执行')
        template_wb = load_template()
        df = load_source_data()
        print_flush(f'数据源加载完成，共 {len(df)} 条记录')
        
        # 获取默认模板工作表用于日期过滤
        default_template_ws = template_wb['自研']
        max_date = get_max_date_from_template(default_template_ws)
        
        if max_date:
            print_flush(f'过滤掉日期晚于 {max_date.strftime("%Y-%m-%d")} 的数据')
            df['日期'] = pd.to_datetime(df['日期'])
            filtered_df = df[df['日期'].isna() | (df['日期'] <= max_date)]
            print_flush(f'过滤后数据条数: {len(filtered_df)}')
        else:
            filtered_df = df
            print_flush('未找到有效日期限制，使用全部数据')

        output_wb = template_wb

        # 动态填充模板各sheet的日期列（row2、row3）
        # 先算出模板最多有多少日期槽（取第一个有效模板的槽数）
        _n_slots = 28  # 默认值
        for _s in ['自研', '代理自发', 'X36国服2', '自研外发', 'UWM国服2']:
            if _s in template_wb.sheetnames:
                _n_slots = len(get_active_date_columns(template_wb[_s]))
                break
        daily_dates = sorted(
            filtered_df['日期'].dropna().dt.normalize().unique()
        )[-_n_slots:]  # 取最新的 N 天，N = 模板日期槽数
        print_flush(f'填充日期列，共 {len(daily_dates)} 个日期（模板槽位={_n_slots}）: {daily_dates[0].date() if daily_dates else "无"} ~ {daily_dates[-1].date() if daily_dates else "无"}')
        for tpl_sheet in ['自研', '代理自发', 'X36国服2', '自研外发', 'UWM国服2']:
            if tpl_sheet not in template_wb.sheetnames:
                continue
            tws = template_wb[tpl_sheet]
            date_col_indices = get_active_date_columns(tws)
            for slot_idx, col_idx in enumerate(date_col_indices):
                if slot_idx < len(daily_dates):
                    dt = daily_dates[slot_idx].to_pydatetime()
                    tws.cell(row=2, column=col_idx).value = dt
                    tws.cell(row=3, column=col_idx).value = dt
                else:
                    tws.cell(row=2, column=col_idx).value = None
                    tws.cell(row=3, column=col_idx).value = None
            restore_header_display_values(tws)

        unique_games = filtered_df['二级游戏名称'].unique()
        # 过滤掉空值/None/NaN/纯空白（防止 new_ws.title = None 报错）
        unique_games = [
            g for g in unique_games
            if g is not None and pd.notna(g) and str(g).strip() != ''
        ]
        print_flush(f'开始处理 {len(unique_games)} 个游戏...')
        
        # 记录已删除的模板工作表，避免重复删除
        deleted_sheets = set()
        
        for i, game in enumerate(unique_games, 1):
            print_flush(f'处理第 {i}/{len(unique_games)} 个游戏: {game}')
            
            # 根据游戏名称选择对应的模板工作表
            template_sheet_name = get_template_sheet_name(game)
            print_flush(f'使用模板工作表: {template_sheet_name}')
            
            template_ws = template_wb[template_sheet_name]
            new_ws = output_wb.copy_worksheet(template_ws)
            new_ws.title = str(game)
            fill_sheet_optimized_smart(new_ws, filtered_df, game)  # 使用智能优化版本
            new_ws.sheet_view.showGridLines = False
        
        # 删除所有模板工作表
        print_flush('删除模板工作表...')
        for sheet_name in ['自研', 'X36国服2', '自研外发', '代理自发', 'SG1国服2', 'UWM国服2']:
            if sheet_name in output_wb.sheetnames and sheet_name not in deleted_sheets:
                try:
                    output_wb.remove(output_wb[sheet_name])
                    deleted_sheets.add(sheet_name)
                    print_flush(f'已删除模板工作表: {sheet_name}')
                except Exception as e:
                    print_flush(f'删除模板工作表 {sheet_name} 时出错: {str(e)}')
        
        current_date = datetime.now().strftime('%Y%m%d')
        
        # 确保输出目录存在
        output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表'
        os.makedirs(output_dir, exist_ok=True)
        
        output_path = f'{output_dir}/展示报表-第二步-可视化查询结果（日报）.xlsx'
        desktop_path = f'/Users/yuqingchen/Desktop/考核日报_{current_date}.xlsx'
        
        import shutil
        output_wb.save(output_path)
        shutil.copy2(output_path, desktop_path)
        print_flush(f'文件已保存到: {desktop_path}')
        print_flush('✅日报优化版脚本执行完成')
        
    except Exception as e:
        print_flush(f'❌执行失败: {str(e)}')
        import traceback
        traceback.print_exc()
        raise

if __name__ == '__main__':
    main()
