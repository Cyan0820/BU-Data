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
        wb = load_workbook(template_path)
        return wb
    except Exception as e:
        raise Exception(f'加载模板文件失败: {str(e)}')

def get_template_sheet_name(game_name):
    """根据游戏名称返回对应的模板工作表名称"""
    if game_name == 'X36国服':
        return 'X36国服'
    elif game_name in ['ROR国服', 'UWM国服']:
        return '代理自发'
    elif game_name in ['StarG东南亚', 'M2G欧美']:
        return '自研外发'
    else:
        return '自研'

def load_source_data():
    source_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第三步-添加临时数据源.parquet'
    if not os.path.exists(source_path):
        raise FileNotFoundError(f'数据源文件不存在: {source_path}')
    try:
        return pd.read_parquet(source_path)
    except Exception as e:
        raise Exception(f'加载数据源文件失败: {str(e)}')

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

def fill_sheet(ws, merged_df, game):
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)
    
    # 获取币种信息
    currency = merged_df[merged_df['二级游戏名称'] == game]['币种'].iloc[0]
    
    # 从第5行开始处理考核科目
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if not subject:  # 空值检查
            continue
        # 增强计算行跳过机制
        if any(calc == str(subject).strip() for calc in ['渠道分成后收入','CP收入','税金','市场投入','市场投入%','发行毛利','毛利%','活跃天数','DAU','正式','外包','客服','发行HC','HC天数','项目利润']):
            continue
        
        # 统一处理所有列
        for col_idx in range(2, ws.max_column + 1):
            col_name = ws.cell(1, col_idx).value
            filter_value = ws.cell(2, col_idx).value
            if not col_name or not filter_value:
                continue
            
            # 统一数据源查询
            filter_cond = get_time_filter(col_name, filter_value, merged_df)
            filtered = merged_df[
                (merged_df['二级游戏名称'] == game) & 
                (merged_df['考核科目'] == subject) & 
                filter_cond
            ]
            
            value = filtered['数值'].sum() / UNIT_FACTORS.get(unit, 1)
            # 新增HC科目单位豁免逻辑
            if any(s in str(subject) for s in ['正式HC', '外包HC', '客服HC']):
                value = filtered['数值'].sum()  # 取消单位换算
            
            # 确保不处理计算行
            if not any(calc == str(subject).strip() for calc in ['渠道分成后收入','CP收入','税金','市场投入','市场投入%','发行毛利','毛利%','活跃天数','DAU','正式','外包','客服','发行HC','HC天数','项目利润']):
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
        
        # CP收入
        elif subject == 'CP收入':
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
            is_domestic = merged_df[merged_df['二级游戏名称'] == game]['是否国服'].iloc[0]
            
            if is_domestic == '是':  # 只有国服游戏才计算税金
                income_row = None
                channel_row = None
                ip_row = None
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
                    if ws.cell(r, 1).value == 'CP成本':
                        cp_row = r
                    if ws.cell(r, 1).value == 'IP成本':
                        ip_row = r
                    if ws.cell(r, 1).value == '运维成本':
                        ops_row = r
                    if ws.cell(r, 1).value == '客服&信息费用':
                        service_row = r
                    if ws.cell(r, 1).value == '手续费':
                        fee_row = r
                    if ws.cell(r, 1).value == '其他费用':
                        other_row = r
                    if ws.cell(r, 1).value == '营销费用':
                        marketing_row = r
                    if ws.cell(r, 1).value == '买量成本':
                        buy_cost_row = r
                
                if all([income_row, channel_row, ip_row, ops_row, service_row, fee_row, other_row, marketing_row, buy_cost_row]):
                    for col_idx in range(2, ws.max_column + 1):
                        values = {}
                        for name, row in [('收入', income_row), ('渠道成本', channel_row), 
                                        ('CP成本', cp_row),('IP成本', ip_row), ('运维成本', ops_row),
                                        ('客服&信息费用', service_row), ('手续费', fee_row),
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
            rows_to_find = ['收入', '渠道成本', 'CP成本','IP成本', '运维成本', '客服&信息费用', 
                           '手续费', '其他费用', '营销费用', '买量成本', '税金']
            row_dict = {}
            
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value in rows_to_find:
                    row_dict[ws.cell(r, 1).value] = r
            
            if len(row_dict) == len(rows_to_find):
                for col_idx in range(2, ws.max_column + 1):
                    values = {}
                    for item in rows_to_find:
                        value = ws.cell(row_dict[item], col_idx).value
                        values[item] = value if value is not None else 0
                    
                    # 计算总和
                    profit_value = sum(values.values())
                    ws.cell(row_idx, col_idx).value = profit_value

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
                    
                    if profit is None or revenue is None or revenue == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        ws.cell(row_idx, col_idx).value = round(profit / revenue * 100) / 100
                        ws.cell(row_idx, col_idx).number_format = '0%'

        # 新增项目利润计算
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
            
            # 修改逻辑：即使某些行不存在，也进行计算，缺失的当作0处理
            for col_idx in range(2, ws.max_column + 1):
                profit = ws.cell(profit_row, col_idx).value if profit_row else 0
                cost = ws.cell(cost_row, col_idx).value if cost_row else 0
                hc = ws.cell(hc_row, col_idx).value if hc_row else 0
                
                # 将None值转换为0
                profit = profit if profit is not None else 0
                cost = cost if cost is not None else 0
                hc = hc if hc is not None else 0
                
                project_profit = profit + cost + hc
                ws.cell(row_idx, col_idx).value = project_profit

        # 新增汇总字段计算（放在基础计算完成后）
        elif subject == '项目利润%':
            profit_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '项目利润':
                    profit_row = r
                if ws.cell(r, 1).value == '流水':
                    revenue_row = r
            
            if profit_row and revenue_row:
                for col_idx in range(2, ws.max_column + 1):
                    profit = ws.cell(profit_row, col_idx).value
                    revenue = ws.cell(revenue_row, col_idx).value
                    
                    if profit is None or revenue is None or revenue == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        try:
                            result = profit / revenue
                            ws.cell(row_idx, col_idx).value = result
                            ws.cell(row_idx, col_idx).number_format = '0%'
                        except Exception as e:
                            ws.cell(row_idx, col_idx).value = None

        # 新增汇总字段计算（放在基础计算完成后）
        elif subject == '净利%':
            profit_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 1).value == '项目利润':
                    profit_row = r
                if ws.cell(r, 1).value == '流水':
                    revenue_row = r
            
            if profit_row and revenue_row:
                for col_idx in range(2, ws.max_column + 1):
                    profit = ws.cell(profit_row, col_idx).value
                    revenue = ws.cell(revenue_row, col_idx).value
                    
                    if profit is None or revenue is None or revenue == 0:
                        ws.cell(row_idx, col_idx).value = None
                    else:
                        try:
                            result = profit / revenue
                            ws.cell(row_idx, col_idx).value = result
                            ws.cell(row_idx, col_idx).number_format = '0%'
                        except Exception as e:
                            ws.cell(row_idx, col_idx).value = None

    # 单独处理发行HC（确保在正式、外包、客服计算完成后）
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if subject == '发行HC':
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
                    
                    sum_value = formal + outsource + service
                    ws.cell(row_idx, col_idx).value = sum_value

    # 更新表头到第3行
    ws.cell(3, 1).value = f"{game} {currency} {unit}"
    print_flush(f'完成游戏: {game}')

# 在main函数前新增函数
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





# 修改main函数
def main():
    try:
        print_flush('脚本开始执行')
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
        
        unique_games = filtered_df['二级游戏名称'].unique()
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
            new_ws.title = game
            fill_sheet(new_ws, filtered_df, game)
            new_ws.sheet_view.showGridLines = False
        
        # 删除所有模板工作表
        print_flush('删除模板工作表...')
        for sheet_name in ['自研', 'X36国服', '自研外发', '代理自发']:
            if sheet_name in output_wb.sheetnames and sheet_name not in deleted_sheets:
                output_wb.remove(output_wb[sheet_name])
                deleted_sheets.add(sheet_name)
        

        
        current_date = datetime.now().strftime('%Y%m%d')
        
        # 确保输出目录存在
        output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表'
        os.makedirs(output_dir, exist_ok=True)
        
        output_path = f'{output_dir}/展示报表-第二步-可视化查询结果（日报）-临时数据版.xlsx'
        desktop_path = f'/Users/yuqingchen/Desktop/考核日报_{current_date}.xlsx'
        
        output_wb.save(output_path)
        output_wb.save(desktop_path)
        print_flush(f'文件已保存到: {desktop_path}')
        print_flush('✅脚本执行完成')
        
    except Exception as e:
        print_flush(f'❌执行失败: {str(e)}')
        raise

if __name__ == '__main__':
    main()
