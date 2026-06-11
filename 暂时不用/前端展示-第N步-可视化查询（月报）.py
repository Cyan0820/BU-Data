import pandas as pd
import re
from openpyxl import load_workbook
from pathlib import Path

# 单位换算系数
UNIT_FACTORS = {
    '万': 10000,
    '千': 1000,
    '百万': 1000000,
    '亿': 100000000
}

def load_template():
    base_dir = Path('/Users/yuqingchen/Desktop/LX系统化')
    template_path = base_dir / '输入' / '考核月报.xlsx'
    wb = load_workbook(str(template_path))
    return wb

def load_source_data():
    base_dir = Path('/Users/yuqingchen/Desktop/LX系统化')
    source_path = base_dir / '输出中间数据' / '展示数据' / '展示数据-第二步-数据源合并结果.parquet'
    return pd.read_parquet(str(source_path))

def process_header(ws):
    # 从第2单元格获取单位
    unit = ws.cell(2, 1).value
    # 已移除split_col相关逻辑
    return unit

def get_time_filter(col_name, filter_value, df):
    # 根据模板列名和筛选值匹配数据
    if col_name not in df.columns:
        return pd.Series([False] * len(df), index=df.index)

    # 处理日期类型转换
    if '日期' in col_name or '月份' in col_name:
        try:
            # 处理Excel日期格式(自1900年1月1日以来的天数)
            if isinstance(filter_value, (int, float)):
                # Excel日期到Python datetime转换
                excel_epoch = pd.Timestamp('1899-12-30')
                filter_date = excel_epoch + pd.Timedelta(days=int(filter_value))
            else:
                # 统一转换为datetime格式
                filter_date = pd.to_datetime(filter_value)
            
            # 处理数据源列
            if pd.api.types.is_datetime64_any_dtype(df[col_name]):
                df_date = df[col_name]
            else:
                # 尝试处理可能的Excel日期数字
                def convert_to_date(val):
                    try:
                        if isinstance(val, (int, float)) or (isinstance(val, str) and val.isdigit()):
                            excel_number = float(val)
                            return pd.Timestamp('1899-12-30') + pd.Timedelta(days=excel_number)
                        return pd.to_datetime(val, errors='coerce')
                    except:
                        return pd.NaT

                df_date = df[col_name].apply(convert_to_date)
            
            # 根据列名类型返回不同比较结果
            if '月份' in col_name:
                # 确保月份格式统一为YYYY年MM月
                df_month = df_date.dt.strftime('%Y年%m月')
                filter_month = filter_date.strftime('%Y年%m月')
                return df_month == filter_month
            else:
                return df_date.dt.date == filter_date.date()
        except Exception as e:
            print(f'⚠️ 日期转换失败: {e}')
            return pd.Series([False] * len(df), index=df.index)

    return df[col_name].astype(str) == str(filter_value)

def fill_sheet(ws, merged_df, game):
    print(f'处理: {game}')
    unit = process_header(ws)
    
    # 获取币种信息
    currency = merged_df[merged_df['项目损益表游戏名称'] == game]['币种'].iloc[0]
    
    # 预先缓存所有行的位置
    row_positions = {}
    for r in range(4, ws.max_row + 1):
        subject = ws.cell(r, 1).value
        if subject:
            row_positions[str(subject).strip()] = r
    
    # 预先处理所有需要的数据过滤
    filtered_data = {}
    for col_idx in range(2, ws.max_column + 1):
        col_name = ws.cell(1, col_idx).value
        filter_value = ws.cell(2, col_idx).value
        if col_name and filter_value:
            filter_cond = get_time_filter(col_name, filter_value, merged_df)
            filtered_data[col_idx] = filter_cond
    
    # 从第4行开始处理考核科目
    for row_idx in range(4, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if not subject:  # 空值检查
            continue
        # 增强计算行跳过机制
        if any(calc in str(subject) for calc in ['渠道分成后收入','税金','市场投入','市场投入%','发行毛利','毛利%','天数','DAU']):
            continue
        
        # 统一处理所有列
        for col_idx in range(2, ws.max_column + 1):
            col_name = ws.cell(1, col_idx).value
            filter_value = ws.cell(2, col_idx).value
            if not col_name or not filter_value:
                continue
            
            # 使用预先过滤的数据
            filter_cond = filtered_data.get(col_idx, pd.Series([False] * len(merged_df)))
            filtered = merged_df[
                (merged_df['项目损益表游戏名称'] == game) &  
                (merged_df['考核科目'] == subject) & 
                filter_cond
            ]
            
            value = filtered['数值'].sum() / UNIT_FACTORS.get(unit, 1)
            ws.cell(row_idx, col_idx).value = value
            
            # 如果是活跃账号科目，统计不同月份数量
            if '活跃账号' in str(subject):
                day_count = filtered['日期'].nunique()
                day_count = int(day_count) if pd.notnull(day_count) else 0
                
                if '天数' in row_positions:
                    ws.cell(row_positions['天数'], col_idx).value = day_count
                    ws.cell(row_positions['天数'], col_idx).data_type = 'n'

    # 使用缓存的行位置处理计算字段
    process_calculated_fields(ws, row_positions, merged_df, game, unit)
    
    # 更新表头
    ws.cell(2, 1).value = f"{game} {currency} {unit}"

def process_calculated_fields(ws, row_positions, merged_df, game, unit):
    """处理所有计算字段"""
    # DAU计算
    if all(key in row_positions for key in ['DAU', '活跃账号', '天数']):
        process_dau(ws, row_positions)
    
    # 渠道分成后收入
    if all(key in row_positions for key in ['渠道分成后收入', '收入', '渠道成本']):
        process_channel_revenue(ws, row_positions)
    
    # 市场投入
    if all(key in row_positions for key in ['市场投入', '营销费用', '买量成本']):
        process_market_investment(ws, row_positions)
    
    # 市场投入%
    if all(key in row_positions for key in ['市场投入%', '市场投入', '流水']):
        process_market_percentage(ws, row_positions)
    
    # 税金
    if '税金' in row_positions:
        process_tax(ws, row_positions, merged_df, game)
    
    # 发行毛利
    if '发行毛利' in row_positions:
        process_gross_profit(ws, row_positions)
    
    # 毛利%
    if all(key in row_positions for key in ['毛利%', '发行毛利', '流水']):
        process_profit_percentage(ws, row_positions)

def process_dau(ws, row_positions):
    """处理DAU计算"""
    dau_row = row_positions['DAU']
    active_row = row_positions['活跃账号']
    day_row = row_positions['天数']
    
    for col_idx in range(2, ws.max_column + 1):
        active_value = ws.cell(active_row, col_idx).value
        day_value = ws.cell(day_row, col_idx).value
        
        if active_value is None or day_value is None:
            ws.cell(dau_row, col_idx).value = None
        elif day_value == 0:
            ws.cell(dau_row, col_idx).value = active_value
        else:
            ws.cell(dau_row, col_idx).value = active_value / day_value

def process_channel_revenue(ws, row_positions):
    """处理渠道分成后收入"""
    revenue_row = row_positions['渠道分成后收入']
    income_row = row_positions['收入']
    channel_row = row_positions['渠道成本']
    
    for col_idx in range(2, ws.max_column + 1):
        income = ws.cell(income_row, col_idx).value or 0
        cost = ws.cell(channel_row, col_idx).value or 0
        ws.cell(revenue_row, col_idx).value = income + cost

def process_market_investment(ws, row_positions):
    """处理市场投入"""
    market_row = row_positions['市场投入']
    marketing_row = row_positions['营销费用']
    buy_cost_row = row_positions['买量成本']
    
    for col_idx in range(2, ws.max_column + 1):
        marketing = ws.cell(marketing_row, col_idx).value or 0
        buy_cost = ws.cell(buy_cost_row, col_idx).value or 0
        ws.cell(market_row, col_idx).value = marketing + buy_cost

def process_market_percentage(ws, row_positions):
    """处理市场投入百分比"""
    percentage_row = row_positions['市场投入%']
    market_row = row_positions['市场投入']
    revenue_row = row_positions['流水']
    
    for col_idx in range(2, ws.max_column + 1):
        market = ws.cell(market_row, col_idx).value or 0
        revenue = ws.cell(revenue_row, col_idx).value or 0
        if revenue != 0:
            ws.cell(percentage_row, col_idx).value = market / revenue
            ws.cell(percentage_row, col_idx).number_format = '0%'

def process_tax(ws, row_positions, merged_df, game):
    """处理税金"""
    is_domestic = merged_df[merged_df['项目损益表游戏名称'] == game]['是否国服'].iloc[0]
    tax_row = row_positions['税金']
    
    if is_domestic == '是':
        required_fields = ['收入', '渠道成本', 'IP成本', '运维成本', '客服&信息费用', 
                          '手续费', '其他费用', '营销费用', '买量成本']
        
        if all(field in row_positions for field in required_fields):
            for col_idx in range(2, ws.max_column + 1):
                total = sum(ws.cell(row_positions[field], col_idx).value or 0 
                          for field in required_fields)
                ws.cell(tax_row, col_idx).value = -total * 0.0072
    else:
        for col_idx in range(2, ws.max_column + 1):
            ws.cell(tax_row, col_idx).value = 0

def process_gross_profit(ws, row_positions):
    """处理发行毛利"""
    profit_row = row_positions['发行毛利']
    required_fields = ['收入', '渠道成本', 'IP成本', '运维成本', '客服&信息费用', 
                      '手续费', '其他费用', '营销费用', '买量成本', '税金']
    
    if all(field in row_positions for field in required_fields):
        for col_idx in range(2, ws.max_column + 1):
            total = sum(ws.cell(row_positions[field], col_idx).value or 0 
                       for field in required_fields)
            ws.cell(profit_row, col_idx).value = total

def process_profit_percentage(ws, row_positions):
    """处理毛利百分比"""
    percentage_row = row_positions['毛利%']
    profit_row = row_positions['发行毛利']
    revenue_row = row_positions['流水']
    
    for col_idx in range(2, ws.max_column + 1):
        profit = ws.cell(profit_row, col_idx).value or 0
        revenue = ws.cell(revenue_row, col_idx).value or 0
        if revenue != 0:
            ws.cell(percentage_row, col_idx).value = round(profit / revenue * 100) / 100
            ws.cell(percentage_row, col_idx).number_format = '0%'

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

# 修改main函数中的调用方式
def main():
    print('🚀 开始生成月报')
    template_wb = load_template()
    df = load_source_data()
    
    template_ws = template_wb['模板']
    # 隐藏模板页的网格线
    template_ws.sheet_view.showGridLines = False
    
    max_date = get_max_date_from_template(template_ws)
    
    if max_date:
        print(f'数据截止日期: {max_date.strftime("%Y-%m-%d")}')
        df['日期'] = pd.to_datetime(df['日期'])
        filtered_df = df[df['日期'] <= max_date]
    else:
        filtered_df = df
        print('⚠️ 未找到日期限制，使用全部数据')
    
    output_wb = template_wb
    template_ws = output_wb['模板']
    
    game_count = len(filtered_df['项目损益表游戏名称'].unique())
    print(f'开始处理 {game_count} 个游戏')
    
    for game in filtered_df['项目损益表游戏名称'].unique():
        new_ws = output_wb.copy_worksheet(template_ws)
        new_ws.title = game
        # 在处理循环中添加进度提示
# 由于 game_name 未定义，使用当前
        fill_sheet(new_ws, filtered_df, game)
    
    output_wb.remove(template_ws)
    
    base_dir = Path('/Users/yuqingchen/Desktop/LX系统化')
    output_path = base_dir / '输出中间数据' / '展示数据' / '展示数据-第四步-可视化查询结果（月报）.xlsx'
    output_wb.save(str(output_path))
    print(f'✅ 月报生成完成')

if __name__ == '__main__':
    main()